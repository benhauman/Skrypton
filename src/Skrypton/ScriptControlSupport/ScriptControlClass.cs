using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.CodeTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;

namespace Skrypton.ScriptControlSupport
{
    public sealed class ScriptControlClass : IScriptControl, IDisposable
    {
        private int _timeout = -1; // -1 means no timeout (infinite execution time) - MSScriptControl has 10000, Skrypton does not stop a host's script that it did not limit
        private bool _allowUI = true; // as MSScriptControl: MsgBox / InputBox through the host services; False: error 70 Permission denied
        private string _language = "";// ('VBScript') No scripting language is selected by default. It must be set explicitly, otherwise script execution will fail
        private ScriptControlStates _state = ScriptControlStates.Initialized;
        private int _sitehWnd; // required (Must be a valid HWND (window handle)) if allowUI is true otherwise ignored. No host window is associated by default => 0
        private bool _useSafeSubset; // as MSScriptControl: False; True - CreateObject only of the objects that are safe for scripting, no GetObject
        private bool _engineStarted; // code was added or run since the creation / Reset: UseSafeSubset cannot be changed (as MSScriptControl)

        //private Error _error; // Default value: null (or Nothing in VBScript) — no error has occurred yet.
        //#pragma warning disable CS0414 // The field is assigned but its value is never used
        //        private object _codeObject = null; // Default value: null (or Nothing in VBScript) — no code object has been set yet. This allows you to interact with script members directly, instead of using Run or ExecuteStatement.
        //#pragma warning restore CS0414 // The field is assigned but its value is never used
        private readonly ScriptControlConfiguration _config;

        public ScriptControlClass(IRuntimeHost engineRuntimeHost, IRuntimeLogger engineRuntimeLogger, CultureInfo engineCulture, ScriptControlConfiguration config)
        {
            EngineRuntimeHost = engineRuntimeHost ?? throw new ArgumentNullException(nameof(engineRuntimeHost));
            EngineCulture = engineCulture ?? throw new ArgumentNullException(nameof(engineCulture));
            EngineRuntimeLogger = engineRuntimeLogger ?? throw new ArgumentNullException(nameof(engineRuntimeLogger));
            _config = config ?? throw new ArgumentNullException(nameof(config));
            if ((config is ScriptEngineConfiguration engineConfig) && (engineConfig.Mode != ScriptEngineMode.ScriptControl))
                throw new ArgumentException($"A configuration in {nameof(ScriptEngineMode)}.{engineConfig.Mode} is for {nameof(EagerScriptEngine)}, not for {nameof(ScriptControlClass)} (issue #190)", nameof(config));
        }

        string IScriptControl.Language { get => _language; set => _language = value; }
        ScriptControlStates IScriptControl.State
        {
            get => _state;

            // Initialized / Connected; the code and the variables stay (as MSScriptControl - Reset discards them); another value: "The value is
            // not a valid state." (error 380 of MSScriptControl)
            set => _state = ((value == ScriptControlStates.Initialized) || (value == ScriptControlStates.Connected))
                ? value
                : throw new ArgumentOutOfRangeException(nameof(value), value, "The value is not a valid state.");
        }
        int IScriptControl.SitehWnd { get => _sitehWnd; set => _sitehWnd = value; }

        /// <summary>
        /// The time limit of ExecuteStatement / Eval / Run / AddCode in milliseconds: then the script is aborted (ScriptAbortedException, Error
        /// 0x80004005 "The script was aborted because execution exceeded the specified timeout period.", events Error and Timeout); -1
        /// (NoTimeout) or 0: no limit; below -1: "The timeout value must be greater than or equal to 0." (error 380 of MSScriptControl)
        /// </summary>
        int IScriptControl.Timeout
        {
            get => _timeout;
            set => _timeout = (value >= ScriptControlConstants.NoTimeout) ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "The timeout value must be greater than or equal to 0.");
        }

        bool IScriptControl.AllowUI { get => _allowUI; set => _allowUI = value; }

        /// <summary>
        /// The safe subset: CreateObject creates only the objects that are safe for scripting (Scripting.Dictionary, VBScript.RegExp, the
        /// DOMDocuments, XMLHTTP, ...; others are error 429), GetObject is error 429; it cannot be changed once code was added or run (until
        /// Reset): InvalidOperationException "Cannot set safety options for engine." (MSScriptControl: 0x80004005)
        /// </summary>
        bool IScriptControl.UseSafeSubset
        {
            get => _useSafeSubset;
            set
            {
                if ((value != _useSafeSubset) && _engineStarted)
                    throw new InvalidOperationException("Cannot set safety options for engine.");
                _useSafeSubset = value;
            }
        }

        // The list of all script modules loaded into the control
        // When you use AddCode(...), the code is added to the default module automatically.
        // All functions, subs, and variables you define live there.
        // Everything goes into the default module unless you load a script file that has modules defined.
        // No named modules (by default).
        // VBScript does not really support named modules like VBA, so everything still ends up in the default module in ScriptControl.
        // If you want true separate modules, you would need multiple ScriptControl instances.
        // !!! You cannot have two modules with the same function name and signature that behave differently
        //    => 1. Use separate ScriptControl instances
        //    => 2. Use different function names
        //    => 3. Wrap in classes/objects (VBScript only) and then instantiate them in vbs code.
        // The Modules collection is mostly for inspection; it does not separate namespaces.
        // VBScript in ScriptControl does not support namespaces or module scoping like C#.
        //
        //   sc.AddCode(@"
        //   Module MathModule
        //       Function Multiply(x, y)
        //           Multiply = x * y
        //       End Function
        //   End Module
        //   ");
        //
        Modules IScriptControl.Modules => throw new NotImplementedException();

        private readonly ScriptControlError _error = new ScriptControlError();
        private IReadOnlyDictionary<int, int>? _lastSourceLineMap;
        private string? _lastScriptContent;
        private string? _lastCsCode; // the C# program of the script - for the column of an error (issue #87)

        /// <summary>
        /// The error raised by the most recent ExecuteStatement call (Number is zero if there was none), see issue #47
        /// </summary>
        Error? IScriptControl.Error => _error;

        object IScriptControl.CodeObject => throw new NotImplementedException();

        /// <summary>
        /// The Subs and Functions declared in the code added with AddCode (see issue #47)
        /// </summary>
        Procedures IScriptControl.Procedures => CompiledScriptCache.GetProcedures(EngineCulture, _code.ToString()); // parsed once per script text (issue #187)

        /// <summary>
        /// _AboutBox (DISPID_ABOUTBOX, -552): the dialog of the control with its name and version - shown through the message box of the host (as
        /// MsgBox); a host without one (no user interface) shows nothing
        /// </summary>
        void IScriptControl._AboutBox()
        {
            string version = typeof(ScriptControlClass).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion
                ?? typeof(ScriptControlClass).Assembly.GetName().Version?.ToString()
                ?? "";
            EngineRuntimeHost.TryGetRuntimeHostService<IHostMessageBoxHostService>()?.ShowMessageBox(
                "Skrypton Script Control " + version + Environment.NewLine + "VBScript translated to C#, compiled with Roslyn and run on .NET.",
                MessageBoxButtons.vbOkOnly,
                AboutBoxTitle);
        }

        internal const string AboutBoxTitle = "About Skrypton Script Control";

        private readonly Dictionary<string, object> _addedObjects = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string[]> _addedObjectMembers = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        void IScriptControl.AddObject(string objectName, object objectInstance, bool addMembers)
        {
            if (objectName == null) throw new ArgumentNullException(nameof(objectName));
            if (string.IsNullOrEmpty(objectName)) throw new ArgumentException("Value cannot be null or empty.", nameof(objectName));

            if (_addedObjects.ContainsKey(objectName))
            {
                // “An object with this name already exists in the script namespace.”
                throw new InvalidOperationException($"An object with this name already exists in the script namespace. '{objectName}' HR:0x800A03EC (SCRIPT_E_DUPLICATEOBJECTNAME)"); // SCRIPT_E_DUPLICATEOBJECTNAME
            }
            if (addMembers)
            {
                string[] methods = objectInstance.GetType().GetMethods(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.DeclaredOnly).Where(x => x.DeclaringType != typeof(object)).Select(x => x.Name).Distinct().ToArray();
                if (methods.Length > 0)
                {
                    _addedObjectMembers.Add(objectName, methods);
                }
            }
            _addedObjects[objectName] = objectInstance ?? throw new ArgumentNullException(nameof(objectInstance));

            if (addMembers)
            {
                //throw new NotImplementedException();
            }
        }

        void IScriptControl.Reset()
        {
            ResetCore();
        }

        /// <summary>
        /// Reset: the code of AddCode is discarded - and the session (its variables and procedures - KeepSession, issue #302)
        /// </summary>
        private void ResetCore()
        {
            _session?.Dispose();
            _session = null;
            _sessionCompatLayer = null;
            _code.Clear();
            _error.Clear();
            _engineStarted = false;
        }

        private readonly StringBuilder _code = new StringBuilder();
        void IScriptControl.AddCode(string code)
        {
            if (string.IsNullOrEmpty(code)) throw new ArgumentException("Value cannot be null or empty.", nameof(code));
            _engineStarted = true;
            _code.Append(code);
            if (_config.KeepSession)
            {
                // the session (issue #302): the statements of the code run now, once - as MSScriptControl
                _code.Append(NewLineNormalized);
                RunInSession(session => session.Add(code), code);
            }
        }

        /// <summary>
        /// The Error event of MSScriptControl: an error of the script reached the host (Error describes it) - before ExecuteStatement / Eval / Run
        /// / AddCode throws it
        /// </summary>
        public event EventHandler? Error;

        /// <summary>
        /// The Timeout event of MSScriptControl: the script was aborted after Timeout milliseconds (after the Error event)
        /// </summary>
        public event EventHandler? Timeout;

        private CancellationToken _abortToken;
        private long _abortDeadline;
        private DefaultRuntimeFunctionalityProvider? _sessionCompatLayer;

        /// <summary>
        /// Runs the script code with the time limit of Timeout: the translated code checks the abort token at every loop iteration and procedure
        /// entry (issue #202)
        /// </summary>
        private T WithTimeLimit<T>(Func<T> run)
        {
            _engineStarted = true;
            using var limit = new CancellationTokenSource();
            if (_timeout > 0)
                limit.CancelAfter(_timeout);
            _abortToken = limit.Token;
            _abortDeadline = DefaultRuntimeFunctionalityProvider.DeadlineAfter(TimeSpan.FromMilliseconds(_timeout));
            if (_sessionCompatLayer != null)
            {
                _sessionCompatLayer.AbortToken = limit.Token;
                _sessionCompatLayer.AbortDeadline = _abortDeadline;
            }
            try
            {
                return run();
            }
            finally
            {
                _abortToken = CancellationToken.None;
                _abortDeadline = 0;
                if (_sessionCompatLayer != null)
                {
                    _sessionCompatLayer.AbortToken = CancellationToken.None;
                    _sessionCompatLayer.AbortDeadline = 0;
                }
            }
        }

        /// <summary>
        /// The error reached the host: Error describes it (set by the caller), the events Error and - if the time limit aborted the script -
        /// Timeout, as MSScriptControl
        /// </summary>
        private void OnError(Exception e)
        {
            Error?.Invoke(this, EventArgs.Empty);
            if (Skrypton.RuntimeSupport.ScriptAbortedException.Find(e)?.TimedOut == true)
                Timeout?.Invoke(this, EventArgs.Empty);
        }

        /// <summary>
        /// Eval: the value of the expression in the global scope of the session (KeepSession - issue #300)
        /// </summary>
        object IScriptControl.Eval(string expression)
        {
            if (string.IsNullOrEmpty(expression)) throw new ArgumentException("Value cannot be null or empty.", nameof(expression));
            if (!_config.KeepSession)
                throw new NotImplementedException("ScriptControl.Eval needs the session: ScriptControlConfiguration keepSession: true (issue #300)");
            return RunInSession(session => session.Evaluate(expression), expression)!;
        }

        // The session of KeepSession (issue #302) - one compat layer for the whole session (Err, the objects of the script)
        private ScriptControlSession? _session;

        private object? RunInSession(Func<ScriptControlSession, object?> work, string code) => WithTimeLimit(() =>
        {
            _error.Clear();
            if (_session == null)
            {
                _sessionCompatLayer = CreateCompatLayer();
                _session = new ScriptControlSession(_config, EngineCulture, _sessionCompatLayer, _addedObjects, _addedObjectMembers);
            }
            try
            {
                return work(_session);
            }
            catch (Exception e)
            {
                _error.SetFrom(e, _session.ProgramAssembly, null, code, _session.ProgramCode);
                OnError(e);
                throw;
            }
        });

        private void RunInSession(Action<ScriptControlSession> work, string code) => RunInSession(session => { work(session); return null; }, code);

        /// <summary>
        /// Ends the session (KeepSession - its variables, the objects of the script, the compat layer)
        /// </summary>
        public void Dispose()
        {
            _session?.Dispose();
            _session = null;
            _sessionCompatLayer = null;
        }

        public void TestTranslatedStatement(string programName, string csCode, string[] nowarn, bool doRun, Action<GlobalReferencesBase> testHandler)
        {
            if (nowarn == null) throw new ArgumentNullException(nameof(nowarn));
            if (testHandler == null) throw new ArgumentNullException(nameof(testHandler));
            if (string.IsNullOrEmpty(csCode)) throw new ArgumentException("Value cannot be null or empty.", nameof(csCode));
            CodeLoadContext? asmctx = RoslynScriptControl.CompileCSharpProgram(_config, programName, codeNumber: _lastExecNumber, csCode, nowarn);
            try
            {
                using Skrypton.RuntimeSupport.IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer = CreateCompatLayer();
                Type tRunner = asmctx!.LoadedAssembly.GetType("TranslatedProgram.Runner", true);
                RunnerBase runner = RunnerBase.CreateRunnerInstanceForType(tRunner, compatLayer);

                EnvironmentReferencesBase environmentReferences = runner.CreateEnvironmentReferencesInstance();

                foreach (KeyValuePair<string, object> externalReferencesEntry in _addedObjects)
                {
                    environmentReferences.InitializeExternalReference(externalReferencesEntry.Key, externalReferencesEntry.Value);
                }

                if (doRun)
                {
                    using GlobalReferencesBase globalRefs = runner.Run(environmentReferences);
                    testHandler(globalRefs);
                }
            }
            finally
            {
                asmctx?.UnloadContextCollectAndWait();
                asmctx = null;
            }
        }
        private static int _lastExecNumber;
        internal static int NextExecNumber() => Interlocked.Increment(ref _lastExecNumber); // threadsafe

        /// <summary>
        /// The assembly of the program that was run by the most recent ExecuteStatement call (programs are cached, see CompiledProgramCache)
        /// </summary>
        public Assembly? LastExecutedProgramAssembly { get; private set; }

        void IScriptControl.ExecuteStatement(string statement)
        {
            if (string.IsNullOrEmpty(statement))
                throw new ArgumentException("Value cannot be null or empty.", nameof(statement));

            if (_config.KeepSession)
            {
                // the session (issue #302): the statement runs in the global scope of the session - its definitions join the session
                RunInSession(session => session.Add(statement), statement);
                return;
            }

            // As with MSScriptControl, Error describes the error raised by the most recent call (and is cleared by a call that succeeds), see issue #47
            _error.Clear();
            LastCompiledScriptKey = null;
            LastCompiledScriptReused = false;
            Assembly? programAssembly = null;
            WithTimeLimit(() =>
            {
                try
                {
                    if (!TryExecuteProcedureOfCompiledScript(statement, out programAssembly))
                        ExecuteStatementCore(statement, out programAssembly);
                }
                catch (Exception e)
                {
                    _error.SetFrom(e, programAssembly, _lastSourceLineMap, _lastScriptContent, _lastCsCode);
                    OnError(e);
                    throw;
                }
                return true;
            });
        }

        /// <summary>
        /// The cache key of the whole compiled script that the most recent ExecuteStatement / Run call used (null if the statement was translated
        /// with the script) and whether that call reused it (no parse, no translation, no compile) - see issue #187
        /// </summary>
        public string? LastCompiledScriptKey { get; private set; }
        public bool LastCompiledScriptReused { get; private set; }

        // A statement that only calls a procedure without arguments ("Name", "Name()", "Call Name" or "Call Name()")
        private static readonly System.Text.RegularExpressions.Regex ProcedureCallStatement = new System.Text.RegularExpressions.Regex(
            @"^\s*(?:call\s+)?(?<name>[a-z][a-z0-9_]*)\s*(?:\(\s*\))?\s*$",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        /// <summary>
        /// If the statement only calls a procedure of the script (without arguments), then the whole script is compiled once (see CompiledScriptCache,
        /// issue #187) - not once per statement - and the procedure is called after the outer scope ran, as if the statement was appended to the script
        /// </summary>
        private bool TryExecuteProcedureOfCompiledScript(string statement, out Assembly? programAssemblyIfCompiled)
        {
            programAssemblyIfCompiled = null;
            System.Text.RegularExpressions.Match match = ProcedureCallStatement.Match(statement);
            if (!match.Success || string.IsNullOrWhiteSpace(_code.ToString()))
                return false;
            string procedureName = match.Groups["name"].Value;
            CompiledScript script = GetCompiledScript(out bool reused);
            if (!script.Procedures.Any(p => p.Name.Equals(procedureName, StringComparison.OrdinalIgnoreCase) && (p.NumArgs == 0)))
                return false; // eg. a call of a host object member or of a procedure with parameters: translated with the script, as before

            programAssemblyIfCompiled = UseCompiledScript(script, reused);
            using CompiledScriptRun run = script.Run(CreateCompatLayer(), _addedObjects);
            run.Call(procedureName, Array.Empty<object?>());
            return true;
        }

        /// <summary>
        /// The whole script, compiled once per version (see CompiledScriptCache, issue #187)
        /// </summary>
        private CompiledScript GetCompiledScript(out bool reused)
        {
            string scriptContent = _code.ToString();
            _lastScriptContent = scriptContent;
            _lastSourceLineMap = null;
            _lastCsCode = null;
            CompiledScript script = CompiledScriptCache.GetOrCompile(new CompiledScriptSource(scriptContent, EngineCulture, _config, _addedObjects.Keys.ToArray(), _addedObjectMembers), out bool compiled);
            reused = !compiled;
            return script;
        }

        private Assembly UseCompiledScript(CompiledScript script, bool reused)
        {
            LastCompiledScriptKey = script.Key;
            LastCompiledScriptReused = reused;
            _lastSourceLineMap = script.SourceLineMap;
            _lastCsCode = script.CsCode;
            _translationIssues.Clear();
            foreach (KeyValuePair<string, int> undeclaredName in script.UndeclaredVariableNames)
                _translationIssues._undeclaredNames[undeclaredName.Key] = undeclaredName.Value;
            LastExecutedProgramAssembly = script.ProgramAssembly;
            return script.ProgramAssembly;
        }

        private void ExecuteStatementCore(string statement, out Assembly? programAssemblyIfCompiled)
        {
            programAssemblyIfCompiled = null;
            //RoslynScriptControl sc = StartAsync(statement, cancellationToken: default).ConfigureAwait(false).GetAwaiter().GetResult();
            //sc.ExecuteStatementAsync(statement)
            string csCode = GenerateCSharpCode(statement, _addedObjectMembers);
            //RoslynScriptControl sc = new RoslynScriptControl();
            //sc.ExecuteStatementAsync(csCode, cancellationToken: default).ConfigureAwait(false).GetAwaiter().GetResult();
            // Identical programs are compiled and loaded once and then reused (see issue #43 and CompiledProgramCache) - each run gets its own compat
            // layer and its own environment / global references, so nothing is shared between runs other than the compiled code
            string cacheKey = CompiledProgramCache.GetKey(csCode, _config.NoWarn, _config.TempEnabled, _config.EnabledLoadFromDisk, _config.TreatWarningsAsErrors);
            Assembly programAssembly = CompiledProgramCache.GetOrAdd(cacheKey, () =>
            {
                int execNumber = Interlocked.Increment(ref _lastExecNumber); // threadsafe
                try
                {
                    CodeLoadContext? asmctx = RoslynScriptControl.CompileCSharpProgram(_config, "TempScriptProgram", codeNumber: execNumber, csCode, _config.NoWarn);
                    return asmctx!.LoadedAssembly;
                }
                catch (CompilationFailedException e) when ((_lastSourceLineMap != null) && Skrypton.LegacyParser.CompilationErrorLine.Record(e, CompiledScript.ScriptLineOf(e.CSharpLine, _lastSourceLineMap)))
                {
                    throw; // (the filter records the line of the script and is false - issue #422 T5)
                }
            });
            LastExecutedProgramAssembly = programAssembly;
            programAssemblyIfCompiled = programAssembly;

            //DefaultRuntimeSupportClassFactory defaultRuntimeSupportClassFactoryInstance = _defaultRuntimeSupportClassFactoryProvider(EngineRuntimeHost, EngineRuntimeLogger, EngineCulture);
            using Skrypton.RuntimeSupport.IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer = CreateCompatLayer();// defaultRuntimeSupportClassFactoryInstance.RuntimeHost, defaultRuntimeSupportClassFactoryInstance.RuntimeLogger, defaultRuntimeSupportClassFactoryInstance.DefaultVBScriptValueRetriever, EngineCulture);
            Type tRunner = programAssembly.GetType("TranslatedProgram.Runner", true)!;
            RunnerBase runner = RunnerBase.CreateRunnerInstanceForType(tRunner, compatLayer);

            EnvironmentReferencesBase environmentReferences = runner.CreateEnvironmentReferencesInstance();

            foreach (KeyValuePair<string, object> externalReferencesEntry in _addedObjects)
            {
                environmentReferences.InitializeExternalReference(externalReferencesEntry.Key, externalReferencesEntry.Value);
            }

            using GlobalReferencesBase globalRefs = runner.Run(environmentReferences);
            // Note: There is no forced GC.Collect / WaitForPendingFinalizers here any more - the compiled program is loaded into the default load
            // context (so it could never be unloaded by a collection) and a blocking full GC per call is expensive on a busy server (see issue #43)

            //if (!weakRef.IsAlive)
            //    Console.WriteLine("ALC successfully unloaded");
            //else
            //    Console.WriteLine("ALC still alive");
        }

        private DefaultRuntimeFunctionalityProvider CreateCompatLayer()
        {
            DefaultRuntimeSupportClassFactory defaultRuntimeSupportClassFactoryInstance = DefaultRuntimeSupportClassFactory.Create(EngineRuntimeHost, EngineRuntimeLogger, EngineCulture);
            DefaultRuntimeFunctionalityProvider compatLayer = new DefaultRuntimeFunctionalityProvider(EngineRuntimeHost, EngineRuntimeLogger, defaultRuntimeSupportClassFactoryInstance.DefaultVBScriptValueRetriever, EngineCulture);
            compatLayer.ScriptChunkRunner = new ScriptChunkRunner(_config, EngineCulture); // code of the run time: Execute / ExecuteGlobal / Eval (issue #256)
            compatLayer.AbortToken = _abortToken; // Timeout
            compatLayer.AbortDeadline = _abortDeadline;
            compatLayer.AllowsUI = () => _allowUI;
            compatLayer.SafeSubset = () => _useSafeSubset;
            if (_setupDefaultRuntimeFunctionalityProvider != null)
            {
                _setupDefaultRuntimeFunctionalityProvider.Invoke(compatLayer);
            }
            return compatLayer;
        }
        private Action<DefaultRuntimeFunctionalityProvider>? _setupDefaultRuntimeFunctionalityProvider;
        public void TestSetDefaultRuntimeFunctionalityProviderSetup(Action<DefaultRuntimeFunctionalityProvider> setupDefaultRuntimeFunctionalityProvider)
        {
            _setupDefaultRuntimeFunctionalityProvider = setupDefaultRuntimeFunctionalityProvider ?? throw new ArgumentNullException(nameof(setupDefaultRuntimeFunctionalityProvider));
        }
        /// <summary>
        /// Call a Sub or Function of the script with arguments, as MSScriptControl's Run: the outer scope of the script runs first, then the procedure
        /// (a ByRef parameter that the procedure changes updates its element of parameters). The whole script is compiled once per version and
        /// reused (issue #187). Error describes the error raised by the call.
        /// </summary>
        object IScriptControl.Run(string procedureName, ref object[] parameters)
        {
            if (string.IsNullOrEmpty(procedureName))
                throw new ArgumentException("Value cannot be null or empty.", nameof(procedureName));
            object?[] arguments = parameters ?? Array.Empty<object?>();
            if (_config.KeepSession)
                return RunInSession(session => session.Run(procedureName, arguments), procedureName)!; // a procedure of the session (issue #302)

            _error.Clear();
            LastCompiledScriptKey = null;
            LastCompiledScriptReused = false;
            Assembly? programAssembly = null;
            return WithTimeLimit(() =>
            {
                try
                {
                    CompiledScript script = GetCompiledScript(out bool reused);
                    if (!script.Procedures.Any(p => p.Name.Equals(procedureName, StringComparison.OrdinalIgnoreCase)))
                        throw new ArgumentException($"The script has no Sub or Function '{procedureName}'", nameof(procedureName));
                    programAssembly = UseCompiledScript(script, reused);
                    using CompiledScriptRun run = script.Run(CreateCompatLayer(), _addedObjects);
                    return run.Call(procedureName, arguments)!;
                }
                catch (Exception e)
                {
                    _error.SetFrom(e, programAssembly, _lastSourceLineMap, _lastScriptContent, _lastCsCode);
                    OnError(e);
                    throw;
                }
            });
        }

        public static object RunProcedure(GlobalReferencesBase globalRefs, string procedureName, object[] parameters)
        {
            if (globalRefs == null) throw new ArgumentNullException(nameof(globalRefs));
            if (parameters == null) throw new ArgumentNullException(nameof(parameters));

            var mi = globalRefs.GetMethodInfoByNameAndArgs(procedureName, parameters);
            return mi.Invoke(globalRefs, parameters);
        }

        public IRuntimeHost EngineRuntimeHost { get; private set; }
        public IRuntimeLogger EngineRuntimeLogger { get; set; }
        public CultureInfo EngineCulture { get; set; }
        /*private Task<RoslynScriptControl> StartAsync(string statementOrNull, CancellationToken cancellationToken)
        {
            string csCode = GenerateCSharpCode(statementOrNull);
            //RoslynScriptControl sc = new RoslynScriptControl();
            //sc.
            //sc.ExecuteStatementAsync(csCode, cancellationToken).ConfigureAwait(false).GetAwaiter().GetResult();
            return Task.FromResult(sc);
            //return Task.CompletedTask;
        }*/
        public string TestGenerateCSharpCode()
        {
            return GenerateCSharpCode(null, _addedObjectMembers);
        }

        int _translationCount;
        private string GenerateCSharpCode(string? statementOrNull, Dictionary<string, string[]> addedObjectMembers)
        {
            string scriptContent = _code.ToString(); // Assume this is populated with the script code to be parsed
            if (!string.IsNullOrEmpty(scriptContent))
            {
                if (statementOrNull != null)
                {
                    scriptContent += NewLineNormalized;
                }
            }
            if (statementOrNull != null)
            {
                scriptContent += statementOrNull;
            }
            NonNullImmutableList<string> externalDependencies = _addedObjects.Keys.ToArray().ToNonNullImmutableList();
            List<ExternalMemberMethodInfo> externalMemberMethods = new List<ExternalMemberMethodInfo>();
            foreach (var xx in addedObjectMembers)
            {
                foreach (string externalMemberName in xx.Value)
                {
                    externalMemberMethods.Add(new ExternalMemberMethodInfo(xx.Key, externalMemberName));
                }
            }

            // Translation warnings ("Option Explicit is ignored ..") go to the trace listeners, not to the console of the host (whose standard output
            // may be the output of the script, eg. for the command line tools)
            var warningLogger = Skrypton.CSharpWriter.DefaultTranslator.CommentsLogger(true, new Skrypton.CSharpWriter.DefaultTranslator.DelegateWrappingWarningLogger(warningMessageText =>
            {
                System.Diagnostics.Trace.WriteLine(warningMessageText, "Skrypton");
            }));

            _translationCount++;

            string programSourceFileNameNoExt = $"ProgramName{(_translationCount > 1 ? _translationCount.ToString(CultureInfo.InvariantCulture) : string.Empty)}";
            if (_config.TempEnabled)
            {
                _config.TempFileWriteAllText($"ProgramName", $"{programSourceFileNameNoExt}.vbs", scriptContent);
            }
            _translationIssues.Clear();
            string[] suppressions = _config._translationSuppression;
            _lastScriptContent = scriptContent;
            _lastSourceLineMap = null;
            _lastCsCode = null;
            string csCode = Skrypton.CSharpWriter.DefaultTranslator.TranslateCoreWithSourceLineMap(EngineCulture, scriptContent, externalDependencies, externalMemberMethods, CSharpWriter.CodeTranslation.BlockTranslators.OuterScopeBlockTranslator.OutputTypeOptions.Executable, DefaultTranslator.CreateTranslatorOptions(CSharpWriter.CodeTranslation.BlockTranslators.OuterScopeBlockTranslator.OutputTypeOptions.Executable, suppressions, _translationIssues, _config.UndeclaredVariablesAreErrors), warningLogger, out IReadOnlyDictionary<int, int> sourceLineMap);
            _lastSourceLineMap = sourceLineMap;
            _lastCsCode = csCode;
            if (_config.TempEnabled)
            {
                _config.TempFileWriteAllText($"ProgramName", $"{programSourceFileNameNoExt}.cs", csCode);
            }
            return csCode;
        }
        private const char NewLineNormalized = '\n';
        internal sealed class ScriptTranslationIssuesCollector : TranslationIssuesCollectorBase
        {
            internal Dictionary<string, int> _undeclaredNames = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            public override void UndeclaredNamedReferenceDetected(string errorKey, string referenceName, int lineIndex)
            {
                if (string.IsNullOrEmpty(referenceName)) throw new ArgumentException("Value cannot be null or empty.", nameof(referenceName));
                if (!_undeclaredNames.ContainsKey(referenceName))
                    _undeclaredNames.Add(referenceName, lineIndex);
            }

            internal void Clear() => _undeclaredNames.Clear();
        }

        private readonly ScriptTranslationIssuesCollector _translationIssues = new ScriptTranslationIssuesCollector();
        public IReadOnlyCollection<string> CollectUndeclaredVariableNames() => _translationIssues._undeclaredNames.Keys;
    }

    [AttributeUsage(AttributeTargets.Assembly)]
    public sealed class EntryRunnerTypeAttribute : Attribute // [assembly: EntryRunnerType(typeof(MyClass))]
    {
        public Func<object> Factory { get; }
        //public Type TargetType { get; }
        //public EntryRunnerTypeAttribute(Type targetType)
        //{
        //    TargetType = targetType ?? throw new ArgumentNullException(nameof(targetType));
        //}
        public EntryRunnerTypeAttribute(Func<object> factory)
        {
            Factory = factory;
        }
    }

    public class ScriptControlConfiguration
    {
        internal readonly string[] _translationSuppression;
        public bool TempEnabled { get; }
        protected string TempDirectoryPath { get; }

        internal readonly string[] NoWarn;

        public ScriptControlConfiguration(bool tempEnabled, string? tempDirectoryPath, bool enabledLoadFromDisk, string[] translationSuppression, string[] noWarn, bool treatWarningsAsErrors = true, bool undeclaredVariablesAreErrors = true, bool keepSession = false)
        {
            _translationSuppression = translationSuppression ?? throw new ArgumentNullException(nameof(translationSuppression));
            TempEnabled = tempEnabled;
            TempDirectoryPath = tempDirectoryPath ?? "";
            EnabledLoadFromDisk = enabledLoadFromDisk;
            NoWarn = noWarn ?? throw new ArgumentNullException(nameof(noWarn));
            TreatWarningsAsErrors = treatWarningsAsErrors;
            UndeclaredVariablesAreErrors = undeclaredVariablesAreErrors;
            KeepSession = keepSession;
        }

        /// <summary>
        /// Whether a variable that is used without being declared (Dim) is an error (default: true, Skrypton's strict mode; the translation errors
        /// SKY101..SKY109 can also be suppressed one by one). Pass false for VBScript's rule (cscript, MSScriptControl): undeclared variables are
        /// implicitly declared unless the script has Option Explicit (see issue #86).
        /// </summary>
        public bool UndeclaredVariablesAreErrors { get; }

        /// <summary>
        /// The session of MSScriptControl (issue #302 - opt-in, default: false): AddCode runs its statements once and keeps the variables and
        /// procedures, ExecuteStatement / Eval / Run use them, Reset ends the session. Without it (default) each ExecuteStatement runs the code of
        /// AddCode with the statement from the start, with new global variables (issue #187), and Eval is not supported.
        /// </summary>
        public bool KeepSession { get; }

        internal bool EnabledLoadFromDisk { get; }

        /// <summary>
        /// Whether C# compiler warnings in the translated program are treated as errors (default: true). Legal VBScript can translate into C# that
        /// produces warnings (CS0219 / CS0168 unused variables, CS0162 unreachable code after Exit Sub, CS0164 unreferenced labels, CS1717 "x = x"),
        /// so a host that runs such scripts can pass false to the constructor instead of listing every warning in noWarn (see issue #48).
        /// </summary>
        public bool TreatWarningsAsErrors { get; }

        internal string EnsureFilePathX(string folderName, string fileName)
        {
            string folderPath = Path.Combine(TempDirectoryPath, folderName);
            if (!Directory.Exists(folderName))
            {
                Directory.CreateDirectory(folderPath);
            }
            string filePath = Path.Combine(folderPath, fileName);
            return filePath;
        }

        private string EnsureFilePath(string folderName, string fileName)
        {
            string filePath = EnsureFilePathX(folderName, fileName);
            OnTempFileAdd(filePath);
            return filePath;
        }
        protected virtual void OnTempFileAdd(string filePath)
        {
        }
#pragma warning disable CA1822 // Mark members as static
        protected internal virtual void TempFileWriteAllBytes(string folderName, string fileName, byte[] bytes)
        {
            File.WriteAllBytes(EnsureFilePath(folderName, fileName), bytes);
        }

        protected internal virtual void TempFileWriteAllLines(string folderName, string fileName, IEnumerable<string> contents)
        {
            File.WriteAllLines(EnsureFilePath(folderName, fileName), contents);
        }

        protected internal virtual void TempFileWriteAllText(string folderName, string fileName, string contents)
        {
            File.WriteAllText(EnsureFilePath(folderName, fileName), contents);
        }
#pragma warning restore CA1822 // Mark members as static
    }
}