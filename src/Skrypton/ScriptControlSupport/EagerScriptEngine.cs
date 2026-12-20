using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// IEagerScriptEngine (issue #190): declare the host objects, set the code, compile it once (process-wide, see EagerScriptCache), then bind the
    /// host objects and call procedures - the global code runs once per engine and the module state is kept between calls. Requires a
    /// ScriptEngineConfiguration in ScriptEngineMode.EagerScript. Not thread-safe: one engine per request (CompiledCodeHandle.CreateEngine).
    /// </summary>
    public sealed class EagerScriptEngine : IEagerScriptEngine
    {
        private enum Phase
        {
            Declare,
            Code,
            Sealed,
            Running,
            Faulted,
            Disposed,
        }

        private readonly IRuntimeHost _runtimeHost;
        private readonly IRuntimeLogger _runtimeLogger;
        private readonly CultureInfo _culture;
        private readonly ScriptEngineConfiguration _configuration;
        private readonly ScriptCompileErrors _compileErrors = new ScriptCompileErrors(); // the error, the further errors and the hints
        private readonly List<(string Name, Type Type, bool AddMembers)> _declarations = new List<(string Name, Type Type, bool AddMembers)>();
        private readonly Dictionary<string, object> _boundObjects = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        private IReadOnlyDictionary<string, Type> _declaredObjects = new Dictionary<string, Type>(StringComparer.OrdinalIgnoreCase);
        private Phase _phase;
        private string? _code;
        private EagerScriptCache.Entry? _entry;
        private CompiledScriptRun? _run;
        private DefaultRuntimeFunctionalityProvider? _compatLayer;
        private TimeSpan _executionTimeLimit = Timeout.InfiniteTimeSpan;
        private readonly IHostScriptDomainHostService? _domainService; // a scenario with script domains (issue #457)
        private ScriptDomainEngineProxy? _domainEngine; // the proxy of the engine of the version inside its domain - from CompileCode on, kept after Dispose for Error and Errors
        private Procedures? _domainProcedures; // the procedures of the version in the domain

        public EagerScriptEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger, CultureInfo culture, ScriptEngineConfiguration configuration)
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
            _runtimeLogger = runtimeLogger ?? throw new ArgumentNullException(nameof(runtimeLogger));
            _culture = culture ?? throw new ArgumentNullException(nameof(culture));
            _configuration = configuration ?? throw new ArgumentNullException(nameof(configuration));
            if (configuration.Mode != ScriptEngineMode.EagerScript)
                throw new ArgumentException($"An {nameof(EagerScriptEngine)} needs a configuration in {nameof(ScriptEngineMode)}.{nameof(ScriptEngineMode.EagerScript)}", nameof(configuration));
            if (configuration.DomainScenario != ScriptDomainScenario.PrimaryDomain)
            {
                _domainService = runtimeHost.TryGetRuntimeHostService<IHostScriptDomainHostService>()
                    ?? throw new ArgumentException($"The runtime host provides no script domains ({nameof(IHostScriptDomainHostService)}) for {nameof(ScriptDomainScenario)}.{configuration.DomainScenario}", nameof(runtimeHost));
            }
            RefuseExceptionDataCollectorsInThePrimaryDomain(runtimeHost, configuration);
            _phase = Phase.Declare;
        }

        /// <summary>
        /// The proxy of the engine inside the domain of the version, once CompileCode succeeded there - the engine there does the work of this engine
        /// from then on (this engine checks each call first, as in the primary domain - issue #459)
        /// </summary>
        private ScriptDomainEngineProxy? CompiledDomainEngine => ((_phase == Phase.Sealed) || (_phase == Phase.Running) || (_phase == Phase.Faulted)) ? _domainEngine : null;

        /// <summary>
        /// An engine of a compiled version (CompiledCodeHandle.CreateEngine) - it starts in phase 4 and holds a reference of the version
        /// </summary>
        internal EagerScriptEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger, CultureInfo culture, ScriptEngineConfiguration configuration, EagerScriptCache.Entry entry, IReadOnlyDictionary<string, Type> declaredObjects)
        {
            RefuseExceptionDataCollectorsInThePrimaryDomain(runtimeHost, configuration);
            _runtimeHost = runtimeHost;
            _runtimeLogger = runtimeLogger;
            _culture = culture;
            _configuration = configuration;
            _entry = entry;
            _declaredObjects = declaredObjects;
            _phase = Phase.Sealed;
        }

        /// <summary>
        /// An engine of a compiled version in a script domain (CompiledCodeHandle.CreateEngine - issue #457) - it starts in phase 4 and passes its work
        /// to the proxy of an engine of the version in the domain, after it checked the call with the declared objects and the procedures of the
        /// version (issue #459)
        /// </summary>
        internal EagerScriptEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger, CultureInfo culture, ScriptEngineConfiguration configuration, ScriptDomainEngineProxy domainEngine, IReadOnlyDictionary<string, Type> declaredObjects, Procedures procedures)
        {
            _runtimeHost = runtimeHost;
            _runtimeLogger = runtimeLogger;
            _culture = culture;
            _configuration = configuration;
            _domainEngine = domainEngine;
            _declaredObjects = declaredObjects;
            _domainProcedures = procedures;
            _phase = Phase.Sealed;
        }

        /// <summary>
        /// The exception data collectors of a runtime host run only where an exception crosses a script domain (issue #459): an engine in the primary
        /// domain refuses a host that has them - but not the engine inside a script domain, whose host has them for the host of the domain
        /// </summary>
        private static void RefuseExceptionDataCollectorsInThePrimaryDomain(IRuntimeHost runtimeHost, ScriptEngineConfiguration configuration)
        {
            if ((configuration.DomainScenario == ScriptDomainScenario.PrimaryDomain) && !configuration.IsInsideScriptDomain && (runtimeHost.TryGetRuntimeHostService<IHostExceptionDataHostService>() != null))
                throw new InvalidOperationException($"The runtime host has exception data collectors, which run only across script domains - not in {nameof(ScriptDomainScenario)}.{nameof(ScriptDomainScenario.PrimaryDomain)}: register them only for a configuration with script domains");
        }

        public void DeclareObject(string name, Type type, bool addMembers = false)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
            if (type == null) throw new ArgumentNullException(nameof(type));
            Expect(Phase.Declare, nameof(DeclareObject));
            if (_declarations.Any(d => d.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException($"An object with this name is already declared: '{name}'");
            _declarations.Add((name, type, addMembers));
        }

        public void SetCode(string code)
        {
            if (string.IsNullOrEmpty(code)) throw new ArgumentException("Value cannot be null or empty.", nameof(code));
            Expect(Phase.Declare, nameof(SetCode));
            _code = code;
            _phase = Phase.Code;
        }

        public CompiledCodeHandle CompileCode()
        {
            Expect(Phase.Code, nameof(CompileCode));
            ClearErrors();
            if (_domainService != null)
                return CompileCodeInADomain(_domainService);
            if (VerificationMode == ScriptVerificationMode.CollectAllIssues)
                _compileErrors.AddHints(ScriptCodeAnalysis.Analyze(_culture, _code ?? "", _declarations.ToDictionary(d => d.Name, d => d.Type, StringComparer.OrdinalIgnoreCase))); // the hints of the code analysis (issue #422 T6), the members of the host objects (T7)
            Dictionary<string, Type> declaredObjects = _declarations.ToDictionary(d => d.Name, d => d.Type, StringComparer.OrdinalIgnoreCase);
            CompiledScriptSource source = CreateSource(declaredObjects);
            string key = GetKey(source);
            IHostCodeLoadContextHostService? codeLoadContextService = _runtimeHost.TryGetRuntimeHostService<IHostCodeLoadContextHostService>();

            EagerScriptCache.Entry entry;
            bool reused;
            try
            {
                entry = EagerScriptCache.Acquire(key, () => CompiledScript.Compile(key, source, codeLoadContextService, collectsErrors: VerificationMode == ScriptVerificationMode.CollectAllIssues), out reused);
            }
            catch (Exception e)
            {
                _compileErrors.Error.SetFrom(e, null, null, _code);
                if (VerificationMode == ScriptVerificationMode.CollectAllIssues)
                    _compileErrors.CollectFurtherErrors(e, _code ?? "", code => CompiledScript.Translate(source.WithScriptContent(code), new ScriptControlClass.ScriptTranslationIssuesCollector(), out _, out _, collectsErrors: true)); // FastFailOnFirstErrors stops at the first error (issue #422)
                throw;
            }
            // one reference for the engine (released by Dispose) and one for the handle
            EagerScriptCache.AddReference(entry);
            _entry = entry;
            _declaredObjects = declaredObjects;
            _phase = Phase.Sealed;
            return new CompiledCodeHandle(entry, reused, _culture, _configuration, declaredObjects);
        }

        /// <summary>
        /// The key under which a verification session opens its channel (IHostScriptDomainHostService.OpenChannel): one for all sessions, so that the
        /// sessions of a domain take one of its versions at most (issue #464)
        /// </summary>
        private static readonly string VerificationSessionKey = CompiledScriptCache.Hash("Skrypton.VerificationSession.v1");

        public IScriptVerificationSession StartVerificationSession()
        {
            if ((_phase != Phase.Declare) && (_phase != Phase.Code))
                throw OutOfOrder(nameof(StartVerificationSession));
            if (_domainService == null)
                return new ScriptVerificationSession(_culture, _configuration, _declarations);
            // in the verification domain of the scenario: an engine there with the declarations starts the session, the channel of the session keeps
            // the domain (the engine is not needed any more)
            using ScriptDomainEngineProxy engine = new ScriptDomainEngineProxy(_domainService, _runtimeLogger, _domainService.OpenChannel(VerificationSessionKey, _configuration, ScriptDomainProtocol.EngineStart(_culture, _configuration), _runtimeHost));
            foreach ((string name, Type type, bool addMembers) in _declarations)
                engine.DeclareObject(name, type, addMembers);
            return engine.StartVerificationSession();
        }

        /// <summary>
        /// The source of the version: the code, the culture, the configuration, the names of the declared objects and their members (AddMembers)
        /// </summary>
        private CompiledScriptSource CreateSource(Dictionary<string, Type> declaredObjects) => CreateSource(_code!, _culture, _configuration, _declarations, declaredObjects);

        /// <summary>
        /// The source of a code with the declared objects (also of a verification session - issue #464)
        /// </summary>
        internal static CompiledScriptSource CreateSource(string code, CultureInfo culture, ScriptEngineConfiguration configuration, IEnumerable<(string Name, Type Type, bool AddMembers)> declarations, IReadOnlyDictionary<string, Type> declaredObjects)
        {
            Dictionary<string, string[]> members = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
            foreach ((string name, Type type, bool addMembers) in declarations)
            {
                // as IScriptControl.AddObject with AddMembers, but from the declared type (there is no instance)
                string[] methods = addMembers
                    ? type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly).Where(m => m.DeclaringType != typeof(object)).Select(m => m.Name).Distinct().ToArray()
                    : Array.Empty<string>();
                if (methods.Length > 0)
                    members.Add(name, methods);
            }
            return new CompiledScriptSource(code, culture, configuration, declaredObjects.Keys.ToArray(), members);
        }

        /// <summary>
        /// CompileCode of a scenario with script domains (issue #457): the domain service opens the channel of an engine in the domain of the version;
        /// the proxy of that engine gives it the declarations, the code and the settings of this engine and it compiles there - from then on this engine
        /// passes every call to it. A failed compilation leaves this engine in phase 2 (Error and Errors are those of the domain); the handle creates
        /// further engines of the version (EagerScriptEngines with the proxies of engines in the domain).
        /// </summary>
        private CompiledCodeHandle CompileCodeInADomain(IHostScriptDomainHostService domainService)
        {
            _domainEngine?.Dispose();
            _domainEngine = null;
            Dictionary<string, Type> declaredObjects = _declarations.ToDictionary(d => d.Name, d => d.Type, StringComparer.OrdinalIgnoreCase);
            string key = GetKey(CreateSource(declaredObjects));
            ScriptDomainEngineProxy engine = new ScriptDomainEngineProxy(domainService, _runtimeLogger, domainService.OpenChannel(key, _configuration, ScriptDomainProtocol.EngineStart(_culture, _configuration), _runtimeHost));
            _domainEngine = engine;
            engine.SetVerificationMode(_verificationMode);
            engine.SetExecutionTimeLimit(_executionTimeLimit);
            foreach ((string name, Type type, bool addMembers) in _declarations)
                engine.DeclareObject(name, type, addMembers);
            engine.SetCode(_code!);
            ICompiledCodeVersion version = engine.CompileCode(_culture, _configuration, declaredObjects);
            _declaredObjects = declaredObjects;
            _domainProcedures = version.Procedures;
            _phase = Phase.Sealed;
            return new CompiledCodeHandle(version);
        }

        public void BindObject(string name, object instance)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
            if (instance == null) throw new ArgumentNullException(nameof(instance));
            Expect(Phase.Sealed, nameof(BindObject));
            if (!_declaredObjects.TryGetValue(name, out Type? declaredType))
                throw new ArgumentException($"The object '{name}' was not declared", nameof(name));
            if (!declaredType.IsInstanceOfType(instance)) // an interface passes for an implementing class or a COM object that implements it
                throw new ArgumentException($"The object '{name}' must be a {declaredType.FullName}, not a {instance.GetType().FullName}", nameof(instance));
            if (_boundObjects.ContainsKey(name))
                throw new InvalidOperationException($"The object '{name}' is already bound");
            CompiledDomainEngine?.BindObject(name, instance);
            _boundObjects.Add(name, instance);
        }

        public Procedures Procedures
        {
            get
            {
                ExpectCompiled(nameof(Procedures));
                return _domainProcedures ?? _entry!.Script.Value.Procedures;
            }
        }

        public bool ContainsProcedure(string name)
        {
            if (name == null) throw new ArgumentNullException(nameof(name));
            ExpectCompiled(nameof(ContainsProcedure));
            return Procedures.Any(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        }

        public ScriptVerificationMode VerificationMode
        {
            get => _verificationMode;
            set
            {
                if ((value == ScriptVerificationMode.Unknown) || !Enum.IsDefined(typeof(ScriptVerificationMode), value))
                    throw new ArgumentOutOfRangeException(nameof(value));
                if ((_phase != Phase.Declare) && (_phase != Phase.Code))
                    throw OutOfOrder(nameof(VerificationMode));
                _verificationMode = value;
            }
        }

        private ScriptVerificationMode _verificationMode = ScriptVerificationMode.FastFailOnFirstErrors;

        public TimeSpan ExecutionTimeLimit
        {
            get => _executionTimeLimit;
            set
            {
                if ((value <= TimeSpan.Zero) && (value != Timeout.InfiniteTimeSpan))
                    throw new ArgumentOutOfRangeException(nameof(value), "The execution time limit must be positive or Timeout.InfiniteTimeSpan");
                _executionTimeLimit = value;
                if (CompiledDomainEngine is ScriptDomainEngineProxy domainEngine)
                    domainEngine.SetExecutionTimeLimit(value);
            }
        }

        public void RunGlobalCode() => RunGlobalCode(CancellationToken.None);

        public void RunGlobalCode(CancellationToken cancellationToken)
        {
            Expect(Phase.Sealed, nameof(RunGlobalCode));
            ClearErrors();
            StartRun(cancellationToken);
        }

        public object? CallProcedure(string name, params object?[] args) => CallProcedure(name, CancellationToken.None, args);

        public object? CallProcedure(string name, CancellationToken cancellationToken, params object?[] args)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
            object?[] arguments = args ?? Array.Empty<object?>();
            if ((_phase != Phase.Sealed) && (_phase != Phase.Running))
                throw OutOfOrder(nameof(CallProcedure));
            if (!ContainsProcedure(name))
                throw new ArgumentException($"The script has no Sub or Function '{name}'", nameof(name));
            ClearErrors();
            if (_phase == Phase.Sealed)
                StartRun(cancellationToken); // the global code runs once, before the first procedure
            if (CompiledDomainEngine is ScriptDomainEngineProxy domainEngine)
                return domainEngine.CallProcedure(name, arguments, cancellationToken);
            CompiledScript script = _entry!.Script.Value;
            try
            {
                return WithExecutionLimit(() => _run!.Call(name, arguments), cancellationToken);
            }
            catch (Exception e)
            {
                _compileErrors.Error.SetFrom(e, script.ProgramAssembly, script.SourceLineMap, script.ScriptContent, script.CsCode);
                throw;
            }
        }

        /// <summary>
        /// The error of the most recent operation - in a script domain the one of the engine there, also after Dispose (issue #459)
        /// </summary>
        public Error Error => (_domainEngine != null) ? _domainEngine.Error : _compileErrors.Error;

        public IReadOnlyList<Error> Errors => (_domainEngine != null) ? _domainEngine.Errors : _compileErrors.All;

        private void ClearErrors() => _compileErrors.Clear();

        public void Dispose()
        {
            if (_phase == Phase.Disposed)
                return;
            _phase = Phase.Disposed;
            _domainEngine?.Dispose(); // the domain can be unloaded once its engines are gone - the proxy keeps Error and Errors (issue #459)
            // the run owns the compat layer; without a run (the global code failed) it is disposed here
            if (_run != null)
                _run.Dispose();
            else
                _compatLayer?.Dispose();
            _run = null;
            _compatLayer = null;
            _boundObjects.Clear();
            EagerScriptCache.Entry? entry = _entry;
            _entry = null;
            if (entry != null)
                EagerScriptCache.Release(entry);
        }

        private void StartRun(CancellationToken cancellationToken)
        {
            string[] unbound = _declaredObjects.Keys.Where(name => !_boundObjects.ContainsKey(name)).ToArray();
            if (unbound.Length > 0)
                throw new InvalidOperationException($"Every declared object must be bound before the script runs, not bound: {string.Join(", ", unbound)}");
            if (CompiledDomainEngine is ScriptDomainEngineProxy domainEngine)
            {
                try
                {
                    domainEngine.RunGlobalCode(cancellationToken);
                    _phase = Phase.Running;
                }
                catch
                {
                    _phase = Phase.Faulted;
                    throw;
                }
                return;
            }
            CompiledScript script = _entry!.Script.Value;
            try
            {
                _compatLayer = CreateCompatLayer();
                _run = WithExecutionLimit(() => script.Run(_compatLayer, _boundObjects), cancellationToken);
                _phase = Phase.Running;
            }
            catch (Exception e)
            {
                _phase = Phase.Faulted;
                _compileErrors.Error.SetFrom(e, script.ProgramAssembly, script.SourceLineMap, script.ScriptContent, script.CsCode);
                throw;
            }
        }

        /// <summary>
        /// Runs the script code with the execution time limit and the cancellation token of the host (issue #202): the translated code checks the abort
        /// token at every loop iteration and procedure entry and raises a ScriptAbortedException, which On Error Resume Next does not trap
        /// </summary>
        private T WithExecutionLimit<T>(Func<T> run, CancellationToken cancellationToken)
        {
            using CancellationTokenSource limit = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            if (_executionTimeLimit != Timeout.InfiniteTimeSpan)
                limit.CancelAfter(_executionTimeLimit);
            _compatLayer!.AbortToken = limit.Token;
            _compatLayer.AbortDeadline = DefaultRuntimeFunctionalityProvider.DeadlineAfter(_executionTimeLimit);
            _compatLayer.AbortIsTimeout = () => !cancellationToken.IsCancellationRequested;
            try
            {
                return run();
            }
            finally
            {
                _compatLayer.AbortToken = CancellationToken.None;
                _compatLayer.AbortDeadline = 0;
                _compatLayer.AbortIsTimeout = null;
            }
        }

        private DefaultRuntimeFunctionalityProvider CreateCompatLayer()
        {
            DefaultRuntimeSupportClassFactory factory = DefaultRuntimeSupportClassFactory.Create(_runtimeHost, _runtimeLogger, _culture);
            return new DefaultRuntimeFunctionalityProvider(_runtimeHost, _runtimeLogger, factory.DefaultVBScriptValueRetriever, _culture);
        }

        /// <summary>
        /// The key of CompiledScriptCache (code, culture, names, members, options) and the declared types (assembly-qualified name and module MVID,
        /// so that a changed contract type gives a new version) and addMembers
        /// </summary>
        private string GetKey(CompiledScriptSource source)
        {
            StringBuilder key = new StringBuilder("EagerScript.v1\n").Append(CompiledScriptCache.GetKey(source)).Append('\n');
            foreach ((string name, Type type, bool addMembers) in _declarations.OrderBy(d => d.Name.ToUpperInvariant(), StringComparer.Ordinal))
                key.Append(name.ToUpperInvariant()).Append('=').Append(type.AssemblyQualifiedName).Append('|').Append(type.Module.ModuleVersionId.ToString("N")).Append('|').Append(addMembers).Append('\n');
            return CompiledScriptCache.Hash(key.ToString());
        }

        private void Expect(Phase phase, string member)
        {
            if (_phase != phase)
                throw OutOfOrder(member);
        }

        private void ExpectCompiled(string member)
        {
            if ((_phase != Phase.Sealed) && (_phase != Phase.Running) && (_phase != Phase.Faulted))
                throw OutOfOrder(member);
        }

        private InvalidOperationException OutOfOrder(string member)
        {
            if (_phase == Phase.Disposed)
                throw new ObjectDisposedException(nameof(EagerScriptEngine));
            string state = _phase switch
            {
                Phase.Declare => "objects are declared (call SetCode next)",
                Phase.Code => "the code is set (call CompileCode next)",
                Phase.Sealed => "the code is compiled and sealed (bind the objects, then call RunGlobalCode or CallProcedure)",
                Phase.Running => "the global code has run (call procedures)",
                _ => "the global code of the script failed (create a new engine)",
            };
            return new InvalidOperationException($"{member} is not allowed now: {state}");
        }
    }
}
