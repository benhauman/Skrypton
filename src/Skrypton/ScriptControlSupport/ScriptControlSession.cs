using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The session of a ScriptControl (issue #302 - ScriptControlConfiguration.KeepSession), as MSScriptControl: the definitions of the code (Sub /
    /// Function / Class / Dim / Const) are the program of the session - its GlobalReferences are the global scope; the other statements of AddCode /
    /// ExecuteStatement run once, as code of the run time in that scope (ScriptChunkRunner); Eval evaluates in it; Run calls its procedures. Code
    /// with new definitions gives a new program - the values of the global variables go to it. The session ends with Reset (Dispose).
    /// </summary>
    internal sealed class ScriptControlSession : IDisposable
    {
        private static int _lastProgramNumber;

        private readonly ScriptControlConfiguration _config;
        private readonly CultureInfo _culture;
        private readonly DefaultRuntimeFunctionalityProvider _compatLayer;
        private readonly ScriptChunkRunner _chunkRunner;
        private readonly IReadOnlyDictionary<string, object> _hostObjects;
        private readonly IReadOnlyDictionary<string, string[]> _hostObjectMembers;
        private readonly StringBuilder _definitions = new StringBuilder();
        private GlobalReferencesBase? _globalScope;

        internal ScriptControlSession(ScriptControlConfiguration config, CultureInfo culture, DefaultRuntimeFunctionalityProvider compatLayer, IReadOnlyDictionary<string, object> hostObjects, IReadOnlyDictionary<string, string[]> hostObjectMembers)
        {
            _config = config ?? throw new ArgumentNullException(nameof(config));
            _culture = culture ?? throw new ArgumentNullException(nameof(culture));
            _compatLayer = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));
            _chunkRunner = compatLayer.ScriptChunkRunner ?? throw new ArgumentException("The compat layer has no ScriptChunkRunner", nameof(compatLayer));
            _hostObjects = hostObjects ?? throw new ArgumentNullException(nameof(hostObjects));
            _hostObjectMembers = hostObjectMembers ?? throw new ArgumentNullException(nameof(hostObjectMembers));
        }

        /// <summary>
        /// The C# program of the session (for the errors of its definitions)
        /// </summary>
        internal string? ProgramCode { get; private set; }

        /// <summary>
        /// The assembly of the program of the session (the errors of the run time are reported with it)
        /// </summary>
        internal Assembly? ProgramAssembly { get; private set; }

        /// <summary>
        /// AddCode / ExecuteStatement: the definitions of the code join the program of the session, its statements run once
        /// </summary>
        internal void Add(string code)
        {
            bool hasDefinitions = DefaultTranslator.HasDefinitions(_culture, code);
            if (hasDefinitions)
            {
                string previous = _definitions.ToString();
                _definitions.Append(code).Append("\r\n");
                try
                {
                    BuildProgram();
                }
                catch
                {
                    _definitions.Clear().Append(previous); // the program of the session stays as it was
                    throw;
                }
            }
            else
            {
                EnsureProgram();
            }
            _chunkRunner.Execute(_compatLayer, _globalScope!, code, Options(statementsOnly: hasDefinitions));
        }

        /// <summary>
        /// Eval: the value of the expression in the global scope of the session
        /// </summary>
        internal object? Evaluate(string expression)
        {
            EnsureProgram();
            return _chunkRunner.Evaluate(_compatLayer, _globalScope!, expression, Options(statementsOnly: false));
        }

        /// <summary>
        /// Run: a procedure of the session (ByRef arguments are written back)
        /// </summary>
        internal object? Run(string procedureName, object?[] arguments)
        {
            EnsureProgram();
            IBuildCallArgumentProviders argumentProviders = _compatLayer.ARGS;
            for (int i = 0; i < arguments.Length; i++)
            {
                int index = i;
                argumentProviders = argumentProviders.Ref(arguments[i]!, value => arguments[index] = value);
            }
            return _compatLayer.CALL(_globalScope!, _globalScope!, new[] { procedureName }, argumentProviders.GetArgs());
        }

        private ScriptChunkRunner.SessionOptions Options(bool statementsOnly)
        {
            var members = _hostObjectMembers.SelectMany(owner => owner.Value.Select(member => new ExternalMemberMethodInfo(owner.Key, member))).ToArray();
            return new ScriptChunkRunner.SessionOptions(_hostObjects.Keys.ToArray(), members, statementsOnly);
        }

        private void EnsureProgram()
        {
            if (_globalScope == null)
                BuildProgram();
        }

        /// <summary>
        /// The program of the definitions of the session - compiled once per text (the compiled program cache); the values of the global variables
        /// of the previous program go to the new one
        /// </summary>
        private void BuildProgram()
        {
            var members = _hostObjectMembers.SelectMany(owner => owner.Value.Select(member => new ExternalMemberMethodInfo(owner.Key, member))).ToArray();
            string csCode;
            try
            {
                csCode = DefaultTranslator.TranslateSessionProgram(_culture, _definitions.ToString(), _hostObjects.Keys.ToArray(), members, _config._translationSuppression, _config.UndeclaredVariablesAreErrors);
            }
            catch (Exception e) when (!(e is Skrypton.RuntimeSupport.SpecificVBScriptException))
            {
                throw new Skrypton.RuntimeSupport.Exceptions.SyntaxError(e.Message, e); // a syntax error in the code that is added
            }
            string cacheKey = CompiledProgramCache.GetKey(csCode, _config.NoWarn, _config.TempEnabled, _config.EnabledLoadFromDisk, _config.TreatWarningsAsErrors);
            Assembly programAssembly = CompiledProgramCache.GetOrAdd(cacheKey, () =>
            {
                int programNumber = Interlocked.Increment(ref _lastProgramNumber);
                CodeLoadContext? loadContext = RoslynScriptControl.CompileCSharpProgram(_config, "TempScriptSession", codeNumber: programNumber, csCode, _config.NoWarn);
                return loadContext!.LoadedAssembly;
            });
            ProgramCode = csCode;
            ProgramAssembly = programAssembly;
            RunnerBase runner = RunnerBase.CreateRunnerInstanceForType(programAssembly.GetType("TranslatedProgram.Runner", true)!, _compatLayer);
            EnvironmentReferencesBase environment = runner.CreateEnvironmentReferencesInstance();
            foreach (KeyValuePair<string, object> hostObject in _hostObjects)
                environment.InitializeExternalReference(hostObject.Key, hostObject.Value);
            GlobalReferencesBase globalScope = runner.Run(environment);
            if (_globalScope != null)
            {
                _globalScope.CopyVariablesTo(globalScope);
                _globalScope.Dispose();
            }
            _globalScope = globalScope;
        }

        public void Dispose()
        {
            _globalScope?.Dispose();
            _globalScope = null;
            _compatLayer.Dispose();
        }
    }
}
