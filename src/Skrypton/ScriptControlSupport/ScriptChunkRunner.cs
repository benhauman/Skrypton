using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Threading;
using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Scopes;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// Code of the run time - Execute / ExecuteGlobal / Eval with code that is built when the script runs (issue #256): the code is translated as a
    /// program of its own, compiled once (the compiled program cache) and run against the scope that runs it. Its names that are not its own are
    /// the names of the scope (variables) and the procedures of the script (calls on the script, as on an object of the host).
    /// </summary>
    internal sealed class ScriptChunkRunner
    {
        private const string ScriptObjectName = "SkryptonCallingScript";
        private const string EvalResultObjectName = "SkryptonEval";

        private static readonly char[] StatementSeparators = { (char)13, (char)10 }; // a line break: more than one expression

        private static int _lastChunkNumber;

        private readonly ScriptControlConfiguration _config;
        private readonly CultureInfo _culture;

        internal ScriptChunkRunner(ScriptControlConfiguration config, CultureInfo culture)
        {
            _config = config ?? throw new ArgumentNullException(nameof(config));
            _culture = culture ?? throw new ArgumentNullException(nameof(culture));
        }

        /// <summary>
        /// Execute / ExecuteGlobal: the statements of the code
        /// </summary>
        internal void Execute(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IScriptScope scope, string code)
        {
            Run(compatLayer, scope, code, evalResult: null);
        }

        /// <summary>
        /// Eval: the value of the expression ("=" is a comparison)
        /// </summary>
        internal object? Evaluate(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IScriptScope scope, string expression)
        {
            if (expression.IndexOfAny(StatementSeparators) >= 0)
                throw new SyntaxError("'Eval' (one expression)");
            var evalResult = new EvalResult();
            Run(compatLayer, scope, EvalResult.MethodName + " (" + expression + ")", evalResult);
            return evalResult.Value;
        }

        private void Run(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IScriptScope scope, string code, EvalResult? evalResult)
        {
            if (!(scope is GlobalReferencesBase script))
                throw new NotImplementedException("Dynamic script execution in a procedure. Code:" + code); // the scope of a procedure: not yet (issue #256)

            var externalDependencies = new List<string> { ScriptObjectName };
            var externalMemberMethods = script.GetProcedureNames().Select(name => new ExternalMemberMethodInfo(ScriptObjectName, name)).ToList();
            if (evalResult != null)
            {
                externalDependencies.Add(EvalResultObjectName);
                externalMemberMethods.Add(new ExternalMemberMethodInfo(EvalResultObjectName, EvalResult.MethodName));
            }

            string csCode;
            try
            {
                csCode = DefaultTranslator.TranslateExecutable(_culture, code, externalDependencies, externalMemberMethods, _config._translationSuppression, undeclaredVariablesAreErrors: false);
            }
            catch (Exception e) when (!(e is SpecificVBScriptException))
            {
                throw new SyntaxError(e.Message, e); // a syntax error in the code is an error when the statement runs
            }
            string cacheKey = CompiledProgramCache.GetKey(csCode, _config.NoWarn, _config.TempEnabled, _config.EnabledLoadFromDisk, _config.TreatWarningsAsErrors);
            Assembly programAssembly = CompiledProgramCache.GetOrAdd(cacheKey, () =>
            {
                int chunkNumber = Interlocked.Increment(ref _lastChunkNumber);
                CodeLoadContext? loadContext = RoslynScriptControl.CompileCSharpProgram(_config, "TempScriptChunk", codeNumber: chunkNumber, csCode, _config.NoWarn);
                return loadContext!.LoadedAssembly;
            });

            RunnerBase runner = RunnerBase.CreateRunnerInstanceForType(programAssembly.GetType("TranslatedProgram.Runner", true)!, compatLayer);
            EnvironmentReferencesBase environmentReferences = runner.CreateEnvironmentReferencesInstance();
            environmentReferences.InitializeExternalReference(ScriptObjectName, script);
            if (evalResult != null)
                environmentReferences.InitializeExternalReference(EvalResultObjectName, evalResult);
            environmentReferences.SetCallingScope(scope);
            using GlobalReferencesBase chunkReferences = runner.Run(environmentReferences);
        }

        /// <summary>
        /// The value of the expression of Eval
        /// </summary>
        internal sealed class EvalResult
        {
            internal const string MethodName = nameof(SkryptonEvalResult);

            internal object? Value { get; private set; }

            public void SkryptonEvalResult(object value) => Value = value;
        }
    }
}
