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
        private const string MeObjectName = "SkryptonMe"; // Me in the code of a method of a class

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
            // the script: the global scope itself, or the global scope of the scope of a procedure
            if (!(((scope as IProcedureScriptScope)?.GlobalScope ?? scope) is GlobalReferencesBase script))
                throw new NotImplementedException("Dynamic script execution in this scope. Code:" + code);
            // a method of a class: Me is the instance, and its methods come before the procedures of the script (as VBScript)
            ScriptClassBase? classInstance = (scope as IClassMethodScriptScope)?.ClassInstance as ScriptClassBase;

            var externalDependencies = new List<string> { ScriptObjectName };
            var externalMemberMethods = new List<ExternalMemberMethodInfo>();
            string[] classMethodNames = (classInstance == null) ? Array.Empty<string>() : classInstance.GetMethodNames();
            if (classInstance != null)
            {
                externalDependencies.Add(MeObjectName);
                externalMemberMethods.AddRange(classMethodNames.Select(name => new ExternalMemberMethodInfo(MeObjectName, name)));
            }
            externalMemberMethods.AddRange(script.GetProcedureNames()
                .Where(name => !classMethodNames.Contains(name, StringComparer.OrdinalIgnoreCase))
                .Select(name => new ExternalMemberMethodInfo(ScriptObjectName, name)));
            if (evalResult != null)
            {
                externalDependencies.Add(EvalResultObjectName);
                externalMemberMethods.Add(new ExternalMemberMethodInfo(EvalResultObjectName, EvalResult.MethodName));
            }

            string csCode;
            var declaredNames = new List<string>();
            try
            {
                csCode = DefaultTranslator.TranslateChunk(_culture, code, externalDependencies, externalMemberMethods, _config._translationSuppression, declaredNames, (classInstance == null) ? null : MeObjectName);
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
            if (classInstance != null)
                environmentReferences.InitializeExternalReference(MeObjectName, classInstance);
            if (evalResult != null)
                environmentReferences.InitializeExternalReference(EvalResultObjectName, evalResult);
            environmentReferences.SetCallingScope(scope);
            foreach (string name in declaredNames)
            {
                // Dim in the code: a variable of the scope that runs it (a local variable of the procedure, or a global variable)
                if (scope is IProcedureScriptScope procedureScope)
                    procedureScope.DeclareLocalVariable(name);
                else if (scope is IGlobalScriptScope globalScope)
                    globalScope.DeclareGlobalVariable(name);
            }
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
