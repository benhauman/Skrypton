using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Threading;
using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Attributes;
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
        internal void Execute(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IScriptScope scope, string code, SessionOptions? session = null)
        {
            if ((scope is IProcedureScriptScope procedureScope) && (session == null) && DefaultTranslator.HasProcedureBlocks(_culture, code))
            {
                // Execute in a procedure with Sub / Function (MSDN): "the new procedure's scope is global" - but it can only be called in the context of
                // the procedure: its blocks run against the global scope, each one is a local variable of this call (with its delegate); the other
                // statements of the code run in the scope of the call
                Run(compatLayer, procedureScope.GlobalScope, code, evalResult: null, session: null, Skrypton.LegacyParser.SessionCode.ProcedureBlocks, (name, procedure) =>
                {
                    procedureScope.DeclareLocalVariable(name);
                    procedureScope.LetVariableValue(name, procedure);
                }, (name, createInstance) => procedureScope.DefineLocalClass(name, createInstance));
                Run(compatLayer, scope, code, evalResult: null, session: null, Skrypton.LegacyParser.SessionCode.WithoutProcedureBlocks);
                return;
            }
            Run(compatLayer, scope, code, evalResult: null, session);
        }

        /// <summary>
        /// Eval: the value of the expression ("=" is a comparison)
        /// </summary>
        internal object? Evaluate(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IScriptScope scope, string expression, SessionOptions? session = null)
        {
            if (expression.IndexOfAny(StatementSeparators) >= 0)
                throw new SyntaxError("'Eval' (one expression)");
            var evalResult = new EvalResult();
            try
            {
                Run(compatLayer, scope, EvalResult.MethodName + " (" + expression + ")", evalResult, session);
            }
            catch (CustomException e) when ((e.ErrorNumber == 1006) && AreValuesNextToEachOther(expression))
            {
                // two values next to each other in the expression (Eval("1 2")) are Syntax error, as VBScript - not Expected ')' of the brackets that the
                // expression is translated in (issue #422 T3); inside brackets of the expression (Eval("(1 2)")) they stay Expected ')'
                throw new CustomException(1002, ScriptControlError.CompilationErrorSource, ScriptControlError.CompilationErrorDescription(e, 1002));
            }
            return evalResult.Value;
        }

        /// <summary>
        /// The expression has two values next to each other outside of brackets ("1 2"): Expected end of statement as the value of an assignment
        /// </summary>
        private bool AreValuesNextToEachOther(string expression)
        {
            try
            {
                using IDisposable raised = Skrypton.LegacyParser.RecoverableCompilationErrors.Suspend();
                DefaultTranslator.Parse(_culture, "x = " + expression);
                return false;
            }
            catch (Skrypton.LegacyParser.SourceProcessingException e)
            {
                return ScriptControlError.CompilationErrorNumber(e) == 1025;
            }
        }

        private void Run(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IScriptScope scope, string code, EvalResult? evalResult, SessionOptions? session, Func<Skrypton.LegacyParser.Tokens.IToken[], Skrypton.LegacyParser.Tokens.IToken[]>? codePart = null, Action<string, Delegate>? defineProcedure = null, Action<string, Func<object>>? defineClass = null)
        {
            // the script: the global scope itself, or the global scope of the scope of a procedure
            if (!(((scope as IProcedureScriptScope)?.GlobalScope ?? scope) is GlobalReferencesBase script))
                throw new NotImplementedException("Dynamic script execution in this scope. Code:" + code);
            // a method of a class: Me is the instance, and its methods come before the procedures of the script (as VBScript)
            ScriptClassBase? classInstance = (scope as IClassMethodScriptScope)?.ClassInstance as ScriptClassBase;

            var externalDependencies = new List<string> { ScriptObjectName };
            string[] procedureNames = script.GetProcedureNames();
            // the global variables of the script (also the objects of the host and the procedures that code of the run time defined): the procedures
            // of the code use them (not local variables of the same name) - names that C# rewrites (rewritten_) are left out
            externalDependencies.AddRange(script.GetGlobalNames().Where(name => !name.StartsWith("rewritten_", StringComparison.Ordinal) && !procedureNames.Contains(name, StringComparer.OrdinalIgnoreCase)));
            if (session != null)
                externalDependencies.AddRange(session.HostObjectNames); // the objects of the host of the session (the scope resolves them)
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
            if (session != null)
                externalMemberMethods.AddRange(session.HostMemberMethods); // AddObject(addMembers: true): the members of the object are global names
            if (evalResult != null)
            {
                externalDependencies.Add(EvalResultObjectName);
                externalMemberMethods.Add(new ExternalMemberMethodInfo(EvalResultObjectName, EvalResult.MethodName));
            }

            string csCode;
            var declaredNames = new List<string>();
            try
            {
                // the errors of the code are raised, also while a verification of the script collects its errors on this thread (Execute "Dim 1" ran -
                // issue #422 F51)
                using IDisposable raised = Skrypton.LegacyParser.RecoverableCompilationErrors.Suspend();
                csCode = DefaultTranslator.TranslateChunk(_culture, code, externalDependencies, externalMemberMethods, _config._translationSuppression, declaredNames, (classInstance == null) ? null : MeObjectName, codePart: codePart ?? ((session?.StatementsOnly ?? false) ? Skrypton.LegacyParser.SessionCode.Statements : null));
            }
            catch (Exception e) when (!(e is SpecificVBScriptException))
            {
                // a syntax error in the code is an error when the statement runs - a compilation error of VBScript with its number and description
                // (1006 Expected ')', 1025 Expected end of statement, .. - issue #422 T3), 1002 Syntax error for one without a number of VBScript; the
                // source is "Microsoft VBScript compilation error" (Err.Source), as VBScript
                int number = ScriptControlError.CompilationErrorNumber(e);
                System.Diagnostics.Trace.WriteLine(e.Message, "Skrypton"); // what the parser or the translation found - the description is VBScript's
                throw new CustomException(number, ScriptControlError.CompilationErrorSource, ScriptControlError.CompilationErrorDescription(e, number));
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
            GlobalReferencesBase chunkReferences = runner.Run(environmentReferences);
            IGlobalScriptScope? definingScope = scope as IGlobalScriptScope;
            string[] definedProcedures = (definingScope != null) ? chunkReferences.GetProcedureNames() : Array.Empty<string>();
            Type[] definedClasses = (definingScope != null)
                ? programAssembly.GetTypes().Where(type => type.GetCustomAttribute<SourceClassNameAttribute>(inherit: false) != null).ToArray()
                : Array.Empty<Type>();
            if ((definedProcedures.Length == 0) && (definedClasses.Length == 0))
            {
                chunkReferences.Dispose(); // the code defined nothing - its program is not used any more
                return;
            }
            // ExecuteGlobal (or Execute in the code of the script) with Sub / Function / Class: procedures and classes of the script from now on - the
            // program of the code stays (the delegates and the factories use it); Execute in a procedure: defineProcedure / defineClass - of that call
            // only (MSDN)
            foreach (string procedureName in definedProcedures)
            {
                var procedure = (Delegate)compatLayer.GETREF(procedureName, chunkReferences);
                if (defineProcedure != null)
                    defineProcedure(procedureName, procedure); // Execute in a procedure: only for this call (MSDN)
                else
                    definingScope!.DefineGlobalProcedure(procedureName, procedure);
            }
            foreach (Type classType in definedClasses)
            {
                Type type = classType;
                string className = type.GetCustomAttribute<SourceClassNameAttribute>(inherit: false)!.Name;
                Func<object> createInstance = () => compatLayer.NEW(Activator.CreateInstance(type, compatLayer, environmentReferences, chunkReferences)!);
                if (defineClass != null)
                    defineClass(className, createInstance); // Execute in a procedure: a class of this call only (as VBScript)
                else
                    definingScope!.DefineGlobalClass(className, createInstance);
            }
        }

        /// <summary>
        /// The value of the expression of Eval
        /// </summary>
        /// <summary>
        /// The code of a ScriptControl session (issue #302): the objects of the host (AddObject - the scope of the session resolves them) and their
        /// members as global names (addMembers); StatementsOnly - the definitions of the code are in the program of the session already
        /// </summary>
        internal sealed class SessionOptions
        {
            internal SessionOptions(IReadOnlyCollection<string> hostObjectNames, IReadOnlyCollection<ExternalMemberMethodInfo> hostMemberMethods, bool statementsOnly)
            {
                HostObjectNames = hostObjectNames ?? throw new ArgumentNullException(nameof(hostObjectNames));
                HostMemberMethods = hostMemberMethods ?? throw new ArgumentNullException(nameof(hostMemberMethods));
                StatementsOnly = statementsOnly;
            }

            internal IReadOnlyCollection<string> HostObjectNames { get; }

            internal IReadOnlyCollection<ExternalMemberMethodInfo> HostMemberMethods { get; }

            internal bool StatementsOnly { get; }
        }

        internal sealed class EvalResult
        {
            internal const string MethodName = nameof(SkryptonEvalResult);

            internal object? Value { get; private set; }

            public void SkryptonEvalResult(object value) => Value = value;
        }
    }
}
