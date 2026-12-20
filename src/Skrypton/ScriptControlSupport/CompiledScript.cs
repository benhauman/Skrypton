using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.CodeTranslation;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;
using Skrypton.CSharpWriter.Lists;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.RuntimeSupport;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A whole script that was parsed, translated and compiled once (see issue #187 and CompiledScriptCache). It knows its procedures without a
    /// further parse and every run gets a fresh compat layer and fresh environment / global references, so runs never share state - only the
    /// compiled code is shared (and a compiled script may be used by any number of parallel runs).
    /// </summary>
    internal sealed class CompiledScript
    {
        private readonly CodeLoadContext _codeLoadContext;

        private CompiledScript(string key, CompiledScriptSource source, CodeLoadContext codeLoadContext, string csCode, IReadOnlyDictionary<int, int> sourceLineMap, ScriptControlProcedures procedures, IReadOnlyDictionary<string, int> undeclaredVariableNames)
        {
            Key = key;
            ScriptContent = source.ScriptContent;
            _codeLoadContext = codeLoadContext;
            ProgramAssembly = codeLoadContext.LoadedAssembly;
            CsCode = csCode;
            SourceLineMap = sourceLineMap;
            Procedures = procedures;
            UndeclaredVariableNames = undeclaredVariableNames;
        }

        /// <summary>
        /// The cache key: a hash of the script text, the culture, the host object names (and members) and the translator / compiler options
        /// </summary>
        public string Key { get; }

        public string ScriptContent { get; }

        /// <summary>
        /// The Subs and Functions declared in the script (from the parse of the compilation - no further parse)
        /// </summary>
        public ScriptControlProcedures Procedures { get; }

        /// <summary>
        /// The loaded assembly of the compiled program (the same instance for every run of this compiled script)
        /// </summary>
        public Assembly ProgramAssembly { get; }

        public string CsCode { get; }
        public IReadOnlyDictionary<int, int> SourceLineMap { get; }
        public IReadOnlyDictionary<string, int> UndeclaredVariableNames { get; }

        /// <summary>
        /// Start a run with the compat layer of the caller (which the returned run disposes): fresh environment references with the host
        /// objects, then the outer scope of the script (its global statements) runs. Procedures are then called on the returned run.
        /// </summary>
        public CompiledScriptRun Run(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, IEnumerable<KeyValuePair<string, object>> externalObjects)
        {
            try
            {
                Type runnerType = ProgramAssembly.GetType("TranslatedProgram.Runner", true)!;
                RunnerBase runner = RunnerBase.CreateRunnerInstanceForType(runnerType, compatLayer);
                EnvironmentReferencesBase environmentReferences = runner.CreateEnvironmentReferencesInstance();
                foreach (KeyValuePair<string, object> externalObject in externalObjects)
                    environmentReferences.InitializeExternalReference(externalObject.Key, externalObject.Value);
                GlobalReferencesBase globalReferences = runner.Run(environmentReferences);
                return new CompiledScriptRun(compatLayer, globalReferences);
            }
            catch
            {
                compatLayer.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Release the program: unloaded if its code load context can unload (issue #190), otherwise it stays loaded and only the reference goes
        /// </summary>
        internal void Unload() => _codeLoadContext.Unload();

        /// <summary>
        /// Parse, translate and compile the whole script (the parse of the translation also gives the procedures)
        /// </summary>
        internal static CompiledScript Compile(string key, CompiledScriptSource source, IHostCodeLoadContextHostService? codeLoadContextService = null, bool collectsErrors = false)
        {
            ScriptControlConfiguration config = source.Configuration;
            string programName = "CompiledScript_" + key.Substring(0, 16);
            if (config.TempEnabled)
                config.TempFileWriteAllText("CompiledScript", programName + ".vbs", source.ScriptContent);

            ScriptControlClass.ScriptTranslationIssuesCollector translationIssues = new ScriptControlClass.ScriptTranslationIssuesCollector();
            string csCode = Translate(source, translationIssues, out IReadOnlyDictionary<int, int> sourceLineMap, out ScriptControlProcedures? procedures, collectsErrors);
            if (config.TempEnabled)
                config.TempFileWriteAllText("CompiledScript", programName + ".cs", csCode);

            CodeLoadContext asmctx;
            try
            {
                asmctx = RoslynScriptControl.CompileCSharpProgram(config, programName, codeNumber: ScriptControlClass.NextExecNumber(), csCode, config.NoWarn, codeLoadContextService)!;
            }
            catch (CompilationFailedException e) when (Skrypton.LegacyParser.CompilationErrorLine.Record(e, ScriptLineOf(e.CSharpLine, sourceLineMap)))
            {
                throw; // (the filter records the line of the script and is false)
            }
            return new CompiledScript(key, source, asmctx, csCode, sourceLineMap, procedures!, new Dictionary<string, int>(translationIssues._undeclaredNames, StringComparer.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Translate the script and check its C# program without an assembly (issue #464 D12-A: a verification session never emits or loads) - an
        /// error of the script is raised as by Compile (with collectsErrors: the further errors of the translation attached, the line of an error of the
        /// C# compiler mapped to the line of the script); check keeps the syntax trees of the session (issue #464 O4)
        /// </summary>
        internal static void Verify(CompiledScriptSource source, IncrementalCSharpCheck check)
        {
            string csCode = Translate(source, new ScriptControlClass.ScriptTranslationIssuesCollector(), out IReadOnlyDictionary<int, int> sourceLineMap, out _, collectsErrors: true);
            try
            {
                check.Check(source.Configuration, csCode);
            }
            catch (CompilationFailedException e) when (Skrypton.LegacyParser.CompilationErrorLine.Record(e, ScriptLineOf(e.CSharpLine, sourceLineMap)))
            {
                throw; // (the filter records the line of the script and is false)
            }
        }

        /// <summary>
        /// The line of the script of a line of the C# program: the statement that it belongs to started on the closest mapped line at or before it
        /// (issue #422 T5: an error of the C# compiler is reported at the line of the script, not at line 0) - 0 if it is not known
        /// </summary>
        internal static int ScriptLineOf(int csLine, IReadOnlyDictionary<int, int> sourceLineMap)
        {
            int[] candidates = sourceLineMap.Keys.Where(l => l <= csLine).ToArray();
            return ((csLine > 0) && (candidates.Length > 0)) ? sourceLineMap[candidates.Max()] : 0;
        }

        /// <summary>
        /// Parse and translate the script to C# (no compilation) - an error of the script is raised with its line
        /// </summary>
        internal static string Translate(CompiledScriptSource source, ScriptControlClass.ScriptTranslationIssuesCollector translationIssues, out IReadOnlyDictionary<int, int> sourceLineMap, out ScriptControlProcedures? procedures, bool collectsErrors = false)
        {
            ScriptControlConfiguration config = source.Configuration;
            NonNullImmutableList<string> externalDependencies = source.ExternalObjectNames.ToNonNullImmutableList();
            List<ExternalMemberMethodInfo> externalMemberMethods = new List<ExternalMemberMethodInfo>();
            foreach (KeyValuePair<string, string[]> objectMembers in source.ExternalObjectMembers)
            {
                foreach (string memberName in objectMembers.Value)
                    externalMemberMethods.Add(new ExternalMemberMethodInfo(objectMembers.Key, memberName));
            }

            // Translation warnings go to the trace listeners, as for ScriptControlClass
            var warningLogger = DefaultTranslator.CommentsLogger(true, new DefaultTranslator.DelegateWrappingWarningLogger(warningMessageText =>
            {
                System.Diagnostics.Trace.WriteLine(warningMessageText, "Skrypton");
            }));

            ScriptControlProcedures? parsedProcedures = null;
            // CollectAllIssues: the errors that the translation goes on after are collected (issue #422 T3c) - the first one is raised with the others
            // attached; otherwise (FastFailOnFirstErrors) the first error is raised
            List<Exception> recorded = new List<Exception>();
            using IDisposable collection = collectsErrors ? Skrypton.LegacyParser.RecoverableCompilationErrors.Collect(out recorded) : Skrypton.LegacyParser.RecoverableCompilationErrors.Suspend();
            string csCode;
            try
            {
                csCode = DefaultTranslator.TranslateCoreWithSourceLineMap(
                source.Culture,
                source.ScriptContent,
                externalDependencies,
                externalMemberMethods,
                OuterScopeBlockTranslator.OutputTypeOptions.Executable,
                DefaultTranslator.CreateTranslatorOptions(Skrypton.CSharpWriter.CodeTranslation.BlockTranslators.OuterScopeBlockTranslator.OutputTypeOptions.Executable, config._translationSuppression, translationIssues, config.UndeclaredVariablesAreErrors),
                warningLogger,
                out sourceLineMap,
                parsedBlocks => parsedProcedures = ScriptControlProcedures.FromBlocks(parsedBlocks));
            }
            catch (Exception fatal) when ((recorded.Count > 0) && !(fatal is OutOfMemoryException))
            {
                throw Skrypton.LegacyParser.RecoverableCompilationErrors.WithFurtherErrors(recorded, fatal);
            }
            if (recorded.Count > 0)
                throw Skrypton.LegacyParser.RecoverableCompilationErrors.WithFurtherErrors(recorded, null);
            procedures = parsedProcedures;
            return csCode;
        }
    }
}
