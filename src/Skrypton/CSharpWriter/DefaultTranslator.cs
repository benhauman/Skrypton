using Skrypton.CSharpWriter.CodeTranslation;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.ContentBreaking;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using Skrypton.StageTwoParser.TokenCombining.NumberRebuilding;
using Skrypton.StageTwoParser.TokenCombining.OperatorCombinations;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Skrypton.CSharpWriter
{
    public sealed class DefaultTranslator
    {
        /// <summary>
        /// This will attempt to translate VBScript content into C# using the default configurations, probably the best place to start (it uses the
        /// DefaultRuntimeSupportClassFactory for name rewriting, so that same name rewriter must be used to execute the output generated here). If
        /// there are any runtime references that are known to be present (such as WScript when run within CScript at the command line, or Request,
        /// Response, Session, etc.. when run within ASP) then specify their names in the externalDependencies set - this will prevent warnings
        /// being logged in relation to the absence of their definition in the source.
        /// </summary>
        public static string TranslateExecutable(CultureInfo culture, string scriptContent, IReadOnlyCollection<string> externalDependencies, IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods, IReadOnlyCollection<string> suppressions)
        {
            return TranslateExecutable(culture, scriptContent, externalDependencies, externalMemberMethods, suppressions, undeclaredVariablesAreErrors: true);
        }

        /// <summary>
        /// undeclaredVariablesAreErrors: false for VBScript's rule - undeclared variables are implicitly declared unless the script has Option
        /// Explicit (issue #86)
        /// </summary>
        public static string TranslateExecutable(CultureInfo culture, string scriptContent, IReadOnlyCollection<string> externalDependencies, IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods, IReadOnlyCollection<string> suppressions, bool undeclaredVariablesAreErrors)
        {
            // the warnings become comments in the program (and go to the trace listeners, not to the console)
            ILogInformation logger = CommentsLogger(renderCommentsAboutUndeclaredVariables: true, new DelegateWrappingWarningLogger(warning => System.Diagnostics.Trace.WriteLine(warning, "Skrypton")));
            return TranslateCore(culture, scriptContent, externalDependencies, externalMemberMethods, OuterScopeBlockTranslator.OutputTypeOptions.Executable, CreateTranslatorOptions(OuterScopeBlockTranslator.OutputTypeOptions.Executable, suppressions, TranslationIssuesCollectorDefault.Instance, undeclaredVariablesAreErrors), logger);
        }

        /// <summary>
        /// Code of the run time (Execute / ExecuteGlobal / Eval - issue #256): its Dim statements declare variables of the scope that runs it - the names
        /// (declaredNames) are declared there by the caller, they are not variables of the code
        /// </summary>
        internal static string TranslateChunk(CultureInfo culture, string code, IReadOnlyCollection<string> externalDependencies, IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods, IReadOnlyCollection<string> suppressions, ICollection<string> declaredNames, string? meName, Func<IToken[], IToken[]>? codePart = null)
        {
            ILogInformation logger = CommentsLogger(renderCommentsAboutUndeclaredVariables: true, new DelegateWrappingWarningLogger(warning => System.Diagnostics.Trace.WriteLine(warning, "Skrypton")));
            // the names of the Dim statements of the code are variables of the scope that runs it (declared before the run): the code uses them -
            // "Dim a(2)" (a ReDim of a) creates the array in the variable of the scope, not in a variable of the code (issue #422 F52)
            IToken[] rawTokens = GetRawTokens(culture, code);
            var namesOfTheScope = new List<string>();
            Skrypton.LegacyParser.CallingScopeDeclarations.Rewrite((codePart == null) ? rawTokens : codePart(rawTokens), namesOfTheScope, meName);
            externalDependencies = externalDependencies
                .Concat(namesOfTheScope.Where(name => !externalDependencies.Contains(name, StringComparer.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase))
                .ToArray();
            return TranslateCore(culture, code, externalDependencies, externalMemberMethods, OuterScopeBlockTranslator.OutputTypeOptions.Executable,
                CreateTranslatorOptions(OuterScopeBlockTranslator.OutputTypeOptions.Executable, suppressions, TranslationIssuesCollectorDefault.Instance, undeclaredVariablesAreErrors: false),
                logger,
                tokenTransform: tokens => Skrypton.LegacyParser.CallingScopeDeclarations.Rewrite((codePart == null) ? tokens : codePart(tokens), declaredNames, meName),
                isCodeOfTheRunTime: true);
        }

        /// <summary>
        /// The program of a ScriptControl session (issue #302): the definitions of its code (Sub / Function / Class / Dim / Const) - its statements
        /// run once as code of the run time; the global variables are registered by name (the code of the run time uses them)
        /// </summary>
        internal static string TranslateSessionProgram(CultureInfo culture, string code, IReadOnlyCollection<string> externalDependencies, IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods, IReadOnlyCollection<string> suppressions, bool undeclaredVariablesAreErrors)
        {
            ILogInformation logger = CommentsLogger(renderCommentsAboutUndeclaredVariables: true, new DelegateWrappingWarningLogger(warning => System.Diagnostics.Trace.WriteLine(warning, "Skrypton")));
            return TranslateCore(culture, code, externalDependencies, externalMemberMethods, OuterScopeBlockTranslator.OutputTypeOptions.Executable,
                new DefaultTranslatorOptions(suppressions, TranslationIssuesCollectorDefault.Instance, emitsExecutionChecks: true, undeclaredVariablesAreErrors, registersGlobalVariables: true),
                logger,
                tokenTransform: Skrypton.LegacyParser.SessionCode.Definitions,
                isCodeOfTheRunTime: true);
        }

        /// <summary>
        /// Whether the code has definitions (Sub / Function / Class / Dim / Const) - they change the program of a ScriptControl session
        /// </summary>
        internal static bool HasDefinitions(CultureInfo culture, string code) => Skrypton.LegacyParser.SessionCode.HasDefinitions(GetRawTokens(culture, code));

        /// <summary>
        /// Whether the code has Sub / Function / Class / Property blocks (Execute in a procedure - issue #256)
        /// </summary>
        internal static bool HasProcedureBlocks(CultureInfo culture, string code) => Skrypton.LegacyParser.SessionCode.HasProcedureBlocks(GetRawTokens(culture, code));

        /// <summary>
        /// The options for a translation to the output type: the executable program checks for an aborted run in every loop iteration and procedure (issue #202)
        /// </summary>
        internal static DefaultTranslatorOptions CreateTranslatorOptions(OuterScopeBlockTranslator.OutputTypeOptions outputType, IReadOnlyCollection<string> suppressions, TranslationIssuesCollectorBase issuesCollector, bool undeclaredVariablesAreErrors = true) => new DefaultTranslatorOptions(suppressions, issuesCollector, emitsExecutionChecks: outputType == OuterScopeBlockTranslator.OutputTypeOptions.Executable, undeclaredVariablesAreErrors);

        public static string TranslateWithoutScaffolding(CultureInfo culture, string scriptContent, NonNullImmutableList<string> externalDependencies, IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods, IReadOnlyCollection<string> suppressions)
        {
            return TranslateCore(culture, scriptContent, externalDependencies, externalMemberMethods, OuterScopeBlockTranslator.OutputTypeOptions.WithoutScaffolding, CreateTranslatorOptions(OuterScopeBlockTranslator.OutputTypeOptions.WithoutScaffolding, suppressions, TranslationIssuesCollectorDefault.Instance), CommentsLogger(renderCommentsAboutUndeclaredVariables: true));
        }
        internal static ILogInformation CommentsLogger(bool renderCommentsAboutUndeclaredVariables = true, ILogInformation? logger = null) => renderCommentsAboutUndeclaredVariables
            ? new CSharpCommentMakingLogger(logger ?? new ConsoleLogger())
            : new NullLogger();

        /// <summary>
        /// This Translate signature is what the others call into - it doesn't try to hide the fact that externalDependencies should be a NonNullImmutableList
        /// of strings and it requires an ILogInformation implementation to deal with logging warnings
        /// </summary>
        internal static string TranslateCore(
            CultureInfo culture,
            string scriptContent,
            IReadOnlyCollection<string> externalDependencies,
            IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods,
            OuterScopeBlockTranslator.OutputTypeOptions outputType,
            ITranslatorOptions translatorOptions,
            ILogInformation logger,
            Action<IReadOnlyList<ICodeBlock>>? parsedBlocksObserver = null,
            Func<IToken[], IToken[]>? tokenTransform = null,
            bool isCodeOfTheRunTime = false
            )
        {
            if (scriptContent == null)
                throw new ArgumentNullException(nameof(scriptContent));
            if (externalDependencies == null)
                throw new ArgumentNullException(nameof(externalDependencies));
            if (translatorOptions == null) throw new ArgumentNullException(nameof(translatorOptions));
            if ((outputType != OuterScopeBlockTranslator.OutputTypeOptions.Executable) && (outputType != OuterScopeBlockTranslator.OutputTypeOptions.WithoutScaffolding))
                throw new ArgumentOutOfRangeException(nameof(outputType));
            if (logger == null)
                throw new ArgumentNullException(nameof(logger));

            CSharpName startNamespace = new CSharpName("TranslatedProgram");
            CSharpName startClassName = new CSharpName("Runner");
            CSharpName startMethodName = new CSharpName("Go");
            CSharpName runtimeDateLiteralValidatorClassName = new CSharpName("RuntimeDateLiteralValidator");
            CSharpName supportRefName = new CSharpName("_");
            CSharpName envClassName = new CSharpName("EnvironmentReferences");
            CSharpName envRefName = new CSharpName("_env");
            CSharpName outerClassName = new CSharpName("GlobalReferences");
            CSharpName outerRefName = new CSharpName("_outer");
            VBScriptNameRewriter nameRewriter = new DefaultVBScriptNameRewriter();
            TempValueNameGenerator tempNameGenerator = new DefaultTempValueNameGenerator().GenerateTempValueName;
            StatementTranslator statementTranslator = new StatementTranslator(supportRefName, envRefName, outerRefName, nameRewriter, tempNameGenerator, logger);
            OuterScopeBlockTranslator codeBlockTranslator = new OuterScopeBlockTranslator(
                startNamespace,
                startClassName,
                startMethodName,
                runtimeDateLiteralValidatorClassName,
                supportRefName,
                envClassName,
                envRefName,
                outerClassName,
                outerRefName,
                nameRewriter,
                tempNameGenerator,
                statementTranslator,
                new ValueSettingStatementsTranslator(supportRefName, envRefName, outerRefName, nameRewriter, statementTranslator, logger),
                externalDependencies.Select(name => new NameToken(false, name.ToUpperX(), 1)).ToNonNullImmutableList(), //1:First line
                externalMemberMethods,
                outputType,
                translatorOptions,
                logger
            );

            IReadOnlyList<ICodeBlock> parsedBlocks = CodeBlockHandler.RootBlock.Process(GetTokens(culture, scriptContent, tokenTransform).ToList(), out string[]? _);
            parsedBlocksObserver?.Invoke(parsedBlocks); // eg. the procedures of a compiled script, without a second parse (issue #187)
            // New of a class that the script does not have: created by its name when it runs, if code of the run time may define it (issue #256)
            statementTranslator.ResolvesUnknownClassesAtRunTime = isCodeOfTheRunTime || Skrypton.CSharpWriter.CodeTranslation.Extensions.IEnumerableOfCodeBlocksExtensions.EnumerateAllTokens(parsedBlocks).OfType<BuiltInFunctionToken>()
                .Any(token => string.Equals(token.Content, "EXECUTE", StringComparison.OrdinalIgnoreCase) || string.Equals(token.Content, "EXECUTEGLOBAL", StringComparison.OrdinalIgnoreCase));
            // Option Explicit (the first statement of a script) applies to the whole script, including the procedures that may be translated first
            if (parsedBlocks.OfType<Skrypton.LegacyParser.CodeBlocks.Basic.OptionExplicit>().Any())
                translatorOptions.OptionExplicitDetected();
            CSharpOutermostCodeBuilder outerBuilder = codeBlockTranslator.Translate(parsedBlocks);
            if (translatorOptions.UndefinedVariables.Count > 0)
            {
                // Option Explicit: the error of VBScript is the first variable; all of them with their line and where they are used (what to fix)
                var undefined = translatorOptions.UndefinedVariables;
                var byLine = undefined.OrderBy(v => v.LineIndex).ToArray();
                string details = string.Format(CultureInfo.InvariantCulture, "Option Explicit: {0} - declare {1} with Dim (or remove Option Explicit):", (undefined.Count == 1) ? "1 variable is not declared" : undefined.Count.ToString(CultureInfo.InvariantCulture) + " variables are not declared", (undefined.Count == 1) ? "it" : "them")
                    + string.Concat(byLine.Select(v => string.Format(CultureInfo.InvariantCulture, "{0}  line {1}: '{2}' in {3}", Environment.NewLine, v.LineIndex, v.VariableName, v.UsedIn)));
                // the names that are not declared are no fix ("Use b" for an undefined a, when b is not declared either - issue #464 F35)
                string[] undefinedNames = undefined.Select(v => v.VariableName).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
                Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException first = new Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException(undefined[0].VariableName, undefined[0].LineIndex, details);
                first.Data[Skrypton.ScriptControlSupport.ScriptFixes.UndefinedNamesDataKey] = undefinedNames;
                // all issues are collected (CollectAllIssues): each use is an error of its own, all from this one translation - before, the script was
                // translated again for each of them (issue #464)
                if (!Skrypton.LegacyParser.RecoverableCompilationErrors.TryRecord(first))
                    throw first;
                foreach (var variable in undefined.Skip(1))
                {
                    Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException further = new Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException(variable.VariableName, variable.LineIndex, details);
                    further.Data[Skrypton.ScriptControlSupport.ScriptFixes.UndefinedNamesDataKey] = undefinedNames;
                    _ = Skrypton.LegacyParser.RecoverableCompilationErrors.TryRecord(further);
                }
            }
            return outerBuilder.RenderTranslatedProgramCode();
        }

        /// <summary>
        /// As TranslateCore, but also returns which VBScript source line index each (1-based) line of the C# program came from
        /// </summary>
        internal static string TranslateCoreWithSourceLineMap(
            CultureInfo culture,
            string scriptContent,
            IReadOnlyCollection<string> externalDependencies,
            IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods,
            OuterScopeBlockTranslator.OutputTypeOptions outputType,
            ITranslatorOptions translatorOptions,
            ILogInformation logger,
            out IReadOnlyDictionary<int, int> csLineToSourceLineIndex,
            Action<IReadOnlyList<ICodeBlock>>? parsedBlocksObserver = null
            )
        {
            using SourceLineMapRecorder recorder = SourceLineMapRecorder.Start();
            string csCode = TranslateCore(culture, scriptContent, externalDependencies, externalMemberMethods, outputType, translatorOptions, logger, parsedBlocksObserver);
            csLineToSourceLineIndex = recorder.CSharpLineToSourceLineIndex;
            return csCode;
        }

        /// <summary>
        /// This will return just the parsed VBScript content, it will not attempt any translation. It will never return null nor a set containing
        /// any null references. This may be used to analyse the structure of a script, if so desired.
        /// </summary>
        public static IReadOnlyList<ICodeBlock> Parse(CultureInfo culture, string scriptContent)
        {
            // Translate these tokens into ICodeBlock implementations (representing code VBScript structures)
            return CodeBlockHandler.RootBlock.Process(
                GetTokens(culture, scriptContent).ToList(),
                out string[]? _
            );
        }

        /// <summary>
        /// This will wrap log messages in C# comments (ensuring that there is no closing-comment symbol in the content which would invalidate the
        /// output as a comment). If a ConsoleLogger is used and the translated program content is sent to the console then this allows all of the
        /// output to be copy-pasted into a C# file for testing. Pretty rough and ready but can make things a little easier!
        /// </summary>
        private sealed class CSharpCommentMakingLogger : ILogInformation
        {
            private readonly ILogInformation _logger;
            public CSharpCommentMakingLogger(ILogInformation logger)
            {
                _logger = logger ?? throw new ArgumentNullException(nameof(logger));
            }
            public void Warning(string content)
            {
                if (!string.IsNullOrWhiteSpace(content))
                    content = "/* " + content.Replace("*/", "*", StringComparison.Ordinal) + " */";
                _logger.Warning(content);
            }
        }

        private static IToken[] GetTokens(CultureInfo culture, string scriptContent, Func<IToken[], IToken[]>? tokenTransform = null)
        {
            // Execute / ExecuteGlobal / Eval with code that is known now (a literal, a constant expression) are translated with the script (issue #256)
            IToken[] tokens = GetRawTokens(culture, scriptContent);
            // the last statement ends without a line break (code of Execute, a file without one at its end): it ends as any other statement - a
            // block that is not closed ("Do", "If 1 Then") is its error of VBScript, not "Insufficient tokens" (issue #422)
            if ((tokens.Length > 0) && !(tokens[tokens.Length - 1] is AbstractEndOfStatementToken) && !(tokens[tokens.Length - 1] is CommentToken))
                tokens = tokens.Concat(new IToken[] { new EndOfStatementNewLineToken(tokens[tokens.Length - 1].LineIndex) }).ToArray();
            if (tokenTransform != null)
                tokens = tokenTransform(tokens);
            return Skrypton.LegacyParser.DynamicCodeLiteralInliner.Inline(tokens, code => GetRawTokens(culture, code), code => CanTranslate(culture, code));
        }

        /// <summary>
        /// Whether the code translates (a known value of Execute that may never run - issue #256: a syntax error in it is not an error of the script)
        /// </summary>
        private static bool CanTranslate(CultureInfo culture, string code)
        {
            try
            {
                using IDisposable raised = Skrypton.LegacyParser.RecoverableCompilationErrors.Suspend(); // its errors must be raised, not recorded for the script
                TranslateExecutable(culture, code, Array.Empty<string>(), Array.Empty<ExternalMemberMethodInfo>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false);
                return true;
            }
            catch (Exception e) when (!(e is OutOfMemoryException))
            {
                return false;
            }
        }

        /// <summary>
        /// The tokens of programs that are known already, by the instance of the text of the program (a verification session puts its program
        /// together from the tokens of its parts - issue #464 O3)
        /// </summary>
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<string, IToken[]> KnownRawTokens = new System.Runtime.CompilerServices.ConditionalWeakTable<string, IToken[]>();

        /// <summary>
        /// The tokens of a program are the given ones while the program (this instance of its text) is in use: GetRawTokens of it returns them
        /// </summary>
        internal static void KnowRawTokens(string scriptContent, IToken[] rawTokens)
        {
            KnownRawTokens.Remove(scriptContent);
            KnownRawTokens.Add(scriptContent, rawTokens);
        }

        /// <summary>
        /// The tokens of a script; firstLineIndex is the line index of its first line (a part of a program - issue #464 O3)
        /// </summary>
        internal static IToken[] GetRawTokens(CultureInfo culture, string scriptContent, int firstLineIndex = 1)
        {
            if ((firstLineIndex == 1) && KnownRawTokens.TryGetValue(scriptContent, out IToken[]? known))
                return (IToken[])known.Clone(); // (a caller may change its array)

            // Break down content into String, Comment and UnprocessedContent tokens
            List<IToken> tokens = StringBreaker.SegmentString(culture, scriptContent, firstLineIndex);

            // Break down further into String, Comment, Atom and AbstractEndOfStatement tokens
            List<IToken> atomTokens = new List<IToken>();
            foreach (IToken? token in tokens)
            {
                if (token is UnprocessedContentToken unProccessed)
                {
                    atomTokens.AddRange(TokenBreaker.BreakUnprocessedToken(unProccessed));
                }
                else
                {
                    atomTokens.Add(token);
                }
            }

            // the column of each token on its line, for the position of an error (issue #422 T2)
            Skrypton.LegacyParser.Tokens.TokenColumns.Assign(scriptContent, atomTokens, firstLineIndex);
            return NumberRebuilder.Rebuild(OperatorCombiner.Combine(atomTokens)).ToArray();
        }

        internal sealed class DelegateWrappingWarningLogger : ILogInformation
        {
            private readonly Action<string> _warningLogger;
            public DelegateWrappingWarningLogger(Action<string> warningLogger)
            {
                _warningLogger = warningLogger ?? throw new ArgumentNullException(nameof(warningLogger));
            }

            public void Warning(string content)
            {
                _warningLogger(content);
            }
        }
    }

    internal sealed class DefaultTempValueNameGenerator
    {
        private readonly Dictionary<string, string> _names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        //private int _tempNameGeneratorNextNumber;
        public DefaultTempValueNameGenerator()
        {
        }
        public CSharpName GenerateTempValueName(CSharpName optionalPrefix, ScopeAccessInformation scopeAccessInformation)
        {
            // To get unique names for any given translation, a running counter is maintained and appended to the end of the generated
            // name. This is only run during translation (this code is not used during execution) so there will be a finite number of
            // times that this is called (so there should be no need to worry about the int value overflowing!)
            //_tempNameGeneratorNextNumber++;
            //string numberSuffix = (_tempNameGeneratorNextNumber == 1) ? "" : _tempNameGeneratorNextNumber.ToString(CultureInfo.InvariantCulture);
            //string name = ((optionalPrefix == null) ? "temp" : optionalPrefix.Name) + numberSuffix;
            //return new CSharpName(name);
            int tempNameGeneratorNextNumber = 1;
            string prefix = optionalPrefix?.Name ?? "temp";
            string name = prefix;
            while (_names.ContainsKey(name))
            {
                tempNameGeneratorNextNumber++;
                string numberSuffix = (tempNameGeneratorNextNumber == 1) ? "" : tempNameGeneratorNextNumber.ToString(CultureInfo.InvariantCulture);
                name = prefix + numberSuffix;
            }
            _names.Add(name, prefix);
            return new CSharpName(name);
        }
    }

    public sealed class DefaultVBScriptNameRewriter : VBScriptNameRewriter
    {
        private readonly Dictionary<string, (RewriteEntry, CSharpName)> _entries = new Dictionary<string, (RewriteEntry, CSharpName)>();
        private sealed class RewriteEntry
        {
            public string OriginalName { get; }
            public string RewrittenName { get; }
            public int LineIndex { get; }

            public RewriteEntry(string originalName, string rewrittenName, int lineIndex)
            {
                OriginalName = originalName ?? throw new ArgumentNullException(nameof(originalName));
                RewrittenName = rewrittenName ?? throw new ArgumentNullException(nameof(rewrittenName));
                LineIndex = lineIndex;
            }
        }
        public DefaultVBScriptNameRewriter()
        {
        }
        /// <summary>
        /// The name of the C# member for reflection: without the "@" of a C# keyword (issue #422 F49)
        /// </summary>
        internal string RewriteName(string value, int line)
        {
            return RewriteNameX(value, line).Entry.RewrittenName.TrimStart('@');
        }
        private (RewriteEntry Entry, CSharpName Name) RewriteNameX(string value, int line)
        {
            if (value == null)
                throw new ArgumentNullException(nameof(value));

#pragma warning disable CA1308 // Specify CultureInfo
            string key = value.ToLower(CultureInfo.InvariantCulture);
#pragma warning restore CA1308 // Specify CultureInfo
            if (_entries.TryGetValue(key, out (RewriteEntry, CSharpName) entry))
            {
                // already registered.
            }
            else
            {
                string rewrittenName = DefaultRuntimeSupportClassFactory.RewriteName(value);
                if (DefaultRuntimeSupportClassFactory._caseInsensitiveCSharpKeywordMatcher.Contains(rewrittenName))
                    rewrittenName = "@" + rewrittenName; // a C# keyword: a verbatim identifier (issue #422 F49)
                RewriteEntry entryR = new RewriteEntry(originalName: value, rewrittenName: rewrittenName, 0);
                entry = (entryR, new CSharpName(entryR.RewrittenName));
                _entries.Add(key, entry);
            }
            return entry;
        }
        public override CSharpName RewriteVBScriptName(NameToken name)
        {
            return RewriteNameX(name.Content, name.LineIndex).Name;
        }
        public override CSharpName RewriteVBScriptFunctionName(BuiltInFunctionToken name)
        {
            return RewriteNameX(name.Content, name.LineIndex).Name;
        }
    }
}
