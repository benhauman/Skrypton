using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using System;
using System.Globalization;
using System.Linq;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    internal sealed class DoBlockTranslator : CodeBlockTranslator
    {
        private readonly ITranslateIndividualStatements _statementTranslator;
        private readonly ILogInformation _logger;
        public DoBlockTranslator(
            CSharpName supportRefName,
            CSharpName envClassName,
            CSharpName envRefName,
            CSharpName outerClassName,
            CSharpName outerRefName,
            VBScriptNameRewriter nameRewriter,
            TempValueNameGenerator tempNameGenerator,
            ITranslateIndividualStatements statementTranslator,
            ITranslateValueSettingsStatements valueSettingStatementTranslator,
            ITranslatorOptions translatorOptions,
            ILogInformation logger)
            : base(supportRefName, envClassName, envRefName, outerClassName, outerRefName, nameRewriter, tempNameGenerator, statementTranslator, valueSettingStatementTranslator, translatorOptions, logger)
        {
            _statementTranslator = statementTranslator ?? throw new ArgumentNullException(nameof(statementTranslator));
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        public TranslationResult Translate(DoBlock doBlock, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (doBlock == null)
                throw new ArgumentNullException(nameof(doBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            if ((doBlock.ConditionIfAny == null) && !doBlock.Statements.Any())
            {
                _logger.Warning("Infinite DO/WHILE loop at line " + (doBlock.LineIndexOfStartOfConstruct + 1));
                return TranslationResult.Empty.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    _translatorOptions.EmitsExecutionChecks ? "while (true) { " + ExecutionCheck + " }" : "while (true) { }",
                    indentationDepth,
                    doBlock.LineIndexOfStartOfConstruct
                ));
            }

            var earlyExitNameIfAny = GetEarlyExitNameIfRequired(doBlock, scopeAccessInformation);
            var loopStatementsTranslationResult = Translate(
                doBlock.Statements.ToNonNullImmutableList(),
                scopeAccessInformation.SetParent(doBlock),
                doBlock.SupportsExit,
                earlyExitNameIfAny,
                indentationDepth + 1
            );

            TranslatedStatementContentDetails? whileConditionExpressionContentIfAny;
            if (doBlock.ConditionIfAny == null)
            {
                whileConditionExpressionContentIfAny = null;
            }
            else
            {
                whileConditionExpressionContentIfAny = _statementTranslator.Translate(
                    doBlock.ConditionIfAny,
                    scopeAccessInformation,
                    ExpressionReturnTypeOptions.Boolean,
                    _logger.Warning
                );
                if (!doBlock.IsDoWhileCondition)
                {
                    // C# doesn't support "DO UNTIL x" but it's equivalent to "DO WHILE !x"
                    whileConditionExpressionContentIfAny = new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.NotUntil,
                        "!" + whileConditionExpressionContentIfAny.TranslatedContent,
                        whileConditionExpressionContentIfAny.VariablesAccessed
                    );
                }
                if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
                {
                    // Ensure that the frankly ludicrous VBScript error-handling is applied where required. As the IProvideVBScriptCompatFunctionality's IF method
                    // signature describes, if an error occurs in retrieving the value, it will be evaluated as true. So, given a function
                    //
                    //   FUNCTION GetValue()
                    //     Err.Raise vbObjectError, "Test", "Test"
                    //   END FUNCTION
                    //
                    // both of the following loops will be entered:
                    //
                    //   ON ERROR RESUME NEXT
                    //   DO WHILE GetValue()
                    //     WScript.Echo "True"
                    //     EXIT DO
                    //   LOOP
                    //
                    //   ON ERROR RESUME NEXT
                    //   DO UNTIL GetValue()
                    //     WScript.Echo "True"
                    //     EXIT DO
                    //   LOOP
                    //
                    // This is why an additional IF call must be wrapped around the IF above - since the negation of a DO UNTIL (as opposed to a DO WHILE) loop
                    // must be within the outer, error-handling IF call. (A simpler example of the above is to replace the GetValue() call with 1/0, which will
                    // result in a "Division by zero" error if ON ERROR RESUME NEXT is not present, but which will result in both of the above loops being
                    // entered if it IS present).
                    whileConditionExpressionContentIfAny = new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotIf,
                        string.Format(CultureInfo.InvariantCulture,
                            "{0}.IF(() => {1}, {2})",
                            _supportRefName.Name,
                            whileConditionExpressionContentIfAny.TranslatedContent,
                            scopeAccessInformation.ErrorRegistrationTokenIfAny.Name
                        ),
                        whileConditionExpressionContentIfAny.VariablesAccessed
                    );
                }
            }

            var translationResult = TranslationResult.Empty;
            if (whileConditionExpressionContentIfAny != null)
            {
                translationResult = translationResult.AddUndeclaredVariables(
                    whileConditionExpressionContentIfAny.GetUndeclaredVariablesAccessed(scopeAccessInformation, _nameRewriter)
                );
            }

            if (whileConditionExpressionContentIfAny == null)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    "while (true)",
                    indentationDepth,
                    doBlock.LineIndexOfStartOfConstruct
                ));
            }
            else if (doBlock.IsPreCondition)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    "while (" + whileConditionExpressionContentIfAny.TranslatedContent + ")",
                    indentationDepth,
                    doBlock.LineIndexOfStartOfConstruct
                ));
            }
            else
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    "do",
                    indentationDepth,
                    doBlock.LineIndexOfStartOfConstruct
                ));
            }
            translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, doBlock.LineIndexOfStartOfConstruct));
            translationResult = AddExecutionCheck(translationResult, indentationDepth + 1, doBlock.LineIndexOfStartOfConstruct);
            if (earlyExitNameIfAny != null)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    string.Format(CultureInfo.InvariantCulture, "var {0} = false;", earlyExitNameIfAny.Name),
                    indentationDepth + 1,
                    doBlock.LineIndexOfStartOfConstruct
                ));
            }
            translationResult = translationResult.Add(loopStatementsTranslationResult);
            var lineIndexForClosingCode = loopStatementsTranslationResult.TranslatedStatements.Any()
                ? loopStatementsTranslationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource
                : doBlock.LineIndexOfStartOfConstruct;
            if ((whileConditionExpressionContentIfAny == null) || doBlock.IsPreCondition)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, lineIndexForClosingCode));
            }
            else
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    "} while (" + whileConditionExpressionContentIfAny.TranslatedContent + ");",
                    indentationDepth,
                    doBlock.ConditionIfAny!.Tokens.First().LineIndex
                ));
            }
            string[] earlyExitFlagNamesToCheck = scopeAccessInformation.StructureExitPoints
                .Where(e => e.ExitEarlyBooleanNameIfAny != null)
                .Select(e => e.ExitEarlyBooleanNameIfAny!.Name)
                .ToArray();
            if (earlyExitFlagNamesToCheck.Length > 0)
            {
                // These lines do not directly have equivalents in the source, so just take the line index of the previous line that was generated
                // by the above code
                var lineIndexForEarlyExitCode = translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource;

                // Perform early-exit checks for any scopeAccessInformation.StructureExitPoints - if this is DO..LOOP loop inside a FOR loop and an
                // EXIT FOR was encountered within the DO..LOOP that must refer to the containing FOR, then the DO..LOOP will have been broken out
                // of, but also a flag set that means that we must break further to get out of the FOR loop.
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        "if (" + string.Join(" || ", earlyExitFlagNamesToCheck) + ")",
                        indentationDepth,
                        lineIndexForEarlyExitCode
                    ))
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        "break;",
                        indentationDepth + 1,
                        lineIndexForEarlyExitCode
                    ));
            }
            return translationResult;
        }

        private CSharpName? GetEarlyExitNameIfRequired(DoBlock doBlock, ScopeAccessInformation scopeAccessInformation)
        {
            if (doBlock == null)
                throw new ArgumentNullException(nameof(doBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));

            if (!doBlock.SupportsExit || !doBlock.ContainsLoopThatContainsMismatchedExitThatMustBeHandledAtThisLevel())
                return null;

            return _tempNameGenerator(new CSharpName("exitDo"), scopeAccessInformation);
        }

        private TranslationResult Translate(
            NonNullImmutableList<ICodeBlock> blocks,
            ScopeAccessInformation scopeAccessInformation,
            bool supportsExit,
            CSharpName? earlyExitNameIfAny,
            int indentationDepth)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (!supportsExit && (earlyExitNameIfAny != null))
                throw new ArgumentException("earlyExitNameIfAny should always be null if supportsExit is false");
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // Add a StructureExitPoint entry for the current loop so that the "early-exit" logic described in the Translate method above is possible
            if (supportsExit)
            {
                scopeAccessInformation = scopeAccessInformation.AddStructureExitPoints(
                    earlyExitNameIfAny,
                    ScopeAccessInformation.ExitableNonScopeDefiningConstructOptions.Do
                );
            }
            return base.TranslateCommon(
                base.GetWithinFunctionBlockTranslators(),
                blocks,
                scopeAccessInformation,
                indentationDepth
            );
        }
    }
}
