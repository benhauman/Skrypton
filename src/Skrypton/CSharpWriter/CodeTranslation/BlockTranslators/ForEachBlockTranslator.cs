using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    internal sealed class ForEachBlockTranslator : CodeBlockTranslator
    {
        private readonly ITranslateIndividualStatements _statementTranslator;
        private readonly ILogInformation _logger;
        public ForEachBlockTranslator(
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

        public TranslationResult Translate(ForEachBlock forEachBlock, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (forEachBlock == null)
                throw new ArgumentNullException(nameof(forEachBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // The approach here is to get an IEnumerator reference and then loop over it in a "while (true)" loop, exiting when there are no more items. It would
            // feel more natural to use a C# foreach loop but the loop variable may not be restricted in scope to the loop (in fact, in VBScript this is very unlikely)
            // and so a "Type and identifier are both required in a foreach statement" compile error would result - "foreach (i in a)" is not valid, it must be of the
            // form "foreach (var i in a)" which only works if "i" is limited in scope to that loop. The "while (true)" structure also works better when error-trapping
            // may be enabled since the call-MoveNext-and-set-loop-variable-to-enumerator-Current-value-if-not-reached-end-of-data can be bypassed entirely if an error
            // was caught while evaluating the enumerator (in which case the loop should be processed once but the loop variable not set).

            // Note: The looped-over content must be of type "Reference" since VBScript won't enumerate over strings, for example, whereas C# would be happy to.
            // However, to make the output marginally easier to read, the ENUMERABLE method will deal with this logic and so the ExpressionReturnTypeOptions
            // value passed to the statement translator is "NotSpecified".

            // If the loop source references by-ref arguments of the containing function (or property) and it is evaluated within a lambda (a HANDLEERROR wrapper
            // if error-trapping may be enabled, or a by-ref argument of a further call) then those arguments must be aliased by temporary references, since C# will
            // not allow "ref" arguments in lambdas (CS1628) - the same as the loop constraints of a FOR loop (issue #198)
            NonNullImmutableList<FuncByRefMapping> byRefArgumentsToRewrite = new FuncByRefArgumentMapper(_nameRewriter, _tempNameGenerator, _logger).GetByRefArgumentsThatNeedRewriting(
                forEachBlock.LoopSrc.ToStageTwoParserExpression(scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning),
                scopeAccessInformation,
                new NonNullImmutableList<FuncByRefMapping>()
            );
            ScopeAccessInformation loopSourceScopeAccessInformation = scopeAccessInformation.ExtendVariables(
                byRefArgumentsToRewrite
                    .Select(r => new ScopedNameToken(r.To.Name.ToUpperX(), r.From.LineIndex, ScopeLocationOptions.WithinFunctionOrPropertyOrWith))
                    .ToArray()
            );
            TranslatedStatementContentDetails loopSourceContent = _statementTranslator.Translate(
                byRefArgumentsToRewrite.RewriteExpressionUsingByRefArgumentMappings(forEachBlock.LoopSrc, _nameRewriter),
                loopSourceScopeAccessInformation,
                ExpressionReturnTypeOptions.NotSpecified,
                _logger.Warning
            );
            IReadOnlyCollection<NameToken> undeclaredVariablesInLoopSourceContent = loopSourceContent.GetUndeclaredVariablesAccessed(loopSourceScopeAccessInformation, _nameRewriter);
            LogUndeclaredVariables(undeclaredVariablesInLoopSourceContent, forEachBlock, scopeAccessInformation);
            TranslationResult translationResult = TranslationResult.Empty.AddUndeclaredVariables(undeclaredVariablesInLoopSourceContent);
            CSharpName enumerationContentVariableName = _tempNameGenerator(new CSharpName("enumerationContent"), scopeAccessInformation);
            string enumeratorInitialisationContent = string.Format(CultureInfo.InvariantCulture,
                "{0} = {1}.ENUMERABLE({2}).GetEnumerator();",
                enumerationContentVariableName.Name,
                _supportRefName.Name,
                loopSourceContent.TranslatedContent
            );
            if (!scopeAccessInformation.IsDeclaredReference(forEachBlock.LoopVar, _nameRewriter))
            {
                // an undeclared loop variable - with VBScript's rule and Option Explicit "Variable is undefined" (as cscript); Skrypton's own rule
                // (every undeclared variable is an error) accepts it, as before
                if (_translatorOptions.UsesVBScriptRuleForUndeclaredVariables)
                    LogUndeclaredVariables(new[] { forEachBlock.LoopVar }, forEachBlock, scopeAccessInformation);
                translationResult = translationResult.AddUndeclaredVariables(new[] { forEachBlock.LoopVar });
            }

            string rewrittenLoopVarName = _nameRewriter.GetMemberAccessTokenName(forEachBlock.LoopVar);
            CSharpName? loopVarTargetContainer = scopeAccessInformation.GetNameOfTargetContainerIfAnyRequired(forEachBlock.LoopVar, _envRefName, _outerRefName, _nameRewriter);
            if (loopVarTargetContainer != null)
                rewrittenLoopVarName = loopVarTargetContainer.Name + "." + rewrittenLoopVarName;
            if ((scopeAccessInformation.ErrorRegistrationTokenIfAny == null) && !byRefArgumentsToRewrite.Any())
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    "var " + enumeratorInitialisationContent,
                    indentationDepth,
                    forEachBlock.LoopVar.LineIndex
                ));
            }
            else
            {
                // If ON ERROR RESUME NEXT wraps a FOR EACH loop and there is an error in evaluating the enumerator, then the loop will be entered once. The
                // loop variable will not be altered - eg.
                //
                //   On Error Resume Next
                //   Dim i: For Each i in "12"
                //     WScript.Echo "We're in the loop! i is " & TypeName(i)
                //   Next
                //
                // VBScript can not enumerate a string, so the loop errors. But the ON ERROR RESUME NEXT causes the loop to be processed - only once. This is
                // approached by calling _.ENUMERABLE before the loop construct, setting a temporary variable to be the returned enumerable inside a call to
                // "HANDLEERROR" - meaning that it will be left as null if it fails. Null values are replaced with a single-item array, where the element is
                // the current value of the loop variable - so its value is not altered when the loop is entered.
                // - Note: The "error-trapping" wrapper functions ("HANDLEERROR") are used around code that MAY have error-trapping enabled (there are cases
                //   where we can't know at translation time whether it will have been turned off with ON ERROR GOTO 0 or not - and there are probably some
                //   cases that could be picked up if the translation process was more intelligent). If the above example had an ON ERROR GOTO 0 between the
                //   ON ERROR RESUME NEXT and the FOR EACH loop then the error (about trying to enumerate a string) would be raised and so the FOR EACH would
                //   not be entered, and so the single-element "fallback array" would never come to exist. If errors WERE still being captured, then the
                //   translated FOR EACH loop WOULD be entered and enumerated through once (without the value of the loop variable being altered, as
                //   is consistent with VBScript)
                // - Note: If by-ref arguments are aliased (see above) then the enumerator is declared before the block that defines the aliases and set within it
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                        string.Format(CultureInfo.InvariantCulture,
                            "IEnumerator {0} = null;",
                            enumerationContentVariableName.Name
                        ),
                        indentationDepth,
                        forEachBlock.LoopVar.LineIndex
                    ));
                FuncByRefMappingListExtensions.ByRefReplacementTranslationResultDetails byRefMappingOpeningTranslationDetails = byRefArgumentsToRewrite.OpenByRefReplacementDefinitionWork(translationResult, indentationDepth, _nameRewriter);
                translationResult = byRefMappingOpeningTranslationDetails.TranslationResult;
                int enumeratorInitialisationIndentationDepth = indentationDepth + byRefMappingOpeningTranslationDetails.DistanceToIndentCodeWithMappedValues;
                if (scopeAccessInformation.ErrorRegistrationTokenIfAny == null)
                {
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        enumeratorInitialisationContent,
                        enumeratorInitialisationIndentationDepth,
                        forEachBlock.LoopVar.LineIndex
                    ));
                }
                else
                {
                    translationResult = translationResult
                        .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                            string.Format(CultureInfo.InvariantCulture,
                                "{0}.HANDLEERROR({1}, () => {{",
                                _supportRefName.Name,
                                scopeAccessInformation.ErrorRegistrationTokenIfAny.Name
                            ),
                            enumeratorInitialisationIndentationDepth,
                            forEachBlock.LoopVar.LineIndex
                        ))
                        .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                            enumeratorInitialisationContent,
                            enumeratorInitialisationIndentationDepth + 1,
                            forEachBlock.LoopVar.LineIndex
                        ))
                        .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "});", enumeratorInitialisationIndentationDepth, forEachBlock.LoopVar.LineIndex));
                }
                translationResult = byRefArgumentsToRewrite.CloseByRefReplacementDefinitionWork(translationResult, indentationDepth, _nameRewriter);
            }
            translationResult = translationResult
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "while (true)", indentationDepth, forEachBlock.LoopVar.LineIndex))
                .Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "{", indentationDepth, forEachBlock.LoopVar.LineIndex));
            translationResult = AddExecutionCheck(translationResult, indentationDepth + 1, forEachBlock.LoopVar.LineIndex);
            if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
            {
                // If error-trapping is enabled and an error was indeed trapped while trying evaluate the enumerator, then the enumerator will be null.
                // In this case, the loop should be executed once but the loop variable not set to anything. When this happens, there is no point trying
                // to call MoveNext (since the enumerator is null) and the loop-variable-setting should be skipped. So an is-null check is wrapper around
                // that work. If error-trapping is not enabled then this check is not required and a level of nesting in the translated output can be
                // avoided.
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        string.Format(CultureInfo.InvariantCulture,
                            "if ({0} != null)",
                            enumerationContentVariableName.Name
                        ),
                        indentationDepth + 1,
                        forEachBlock.LoopVar.LineIndex
                    ))
                    .Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth + 1, forEachBlock.LoopVar.LineIndex));
                indentationDepth++;
            }
            translationResult = translationResult
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText, string.Format(CultureInfo.InvariantCulture,
                        "if (!{0}.MoveNext())",
                        enumerationContentVariableName.Name
                    ),
                    indentationDepth + 1,
                    forEachBlock.LoopVar.LineIndex
                ))
                // At the end of the loop, VBScript sets the loop variable to Empty (it keeps its value only with Exit For) - issue #112
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth + 1, forEachBlock.LoopVar.LineIndex))
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    string.Format(CultureInfo.InvariantCulture, "{0} = null;", rewrittenLoopVarName),
                    indentationDepth + 2,
                    forEachBlock.LoopVar.LineIndex
                ))
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "break;", indentationDepth + 2, forEachBlock.LoopVar.LineIndex))
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "}", indentationDepth + 1, forEachBlock.LoopVar.LineIndex))
                .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0} = {1}.Current;",
                        rewrittenLoopVarName,
                        enumerationContentVariableName.Name
                    ),
                    indentationDepth + 1,
                    forEachBlock.LoopVar.LineIndex
                ));
            if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
            {
                // If error-trapping may be enabled then the above MoveNext and set-to-Current work was wrapped in a condition which must be closed
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, forEachBlock.LoopVar.LineIndex));
                indentationDepth--;
            }
            CSharpName? earlyExitNameIfAny = GetEarlyExitNameIfRequired(forEachBlock, scopeAccessInformation);
            if (earlyExitNameIfAny != null)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    string.Format(CultureInfo.InvariantCulture, "var {0} = false;", earlyExitNameIfAny.Name),
                    indentationDepth + 1,
                    forEachBlock.LoopVar.LineIndex
                ));
            }
            translationResult = translationResult.Add(
                Translate(
                    forEachBlock.Statements.ToNonNullImmutableList(),
                    scopeAccessInformation.SetParent(forEachBlock),
                    earlyExitNameIfAny,
                    indentationDepth + 1
                )
            );
            if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
            {
                // If error-trapping was enabled and an error caught, then the loop should be processed once and only once. The enumerator reference
                // will be null - so check for that and exit if so. If there is no chance that error-trapping is enabled then this condition is not
                // required and there is no point emitting it.
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        string.Format(CultureInfo.InvariantCulture,
                            "if ({0} == null)",
                            enumerationContentVariableName.Name
                        ),
                        indentationDepth + 1,
                        forEachBlock.LoopVar.LineIndex
                    ))
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "break;", indentationDepth + 2, forEachBlock.LoopVar.LineIndex));
            }
            translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, forEachBlock.LoopVar.LineIndex));

            string[] earlyExitFlagNamesToCheck = scopeAccessInformation.StructureExitPoints
                .Where(e => e.ExitEarlyBooleanNameIfAny != null)
                .Select(e => e.ExitEarlyBooleanNameIfAny!.Name)
                .ToArray();
            if (earlyExitFlagNamesToCheck.Length > 0)
            {
                // Perform early-exit checks for any scopeAccessInformation.StructureExitPoints - if this is FOR loop inside a DO..LOOP loop and an
                // EXIT DO was encountered within the FOR that must refer to the containing DO, then the FOR loop will have been broken out of, but
                // also a flag set that means that we must break further to get out of the DO loop.
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        "if (" + string.Join(" || ", earlyExitFlagNamesToCheck) + ")",
                        indentationDepth,
                        forEachBlock.LoopVar.LineIndex
                    ))
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        "break;",
                        indentationDepth + 1,
                        forEachBlock.LoopVar.LineIndex
                    ));
            }
            return translationResult;
        }

        private CSharpName? GetEarlyExitNameIfRequired(ForEachBlock forEachBlock, ScopeAccessInformation scopeAccessInformation)
        {
            if (forEachBlock == null)
                throw new ArgumentNullException(nameof(forEachBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));

            if (!forEachBlock.ContainsLoopThatContainsMismatchedExitThatMustBeHandledAtThisLevel())
                return null;

            return _tempNameGenerator(new CSharpName("exitFor"), scopeAccessInformation);
        }

        private TranslationResult Translate(NonNullImmutableList<ICodeBlock> blocks, ScopeAccessInformation scopeAccessInformation, CSharpName? earlyExitNameIfAny, int indentationDepth)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // Add a StructureExitPoint entry for the current loop so that the "early-exit" logic described in the Translate method above is possible
            return base.TranslateCommon(
                base.GetWithinFunctionBlockTranslators(),
                blocks,
                scopeAccessInformation.AddStructureExitPoints(
                    earlyExitNameIfAny,
                    ScopeAccessInformation.ExitableNonScopeDefiningConstructOptions.For
                ),
                indentationDepth
            );
        }
    }
}
