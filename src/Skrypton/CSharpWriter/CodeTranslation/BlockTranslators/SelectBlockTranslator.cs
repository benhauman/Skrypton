using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    // TODO: Test..
    //  1. Literal value cases enforce appropriate comparisons (strings, dates, numbers?)
    //  2. Literal target enforces appropriate comparisons, where required
    //  3. VAL is not called on the target (needs to be called for each comparison)

    internal sealed class SelectBlockTranslator : CodeBlockTranslator
    {
        private readonly ITranslateIndividualStatements _statementTranslator;
        private readonly ILogInformation _logger;
        public SelectBlockTranslator(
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

        public TranslationResult Translate(SelectBlock selectBlock, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (selectBlock == null)
                throw new ArgumentNullException(nameof(selectBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // Notes:
            // 1. Case values are lazily evaluated; as soon as one is matched, no more are considered.
            // 2. There is no fall-through from one section to another; the first matched section (if any) is processed and no more are considered.

            TranslationResult? translationResult = TranslationResult.Empty;
            foreach (CommentStatement openingComment in selectBlock.OpeningComments)
            {
                translationResult = TryToTranslateComment(translationResult!, openingComment, scopeAccessInformation, indentationDepth);
            }

            // Do all of the work to decide what needs doing with the target codeExpression (if it's not a simple value then it will be evaluating - this is done once for the entire
            // block and the resulting value reused for each case-value comparison)
            SelectTargetExpressionTranslationData targetExpressionTranslationDetails = TranslateTargetExpression(selectBlock.Expression, translationResult!, scopeAccessInformation, indentationDepth);
            translationResult = targetExpressionTranslationDetails.ExtendedTranslationResult;
            scopeAccessInformation = targetExpressionTranslationDetails.ExtendedScopeAccessInformation;

            // If evaluation of the target codeExpression fails at runtime then no comparisons work is required - note that this check is not required if there are zero comparisons
            // to deal with. In this case, VBScript would still evaluate the target even though there's nothing to compare it to (and we remain consistent with that; the target
            // evaluation occurs above but we do nothing more if there are no comparison values).
            if ((targetExpressionTranslationDetails.SuccessfullyEvaluatedTargetNameIfRequired != null) && selectBlock.Content.Length != 0)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.IfWithCondition,
                    string.Format(CultureInfo.InvariantCulture, "if ({0})", targetExpressionTranslationDetails.SuccessfullyEvaluatedTargetNameIfRequired.Name),
                    indentationDepth,
                    selectBlock.Expression.Tokens.First().LineIndex
                ));
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, selectBlock.Expression.Tokens.First().LineIndex));
                indentationDepth++;
            }

            // In simple cases, a SELECT CASE structure can be represented by a set of "if { .. } else if { .. } else if { .. } else { .. }" configuration. However, if we have to
            // do any by-ref argument aliasing (if we're in a function with by-ref arguments and any of those arguments is required within case-value-matching AND that case-value-
            // matching uses lambdas to wrap the work; if error-trapping is enabled, generally) then we need to use temporary booleans for each "CASE" did-match result, which means
            // that the structure has to become progressively nested - eg. "if { .. } else { if { .. } else { if { .. } else { .. } } }". Each time a CASE is processed, it records
            // whether an additional level of nesting was required for it, in which case the next CASE will start with an "if" rather than an "else if". Obviously this should be
            // the case for the very first CASE that will be encountered. On a related note, the number of times that this is required is recorded since when everything else is
            // complete, there will need to be additional closing braces.
            bool shouldNextCaseValueBlockBeFreshIfBlock = true;
            int numberOfAdditionalIndentsRequiredForByRefAliasing = 0;

            var annotatedCaseBlocks = selectBlock.Content.Select((c, i) =>
            {
                int lastIndex = selectBlock.Content.Length - 1;
                return new
                {
                    IsFirstBlock = (i == 0),
                    IsCaseLastBlockWithValuesToCheck =
                        ((i == lastIndex) && (c is SelectBlock.CaseBlockExpressionSegment)) ||
                        ((i == (lastIndex - 1)) && (c is SelectBlock.CaseBlockExpressionSegment) && (selectBlock.Content.Last() is SelectBlock.CaseBlockElseSegment)),
                    CaseBlock = c
                };
            });
            foreach (var annotatedCaseBlock in annotatedCaseBlocks)
            {
                SelectBlock.CaseBlockExpressionSegment? explicitOptionsCaseBlock = annotatedCaseBlock.CaseBlock as SelectBlock.CaseBlockExpressionSegment;
                if (explicitOptionsCaseBlock != null)
                {
                    // For each case value (VBScript supports multiple values per case, unlike languages like JavaScript and C#). For each value, we'll be generating part of a
                    // combined "if" condition. The first thing we need to do with these segments is log any undeclared variables that are accessed. We'll use this data later
                    // on, too, to generate the "if" condition (since we'll often use this at least twice - see note about by-ref argument handling further down as to why we
                    // don't ALWAYS use it twice - and since we will always access EVERY value while checking for undeclared variable access, we might as well ToArray it to
                    // prevent repeating any work).
                    TranslatedStatementContentDetails[] conditions = explicitOptionsCaseBlock.Values
                        .Select((value, index) => GetComparison(
                            targetExpressionTranslationDetails.EvaluatedTarget,
                            value,
                            isFirstValueInCaseSet: (index == 0),
                            scopeAccessInformation: scopeAccessInformation
                        ))
                        .ToArray();

                    NameToken[] undeclaredVariablesInCondition = conditions.SelectMany(c => c.GetUndeclaredVariablesAccessed(scopeAccessInformation, _nameRewriter)).ToArray();
                    if (undeclaredVariablesInCondition.Length > 0)
                    {
                        LogUndeclaredVariables(undeclaredVariablesInCondition, selectBlock, scopeAccessInformation);
                        translationResult = translationResult.AddUndeclaredVariables(undeclaredVariablesInCondition);
                    }

                    // We need to record line index values for the "scaffolding" C# code that will be emitted here - we'll approximate by taking the line index of the first
                    // value in the case options. This might not be perfect, depending upon the formatting of the VBScript source, but it should be close enough,
                    int lineIndexForScaffolding = explicitOptionsCaseBlock.Values.First().Tokens.First().LineIndex;

                    // If we're inside a function with by-ref arguments and any of those arguments needs to be accessed within a lambda (such as if error-trapping is enabled,
                    // meaning we'll be performing the "IF" comparisons using the method signature that takes the codeExpression to evaluate in as a lambda) then we'll need aliases
                    // for those by-ref arguments. In this case, we'll use a temporary boolean to record the did-any-case-values-match-the-target-codeExpression and set this flag
                    // using the aliases. We'll then tidy up the aliases and the "if" block itself will just reference that flag. If there are no by-ref argument aliases
                    // required then this complexity and temporary boolean are not required.
                    FuncByRefArgumentMapper byRefArgumentIdentifier = new FuncByRefArgumentMapper(_nameRewriter, _tempNameGenerator, _logger);
                    NonNullImmutableList<FuncByRefMapping> byRefArgumentsToRewrite = new NonNullImmutableList<FuncByRefMapping>();
                    foreach (CodeExpression caseValue in explicitOptionsCaseBlock.Values)
                    {
                        byRefArgumentsToRewrite = byRefArgumentIdentifier.GetByRefArgumentsThatNeedRewriting(
                            caseValue.ToStageTwoParserExpression(scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning),
                            scopeAccessInformation,
                            byRefArgumentsToRewrite
                        );
                    }
                    ConditionMatchingByRefArgAliasingDetails? byRefArgAliasMappingDetailsIfRequired;
                    if (byRefArgumentsToRewrite.Any())
                    {
                        // If this is not the first CASE block then we need to move in a level of indentation to limit the scope of the temporary boolean value but also to ensure
                        // that if any earlier CASE values matched that these are not evaluated and considered (nor are any later CASE values)
                        if (!annotatedCaseBlock.IsFirstBlock)
                        {
                            translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.Else, "else", indentationDepth, lineIndexForScaffolding));
                            translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, lineIndexForScaffolding));
                            indentationDepth++;
                            numberOfAdditionalIndentsRequiredForByRefAliasing++;
                        }

                        CSharpName isCaseMatchResultName = _tempNameGenerator(new CSharpName("isCaseMatch"), scopeAccessInformation);
                        translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                            "bool " + isCaseMatchResultName.Name + ";",
                            indentationDepth,
                            lineIndexForScaffolding
                        ));
                        FuncByRefMappingListExtensions.ByRefReplacementTranslationResultDetails byRefAliasWrappingDetailsIfAny = byRefArgumentsToRewrite.OpenByRefReplacementDefinitionWork(translationResult, indentationDepth, _nameRewriter);
                        translationResult = byRefAliasWrappingDetailsIfAny.TranslationResult;
                        indentationDepth += byRefAliasWrappingDetailsIfAny.DistanceToIndentCodeWithMappedValues;
                        scopeAccessInformation = scopeAccessInformation.ExtendVariables(
                            byRefArgumentsToRewrite
                                .Select(r => new ScopedNameToken(r.To.Name.ToUpperX(), r.From.LineIndex, ScopeLocationOptions.WithinFunctionOrPropertyOrWith))
                                .ToNonNullImmutableList()
                        );
                        byRefArgAliasMappingDetailsIfRequired = new ConditionMatchingByRefArgAliasingDetails(
                            byRefArgumentsToRewrite,
                            byRefAliasWrappingDetailsIfAny,
                            isCaseMatchResultName
                        );

                        // The case-value-match condition fragments need to be rewritten to reference the aliases, rather than the by-ref arguments (this means that these fragments
                        // are safe to use within lambdas now)
                        conditions = explicitOptionsCaseBlock.Values
                            .Select((value, index) => GetComparison(
                                targetExpressionTranslationDetails.EvaluatedTarget,
                                byRefArgumentsToRewrite.RewriteExpressionUsingByRefArgumentMappings(value, _nameRewriter),
                                isFirstValueInCaseSet: (index == 0),
                                scopeAccessInformation: scopeAccessInformation
                            ))
                            .ToArray();
                    }
                    else
                    {
                        // If the previous CASE block needed some by-ref alias jiggery pokery and required that this block be indented inside its own "else", then create that structure now
                        if (!annotatedCaseBlock.IsFirstBlock && shouldNextCaseValueBlockBeFreshIfBlock)
                        {
                            translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.Else, "else", indentationDepth, lineIndexForScaffolding));
                            translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, lineIndexForScaffolding));
                            indentationDepth++;
                            numberOfAdditionalIndentsRequiredForByRefAliasing++;
                        }
                        byRefArgAliasMappingDetailsIfRequired = null;
                    }

                    // If byRefArgAliasMappingDetailsIfRequired is null, then there was no funny business - we can just generate an "if" block directly, there mustn't have been any by-ref
                    // argument handling to do. On the other hand, if byRefArgAliasMappingDetailsIfRequired is NOT null then we need to evaluate the do-any-conditions-match-the-target
                    // possibilities and store then in a temporary boolean - then the by-ref argument aliases need tidying up and THEN we open an "if" block, using the temporary flag.
                    if (byRefArgAliasMappingDetailsIfRequired == null)
                    {
                        translationResult = OpenIfBlockDirectly(
                            translationResult,
                            indentationDepth,
                            conditions,
                            openAsElseIf: !shouldNextCaseValueBlockBeFreshIfBlock,
                            errorRegistrationTokenIfAny: scopeAccessInformation.ErrorRegistrationTokenIfAny,
                            lineIndex: explicitOptionsCaseBlock.Values.First().Tokens.First().LineIndex
                        );
                    }
                    else
                    {
                        translationResult = SetCaseMatchResultValue(
                            translationResult,
                            indentationDepth,
                            conditions,
                            byRefArgAliasMappingDetailsIfRequired.CaseValueMatchResultName,
                            scopeAccessInformation.ErrorRegistrationTokenIfAny,
                            lineIndex: explicitOptionsCaseBlock.Values.First().Tokens.First().LineIndex
                        );
                        indentationDepth -= byRefArgAliasMappingDetailsIfRequired.ByRefAliasWrappingDetails.DistanceToIndentCodeWithMappedValues;
                        translationResult = byRefArgumentsToRewrite.CloseByRefReplacementDefinitionWork(translationResult, indentationDepth, _nameRewriter);
                        translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.IfWithCondition,
                            string.Format(CultureInfo.InvariantCulture,
                                "if ({0})",
                                byRefArgAliasMappingDetailsIfRequired.CaseValueMatchResultName.Name
                            ),
                            indentationDepth,
                            lineIndexForScaffolding
                        ));
                    }

                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, lineIndexForScaffolding));
                    translationResult = translationResult.Add(
                        Translate(
                            annotatedCaseBlock.CaseBlock.Statements.ToNonNullImmutableList(),
                            scopeAccessInformation.SetParent(selectBlock),
                            indentationDepth + 1
                        )
                    );
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource));

                    // If we needed to break up the simple "if { .. } else if { .. } else if { .. } else { .. }" structure because by-ref argument aliasing was required and a temporary
                    // boolean created for this CASE block, then the next CASE block with values (if there is one) needs to start a new "if" block (and not try to pick up with an "else if")
                    shouldNextCaseValueBlockBeFreshIfBlock = byRefArgumentsToRewrite.Any();
                }
                else
                {
                    bool defaultCaseIsTheOnlyCase = (selectBlock.Content.Length == 1);
                    if (!defaultCaseIsTheOnlyCase)
                    {
                        // We need to record line index values for the "scaffolding" C# code that will be emitted here - when dealing with a case that matches value(s) then we use the line
                        // index of one of those values. Here, though, there are no values (it's the Default-Match). However, since we know here that that this is not the ONLY case option
                        // then there must have been some translated content emitted above (since the SelectBlock does not allow any CASE block other than the last one to be Default), so
                        // we can just borrow the previous line's line index.
                        translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.Else, "else", indentationDepth, translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource));
                        translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource));
                        indentationDepth++;
                    }
                    translationResult = translationResult.Add(
                        Translate(
                            annotatedCaseBlock.CaseBlock.Statements.ToNonNullImmutableList(),
                            scopeAccessInformation.SetParent(selectBlock),
                            indentationDepth
                        )
                    );
                    if (!defaultCaseIsTheOnlyCase)
                    {
                        indentationDepth--;
                        translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource));
                    }
                }
            }
            for (int i = 0; i < numberOfAdditionalIndentsRequiredForByRefAliasing; i++)
            {
                indentationDepth--;
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource));
            }

            // If error-trapping may be active at runtime then the meat of translated content will have been wrapped in an "if", based upon whether the select target was successfully evaluated (in which case
            // we'll need to close that content here). Note that this will not have been the case if there were no codeExpression to compare the target to (VBScript allows this - it evaluates the target codeExpression
            // but then does nothing more).
            if ((targetExpressionTranslationDetails.SuccessfullyEvaluatedTargetNameIfRequired != null) && selectBlock.Content.Length != 0)
            {
                indentationDepth--;
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource));
            }

            return translationResult;
        }

        private TranslationResult OpenIfBlockDirectly(
            TranslationResult translationResult,
            int indentationDepth,
            IReadOnlyCollection<TranslatedStatementContentDetails> conditionSegments,
            bool openAsElseIf,
            CSharpName? errorRegistrationTokenIfAny,
            int lineIndex)
        {
            if (translationResult == null)
                throw new ArgumentNullException(nameof(translationResult));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth));
            if (conditionSegments == null)
                throw new ArgumentNullException(nameof(conditionSegments));
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "Must be zero or greater");

            TranslatedStatementContentDetails[] conditionSegmentsArray = conditionSegments.ToArray();
            if (conditionSegmentsArray.Length == 0)
                throw new ArgumentException("There must be at least one condition segment");
            if (conditionSegmentsArray.Any(segment => segment == null))
                throw new ArgumentException("Null reference encountered in conditionSegments set");

            string[] wrappedConditionSegments = conditionSegments
                .Select(segment => string.Format(CultureInfo.InvariantCulture,
                    (errorRegistrationTokenIfAny == null) ? "{0}.IF({1})" : "{0}.IF(() => {1}, {2})",
                    _supportRefName.Name,
                    segment.TranslatedContent,
                    (errorRegistrationTokenIfAny == null) ? "" : errorRegistrationTokenIfAny.Name
                ))
                .ToArray();

            // The conditions where if blocks are opened directly (no by-ref argument aliasing and no error-trapping) tend to be quite short in a lot of cases - if the combined
            // content is not that long then put them all on a single line
            if (wrappedConditionSegments.Sum(segment => segment.Length) < 80)
            {
                return translationResult.Add(new TranslatedStatement(TranslatedStatementKind.IfWithCondition,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}if ({1})",
                        openAsElseIf ? "else " : "",
                        string.Join(" || ", wrappedConditionSegments.Select(segment => segment))
                    ),
                    indentationDepth,
                    lineIndex
                ));
            }

            // Otherwise generate one line per condition
            for (int i = 0; i < wrappedConditionSegments.Length; i++)
            {
                string format;
                if (i == 0)
                {
                    format = "if ({0}";
                    if (openAsElseIf)
                        format = "else " + format;
                }
                else
                    format = "|| ({0})";
                if (i == (wrappedConditionSegments.Length - 1))
                    format += ")";

                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.IfWithCondition,
                    string.Format(CultureInfo.InvariantCulture, format, wrappedConditionSegments[i]),
                    indentationDepth,
                    lineIndex
                ));
            }
            return translationResult;
        }

        private static TranslationResult SetCaseMatchResultValue(
            TranslationResult translationResult,
            int indentationDepth,
            IEnumerable<TranslatedStatementContentDetails> conditionSegments,
            CSharpName isCaseMatchResultName,
            CSharpName? errorRegistrationTokenIfAny,
            int lineIndex)
        {
            if (translationResult == null)
                throw new ArgumentNullException(nameof(translationResult));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth));
            if (conditionSegments == null)
                throw new ArgumentNullException(nameof(conditionSegments));
            if (isCaseMatchResultName == null)
                throw new ArgumentNullException(nameof(isCaseMatchResultName));
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "Must be zero or greater");

            TranslatedStatementContentDetails[] conditionSegmentsArray = conditionSegments.ToArray();
            if (conditionSegmentsArray.Length == 0)
                throw new ArgumentException("There must be at least one condition segment");
            if (conditionSegmentsArray.Any(segment => segment == null))
                throw new ArgumentException("Null reference encountered in conditionSegments set");

            for (int i = 0; i < conditionSegmentsArray.Length; i++)
            {
                string format;
                if (i == 0)
                    format = "{0} = ({1}";
                else
                    format = "|| ({1})";
                if (i == (conditionSegmentsArray.Length - 1))
                    format += ");";

                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.IfText,
                    string.Format(CultureInfo.InvariantCulture, format, isCaseMatchResultName.Name, conditionSegmentsArray[i].TranslatedContent),
                    (i == 0) ? indentationDepth : indentationDepth + 1,
                    lineIndex
                ));
            }
            return translationResult;
        }

        private SelectTargetExpressionTranslationData TranslateTargetExpression(CodeExpression targetCodeExpression, TranslationResult translationResult, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (targetCodeExpression == null)
                throw new ArgumentNullException(nameof(targetCodeExpression));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (translationResult == null)
                throw new ArgumentNullException(nameof(translationResult));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth));

            // If the target codeExpression is a simple constant then we can skip any work required in evaluating its value
            if (Is<NumericValueToken>(targetCodeExpression) || Is<DateLiteralToken>(targetCodeExpression) || Is<StringToken>(targetCodeExpression) || Is<BuiltInValueToken>(targetCodeExpression))
            {
                return new SelectTargetExpressionTranslationData(
                    evaluatedTarget: targetCodeExpression.Tokens.Single(),
                    successfullyEvaluatedTargetNameIfRequired: null,
                    extendedTranslationResult: translationResult,
                    extendedScopeAccessInformation: scopeAccessInformation
                );
            }

            // If it's a single NameToken then we can also avoid some work since we don't need to evaluate it (but do need to apply the usual logic to determine whether it's an undeclared
            // variable). If the target IS a single NameToken, it does not matter at this point whether it is a VBScript value or object type at this point - if it IS an object type then it
            // will need a default parameterless method or property, but that will be called when each comparison is made (this is important; the default member will not be called once and
            // its value stashed, it will be called for EACH comparison - so the NameToken is not wrapped in a VAL call at this point, the must-be-value-type logic will be handled in the EQ
            // implementation in the compat library since EQ only deals with value types, the IS operator deals with object types).
            // (not a ByRef argument when error-trapping may be enabled: the comparisons are in lambdas, where C# does not accept a ref parameter - it is
            // copied as for any other expression, issue #382)
            if (Is<NameToken>(targetCodeExpression) && !IsByRefArgumentInLambdas(targetCodeExpression, scopeAccessInformation))
            {
                NameToken targetNameToken = (NameToken)targetCodeExpression.Tokens.Single();
                if (!scopeAccessInformation.IsDeclaredReference(targetNameToken, _nameRewriter))
                {
                    LogUndeclaredVariables([targetNameToken], null, scopeAccessInformation);
                    translationResult = translationResult.AddUndeclaredVariables(new[] { targetNameToken });
                }
                return new SelectTargetExpressionTranslationData(
                    evaluatedTarget: targetNameToken,
                    successfullyEvaluatedTargetNameIfRequired: null,
                    extendedTranslationResult: translationResult,
                    extendedScopeAccessInformation: scopeAccessInformation
                );
            }

            // If we have to evaluate the target codeExpression then we'll store it in a local variable which will be referenced by the comparisons. This variable needs to be added to the
            // scope access information so that when the comparisons are translated into C#, the code that does so knows that it is a declared local variable and not an undeclared variable
            // that must be accessed through the "Environment References" class. Note that there is currently no way to add a name token to the scope that will not pass through the name
            // rewriter, so the name "target" needs to be one that we do not expect the name rewriter to affect (this is not great since it means that there is an undeclared implicit
            // dependency on the VBScriptNameRewriter implementation but it's all I've got at the moment - since ScopedNameToken is derived from NameToken, I would have to change this
            // around to support a ScopedDoNotRenameNameToken).
            CSharpName evaluatedTargetName = _tempNameGenerator(new CSharpName("targetCaseExpr"), scopeAccessInformation);
            scopeAccessInformation = scopeAccessInformation.ExtendVariables(new NonNullImmutableList<ScopedNameToken>(new[] {
                new ScopedNameToken(evaluatedTargetName.Name.ToUpperX(), targetCodeExpression.Tokens.First().LineIndex, ScopeLocationOptions.WithinFunctionOrPropertyOrWith)
            }));

            // If error-trapping may be enabled at runtime then we need to wrap the select target evaluation in a HANDLEERROR call. If the evaulation fails then nothing else in the select
            // construct should be considered - so a flag is set to false before evaluation is attempted and set to true if the evaluation was successful, the comparisons work will only
            // be executed if the flag was true. (In some cases, VBScript tries to do *something* if an error occurs but is trapped, but this is not one of them - unlike when the
            // comparisons ARE considered; if any of them raise an error while error-trapping is enabled then they will be considered to match and their child statements will
            // be executed).
            // - This complexity is avoided if error-trapping is definitely not in play
            TranslatedStatementContentDetails evaluatedTargetContent;
            FuncByRefArgumentMapper byRefArgumentIdentifier = new FuncByRefArgumentMapper(_nameRewriter, _tempNameGenerator, _logger);
            NonNullImmutableList<FuncByRefMapping> byRefArgumentsToRewrite = byRefArgumentIdentifier.GetByRefArgumentsThatNeedRewriting(
                targetCodeExpression.ToStageTwoParserExpression(scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning),
                scopeAccessInformation,
                new NonNullImmutableList<FuncByRefMapping>()
            );
            CSharpName? successfullyEvaluatedTargetNameIfRequired;
            if (byRefArgumentsToRewrite.Any())
            {
                // If we're in a function or property and that function / property has by-ref arguments that we then need to pass into further function / property calls
                // in order to evaluate the current conditional, then we need to record those values in temporary references, try to evaulate the value and then push the
                // temporary values back into the original references. This is required in order to be consistent with VBScript and yet also produce code that compiles as
                // C# (which will not let "ref" arguments of the containing function be used in lambdas, which is how we deal with updating by-ref arguments after function
                // or property calls complete).
                scopeAccessInformation = scopeAccessInformation.ExtendVariables(
                    byRefArgumentsToRewrite
                        .Select(r => new ScopedNameToken(r.To.Name.ToUpperX(), r.From.LineIndex, ScopeLocationOptions.WithinFunctionOrPropertyOrWith))
                        .ToNonNullImmutableList()
                );
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    string.Format(CultureInfo.InvariantCulture,
                        "object {0} = null;",
                        evaluatedTargetName.Name
                    ),
                    indentationDepth,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                if (scopeAccessInformation.ErrorRegistrationTokenIfAny == null)
                {
                    successfullyEvaluatedTargetNameIfRequired = null;
                }
                else
                {
                    successfullyEvaluatedTargetNameIfRequired = _tempNameGenerator(new CSharpName("targetWasEvaluated"), scopeAccessInformation);
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                        "var " + successfullyEvaluatedTargetNameIfRequired.Name + " = false;",
                        indentationDepth,
                        targetCodeExpression.Tokens.First().LineIndex
                    ));
                }
                FuncByRefMappingListExtensions.ByRefReplacementTranslationResultDetails byRefMappingOpeningTranslationDetails = byRefArgumentsToRewrite.OpenByRefReplacementDefinitionWork(translationResult, indentationDepth, _nameRewriter);
                translationResult = byRefMappingOpeningTranslationDetails.TranslationResult;
                indentationDepth += byRefMappingOpeningTranslationDetails.DistanceToIndentCodeWithMappedValues;
                if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
                {
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SupportHandleError,
                        string.Format(CultureInfo.InvariantCulture,
                            "{0}.HANDLEERROR({1}, () => {{",
                            _supportRefName.Name,
                            scopeAccessInformation.ErrorRegistrationTokenIfAny.Name
                        ),
                        indentationDepth,
                        targetCodeExpression.Tokens.First().LineIndex
                    ));
                    indentationDepth++;
                }
                TranslatedStatementContentDetails rewrittenConditionalContent = _statementTranslator.Translate(
                    byRefArgumentsToRewrite.RewriteExpressionUsingByRefArgumentMappings(targetCodeExpression, _nameRewriter),
                    scopeAccessInformation,
                    ExpressionReturnTypeOptions.NotSpecified,
                    _logger.Warning
                );
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0} = {1};",
                        evaluatedTargetName.Name,
                        rewrittenConditionalContent.TranslatedContent
                    ),
                    indentationDepth,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
                {
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SetText,
                        successfullyEvaluatedTargetNameIfRequired!.Name + " = true;",
                        indentationDepth,
                        targetCodeExpression.Tokens.First().LineIndex
                    ));
                    indentationDepth--;
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "});", indentationDepth, targetCodeExpression.Tokens.First().LineIndex));
                }
                indentationDepth -= byRefMappingOpeningTranslationDetails.DistanceToIndentCodeWithMappedValues;
                translationResult = byRefArgumentsToRewrite.CloseByRefReplacementDefinitionWork(translationResult, indentationDepth, _nameRewriter);
                evaluatedTargetContent = new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.TargetName,
                    evaluatedTargetName.Name,
                    rewrittenConditionalContent.VariablesAccessed
                );
            }
            else if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SetText,
                    string.Format(CultureInfo.InvariantCulture,
                        "object {0} = null;",
                        evaluatedTargetName.Name
                    ),
                    indentationDepth,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                successfullyEvaluatedTargetNameIfRequired = _tempNameGenerator(new CSharpName("targetWasEvaluated"), scopeAccessInformation);
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SetText,
                    string.Format(CultureInfo.InvariantCulture, "var {0} = false;", successfullyEvaluatedTargetNameIfRequired.Name),
                    indentationDepth,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SupportHandleError,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.HANDLEERROR({1}, () => {{",
                        _supportRefName.Name,
                        scopeAccessInformation.ErrorRegistrationTokenIfAny.Name
                    ),
                    indentationDepth,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                evaluatedTargetContent = _statementTranslator.Translate(targetCodeExpression, scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning);
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SetText,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0} = {1};",
                        evaluatedTargetName.Name,
                        evaluatedTargetContent.TranslatedContent
                    ),
                    indentationDepth + 1,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SetText,
                    string.Format(CultureInfo.InvariantCulture, "{0} = true;", successfullyEvaluatedTargetNameIfRequired.Name),
                    indentationDepth + 1,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "});", indentationDepth, targetCodeExpression.Tokens.First().LineIndex));
            }
            else
            {
                evaluatedTargetContent = _statementTranslator.Translate(targetCodeExpression, scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning);
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.SetText,
                    string.Format(CultureInfo.InvariantCulture,
                        "object {0} = {1};", // Best to declare "object" type rather than "var" in case the SELECT CASE target is Empty (ie. null)
                        evaluatedTargetName.Name,
                        evaluatedTargetContent.TranslatedContent
                    ),
                    indentationDepth,
                    targetCodeExpression.Tokens.First().LineIndex
                ));
                successfullyEvaluatedTargetNameIfRequired = null; // Not required since we can don't have to deal with fail cases (since error handling is not enabled)
            }
            IReadOnlyCollection<NameToken> undeclaredVariablesAccessedInTargetExpression = evaluatedTargetContent.GetUndeclaredVariablesAccessed(scopeAccessInformation, _nameRewriter);
            LogUndeclaredVariables(undeclaredVariablesAccessedInTargetExpression, null, scopeAccessInformation);
            translationResult = translationResult.AddUndeclaredVariables(undeclaredVariablesAccessedInTargetExpression);

            // Since the target codeExpression wasn't something simple (like a literal or built-in value), then it's stored in a variable so that it's not evaluated for each case
            // comparison (if it's a function call, for example, then the function shouldn't be called for each comparison). However, if it's an object reference, then each
            // comparison is going to try to force it into a value type reference - meaning it will require a parameter-less default method or property. Assuming it has one
            // of these, this WILL be accessed for each comparison (so it's important not to try to force the evaluatedTarget into a VAL at this point - the comparisons
            // will force it into a value type and the getter / default property will be called each time then, as is consistent with VBScript).
            return new SelectTargetExpressionTranslationData(
                evaluatedTarget: new NameToken(false, evaluatedTargetName.Name.ToUpperX(), targetCodeExpression.Tokens.First().LineIndex),
                successfullyEvaluatedTargetNameIfRequired: successfullyEvaluatedTargetNameIfRequired,
                extendedTranslationResult: translationResult,
                extendedScopeAccessInformation: scopeAccessInformation
            );
        }

        private bool IsByRefArgumentInLambdas(CodeExpression targetCodeExpression, ScopeAccessInformation scopeAccessInformation)
        {
            if (scopeAccessInformation.ErrorRegistrationTokenIfAny == null)
                return false;
            return new FuncByRefArgumentMapper(_nameRewriter, _tempNameGenerator, _logger).GetByRefArgumentsThatNeedRewriting(
                targetCodeExpression.ToStageTwoParserExpression(scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning),
                scopeAccessInformation,
                new NonNullImmutableList<FuncByRefMapping>()
            ).Any();
        }

        private TranslatedStatementContentDetails GetComparison(
            IToken evaluatedTarget,
            CodeExpression value,
            bool isFirstValueInCaseSet,
            ScopeAccessInformation scopeAccessInformation)
        {
            if (evaluatedTarget == null)
                throw new ArgumentNullException(nameof(evaluatedTarget));
            if (value == null)
                throw new ArgumentNullException(nameof(value));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));

            TranslatedStatementContentDetails translatedTargetToCompareTo = _statementTranslator.Translate(
                new CodeExpression(new[] { evaluatedTarget }),
                scopeAccessInformation,
                ExpressionReturnTypeOptions.NotSpecified,
                _logger.Warning
            );

            // If the target case is a numeric literal then the first option in each case set must be parseable as a number
            // If the target case is a numeric literal the non-first options in each case set need not be parseable as numbers but flexible matching will be applied (1 and "1" are considered equal)
            // - Before dealing with these, if the current value is a numeric constant and the target case is a numeric literal then we can do a straight EQ call on them
            // Note: There is no need to specify ExpressionReturnTypeOptions.Value here, it just adds noise to the output since the EQ method will ensure that the left and right values are both
            // value types (since EQ only compares value types - unlike IS, which only compares object types).
            // TODO: Need to do the same for date literals too?
            TranslatedStatementContentDetails evaluatedExpression = _statementTranslator.Translate(value, scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning);
            if ((evaluatedTarget is NumericValueToken) && IsNumericLiteral((NumericValueToken)evaluatedTarget))
            {
                if (Is<NumericValueToken>(value))
                {
                    return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                        string.Format(CultureInfo.InvariantCulture,
                            "{0}.EQ({1}, {2})",
                            _supportRefName.Name,
                            translatedTargetToCompareTo.TranslatedContent,
                            evaluatedExpression.TranslatedContent
                        ),
                        evaluatedExpression.VariablesAccessed
                    );
                }

                if (isFirstValueInCaseSet)
                {
                    return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                        string.Format(CultureInfo.InvariantCulture,
                            "{0}.EQ({1}, {0}.NullableNUM({2}))", // Nullable: Case Null does not match (it was Invalid use of Null - issue #233)
                            _supportRefName.Name,
                            translatedTargetToCompareTo.TranslatedContent,
                            evaluatedExpression.TranslatedContent
                        ),
                        evaluatedExpression.VariablesAccessed
                    );
                }

                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.EQish({1}, {2})",
                        _supportRefName.Name,
                        translatedTargetToCompareTo.TranslatedContent,
                        evaluatedExpression.TranslatedContent
                    ),
                    evaluatedExpression.VariablesAccessed
                );
            }

            // If the case value is a numeric literal then the target must be parseable as a number - TODO: Need to do the same for date literals too?
            if (IsNumericLiteral(value))
            {
                if (evaluatedTarget is NumericValueToken)
                {
                    return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                        string.Format(CultureInfo.InvariantCulture,
                            "{0}.EQ({1}, {2})",
                            _supportRefName.Name,
                            translatedTargetToCompareTo.TranslatedContent,
                            evaluatedExpression.TranslatedContent
                        ),
                        evaluatedExpression.VariablesAccessed
                    );
                }

                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.EQ({0}.NullableNUM({1}), {2})", // Nullable: Select Case Null matches no Case (issue #233)
                        _supportRefName.Name,
                        translatedTargetToCompareTo.TranslatedContent,
                        evaluatedExpression.TranslatedContent
                    ),
                    evaluatedExpression.VariablesAccessed
                );
            }

            // If one of them is a string literal, the other is compared as a string - as in an expression (n = "3" is True for the number 3, while a
            // number and a string of variables are never equal)
            bool targetIsStringLiteral = evaluatedTarget is StringToken;
            bool valueIsStringLiteral = Is<StringToken>(value);
            if (targetIsStringLiteral != valueIsStringLiteral)
            {
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                    string.Format(CultureInfo.InvariantCulture,
                        targetIsStringLiteral ? "{0}.EQ({1}, {0}.NullableSTR({2}))" : "{0}.EQ({0}.NullableSTR({1}), {2})",
                        _supportRefName.Name,
                        translatedTargetToCompareTo.TranslatedContent,
                        evaluatedExpression.TranslatedContent
                    ),
                    evaluatedExpression.VariablesAccessed
                );
            }

            // If neither value (target nor case option) are literals, then no flexible matching is applied
            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotEqual,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.EQ({1}, {2})",
                    _supportRefName.Name,
                    translatedTargetToCompareTo.TranslatedContent,
                    evaluatedExpression.TranslatedContent
                ),
                evaluatedExpression.VariablesAccessed
            );
        }

        /// <summary>
        /// VBScript does not consider -1 to be a numeric literal, it is a subtraction operation against the numeric literal 1 (so special rules around numeric literals do not apply to negative values)
        /// </summary>
        private static bool IsNumericLiteral(CodeExpression codeExpression)
        {
            if (codeExpression == null)
                throw new ArgumentNullException(nameof(codeExpression));

            return Is<NumericValueToken>(codeExpression) && IsNumericLiteral((NumericValueToken)codeExpression.Tokens.Single());
        }

        /// <summary>
        /// VBScript does not consider -1 to be a numeric literal, it is a subtraction operation against the numeric literal 1 (so special rules around numeric literals do not apply to negative values)
        /// </summary>
        private static bool IsNumericLiteral(NumericValueToken numericValueToken)
        {
            if (numericValueToken == null)
                throw new ArgumentNullException(nameof(numericValueToken));

            return !numericValueToken.Content.StartsWith('-', StringComparison.Ordinal);
        }

        private static bool Is<TSingleTokenType>(CodeExpression codeExpression) where TSingleTokenType : IToken
        {
            if (codeExpression == null)
                throw new ArgumentNullException(nameof(codeExpression));

            return (codeExpression.Tokens.Count() == 1) && (codeExpression.Tokens.Single() is TSingleTokenType);
        }

        private TranslationResult Translate(NonNullImmutableList<ICodeBlock> blocks, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            return base.TranslateCommon(
                base.GetWithinFunctionBlockTranslators(),
                blocks,
                scopeAccessInformation,
                indentationDepth
            );
        }

        private sealed class SelectTargetExpressionTranslationData
        {
            public SelectTargetExpressionTranslationData(IToken evaluatedTarget, CSharpName? successfullyEvaluatedTargetNameIfRequired, TranslationResult extendedTranslationResult, ScopeAccessInformation extendedScopeAccessInformation)
            {
                EvaluatedTarget = evaluatedTarget ?? throw new ArgumentNullException(nameof(evaluatedTarget));
                SuccessfullyEvaluatedTargetNameIfRequired = successfullyEvaluatedTargetNameIfRequired;
                ExtendedTranslationResult = extendedTranslationResult ?? throw new ArgumentNullException(nameof(extendedTranslationResult));
                ExtendedScopeAccessInformation = extendedScopeAccessInformation ?? throw new ArgumentNullException(nameof(extendedScopeAccessInformation));
            }

            /// <summary>
            /// This will always be a single token since either the target codeExpression is a simple constant or a single NameToken (in which case the token for it will be present here) or
            /// it's something that needs evaluating, in which case a NameToken will be generated for the temporary value that the codeExpression result will be set into
            /// </summary>
            public IToken EvaluatedTarget { get; private set; }

            /// <summary>
            /// If the target expresssion is simple and does not require evaluation, or if there is no error-handling (in which case a failed evaluation would result in a termination of
            /// work at this point), then this will be null.
            /// </summary>
            public CSharpName? SuccessfullyEvaluatedTargetNameIfRequired { get; private set; }

            /// <summary>
            /// This will never be null
            /// </summary>
            public TranslationResult ExtendedTranslationResult { get; private set; }

            /// <summary>
            /// This will never be null
            /// </summary>
            public ScopeAccessInformation ExtendedScopeAccessInformation { get; private set; }
        }

        private sealed class ConditionMatchingByRefArgAliasingDetails
        {
            public ConditionMatchingByRefArgAliasingDetails(
                NonNullImmutableList<FuncByRefMapping> byRefArgumentsToRewrite,
                FuncByRefMappingListExtensions.ByRefReplacementTranslationResultDetails byRefAliasWrappingDetails,
                CSharpName caseValueMatchResultName)
            {
                if (byRefArgumentsToRewrite == null)
                    throw new ArgumentNullException(nameof(byRefArgumentsToRewrite));
                if (!byRefArgumentsToRewrite.Any())
                    throw new ArgumentException("byRefArgumentsToRewrite may not be an empty set, otherwise there's no point to creating this instance");
                ByRefArgumentsToRewrite = byRefArgumentsToRewrite;
                ByRefAliasWrappingDetails = byRefAliasWrappingDetails ?? throw new ArgumentNullException(nameof(byRefAliasWrappingDetails));
                CaseValueMatchResultName = caseValueMatchResultName ?? throw new ArgumentNullException(nameof(caseValueMatchResultName));
            }

            /// <summary>
            /// This will never be null or empty
            /// </summary>
            public NonNullImmutableList<FuncByRefMapping> ByRefArgumentsToRewrite { get; private set; }

            /// <summary>
            /// This will never be null
            /// </summary>
            public FuncByRefMappingListExtensions.ByRefReplacementTranslationResultDetails ByRefAliasWrappingDetails { get; private set; }

            /// <summary>
            /// This will never be null
            /// </summary>
            public CSharpName CaseValueMatchResultName { get; private set; }
        }
    }
}
