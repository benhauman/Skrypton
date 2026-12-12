using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.StageTwoParser.ExpressionParsing;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;

namespace Skrypton.CSharpWriter.CodeTranslation.StatementTranslation
{
    public sealed class StatementTranslator : StatementTranslatorBase, ITranslateIndividualStatements
    {
        /// <summary>
        /// Numeric built-in functions whose result depends on the VBScript type of the argument, so numeric literal arguments keep their type
        /// </summary>
        private static readonly HashSet<string> FunctionsWhoseResultDependsOnTheArgumentType = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "INT", "FIX", "HEX", "OCT", "ROUND" };

        private readonly VBScriptNameRewriter _nameRewriter;
        private readonly TempValueNameGenerator _tempNameGenerator;
        private readonly ILogInformation _logger;
        public StatementTranslator(
            CSharpName supportRefName,
            CSharpName envRefName,
            CSharpName outerRefName,
            VBScriptNameRewriter nameRewriter,
            TempValueNameGenerator tempNameGenerator,
            ILogInformation logger) : base(supportRefName, envRefName, outerRefName)
        {
            _nameRewriter = nameRewriter ?? throw new ArgumentNullException(nameof(nameRewriter));
            _tempNameGenerator = tempNameGenerator ?? throw new ArgumentNullException(nameof(tempNameGenerator));
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        /// <summary>
        /// This will never return null, it will raise an exception if unable to satisfy the request (this includes the case of a null parsingExpression reference)
        /// </summary>
        public TranslatedStatementContentDetails TranslateParsingExpression(ParsingExpression parsingExpression, ScopeAccessInformation scopeAccessInformation, ExpressionReturnTypeOptions returnRequirements)
        {
            if (parsingExpression == null)
            {
                throw new ArgumentNullException(nameof(parsingExpression));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            if (!Enum.IsDefined(typeof(ExpressionReturnTypeOptions), returnRequirements))
            {
                throw new ArgumentOutOfRangeException(nameof(returnRequirements));
            }

            // See notes in TryToGetShortCutStatementResponse method..
            TranslatedStatementContentDetails? shortCutStatementResponse = TryToGetShortCutStatementResponse(parsingExpression, scopeAccessInformation, returnRequirements);
            if (shortCutStatementResponse != null)
            {
                return shortCutStatementResponse;
            }

            // See notes in TryToGetConcatFlattenedSpecialCaseResponse method..
            TranslatedStatementContentDetails? concatFlattenedSpecialCaseResponse = TryToGetConcatFlattenedSpecialCaseResponse(parsingExpression, scopeAccessInformation, returnRequirements);
            if (concatFlattenedSpecialCaseResponse != null)
            {
                return concatFlattenedSpecialCaseResponse;
            }

            // Assert expectations about numbers of segments and operators (if any)
            // - There may not be more than three segments, and only three where there are two values or calls separated by an operator. CallSetExpressionSegments and
            //   BracketedExpressionSegments are key to ensuring that this format is met.
            IExpressionSegment[] segments = parsingExpression.Segments.ToArray();
            if (segments.Length == 0)
            {
                throw new ArgumentException("The parsingExpression was broken down into zero segments - invalid content");
            }

            if (segments.Length > 3)
            {
                throw new ArgumentException("Expressions with more than three segments are invalid (they must be processed further, potentially using CallSetExpressionSegments and BracketedExpressionSegments where appropriate), this one has " + segments.Length);
            }

            var operatorSegmentsWithIndexes = segments
                .Select((segment, index) => new { Segment = segment as OperationExpressionSegment, SegmentIndex = index })
                .Where(s => s.Segment != null)
                .Select(x => new { Segment = (OperationExpressionSegment)x.Segment!, x.SegmentIndex })
                .ToArray();
            if (operatorSegmentsWithIndexes.Length > 1)
            {
                throw new ArgumentException("Expressions with more than one operators are invalid (they must be broken down further), this one has " + operatorSegmentsWithIndexes.Length);
            }

            // Assert expectations about combinations of segments and operators (if any)
            var operatorSegmentWithIndex = operatorSegmentsWithIndexes.SingleOrDefault();
            if (operatorSegmentWithIndex == null)
            {
                if (segments.Length != 1)
                {
                    throw new ArgumentException("Expressions with multiple segments are not invalid if there is no operator (line " + (segments.First().AllTokens.First().LineIndex + 1) + ")");
                }
            }
            else
            {
                if (segments.Length == 1)
                {
                    throw new ArgumentException("Expressions containing only a single segment, where that segment is an operator, are invalid");
                }
                else if (segments.Length == 2)
                {
                    if (operatorSegmentWithIndex.SegmentIndex != 0)
                    {
                        // Syntax error? VBScript: If Len(info) =< 0 Then
                        throw new ArgumentException($"If there are any only two segments then the first must be a negation operator (the first here isn't an operator). Line:{operatorSegmentWithIndex.Segment?.Token.LineIndex}");
                    }

                    if ((operatorSegmentWithIndex.Segment.Token.Content != "-")
                        && !operatorSegmentWithIndex.Segment.Token.Content.Equals("NOT", StringComparison.OrdinalIgnoreCase))
                    {
                        throw new ArgumentException("If there are any only two segments then the first must be a negation operator (here it has the token content \"" + operatorSegmentWithIndex.Segment.Token.Content + "\")");
                    }
                }
                else if (operatorSegmentWithIndex.SegmentIndex != 1)
                {
                    throw new ArgumentException("If there are three segments, then the middle must be an operator");
                }
            }

            if (segments.Length == 1)
            {
                // a statement that is a call (returnRequirements None) calls a Sub; anywhere else the call is a value (see IsSubUsedAsValue)
                IExpressionSegment? enclosingStatementCall = _statementCall;
                if (returnRequirements == ExpressionReturnTypeOptions.None)
                    _statementCall = segments[0];
                TranslatedStatementContentDetailsWithContentType result;
                try
                {
                    result = TranslateNonOperatorSegment(segments[0], scopeAccessInformation);
                }
                finally
                {
                    _statementCall = enclosingStatementCall;
                }
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.ReturnType,
                    ApplyReturnTypeGuarantee(
                        result.TranslatedContent,
                        result.ContentType,
                        returnRequirements,
                        segments[0].LineIndex
                    ),
                    result.VariablesAccessed
                );
            }
            else if (segments.Length == 2)
            {
                TranslatedStatementContentDetailsWithContentType result = TranslateNonOperatorSegment(segments[1], scopeAccessInformation);
                string fnName1 = GetSupportFunctionName(operatorSegmentWithIndex!.Segment!.Token);
                string translateContentAND1;
                string? operandName = NameOfAVariableOperand(segments[1], scopeAccessInformation);
                if ((operandName != null) && ((fnName1 == "NOT") || (fnName1 == "SUBT")))
                {
                    // "Not p", "-p" of a variable: named in a Type mismatch, as VBScript in a procedure (issue #422 D5-B)
                    translateContentAND1 = $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.OPN1)}({fnName1.ToLiteral()}, {result.TranslatedContent}, {operandName.ToLiteral()})";
                }
                else if (fnName1 == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND))
                {
                    translateContentAND1 = BuildContentAND(1, result, null, null, null);
                }
                else
                {
                    translateContentAND1 = string.Format(CultureInfo.InvariantCulture,
                        "{0}.{1}({2})",
                        _supportRefName.Name,
                        fnName1,
                        result.TranslatedContent
                    );
                }
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.ReturnType,
                    ApplyReturnTypeGuarantee(
                        translateContentAND1,
                        ExpressionReturnTypeOptions.Value, // This will be a negation operation and so will always return a numeric value
                        returnRequirements,
                        segments[0].AllTokens.First().LineIndex
                    ),
                    result.VariablesAccessed
                );
            }

            IExpressionSegment segmentLeft = segments[0];
            IExpressionSegment segmentRight = segments[2];
            bool mustConvertLeftValueToNumber, mustConvertRightValueToNumber;
            bool mustConvertLeftValueToDate, mustConvertRightValueToDate;
            bool mustConvertLeftValueToString, mustConvertRightValueToString;
            if (operatorSegmentWithIndex!.Segment!.Token is ComparisonOperatorToken)
            {
                // If the operator segment is a ComparisonOperatorToken (not a LogicalOperatorToken and not any other type of OperatorToken, such
                // as an arithmetic operation or string concatenation) then there are special rules to apply if one side of the operation is known
                // to be a constant at compile time - namely, the other side must be parseable as a numeric value otherwise a "Type mismatch" will
                // be raised. If both sides of the operation are variables and one of them is a numeric value and the other a word, then the
                // comparison will return false but it won't raise an error. There is similar logic for string constants (but no equivalent
                // for boolean constants).
                // See http://blogs.msdn.com/b/ericlippert/archive/2004/07/30/202432.aspx for details about "hard types" that pertain to this
                // - Update: This only applies to numeric values if they are non-negative. It also doesn't apply if they WOULD be non-negative
                //   if multiple negative signs were remove - eg. the following conditions do NOT count as containing numeric literals:
                //     If ("a" = -1) Then
                //     If ("a" = --1) Then
                //     If ("a" = +1) Then
                //   The first is a negative number, the second looks like it could be considered to be a positive number but the VBScript
                //   interpreter will not cancel out those double negative signs and still consider it a literal. When source content is
                //   being parsed, this must be considered (currently the OperatorCombiner will replace --1 with CDbl(1) so that it's
                //   obvious to the processing here that it should not be a numeric literal - if it replaced --1 with 1 then it WOULD
                //   look like a numeric literal here and there would be an inconsistency with the VBScript interpreter).
                // - Further update: Eric didn't talk about date literals, but they also have similar behaviour to numbers and strings! :(
                //   Dates have higher priority than strings but lower than numbers, so the following is an error
                //     If ("a" = #2015-5-27#) Then
                //   because "a" can not be parsed into a date, but
                //     If (-657435 = #2015-5-27#) Then
                //   is not an error, even though -657435 falls just outside of the VBScript date ranges (because #2015-5-27# is interpreted as
                //   a number, rather than -657435 being parsed as a date)
                NumericValueExpressionSegment? segmentLeftAsNumericValue = segmentLeft as NumericValueExpressionSegment;
                NumericValueExpressionSegment? segmentRightAsNumericValue = segmentRight as NumericValueExpressionSegment;
                bool segmentLeftIsNonNegativeNumericValue = (segmentLeftAsNumericValue != null) && (segmentLeftAsNumericValue.Token.Value >= 0);
                bool segmentRightIsNonNegativeNumericValue = (segmentRightAsNumericValue != null) && (segmentRightAsNumericValue.Token.Value >= 0);
                if ((segmentLeftAsNumericValue != null) && (segmentRightAsNumericValue != null))
                {
                    // If both sides of an operation are numeric constants, then the comparison will be simple and not require any interfering in
                    // terms of casting values at this point
                    mustConvertLeftValueToNumber = false;
                    mustConvertRightValueToNumber = false;
                    mustConvertLeftValueToDate = false;
                    mustConvertRightValueToDate = false;
                    mustConvertLeftValueToString = false;
                    mustConvertRightValueToString = false;
                }
                else if (segmentLeftIsNonNegativeNumericValue || segmentRightIsNonNegativeNumericValue)
                {
                    // However, if one side of an operation is a numeric constant, then the other side must be parseable as a number - otherwise
                    // a "Type mismatch" error should be raised; the statement "IF ("aa" > 0) THEN" will error, for example
                    mustConvertLeftValueToNumber = !segmentLeftIsNonNegativeNumericValue;
                    mustConvertRightValueToNumber = !segmentRightIsNonNegativeNumericValue;
                    mustConvertLeftValueToDate = false;
                    mustConvertRightValueToDate = false;
                    mustConvertLeftValueToString = false;
                    mustConvertRightValueToString = false;
                }
                else if ((segmentLeft is DateValueExpressionSegment) && (segmentRight is DateValueExpressionSegment))
                {
                    // If both sides of an operation are date literals, then the comparison will be simple and not require any interfering in
                    // terms of casting values at this point
                    mustConvertLeftValueToNumber = false;
                    mustConvertRightValueToNumber = false;
                    mustConvertLeftValueToDate = false;
                    mustConvertRightValueToDate = false;
                    mustConvertLeftValueToString = false;
                    mustConvertRightValueToString = false;
                }
                else if ((segmentLeft is DateValueExpressionSegment) || (segmentRight is DateValueExpressionSegment))
                {
                    // However, if one side of an operation is a date literal then the other side must be parsed as a date before the comparison
                    // is made
                    mustConvertLeftValueToNumber = false;
                    mustConvertRightValueToNumber = false;
                    mustConvertLeftValueToDate = !(segmentLeft is DateValueExpressionSegment);
                    mustConvertRightValueToDate = !(segmentRight is DateValueExpressionSegment);
                    mustConvertLeftValueToString = false;
                    mustConvertRightValueToString = false;
                }
                else if ((segmentLeft is StringValueExpressionSegment) && (segmentRight is StringValueExpressionSegment))
                {
                    // If both sides of an operation are string constants, then the comparison will be simple and not require any interfering in
                    // terms of casting values at this point
                    mustConvertLeftValueToNumber = false;
                    mustConvertRightValueToNumber = false;
                    mustConvertLeftValueToDate = false;
                    mustConvertRightValueToDate = false;
                    mustConvertLeftValueToString = false;
                    mustConvertRightValueToString = false;
                }
                else if ((segmentLeft is StringValueExpressionSegment) || (segmentRight is StringValueExpressionSegment))
                {
                    // However, if one side of an operation is a string constant then the other side will be parsed as a string before the
                    // comparison is made. This actually makes it more permissive, rather than more constricting (which the numeric value
                    // coercing does). For example,
                    //   If ("True" = true) Then
                    // will match as the boolean true will be converted into the string "True" and this will match the constant. Unlike
                    //   Dim vStringTrue: vStringTrue = "True"
                    //   If (vStringTrue = true) Then
                    // which will NOT match as the string value "True" does not match the boolean value true and the boolean value is not
                    // converted into a string since there is no string constant in the statement.
                    mustConvertLeftValueToNumber = false;
                    mustConvertRightValueToNumber = false;
                    mustConvertLeftValueToDate = false;
                    mustConvertRightValueToDate = false;
                    mustConvertLeftValueToString = !(segmentLeft is StringValueExpressionSegment);
                    mustConvertRightValueToString = !(segmentRight is StringValueExpressionSegment);
                }
                else
                {
                    // If neither side is a literal then there is nothing to worry about (any complexities of how values should be compared
                    // can be left up to the runtime comparison method implementation)
                    mustConvertLeftValueToNumber = false;
                    mustConvertRightValueToNumber = false;
                    mustConvertLeftValueToDate = false;
                    mustConvertRightValueToDate = false;
                    mustConvertLeftValueToString = false;
                    mustConvertRightValueToString = false;
                }
            }
            else
            {
                mustConvertLeftValueToNumber = false;
                mustConvertRightValueToNumber = false;
                mustConvertLeftValueToDate = false;
                mustConvertRightValueToDate = false;
                mustConvertLeftValueToString = false;
                mustConvertRightValueToString = false;
            }
            TranslatedStatementContentDetailsWithContentType resultLeft = TranslateNonOperatorSegment(segmentLeft, scopeAccessInformation);
            string? leftName = NameOfAVariableOperand(segmentLeft, scopeAccessInformation);
            string? rightName = NameOfAVariableOperand(segmentRight, scopeAccessInformation);
            string namedOperator = GetSupportFunctionName(operatorSegmentWithIndex.Segment.Token);
            if (((leftName != null) || (rightName != null)) && (namedOperator != "IS") && (namedOperator != "CONCAT"))
            {
                // an operand that is a variable is named in a Type mismatch, as VBScript in a procedure ("Type mismatch: 'p'" - issue #422 D5-B): the
                // operator with the names of its operands, it converts them itself (so that a conversion that fails is named too)
                TranslatedStatementContentDetailsWithContentType namedRight = TranslateNonOperatorSegment(segmentRight, scopeAccessInformation);
                string Conversion(bool number, bool date, bool text) => number ? "\"NUM\"" : (date ? "\"DATE\"" : (text ? "\"STR\"" : "null"));
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.ReturnType,
                    ApplyReturnTypeGuarantee(
                        $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.OPN)}({namedOperator.ToLiteral()}, {resultLeft.TranslatedContent}, {namedRight.TranslatedContent}, {(leftName?.ToLiteral() ?? "null")}, {(rightName?.ToLiteral() ?? "null")}, {Conversion(mustConvertLeftValueToNumber, mustConvertLeftValueToDate, mustConvertLeftValueToString)}, {Conversion(mustConvertRightValueToNumber, mustConvertRightValueToDate, mustConvertRightValueToString)})",
                        ExpressionReturnTypeOptions.Value,
                        returnRequirements,
                        segments[0].AllTokens.First().LineIndex
                    ),
                    resultLeft.VariablesAccessed.Concat(namedRight.VariablesAccessed.ToArray()).ToArray()
                );
            }
            if (new[] { mustConvertLeftValueToNumber, mustConvertLeftValueToDate, mustConvertLeftValueToString }.Count(v => v) > 1)
            {
                throw new InvalidOperationException("Something went wrong in the processing, no more than one of mustConvertLeftValueToNumber, mustConvertLeftValueToDate and mustConvertLeftValueToString may be set for a comparison");
            }

            if (mustConvertLeftValueToNumber)
            {
                resultLeft = WrapTranslatedResultInNumericCast(resultLeft);
            }
            else if (mustConvertLeftValueToDate)
            {
                resultLeft = WrapTranslatedResultInDateCast(resultLeft);
            }
            else if (mustConvertLeftValueToString)
            {
                resultLeft = WrapTranslatedResultInStringConversion(resultLeft);
            }

            TranslatedStatementContentDetailsWithContentType resultRight = TranslateNonOperatorSegment(segmentRight, scopeAccessInformation);
            if (new[] { mustConvertRightValueToNumber, mustConvertRightValueToDate, mustConvertRightValueToString }.Count(v => v) > 1)
            {
                throw new InvalidOperationException("Something went wrong in the processing, no more than one of mustConvertRightValueToNumber, mustConvertRightValueToDate and mustConvertRightValueToString may be set for a comparison");
            }

            if (mustConvertRightValueToNumber)
            {
                resultRight = WrapTranslatedResultInNumericCast(resultRight);
            }
            else if (mustConvertRightValueToDate)
            {
                resultRight = WrapTranslatedResultInDateCast(resultRight);
            }
            else if (mustConvertRightValueToString)
            {
                resultRight = WrapTranslatedResultInStringConversion(resultRight);
            }

            string fnName2 = GetSupportFunctionName(operatorSegmentWithIndex.Segment.Token);
            string translateContentAND2;
            if (fnName2 == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND))
            {
                translateContentAND2 = BuildContentAND(2, null, resultLeft, resultRight, null);
            }
            else
            {
                translateContentAND2 = string.Format(CultureInfo.InvariantCulture,
                    "{0}.{1}({2}, {3})",
                    _supportRefName.Name,
                    fnName2,
                    resultLeft.TranslatedContent,
                    resultRight.TranslatedContent
                );
            }
            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.ReturnType,
                ApplyReturnTypeGuarantee(
                    translateContentAND2,
                    ExpressionReturnTypeOptions.Value, // All VBScript operators return numeric (or boolean, which are also numeric in VBScript) values
                    returnRequirements,
                    segments[0].AllTokens.First().LineIndex
                ),
                resultLeft.VariablesAccessed.Concat(resultRight.VariablesAccessed.ToArray()).ToArray()
            );
        }

        private TranslatedStatementContentDetailsWithContentType WrapTranslatedResultInNumericCast(TranslatedStatementContentDetailsWithContentType translatedStatement)
        {
            if (translatedStatement == null)
            {
                throw new ArgumentNullException(nameof(translatedStatement));
            }

            // Note: We have to use NullableNUM here rather than NUM since VBScript Null is acceptable in cases such as
            //   If (Null = 1) Then
            // but it is not in other cases where NUM must be used such as
            //   For i = Null To 10
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotNullableNum,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.NullableNUM({1})",
                    _supportRefName.Name,
                    translatedStatement.TranslatedContent
                ),
                ExpressionReturnTypeOptions.Value,
                translatedStatement.VariablesAccessed
            );
        }

        private TranslatedStatementContentDetailsWithContentType WrapTranslatedResultInDateCast(TranslatedStatementContentDetailsWithContentType translatedStatement)
        {
            if (translatedStatement == null)
            {
                throw new ArgumentNullException(nameof(translatedStatement));
            }

            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotNullableDate,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.NullableDATE({1})",
                    _supportRefName.Name,
                    translatedStatement.TranslatedContent
                ),
                ExpressionReturnTypeOptions.Value,
                translatedStatement.VariablesAccessed
            );
        }

        private TranslatedStatementContentDetailsWithContentType WrapTranslatedResultInStringConversion(TranslatedStatementContentDetailsWithContentType translatedStatement)
        {
            if (translatedStatement == null)
            {
                throw new ArgumentNullException(nameof(translatedStatement));
            }

            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotNullableSTR,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.NullableSTR({1})",
                    _supportRefName.Name,
                    translatedStatement.TranslatedContent
                ),
                ExpressionReturnTypeOptions.Value,
                translatedStatement.VariablesAccessed
            );
        }

        private TranslatedStatementContentDetailsWithContentType TranslateNonOperatorSegment(IExpressionSegment segment, ScopeAccessInformation scopeAccessInformation)
        {
            if (segment == null)
            {
                throw new ArgumentNullException(nameof(segment));
            }

            if (segment is OperationExpressionSegment)
            {
                throw new ArgumentException("This will not accept OperationExpressionSegment instances");
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            NumericValueExpressionSegment? numericValueSegment = segment as NumericValueExpressionSegment;
            if (numericValueSegment != null)
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ValueNum,
                    numericValueSegment.Token.AsCSharpValue(out var _),
                    ExpressionReturnTypeOptions.Value,
                    new NonNullImmutableList<NameToken>()
                );
            }

            StringValueExpressionSegment? stringValueSegment = segment as StringValueExpressionSegment;
            if (stringValueSegment != null)
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ValueString,
                    stringValueSegment.Token.Content.ToLiteral(),
                    ExpressionReturnTypeOptions.Value,
                    new NonNullImmutableList<NameToken>()
                );
            }

            DateValueExpressionSegment? dateValueSegment = segment as DateValueExpressionSegment;
            if (dateValueSegment != null)
            {
                // When initialising a date literal, the culture at runtime may affect the value, as may the current year if the format of the literal did not specify
                // a year. As such, date literals are interpreted at runtime. In the case of a "dynamic year" date literal, the compat layer will ensure that the year
                // from when the request started is used in all cases - if the request is slow and the year ticks over part-way through, all date literals with dynamic
                // years must be use the year from when the request started. Subsequent requests will use the new year. This is consistent with VBScript since the
                // script is re-interpreted each time it's run.
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ValueDateFromParse,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.DateLiteralParser.Parse({1})",
                        _supportRefName.Name,
                        dateValueSegment.Token.Content.ToLiteral()
                    ),
                    ExpressionReturnTypeOptions.Value,
                    new NonNullImmutableList<NameToken>()
                );
            }

            BuiltInValueExpressionSegment? builtInValueExpressionSegment = segment as BuiltInValueExpressionSegment;
            if (builtInValueExpressionSegment != null)
            {
                return TranslateBuiltInValueExpressionSegment(builtInValueExpressionSegment);
            }

            CallExpressionSegment? callExpressionSegment = segment as CallExpressionSegment;
            if (callExpressionSegment != null)
            {
                return TranslateCallExpressionSegment(callExpressionSegment, scopeAccessInformation);
            }

            CallSetExpressionSegment? callSetExpressionSegment = segment as CallSetExpressionSegment;
            if (callSetExpressionSegment != null)
            {
                return TranslateCallSetExpressionSegment(callSetExpressionSegment, scopeAccessInformation);
            }

            BracketedExpressionSegment? bracketedExpressionSegment = segment as BracketedExpressionSegment;
            if (bracketedExpressionSegment != null)
            {
                return TranslateBracketedExpressionSegment(bracketedExpressionSegment, scopeAccessInformation);
            }

            if (segment is MemberOfExpressionSegment memberOfExpression)
            {
                // "(New C).P": the value of the expression, then its members one after another - as the members of a call set after its first one
                // (issue #422 F50)
                TranslatedStatementContentDetailsWithContentType target = TranslateNonOperatorSegment(memberOfExpression.Target, scopeAccessInformation);
                string content = target.TranslatedContent;
                IReadOnlyCollection<NameToken> variablesAccessed = target.VariablesAccessed;
                for (int index = 0; index < memberOfExpression.Members.Count; index++)
                {
                    CallSetItemExpressionSegment member = memberOfExpression.Members[index];
                    TranslatedStatementContentDetailsWithContentType translatedMember = TranslateCallExpressionSegment(
                        new DoNotRenameNameToken(content.ToUpperX(), memberOfExpression.LineIndex),
                        member.MemberAccessTokens,
                        member.Arguments,
                        member.ZeroArgumentBracketsPresence,
                        scopeAccessInformation,
                        index + 1,
                        targetIsKnownToBeBuiltInFunction: false,
                        isStatementCall: ReferenceEquals(memberOfExpression, _statementCall) && (index == memberOfExpression.Members.Count - 1)
                    );
                    content = translatedMember.TranslatedContent;
                    variablesAccessed = variablesAccessed.ConcatCollection(translatedMember.VariablesAccessed);
                }
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText, content, ExpressionReturnTypeOptions.NotSpecified, variablesAccessed);
            }

            NewInstanceExpressionSegment? newInstanceExpressionSegment = segment as NewInstanceExpressionSegment;
            if (newInstanceExpressionSegment != null)
            {
                return TranslateNewInstanceExpressionSegment(newInstanceExpressionSegment, scopeAccessInformation.ScopeDefiningParent.Scope, scopeAccessInformation);
            }

            RuntimeErrorExpressionSegment? runtimeErrorExpressionSegment = segment as RuntimeErrorExpressionSegment;
            if (runtimeErrorExpressionSegment != null)
            {
                return TranslateRuntimeErrorExpressionSegment(runtimeErrorExpressionSegment);
            }
            if (segment is MissingValueExpressionSegment mveSegment)
            {
                // test: 'XCallDefaultParamVal1'
                return TranslateMissingValueExpressionSegment(mveSegment);
            }
            throw NotSupportedExceptionFactory.Create("Unsupported segment type: " + segment.GetType().Name, segment.LineIndex, segment.RenderedContent);
        }

        private static TranslatedStatementContentDetailsWithContentType TranslateMissingValueExpressionSegment(MissingValueExpressionSegment mveSegment)
        {
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.MissingArgValue,
                $"{typeof(Missing).FullName}.{nameof(Missing.Value)}",
                ExpressionReturnTypeOptions.NotSpecified,
                []
            );
        }

        private TranslatedStatementContentDetailsWithContentType TranslateBracketedExpressionSegment(BracketedExpressionSegment bracketedExpressionSegment, ScopeAccessInformation scopeAccessInformation)
        {
            if (bracketedExpressionSegment == null)
            {
                throw new ArgumentNullException(nameof(bracketedExpressionSegment));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            // 2014-12-08 DWR: This previously wrapped the returned content in brackets - largely only because the source is a bracketed codeExpression. But
            // since they're always broken down to respect VBScript's operator precedence and then passed through functions for every operation, there
            // is no benefit to adding further bracketing, so it's been removed.
            TranslatedStatementContentDetails translatedInnerContentDetails = TranslateParsingExpression(
                new ParsingExpression(bracketedExpressionSegment.Segments),
                scopeAccessInformation,
                ExpressionReturnTypeOptions.NotSpecified
            );
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.BracketedExpression,
                translatedInnerContentDetails.TranslatedContent,
                ExpressionReturnTypeOptions.NotSpecified,
                translatedInnerContentDetails.VariablesAccessed
            );
        }

        private TranslatedStatementContentDetailsWithContentType TranslateBuiltInValueExpressionSegment(BuiltInValueExpressionSegment builtInValueExpressionSegment)
        {
            if (builtInValueExpressionSegment == null)
            {
                throw new ArgumentNullException(nameof(builtInValueExpressionSegment));
            }

            // Handle non-constants special cases
            if (builtInValueExpressionSegment.Token.Content.Equals("err", StringComparison.OrdinalIgnoreCase))
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotERR,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.ERR",
                        _supportRefName.Name
                    ),
                    ExpressionReturnTypeOptions.Reference,
                    new NonNullImmutableList<NameToken>()
                );
            }

            // Handle constants special cases
            if (builtInValueExpressionSegment.Token.Content.Equals("nothing", StringComparison.OrdinalIgnoreCase))
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ConstNothing,
                    string.Format(CultureInfo.InvariantCulture,
                        "VBScriptConstants.Nothing"
                    //_supportRefName.Name
                    ),
                    ExpressionReturnTypeOptions.Reference,
                    new NonNullImmutableList<NameToken>()
                );
            }
            else if (builtInValueExpressionSegment.Token.Content.Equals("true", StringComparison.OrdinalIgnoreCase))
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ConstTrue,
                    string.Format(CultureInfo.InvariantCulture,
                        "true"
                    //_supportRefName.Name
                    ),
                    ExpressionReturnTypeOptions.Boolean,
                    new NonNullImmutableList<NameToken>()
                );
            }
            else if (builtInValueExpressionSegment.Token.Content.Equals("false", StringComparison.OrdinalIgnoreCase))
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ConstFalse,
                    string.Format(CultureInfo.InvariantCulture,
                        "false"
                    //_supportRefName.Name
                    ),
                    ExpressionReturnTypeOptions.Boolean,
                    new NonNullImmutableList<NameToken>()
                );
            }

            // Handle regular value-type constants
            PropertyInfo? constantProperty = typeof(VBScriptConstants).GetProperty(
                builtInValueExpressionSegment.Token.Content,
                BindingFlags.IgnoreCase | BindingFlags.Public | BindingFlags.Static
            );
            if ((constantProperty == null) || !constantProperty.CanRead || constantProperty.GetIndexParameters().Length != 0)
            {
                throw NotSupportedExceptionFactory.Create("Unsupported BuiltInValueToken content: " + builtInValueExpressionSegment.Token.Content, builtInValueExpressionSegment.Token.LineIndex, builtInValueExpressionSegment.RenderedContent);
            }

            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.ConstKnown,
                string.Format(CultureInfo.InvariantCulture,
                    "VBScriptConstants.{1}",
                    _supportRefName.Name,
                    constantProperty.Name
                ),
                ExpressionReturnTypeOptions.Value,
                new NonNullImmutableList<NameToken>()
            );
        }

        /// <summary>
        /// This may only be called when a CallExpressionSegment is encountered as one of the segments in the ParsingExpression passed into the public Translate method
        /// or if it is the first segment in a CallSetExpressionSegment, subsequent segments in a CallSetExpressionSegment should be passed direct into the
        /// TranslateCallExpressionSegment method)
        /// </summary>
        private TranslatedStatementContentDetailsWithContentType TranslateCallExpressionSegment(CallExpressionSegment callExpressionSegment, ScopeAccessInformation scopeAccessInformation)
        {
            if (callExpressionSegment == null)
            {
                throw new ArgumentNullException(nameof(callExpressionSegment));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            if (IsSubUsedAsValue(callExpressionSegment, scopeAccessInformation))
            {
                // a Sub of the script used as a value (x = S(1), If S(1), an argument, an operand) is error 13 before it runs, as VBScript
                string name = callExpressionSegment.MemberAccessTokens.First().Content;
                return TranslateRuntimeErrorExpressionSegment(new RuntimeErrorExpressionSegment(
                    name, ((IExpressionSegment)callExpressionSegment).AllTokens, typeof(TypeMismatchException), "'" + name + "'"));
            }

            // We may have to monkey about with the data here - if there are references to the return value of the current function (if we're in one) then these
            // need to be replaced with the scopeAccessInformation's parentReturnValueNameIfAny value (if there is one).
            IToken firstMemberAccessToken = callExpressionSegment.MemberAccessTokens.First();
            bool firstMemberAccessTokenIsParentReturnValueName = false;
            if (scopeAccessInformation.ParentReturnValueNameIfAny != null)
            {
                // If the segment's first (or only) member accessor has no arguments and wasn't expressed in the source code as a function call (ie. it didn't
                // have brackets after the member accessor) and the single member accessor matches the name of the ScopeDefiningParent then we need to make
                // the replacement..
                // - If arguments are specified or brackets used with no arguments then it is always a function (or property) call and the return-value
                //   replacement does not need to be made (the return value may not be DIM'd or REDIM'd to an array and so element access is not allowed,
                //   so ANY argument use always points to a function / property call)
                string rewrittenFirstMemberAccessor = _nameRewriter.GetMemberAccessTokenName(firstMemberAccessToken);
                string rewrittenScopeDefiningParentName = _nameRewriter.GetMemberAccessTokenName(scopeAccessInformation.ScopeDefiningParent.Name);
                // - With further member accessors (Name.Member args) the arguments are those of the last member: the name is the return value (as
                //   with VBScript - issue #161: calling the function again recursed until the stack overflowed)
                bool argumentsAreForTheLastMember = callExpressionSegment.MemberAccessTokens.Count > 1;
                if ((rewrittenFirstMemberAccessor == rewrittenScopeDefiningParentName)
                && (argumentsAreForTheLastMember
                    || ((callExpressionSegment.Arguments.Count == 0)
                        && (callExpressionSegment.ZeroArgumentBracketsPresence == CallExpressionSegment.ArgumentBracketPresenceOptions.Absent))))
                {
                    // The ScopeDefiningParent's Name will have come from a TempValueNameGenerator rather than VBScript source code, and as such it should
                    // not be passed through any VBScriptNameRewriter processing. Using a DoNotRenameNameToken means that, if the extension method
                    // GetMemberAccessTokenName is consistently used for VBScriptNameRewriter access, its name won't be altered.
                    DoNotRenameNameToken parentReturnValueNameToken = new DoNotRenameNameToken(
                        scopeAccessInformation.ParentReturnValueNameIfAny.Name.ToUpperX(),
                        firstMemberAccessToken.LineIndex
                    );
                    bool isTheStatementCall = ReferenceEquals(callExpressionSegment, _statementCall);
                    callExpressionSegment = new CallExpressionSegment(firstMemberAccessToken.LineIndex,
                        new[] { parentReturnValueNameToken }.Concat(callExpressionSegment.MemberAccessTokens.Skip(1)).ToArray(),
                        argumentsAreForTheLastMember ? callExpressionSegment.Arguments : [],
                        argumentsAreForTheLastMember ? callExpressionSegment.ZeroArgumentBracketsPresence : CallExpressionSegment.ArgumentBracketPresenceOptions.Absent
                    );
                    if (isTheStatementCall)
                        _statementCall = callExpressionSegment; // "F.Member args" in F is still the call statement (issue #422 T5) - the caller restores it

                    firstMemberAccessToken = parentReturnValueNameToken;
                    firstMemberAccessTokenIsParentReturnValueName = true;
                }
            }

            if (firstMemberAccessToken is AtomToken aTkn)
            {
                BuiltInFunctionToken? targetBuiltInFunction = firstMemberAccessToken as BuiltInFunctionToken;

                bool builtInFunctionIsOverwrittenAsVariable = false;
                if (targetBuiltInFunction != null)
                {
                    DeclaredReferenceDetails? targetReferenceDetailsZ = scopeAccessInformation.TryToGetDeclaredReferenceDetails(aTkn, _nameRewriter);
                    if (targetReferenceDetailsZ != null && targetReferenceDetailsZ.ReferenceType == ReferenceTypeOptions.Variable)
                    {
                        // the BuiltIn-Function has been overwritten. VBScript: Dim space, Function F(log) (issue #197)
                        builtInFunctionIsOverwrittenAsVariable = true;
                    }
                    else if ((targetReferenceDetailsZ != null) && ((targetReferenceDetailsZ.ReferenceType == ReferenceTypeOptions.Function) || (targetReferenceDetailsZ.ReferenceType == ReferenceTypeOptions.Property)))
                    {
                        // a procedure of the script with the name of a built-in function is called, not the function: Sub Log(s) .. Log "x"
                        // (as cscript)
                        builtInFunctionIsOverwrittenAsVariable = true;
                    }
                    else if (scopeAccessInformation.ExternalDependencies.Any(dependency => !(dependency is ImplicitGlobalNameToken) && string.Equals(dependency.Content, aTkn.Content, StringComparison.OrdinalIgnoreCase)))
                    {
                        // an object of the host (AddObject) with the name of a built-in function hides the function: int.Add "k", 1 (issue #305)
                        builtInFunctionIsOverwrittenAsVariable = true;
                    }
                }
                if (targetBuiltInFunction != null && !builtInFunctionIsOverwrittenAsVariable)
                {
                    if (!KnownTextResolver.isVBScriptFunctionUpper(aTkn.ContentUpperX(), out BuiltInFunctionInfo? binFun) || binFun == null)
                    {
                        throw new NotImplementedException(aTkn.ContentUpperX().UpperText);
                    }

                    BuiltInFunctionDetails supportFunctionDetails = GetDetailsOfBuiltInFunction(targetBuiltInFunction, binFun, callExpressionSegment.Arguments.Count);
                    IEnumerable<IToken> rewrittenMemberAccessTokens = new[] { new DoNotRenameNameToken(supportFunctionDetails.SupportFunctionName.ToUpperX(), targetBuiltInFunction.LineIndex) }
                        .Concat(callExpressionSegment.MemberAccessTokens.Skip(1));

                    // If the call codeExpression is a single-argument call to "CDbl" and the argument is a numeric literal that VBScript would declare as "Double",
                    // we can skip the call entirely. Likewise for "CInt" / "Integer" and "CLng" / "Long". The OperatorCombiner identifies some cases where what
                    // appear to be numeric literals must not be treated as numeric literal later on in the process, so it wraps them in a "CInt" / "CLng" / "CDbl"
                    // call (whichever is appropriate) - this code allows us to remove those injected functions right at the very last minute without changing the
                    // meaning of the translate code. (Note: It is elsewhere in this class where it is important whether tokens should be given "special treatment"
                    // as number literals in comparisons or not).
                    if ((callExpressionSegment.Arguments.Count == 1) && (callExpressionSegment.Arguments.Single().Segments.Count == 1))
                    {
                        IExpressionSegment? singleArgumentSegment = callExpressionSegment.Arguments.Single().Segments.Single();
                        NumericValueExpressionSegment? singleArgumentSegmentAsNumericValue = singleArgumentSegment as NumericValueExpressionSegment;
                        if ((singleArgumentSegmentAsNumericValue != null) && singleArgumentSegmentAsNumericValue.Token.IsSafeToUnwrapFrom(targetBuiltInFunction))
                        {
                            return TranslateNonOperatorSegment(singleArgumentSegmentAsNumericValue, scopeAccessInformation);
                        }
                    }

                    // If supportFunctionDetails.DesiredNumberOfArgumentsMatchedAgainst is not null then there is a support function that has the same number of
                    // arguments as this callExpressionSegment, all of which as not output parameters and not ref parameters and all of which are of type "object".
                    // This means that we can express this more directly, without relying upon an "argument provider" - eg.
                    //   _.CDate(value)
                    // instead of
                    //   _.CALL(this, _, "...
                    // If these conditions are not met then we have to use the argument provider - if, for example, the support function requires a string parameter
                    // then we can't be sure that the argument we have at this point is a string. If there is no support function that matches the segment's number
                    // of arguments then this must fail at runtime, not compile time, and so the "CALL" method approach is required.
                    if (supportFunctionDetails.DesiredNumberOfArgumentsMatchedAgainst != null)
                    {
                        return TranslateAsDirectSupportFunctionCall(supportFunctionDetails, callExpressionSegment.Arguments, scopeAccessInformation);
                    }

                    // a wrong number of arguments fails when the call runs (450, below) - but an empty argument (InStr(, s)) is a syntax error of VBScript
                    if (callExpressionSegment.Arguments.Any(argument => argument.Segments.Any(segment => segment is MissingValueExpressionSegment)))
                    {
                        throw new ArgumentException($"Syntax error: an empty argument of {targetBuiltInFunction.Content}");
                    }

                    return TranslateCallExpressionSegment(
                        new DoNotRenameNameToken(_supportRefName.Name.ToUpperX(), firstMemberAccessToken.LineIndex),
                        rewrittenMemberAccessTokens,
                        callExpressionSegment.Arguments,
                        callExpressionSegment.ZeroArgumentBracketsPresence,
                        scopeAccessInformation,
                        indexInCallSet: 0, // Since this is a single CallExpressionSegment the indexInCallSet value to pass is always zero
                        targetIsKnownToBeBuiltInFunction: true
                    );
                }
            }

            // The only BuiltInValueToken that is acceptable here is "Err", since it is the only one that has members that may be accessed. If any other builtin
            // value is accessed in this manner then an "Object required" error needs to be raised at runtime (this will be handled by the code that is generated
            // since it will likely have use the support library's CALL function which will realise that there is no way to access a property on a value type)
            BuiltInValueToken? targetBuiltInValue = firstMemberAccessToken as BuiltInValueToken;
            bool targetIsErrReference = (targetBuiltInValue != null) && targetBuiltInValue.Content.Equals("Err", StringComparison.OrdinalIgnoreCase);

            // If the target reference IS "Err", then there is a special case of "Err.Raise" to consider. If Err.Raise is called with the correct number of arguments
            // then it may be mapped directly onto the support function (either 1, 2 or 3 arguments must be present). If a different number of arguments are present
            // then the target still needs rewriting from "Err.Raise" to "_.RAISEERROR", but it will have to go through the CALL function. Same goes for "Err.Clear".
            TranslatedStatementContentDetailsWithContentType? specialErrorHandlingFunctionStatementIfApplicable;
            AtomToken target;
            IToken[] memberAccessors = callExpressionSegment.MemberAccessTokens.Skip(1).ToArray();
            if (targetIsErrReference)
            {
                string? specialErrorHandlingFunctionNameIfApplicable;
                if ((memberAccessors.Length == 1) && (memberAccessors.Single() is NameToken))
                {
                    if (memberAccessors.Single().Content.Equals("RAISE", StringComparison.OrdinalIgnoreCase))
                    {
                        specialErrorHandlingFunctionNameIfApplicable = nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.RAISEERROR);
                    }
                    else if (memberAccessors.Single().Content.Equals("CLEAR", StringComparison.OrdinalIgnoreCase))
                    {
                        specialErrorHandlingFunctionNameIfApplicable = nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.CLEARANYERROR);
                    }
                    else
                    {
                        specialErrorHandlingFunctionNameIfApplicable = null;
                    }
                }
                else
                {
                    specialErrorHandlingFunctionNameIfApplicable = null;
                }

                if (specialErrorHandlingFunctionNameIfApplicable != null)
                {
                    NameToken specialErrorHandlingFunctionToken = new NameToken(false, specialErrorHandlingFunctionNameIfApplicable.ToUpperX(), memberAccessors.Single().LineIndex);
                    if (!KnownTextResolver.isVBScriptFunctionUpper(specialErrorHandlingFunctionToken.ContentUpperX(), out BuiltInFunctionInfo? binFun) || binFun == null)
                    {
                        // can be null 'CLEARANYERROR' just a support function
                    }

                    BuiltInFunctionDetails errorSupportFunction = GetDetailsOfBuiltInFunction(specialErrorHandlingFunctionToken, binFun, callExpressionSegment.Arguments.Count);
                    if (errorSupportFunction.DesiredNumberOfArgumentsMatchedAgainst != null)
                    {
                        specialErrorHandlingFunctionStatementIfApplicable = TranslateAsDirectSupportFunctionCall(errorSupportFunction, callExpressionSegment.Arguments, scopeAccessInformation);
                    }
                    else
                    {
                        // Can't call the function directly (argument mismatch that will cause a compile error - so we need to use CALL, which will push the error
                        // down to runtime) but we still need to rewrite the request from "Err.Raise" to "_.RAISEERROR" or "Err.Clear" to "_.CLEARERROR"
                        specialErrorHandlingFunctionStatementIfApplicable = null;
                        memberAccessors = new[] { specialErrorHandlingFunctionToken };
                    }
                    target = new DoNotRenameNameToken(_supportRefName.Name.ToUpperX(), firstMemberAccessToken.LineIndex);
                }
                else
                {
                    target = new DoNotRenameNameToken((_supportRefName.Name + ".ERR").ToUpperX(), firstMemberAccessToken.LineIndex);
                    specialErrorHandlingFunctionStatementIfApplicable = null;
                }
            }
            else
            {
                // Since the CallExpressionSegment's MemberAccessTokens property is documented as only containing BuiltInFunctionToken, BuiltInValueToken, KeyWordToken and
                // NameToken values, it's safe to assume that it is a NameToken in this case since the other possibilities should have been accounted for by this point.
                target = (AtomToken)firstMemberAccessToken;
                specialErrorHandlingFunctionStatementIfApplicable = null;
            }

            // If the target is a function then we can't have that as the target reference in the generated CALL statement, the owner of that function must be the target and
            // the function name must become one of the member accessors (eg. GetSomething().Name can not be represented by _.CALL(GetSomething, "Name") since that is not
            // valid C#, however it CAN be represented by _.CALL(this, _outer, "GetSomething", "Name") or _.CALL(this, "GetSomething", "Name"), depending upon where the function
            // is defined).
            DeclaredReferenceDetails? targetReferenceDetails = scopeAccessInformation.TryToGetDeclaredReferenceDetails(target, _nameRewriter);
            if (targetReferenceDetails == null)
            {

            }
            if (targetReferenceDetails != null)
            {
                if (targetReferenceDetails.ReferenceType == ReferenceTypeOptions.Class)
                {
                    // the name of a class as a value ("x = N", "N.V = 1", "TypeName(N)") is error 500 (Variable is undefined) when the line runs, as
                    // VBScript - it was a translation error (issue #422 F24)
                    return TranslateClassNameAsValue(target, scopeAccessInformation, isTypeMismatch: (memberAccessors.Length == 0) && (ReferenceEquals(callExpressionSegment, _statementCall) || (callExpressionSegment.Arguments.Count > 0) || (callExpressionSegment.ZeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)));
                }

                if ((targetReferenceDetails.ReferenceType == ReferenceTypeOptions.Function) || (targetReferenceDetails.ReferenceType == ReferenceTypeOptions.Property))
                {
                    memberAccessors = new[] { target }.Concat(memberAccessors).ToArray();
                    if (targetReferenceDetails.ScopeLocation == ScopeLocationOptions.OutermostScope)
                    {
                        target = new ProcessedNameToken(_outerRefName.Name.ToUpperX(), target.LineIndex);
                    }
                    else
                    {
                        target = new ProcessedNameToken("this".ToUpperX(), target.LineIndex);
                    }
                }
                else if (targetReferenceDetails.ReferenceType == ReferenceTypeOptions.Constant)
                {
                    // 'CT132_Dialog_83' throw new NotImplementedException();
                }
                else if (targetReferenceDetails.ReferenceType == ReferenceTypeOptions.ExternalDependency && targetReferenceDetails.ScopeLocation == ScopeLocationOptions.ExternalObjectScope)
                {
                    // 'ExternalFuncX'
                    NameToken ownerTkn = new NameToken(targetReferenceDetails.OwnerName!, 1);
                    //DeclaredReferenceDetails? ownerDetails = scopeAccessInformation.TryToGetDeclaredReferenceDetails(new NameToken(targetReferenceDetails.OwnerName!, 1), _nameRewriter);
                    //if (ownerDetails == null)
                    //{
                    //    throw new InvalidOperationException($"Owner '{target}' of method '{targetReferenceDetails.OwnerName}' could not be found.");
                    //}

                    memberAccessors = new AtomToken[] { ownerTkn, target }.Concat(memberAccessors).ToArray();
                    target = new ProcessedNameToken(_envRefName.Name.ToUpperX(), target.LineIndex);
                }
            }

            TranslatedStatementContentDetailsWithContentType result;
            if (specialErrorHandlingFunctionStatementIfApplicable != null)
            {
                result = specialErrorHandlingFunctionStatementIfApplicable;
            }
            else
            {
                result = TranslateCallExpressionSegment(
                    target,
                    memberAccessors,
                    callExpressionSegment.Arguments,
                    callExpressionSegment.ZeroArgumentBracketsPresence,
                    scopeAccessInformation,
                    indexInCallSet: 0, // Since this is a single CallExpressionSegment the indexInCallSet value to pass is always zero
                    targetIsKnownToBeBuiltInFunction: targetIsErrReference, // Don't try to rewrite the target reference if it's the Err reference, we've already got it correct
                    isStatementCall: ReferenceEquals(callExpressionSegment, _statementCall) // "x(1)" of an array is error 13 (issue #422 F22)
                );
            }
            NameToken? targetNameToken = firstMemberAccessToken as NameToken;
            if ((targetNameToken != null) && !firstMemberAccessTokenIsParentReturnValueName)
            {
                result = new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText,
                    result.TranslatedContent,
                    result.ContentType,
                    result.VariablesAccessed.Concat([targetNameToken]).ToArray()
                );
            }
            return result;
        }

        /// <summary>
        /// This will try to return information about a built in function that matches the name of the specified builtInFunctionToken. It will also try to match
        /// a method signature that has parameters that are all of type object and that are not out or ref - if it identifies such a signature where the number
        /// of these paramaters matches the specified desiredNumberOfArguments, then the return value will have a DesiredNumberOfArgumentsMatchedAgainst value
        /// that is consistent with desiredNumberOfArguments, otherwise it will be null. This information affects how the support function may be called.
        /// </summary>
        private static BuiltInFunctionDetails GetDetailsOfBuiltInFunction(IToken builtInFunctionToken, BuiltInFunctionInfo? binFun, int desiredNumberOfArguments)
        {
            if (builtInFunctionToken == null)
            {
                throw new ArgumentNullException(nameof(builtInFunctionToken));
            }

            if (desiredNumberOfArguments < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(desiredNumberOfArguments), "may not be a negative value");
            }

            MethodInfo[] supportFunctionMatches = typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests)
                .GetMethods(BindingFlags.IgnoreCase | BindingFlags.Public | BindingFlags.Instance)
                .Where(m => m.Name.Equals(builtInFunctionToken.Content, StringComparison.OrdinalIgnoreCase))
                .ToArray();
            if (supportFunctionMatches.Length == 0)
            {
                throw NotSupportedExceptionFactory.Create("Unsupported BuiltInFunctionToken content: " + builtInFunctionToken.Content, builtInFunctionToken.LineIndex, builtInFunctionToken.Content);
            }

            MethodInfo? idealMatch = supportFunctionMatches
                .Where(m => m.GetParameters().All(p => !p.IsOut && !p.ParameterType.IsByRef && p.ParameterType == typeof(object)))
                .FirstOrDefault(m => m.GetParameters().Length == desiredNumberOfArguments);
            if (idealMatch != null)
            {
                // If located a support function with the desired number of arguments (in the correct format; "in only" and type "object") then return a
                // BuiltInFunctionDetails with the name from that match (just in case the case of the function name varies - the match above is case insensitive)
                return new BuiltInFunctionDetails(builtInFunctionToken, idealMatch.Name, desiredNumberOfArguments, idealMatch.ReturnType, returnExpressionReturnTypeOptionsIfKnown: binFun?.ReturnExpressionReturnTypeOptionsIfKnown); // idealmatch
            }


            // lubo: check for: (params object[] values) ARRAY(...)
            foreach (var m in supportFunctionMatches.Where(m => m.GetParameters().All(p => !p.IsOut && !p.ParameterType.IsByRef && p.ParameterType == typeof(object[]))))
            {
                var prms = m.GetParameters();
                int pc = 0;
                foreach (ParameterInfo p in prms)
                {
                    if (IsParams(p))
                    {
                        if (pc >= desiredNumberOfArguments)
                        {
                            idealMatch = m;
                            // If located a support function with the desired number of arguments (in the correct format; "in only" and type "object") then return a
                            // BuiltInFunctionDetails with the name from that match (just in case the case of the function name varies - the match above is case insensitive)
                            return new BuiltInFunctionDetails(builtInFunctionToken, idealMatch.Name, desiredNumberOfArguments, idealMatch.ReturnType, returnExpressionReturnTypeOptionsIfKnown: binFun?.ReturnExpressionReturnTypeOptionsIfKnown); // params
                        }
                        break;
                    }
                    else
                    {
                        pc++;
                    }
                }
                if (binFun != null && binFun.FunctionId == BuiltInFunctionId.BuiltInFunctionARRAY)
                {
                    idealMatch = m;
                    return new BuiltInFunctionDetails(builtInFunctionToken, idealMatch.Name, desiredNumberOfArguments, idealMatch.ReturnType, returnExpressionReturnTypeOptionsIfKnown: binFun.ReturnExpressionReturnTypeOptionsIfKnown); // array(...)
                }
            }


            // A built-in function called with a number of arguments that it does not take (CreateObject()) is not a compile error: VBScript raises 450
            // "Wrong number of arguments" when the call runs (issue #422) - the late-bound call below fails then.
            // If a match was found for the name but not the desired number of arguments then return a result with null "desiredNumberOfArgumentsMatchedAgainst"
            // and "returnTypeIfKnown" values (it doesn't matter which of the names we select - for cases where they vary by case, which is not expected but not
            // impossible - so just return the first matched support function name)
            return new BuiltInFunctionDetails(builtInFunctionToken, supportFunctionMatches.First().Name, null, null, returnExpressionReturnTypeOptionsIfKnown: null); // no match
        }
        private static bool IsParams(ParameterInfo p) => p.GetCustomAttribute<ParamArrayAttribute>() != null;

        /// <summary>
        /// A value (Nothing, Null, Empty, True, ..) as the target of a member access, for the error at run time (Nothing.Foo is error 424 - issue #254)
        /// </summary>
        private static string BuiltInValueAsTarget(BuiltInValueToken token)
        {
            switch (token.Content.ToUpperInvariant())
            {
                case "NOTHING": return "VBScriptConstants.Nothing";
                case "NULL": return "DBNull.Value";
                case "EMPTY": return "null";
                case "TRUE": return "true";
                case "FALSE": return "false";
                default: return "VBScriptConstants." + typeof(VBScriptConstants).GetProperty(token.Content, BindingFlags.IgnoreCase | BindingFlags.Public | BindingFlags.Static)?.Name;
            }
        }

        private TranslatedStatementContentDetailsWithContentType TranslateCallExpressionSegment(
            AtomToken target,
            IEnumerable<IToken> targetMemberAccessTokens,
            IEnumerable<ParsingExpression> arguments,
            CallSetItemExpressionSegment.ArgumentBracketPresenceOptions? zeroArgumentBracketsPresence,
            ScopeAccessInformation scopeAccessInformation,
            int indexInCallSet,
            bool targetIsKnownToBeBuiltInFunction,
            bool isStatementCall = false)
        {
            if (target == null)
            {
                throw new ArgumentNullException(nameof(target));
            }

            if (targetMemberAccessTokens == null)
            {
                throw new ArgumentNullException(nameof(targetMemberAccessTokens));
            }

            if (arguments == null)
            {
                throw new ArgumentNullException(nameof(arguments));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            if (indexInCallSet < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(indexInCallSet));
            }

            bool forceAllArgumentsToBeByVal = targetIsKnownToBeBuiltInFunction;

            IToken[] targetMemberAccessTokensArray = targetMemberAccessTokens.ToArray();
            if (targetMemberAccessTokensArray.Any(t => t == null))
            {
                throw new ArgumentException("Null reference encountered in targetMemberAccessTokens set");
            }

            ParsingExpression[] argumentsArray = arguments.ToArray();
            if (argumentsArray.Any(a => a == null))
            {
                throw new ArgumentException("Null reference encountered in arguments set");
            }

            if (argumentsArray.Length == 0)
            {
                if (zeroArgumentBracketsPresence == null)
                {
                    throw new ArgumentException("zeroArgumentBracketsPresence may not be null if there are zero arguments");
                }

                if ((zeroArgumentBracketsPresence.Value != CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent)
                    && (zeroArgumentBracketsPresence.Value != CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present))
                {
                    throw new ArgumentException("Invalid zeroArgumentBracketsPresence value");
                }
            }
            else if (zeroArgumentBracketsPresence != null)
            {
                throw new ArgumentException("zeroArgumentBracketsPresence must be null if there are arguments present");
            }

            // If this is part of a CallSetExpression and is not the first item then there is no point trying to analyse the origin of the targetName (check
            // its scope, etc..) since this should be something of the form "_.CALL(this, _outer, "F", _.ARGS.Val(0))" - there is nothing to be gained from trying
            // to guess whether it's a function or what variables were accessed since this has already been done. (It's still important to check for
            // undeclared variables referenced in the arguments but that is all handled later on). The same applies if the target is known to be
            // a built-in function (such as CDate).
            // a value as the target: Nothing.Foo is error 424 at run time, as with VBScript (issue #254)
            string targetName = (target is BuiltInValueToken valueTarget) ? BuiltInValueAsTarget(valueTarget) : _nameRewriter.GetMemberAccessTokenName(target);
            DeclaredReferenceDetails? targetReferenceDetailsIfAvailable;
            CSharpName? nameOfTargetContainerIfRequired;
            if (targetIsKnownToBeBuiltInFunction || (indexInCallSet > 0))
            {
                targetReferenceDetailsIfAvailable = null;
                nameOfTargetContainerIfRequired = null;
            }
            else
            {
                targetReferenceDetailsIfAvailable = scopeAccessInformation.TryToGetDeclaredReferenceDetails(target, _nameRewriter);
                nameOfTargetContainerIfRequired = scopeAccessInformation.GetNameOfTargetContainerIfAnyRequired(
                    target,
                    _envRefName,
                    _outerRefName,
                    _nameRewriter
                );
            }

            // If there are no member access tokens then we have to consider whether this is a function call or property access, we can find this
            // out by looking into the scope access information. Note: Further down, we rely on function / property calls being identified at this
            // point for cases where there are no target member accessors (it means that if we get further down and there are no target member
            // accessors that it must not be a function or property call).
            // - The call semantics are different for a function call, if there is a method "F" in the outermost scope then something like
            //   "_.CALL(this, _outer, "F", args)" would be generated but if "F" isn't a function then "_.CALL(this, _outer.F, new string[], args)"
            //   would be
            if (targetMemberAccessTokensArray.Length == 0)
            {
                if (targetReferenceDetailsIfAvailable != null)
                {
                    if ((targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Function)
                    || (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property))
                    {
                        // 2014-04-11 DWR: This used to try to call the function directly (rather than through .CALL) which caused two problems;
                        // firstly, VBScript will throw runtime exceptions for invalid argument counts (or allow the error to be swallowed if wrapped
                        // in On Error Resume Next) whereas this code would not compile if the wrong number of arguments was specified (which is a
                        // discrepancy or breaking change, depending upon how you look upon it). Secondly, it couldn't correctly handle updating
                        // arguments that should be passed ByRef. So now this code path uses .CALL as the code further down does.
                        // Note: This relies upon the extension method which allows .CALL to be executed with a target reference and single named
                        // member accessor but no arguments
                        NonNullImmutableList<NameToken> memberCallVariablesAccessed = new NonNullImmutableList<NameToken>();
                        StringBuilder memberCallContent = new StringBuilder();
                        memberCallContent.AppendFormat(CultureInfo.InvariantCulture,
                            "{0}.CALL(this, {1}, \"{2}\"", // Pass "this" as the "context" argument
                            _supportRefName.Name,
                            (nameOfTargetContainerIfRequired == null) ? "this" : nameOfTargetContainerIfRequired.Name, // context
                            targetName // target
                        );
                        if (argumentsArray.Length != 0)
                        {
                            memberCallContent.Append(", ");
                            memberCallContent.Append(_supportRefName.Name);
                            memberCallContent.Append(".ARGS");
                            for (int index = 0; index < argumentsArray.Length; index++)
                            {
                                TranslatedStatementContentDetails argumentContent = TranslateAsArgumentContent(
                                    argumentsArray[index],
                                    scopeAccessInformation,
                                    forceAllArgumentsToBeByVal
                                );
                                memberCallContent.Append(argumentContent.TranslatedContent);
                                memberCallVariablesAccessed = memberCallVariablesAccessed.AddRange(
                                    argumentContent.VariablesAccessed
                                );
                            }
                        }
                        memberCallContent.Append(')');
                        return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText,
                            memberCallContent.ToString(),
                            ExpressionReturnTypeOptions.NotSpecified,
                            memberCallVariablesAccessed
                        );
                    }
                }
            }

            // The "master" CALL method signature is
            //
            //   CALL(object target, IEnumerable<string> members, object[] arguments)
            //
            // (the arguments set is passed as an array as VBScript parameters are, by default, by-ref and so all of the arguments have to be
            // passed in this manner in case any of them need to be access in this manner).
            //
            // However, there are alternate signatures to try to make the most common calls easier to read - eg.
            //
            //   CALL(object)
            //   CALL(object, object[] arguments)
            //   CALL(object, string member1, object[] arguments)
            //   CALL(object, string member1, string member2, object[] arguments)
            //   ..
            //   CALL(object, string member1, string member2, string member3, string member4, string member5, object[] arguments)
            //
            // The maximum number of member access tokens (where only the targetMemberAccessTokens are considered, not the initial targetName
            // token) that may use one of these alternate signatures is stored in a constant in the IProvideVBScriptCompatFunctionality
            // static extension class that provides these convenience signatures.

            // Note: Even if there is only a single member access token (meaning call for "a" not "a.Test") and there are no arguments, we
            // still need to use the CALL method to account for any handling of default properties (eg. a statement "Test" may be a call to
            // a method named "Test" or "Test" may be an instance of a class which has a default parameter-less function, in which case the
            // default function will be executed by that statement.
            // 2014-04-10 DWR: This is not correct since if there are target member accessors and the target can be identified as a function
            // or property (according to the scope access information) then it would have been caught above. So if there are no target member
            // accessors or arguments then we can return a direct reference to the target here. Note that if a single member access token
            // constituted the entire statement then it would have to be forced through a .VAL call but that will also have been handled
            // before this point in the TryToGetShortCutStatementResponse call in the public Translate method (see notes in the
            // TryToGetShortCutStatementResponse method for more information about this).
            // 2015-05-31 DWR: Argh.. this was still not entirely correct :( We can ONLY take this shortcut if there are no arguments AND there
            // were no brackets around this absence-of-arguments, otherwise the brackets MAY have significance. Examples: If "a" is a number and
            // you try to access "a()" then you get a Type mismatch (it's not an array). If "a" is an array then "a()" throws a Subscript out of
            // range. If "a" is a VBScript class with a property "Name" then "a.Name()" will return the value, the same as "a.Name" (without
            // brackets), due to how VBScript describes classes internally. If "a" is an IDispatch reference then "a.Name()" will only work
            // if the target declares it has a method called "Name" (that will return a value for zero arguments), it may have a non-indexed
            // property called "Name" but it may not consider that applicable for a request for "a.Name()" because the brackets signify a
            // method, rather than property. So, if there are brackets then the CALL method must be used so that this logic can be
            // applied - only if there are no arguments and no brackets may the value be returned unwrapped.
            if (targetMemberAccessTokensArray.Length == 0 && argumentsArray.Length == 0 && (zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent))
            {
                string targetContainerText = (nameOfTargetContainerIfRequired == null) ? "" : string.Format(CultureInfo.InvariantCulture, "{0}.", nameOfTargetContainerIfRequired.Name);
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText, $"{targetContainerText}{targetName}",
                    ExpressionReturnTypeOptions.NotSpecified, // This could be anything so we have to report NotSpecified as the return type
                    new NonNullImmutableList<NameToken>()
                );
            }

            bool ableToUseShorthandCallSignature = (targetMemberAccessTokensArray.Length <= IAccessValuesUsingVBScriptRulesExtensions.MaxNumberOfMemberAccessorBeforeArraysRequired);

            bool callNameResolved = false;
            string callName = $"CALLxxx_m{targetMemberAccessTokensArray.Length}_argp{argumentsArray.Length}_zabp{zeroArgumentBracketsPresence}X";
            // nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLarrmargp);
            //nameof(IAccessValuesUsingVBScriptRules.CALL);
            //int todoLength = 0;
            if (targetMemberAccessTokensArray.Length == 0 && argumentsArray.Length > 0 && zeroArgumentBracketsPresence == null)
            {
                bool allArgsConfirmedToBeByVal = forceAllArgumentsToBeByVal || ArgumentsWouldBePassedByValBasedUponItsContent(argumentsArray, scopeAccessInformation, _nameRewriter);
                callName = isStatementCall ? nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm0argpStatement) : nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm0argp);
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 0 && argumentsArray.Length == 0 && zeroArgumentBracketsPresence != CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm0v0);
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 0 && argumentsArray.Length == 0 && zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
            {
                callName = isStatementCall ? nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm0argpStatement) : nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm0argp);
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 0 && argumentsArray.Length == 1 && zeroArgumentBracketsPresence == null)
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1argp); // TODO: CALLm1r
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 1 && argumentsArray.Length == 0 && zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
            {
                // _.ARGS.ForceBrackets() => NumberOfArguments:0, UseBracketsWhereZeroArguments:true
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1argp); // ?!? (this, hlObjectB, "GetType", _.ARGS.ForceBrackets());
                callNameResolved = true;
                _ = nameof(IProvideCallArguments);//.UseBracketsWhereZeroArguments
                //callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v0);
                //throw new NotImplementedException($"m:{targetMemberAccessTokensArray.Length}, a:{argumentsArray.Length}, z:'{zeroArgumentBracketsPresence}'. Line:{target.LineIndex}");
            }
            else if (targetMemberAccessTokensArray.Length == 1 && argumentsArray.Length == 0 && zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent)
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v0);
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 1 && argumentsArray.Length > 0 && zeroArgumentBracketsPresence == null)
            {
                bool allArgsConfirmedToBeByVal = forceAllArgumentsToBeByVal || ArgumentsWouldBePassedByValBasedUponItsContent(argumentsArray, scopeAccessInformation, _nameRewriter);
                if (allArgsConfirmedToBeByVal)
                {
                    //todoLength = 9876;
                    callName = argumentsArray.Length switch
                    {
                        1 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v1),
                        2 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v2),
                        3 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v3),
                        4 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v4),
                        5 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v5),
                        6 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v6), // test : db_TrumpfData_script_649_0_0
                        8 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v8), // test: UnitSelection_Renderer_NoSelects
                        9 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v9), // test: UnitSelection_Renderer_NoSelects
                        10 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v10), // test: UnitSelection_Renderer_NoSelects
                        15 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v15), // test: UnitSelection_Renderer_NoSelects
                        _ => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1argp), // no helper for this number of arguments: the argument provider (issue #156)
                    };
                }
                else
                {
                    //use 'byref' syntax
                    callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1argp); // TODO: CALLm1r
                }
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 2 && argumentsArray.Length == 0 && zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent)
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2v0); // '_.CALLxxx_m2_argp0_zabpAbsentX(this, oAssociationChange, "EndB", "GetID")'
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 2 && argumentsArray.Length == 0 && zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2argp); // VBScript: objTable.Rows.Add()
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 2 && argumentsArray.Length > 0 && zeroArgumentBracketsPresence == null)
            {
                //callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2argp);
                bool allArgsConfirmedToBeByVal = forceAllArgumentsToBeByVal || ArgumentsWouldBePassedByValBasedUponItsContent(argumentsArray, scopeAccessInformation, _nameRewriter);
                if (allArgsConfirmedToBeByVal)
                {
                    //todoLength = 9876;
                    callName = argumentsArray.Length switch
                    {
                        1 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2v1), // test: CT74_
                        2 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2v2), // test: db_TrumpfData_script_649_0_0
                        3 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2v3), // test: ComParity_WordApplication (d.Tables.Add(d.Content, 2, 2))
                        4 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2v4), // CT98_dialog276
                        //5 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2v5),
                        _ => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2argp), // no helper for this number of arguments: the argument provider (issue #156)
                    };
                }
                else
                {
                    //use 'byref' syntax
                    callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm2argp);
                }
                callNameResolved = true;
            }
            else if (targetMemberAccessTokensArray.Length == 3 && argumentsArray.Length > 0 && zeroArgumentBracketsPresence == null)
            {
                bool allArgsConfirmedToBeByVal = forceAllArgumentsToBeByVal || ArgumentsWouldBePassedByValBasedUponItsContent(argumentsArray, scopeAccessInformation, _nameRewriter);
                if (allArgsConfirmedToBeByVal)
                {
                    //todoLength = 9876;
                    callName = argumentsArray.Length switch
                    {
                        1 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3v1), // test: UnitSelection_Renderer_NoSelects
                        2 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3v2), // test: UnitSelection_Renderer_NoSelects
                        3 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3v3), // test: UnitSelection_Renderer_NoSelects  Line:2427 : Page.Functions.Dates.NiceDateGuts(adtStartNight,True,True)
                        4 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3v4), // test: UnitSelection_Renderer_NoSelects  Line:2447 : Page.Functions.Booking.DrawSelectRange("unit_" &objUnit.UnitKey, 0, objUnit.UnitCount, iSelectedQty)
                        5 => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3v5), // test: UnitSelection_Renderer_NoSelects  Line:2060 : Page.Functions.Booking.Booking_MatchQual(0, iDateDiff, iDurDiff, aiReqNights, 2)
                        _ => nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3argp), // no helper for this number of arguments: the argument provider (issue #156)
                    };
                }
                else
                {
                    //use 'byref' syntax
                    callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3argp);
                }
                callNameResolved = true;
            }
            else if ((targetMemberAccessTokensArray.Length == 3) && (argumentsArray.Length == 0) && (zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent))
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm3v0); // test: ComParity_ExcelApplication (ws.UsedRange.Rows.Count)
                callNameResolved = true;
            }
            else if ((targetMemberAccessTokensArray.Length == 4) && (argumentsArray.Length == 0) && (zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent))
            {
                callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm4v0); // test: ComParity_ExcelApplication (xl.ActiveSheet.UsedRange.Rows.Count)
                callNameResolved = true;
            }
            else
            {
                throw new NotImplementedException($"m:{targetMemberAccessTokensArray.Length}, a:{argumentsArray.Length}, z:'{zeroArgumentBracketsPresence}'. Line:{target.LineIndex}");
            }

            string nameOfTargetContainer = (nameOfTargetContainerIfRequired == null) ? "" : string.Format(CultureInfo.InvariantCulture, "{0}.", nameOfTargetContainerIfRequired.Name);

            string targetAccessorName = $"{nameOfTargetContainer}{targetName}";

            StringBuilder callExpressionContent = new StringBuilder();
            ExpressionReturnTypeOptions resultExpressionType = ExpressionReturnTypeOptions.NotSpecified; // This could be anything so we have to report NotSpecified as the return type

            string? knownFn = null;
            if (targetAccessorName == _supportRefName.Name && targetIsKnownToBeBuiltInFunction)
            {
                if (targetMemberAccessTokensArray.Length > 0)
                {
                    (string builtInFnName, ExpressionReturnTypeOptions? exprType) = targetMemberAccessTokensArray[0].ContentUpperX().UpperText switch
                    {
                        nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.RAISEERROR) => ("", null),//nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.RAISEERROR),
                        nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.DATEPART) => ("", null),//nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.DATEPART),
                        //nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.ARRAY) => (nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.ARRAY), null),
                        //nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.GETOBJECT) => (nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.GETOBJECT), ExpressionReturnTypeOptions.Reference),
                        _ => FnInfo("", null)
                    };
                    if (builtInFnName.Length > 0)
                    {
                        knownFn = builtInFnName;
                        if (exprType != null)
                        {
                            resultExpressionType = exprType.Value;
                        }
                        callExpressionContent.Append($@"{_supportRefName.Name}.{builtInFnName}(");
                    }
                    else
                    {
                        // CLEARANYERROR
                        //throw new NotImplementedException(targetMemberAccessTokensArray[0].ContentUpperX().UpperText);
                    }
                }
                else
                {
                    //throw new NotImplementedException();
                }
            }

            int argumentsCountRendered = 0;
            if (knownFn == null)
            {
                // Me.Member goes through the object (IDispatch in VBScript): a Private member is not found (error 438), only an unqualified name
                // reaches it - so there is no "context" for Me (issue #244)
                string callContext = (target is TargetCurrentClassToken) ? "null" : "this";
                // a call statement calls the member as a method, as VBScript: a property is error 438, a variable of a class 5 (issue #422 T5)
                if (isStatementCall)
                    callContext = $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.STATEMENTCALL)}({callContext})";
                // A call of the target itself (f(1), no member) of an Empty target is a Type mismatch (UnknownFn(1) is error 13, as with VBScript), not
                // "Object required" which NnO raises - the runtime CALL reports it (issue #257)
                string renderedTarget = callName.StartsWith("CALLm0", StringComparison.Ordinal) ? targetAccessorName : RenderNnO(targetAccessorName, NameOfAGlobalForAnError(target, targetAccessorName, scopeAccessInformation));
                callExpressionContent.Append($@"{_supportRefName.Name}.{callName}({callContext}, {renderedTarget}"); // Pass "this" as the "context" argument
                argumentsCountRendered = 2; // (this, target


                if (targetMemberAccessTokensArray.Length > 0)
                {
                    callExpressionContent.Append(", ");
                    if (!ableToUseShorthandCallSignature)
                    {
                        callExpressionContent.Append(" new[] { ");
                    }

                    for (int index = 0; index < targetMemberAccessTokensArray.Length; index++)
                    {
                        callExpressionContent.Append(
                            targetMemberAccessTokensArray[index].Content.ToLiteral()
                        );
                        if (index < (targetMemberAccessTokensArray.Length - 1))
                        {
                            callExpressionContent.Append(", ");
                        }
                    }
                    if (!ableToUseShorthandCallSignature)
                    {
                        callExpressionContent.Append(" }");
                    }
                }
            }

            IReadOnlyCollection<NameToken> callExpressionVariablesAccessed = [];
            if (argumentsArray.Length > 0)
            {
                if (argumentsCountRendered == 0)
                {

                }
                else
                {
                    argumentsCountRendered++;
                    callExpressionContent.Append(", ");
                }

                bool allArgsConfirmedToBeByVal = forceAllArgumentsToBeByVal || ArgumentsWouldBePassedByValBasedUponItsContent(argumentsArray, scopeAccessInformation, _nameRewriter);

                //if (isConfirmedToBeByVal && todoLength == 9876)
                if (allArgsConfirmedToBeByVal && zeroArgumentBracketsPresence == null
                                              && (targetMemberAccessTokensArray.Length >= 1 && targetMemberAccessTokensArray.Length <= 3) // 'callName' !!! error CS1503: Argument 4: cannot convert from 'string' to 'Skrypton.RuntimeSupport.IBuildCallArgumentProviders'
                    && (argumentsArray.Length >= 1)// && argumentsArray.Length <= 5)
                    && !callName.EndsWith("argp", StringComparison.Ordinal) // the helper takes an argument provider (issue #156)
                        )
                {
                    // test: 'ConstValuesShouldAlwaysBePassedToFunctionsByVal'
                    for (int ixArg = 0; ixArg < argumentsArray.Length; ixArg++)
                    {
                        if (ixArg > 0)
                        {
                            callExpressionContent.Append(", ");
                        }

                        ParsingExpression argumentValue = argumentsArray[ixArg];
                        TranslatedStatementContentDetails translatedCallExpressionByValArgumentContent = TranslateParsingExpression(
                            argumentValue,
                            scopeAccessInformation,
                            ExpressionReturnTypeOptions.NotSpecified
                        );
                        callExpressionContent.Append(translatedCallExpressionByValArgumentContent.TranslatedContent);
                        callExpressionVariablesAccessed = callExpressionVariablesAccessed.ConcatCollection(translatedCallExpressionByValArgumentContent.VariablesAccessed);
                        if (argumentsArray.Length == 3)
                        {
                            // test: 'CT98__hlsysscript_cncIN', 'CT74_'
                        }
                    }
                }
                else
                {
                    TranslatedStatementContentDetails argumentProviderContent = TranslateAsArgumentProvider(argumentsArray, scopeAccessInformation, forceAllArgumentsToBeByVal);
                    callExpressionContent.Append(argumentProviderContent.TranslatedContent);
                    callExpressionVariablesAccessed = callExpressionVariablesAccessed.ConcatCollection(argumentProviderContent.VariablesAccessed);
                }
            }
            else if (zeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
            {
                // force using a method instead of a property (same name/dispid)
                if (knownFn == null)
                {
                    callExpressionContent.AppendFormat(CultureInfo.InvariantCulture,
                        ", {0}.ARGS.ForceBrackets()",
                        _supportRefName.Name
                    );
                }
                else
                {
                    // it is a function no property
                }
            }

            // a call statement of a variable of a procedure with brackets ("l()"): its name for the Type mismatch of a value, as VBScript (issue #422 D6-B)
            if ((callName == nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm0argpStatement)) && (argumentsArray.Length == 0) && (target is NameToken)
                && !(target is DoNotRenameNameToken) && (scopeAccessInformation.ScopeDefiningParent is AbstractFunctionBlock)
                && (scopeAccessInformation.TryToGetDeclaredReferenceDetails((NameToken)target, _nameRewriter)?.ReferenceType is null or ReferenceTypeOptions.Variable))
                callExpressionContent.Append(", ").Append(target.Content.ToLiteral());
            callExpressionContent.Append(')');

            if (!callNameResolved)
            {
                throw new NotImplementedException(callExpressionContent.ToString());
            }

            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText,
                callExpressionContent.ToString(),
                resultExpressionType,
                callExpressionVariablesAccessed
            );
        }

        private static (string BuiltInFnName, ExpressionReturnTypeOptions? ExprType) FnInfo(string fnName, ExpressionReturnTypeOptions? exprType) => (fnName, exprType);

        /// <summary>
        /// The name that an error of a global variable names, as VBScript (issue #422 D5-B): in a procedure the variable ("Object required: 'g'"), at
        /// the top level an undeclared name ("Object required: 'undefinedVar'"); a declared global at the top level is named by its value (null here)
        /// </summary>
        /// <summary>
        /// The name of an operand that VBScript names in a Type mismatch (issue #422 D5-B): a variable (not in brackets, not a call) in a procedure
        /// ("Type mismatch: 'p'"), or an undeclared name at the top level - a declared variable at the top level is named by its value (null)
        /// </summary>
        private string? NameOfAVariableOperand(IExpressionSegment segment, ScopeAccessInformation scopeAccessInformation)
        {
            if (!(segment is CallExpressionSegment call) || (call.MemberAccessTokens.Count != 1) || (call.Arguments.Count != 0)
                || (call.ZeroArgumentBracketsPresence == CallExpressionSegment.ArgumentBracketPresenceOptions.Present))
                return null;
            IToken token = call.MemberAccessTokens.First();
            if (!(token is NameToken) || (token is DoNotRenameNameToken) || (token is TargetCurrentClassToken) || (token is BuiltInFunctionToken))
                return null;
            DeclaredReferenceDetails? details = scopeAccessInformation.TryToGetDeclaredReferenceDetails((NameToken)token, _nameRewriter);
            if ((details != null) && (details.ReferenceType != ReferenceTypeOptions.Variable))
                return null; // a Function, a Property, a Const, a class: not a variable
            if (scopeAccessInformation.ScopeDefiningParent is AbstractFunctionBlock)
                return token.Content;
            return (details == null) ? token.Content : null; // the top level: an undeclared name only (issue #422 D6-B)
        }

        internal string? NameOfAGlobalForAnError(IToken target, string targetAccessorName, ScopeAccessInformation scopeAccessInformation)
        {
            if (!(target is NameToken) || (target is DoNotRenameNameToken) || (target is TargetCurrentClassToken) || (target is BuiltInFunctionToken))
                return null;
            string first = targetAccessorName.Split('.')[0];
            if (scopeAccessInformation.ExternalDependencies.Any(dependency => string.Equals(dependency.Content, target.Content, StringComparison.OrdinalIgnoreCase)))
                return null; // an object of the host (WScript): an object, its errors name the member
            bool inAProcedure = scopeAccessInformation.ScopeDefiningParent is AbstractFunctionBlock;
            if ((first == _outerRefName.Name) || (first == _envRefName.Name))
                return (inAProcedure || (first == _envRefName.Name)) ? target.Content : null;
            return null; // a local variable: RenderNnO names it
        }

        /// <summary>
        /// This generates the content that initialises a new IProvideCallArguments instance, based upon the specified argument values. This will throw
        /// an exception for null arguments or an argumentValues set containing any null references. It will never return null, it will raise an exception
        /// if unable to satisfy the request.
        /// </summary>
        public TranslatedStatementContentDetails TranslateAsArgumentProvider(
            IEnumerable<ParsingExpression> argumentValues,
            ScopeAccessInformation scopeAccessInformation,
            bool forceAllArgumentsToBeByVal)
        {
            if (argumentValues == null)
            {
                throw new ArgumentNullException(nameof(argumentValues));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            NonNullImmutableList<NameToken> variablesAccessed = new NonNullImmutableList<NameToken>();
            StringBuilder argumentProviderContent = new StringBuilder();
            argumentProviderContent.Append(_supportRefName.Name);
            argumentProviderContent.Append(".ARGS");
            foreach (ParsingExpression argumentValue in argumentValues)
            {
                if (argumentValue == null)
                {
                    throw new ArgumentException("Null reference encountered in argumentValues set");
                }

                TranslatedStatementContentDetails argumentContent = TranslateAsArgumentContent(argumentValue, scopeAccessInformation, forceAllArgumentsToBeByVal);
                argumentProviderContent.Append(argumentContent.TranslatedContent);
                variablesAccessed = variablesAccessed.AddRange(argumentContent.VariablesAccessed);
            }
            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.SupportArgs,
                argumentProviderContent.ToString(),
                variablesAccessed
            );
        }

        /// <summary>
        /// If a call codeExpression is for a support function and all of the arguments are of type object and none of them are out or ref arguments, and the number
        /// of arguments in a call codeExpression matches the signature of the support function, then the support function can be called directly instead of going
        /// thorough a CALL execution. This makes the output code less verbose. If there is no matching signature then CALL must be used so that the argument
        /// mismatch becomes a runtime error, rather than compile time (since that's what VBScript does).
        /// </summary>
        private TranslatedStatementContentDetailsWithContentType TranslateAsDirectSupportFunctionCall(
            BuiltInFunctionDetails function,
            IEnumerable<ParsingExpression> argumentValues,
            ScopeAccessInformation scopeAccessInformation)
        {
            if (function == null)
            {
                throw new ArgumentNullException(nameof(function));
            }

            if (argumentValues == null)
            {
                throw new ArgumentNullException(nameof(argumentValues));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            NonNullImmutableList<NameToken> variablesAccessed = new NonNullImmutableList<NameToken>();
            StringBuilder supportFunctionCallContent = new StringBuilder();
            supportFunctionCallContent.Append(_supportRefName.Name);
            supportFunctionCallContent.Append('.');
            supportFunctionCallContent.Append(function.SupportFunctionName);
            supportFunctionCallContent.Append('(');
            if (function.SupportFunctionName == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.EXECUTEGLOBAL))
            {
                // code of the run time (issue #256): the scope that it runs in comes first - ExecuteGlobal: the global scope of the script
                supportFunctionCallContent.Append(_outerRefName.Name).Append(", ");
            }
            else if ((function.SupportFunctionName == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.EXECUTE))
                || (function.SupportFunctionName == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.EVAL)))
            {
                // Execute / Eval: the scope where the statement is - the code of the script: its global scope; a procedure: the scope of its call
                supportFunctionCallContent.Append((scopeAccessInformation.ScopeDefiningParent.Scope == ScopeLocationOptions.OutermostScope) ? _outerRefName.Name : BlockTranslators.FunctionBlockTranslator.ProcedureScopeName).Append(", ");
            }
            foreach (var indexedArgumentValue in argumentValues.Select((arg, index) => new { Argument = arg, Index = index }))
            {
                ParsingExpression? argumentValue = indexedArgumentValue.Argument;
                if (argumentValue == null)
                {
                    throw new ArgumentException("Null reference encountered in argumentValues set");
                }

                if (indexedArgumentValue.Index > 0)
                {
                    supportFunctionCallContent.Append(", ");
                }

                // If this is a builtin function that is known to return a numeric type and it has a numeric constant as its argument(s), then we can emit
                // just the numeric value and drop any type information, since this will be thrown away when the number-returning function does its work
                // - eg. don't emit "CDBL((Int16)1)" since it's going to return a double so the Int16 type information is useless, "CDBL(1)" is no less
                // useful while being more succinct (and more natural when compared to the source it's being translated from)
                NumericValueExpressionSegment? argumentValueAsNumericConstant = TryToGetExpressionAsSingleNumericValueExpressionSegment(argumentValue);
                // - Not for the functions whose result depends on the type of the argument: Int(5) and Fix(5) are Integers (VBScript literals are
                //   Integers) and Hex(-1) / Oct(-1) are "FFFF" / "177777" for an Integer
                if ((argumentValueAsNumericConstant != null) && (function.Token is BuiltInFunctionToken) && ((BuiltInFunctionToken)function.Token).GuaranteedToReturnNumericContent()
                    && !((indexedArgumentValue.Index == 0) && FunctionsWhoseResultDependsOnTheArgumentType.Contains(function.SupportFunctionName)))
                {
                    supportFunctionCallContent.Append(argumentValueAsNumericConstant.Token.Value);
                    continue;
                }

                TranslatedStatementContentDetails argumentContent = TranslateParsingExpression(
                    argumentValue,
                    scopeAccessInformation,
                    ExpressionReturnTypeOptions.NotSpecified
                );
                supportFunctionCallContent.Append(argumentContent.TranslatedContent);
                variablesAccessed = variablesAccessed.AddRange(argumentContent.VariablesAccessed);
            }
            if (function.SupportFunctionName == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.GETREF))
            {
                // GetRef("Name") is a procedure of the script: the runtime finds it on the script (issue #256)
                supportFunctionCallContent.Append(", ").Append(_outerRefName.Name);
            }
            supportFunctionCallContent.Append(')');
            ExpressionReturnTypeOptions supportFunctionReturnType;
            if (function.ReturnExpressionReturnTypeOptionsIfKnown != null)
            {
                supportFunctionReturnType = function.ReturnExpressionReturnTypeOptionsIfKnown.Value;
            }
            else
            {
                if (function.ReturnTypeIfKnown == null)
                {
                    supportFunctionReturnType = ExpressionReturnTypeOptions.NotSpecified;
                }
                else if (function.ReturnTypeIfKnown == typeof(void))
                {
                    supportFunctionReturnType = ExpressionReturnTypeOptions.None;
                }
                else if ((function.ReturnTypeIfKnown.IsValueType) || (function.ReturnTypeIfKnown == typeof(string)) || function.ReturnTypeIfKnown.IsArray)
                {
                    supportFunctionReturnType = ExpressionReturnTypeOptions.Value;
                }
                else if (function.ReturnTypeIfKnown == typeof(object))
                {
                    // If it's got "object" return type then it might be because it needs to be a string OR DBNull.Value, or it might genuinely be because
                    // it needs to return a Reference type object. There's no way to know so we have to resort to NotSpecified.
                    supportFunctionReturnType = ExpressionReturnTypeOptions.NotSpecified;
                }
                else
                {
                    // If it's a non-object return type (that which is too vague to reason about) and it isn't a type that we know is Value type, then it
                    // must be a Reference type.
                    supportFunctionReturnType = ExpressionReturnTypeOptions.Reference;
                }
            }
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText,
                supportFunctionCallContent.ToString(),
                supportFunctionReturnType,
                variablesAccessed
            );
        }

        private static NumericValueExpressionSegment? TryToGetExpressionAsSingleNumericValueExpressionSegment(ParsingExpression parsingExpression)
        {
            if (parsingExpression == null)
            {
                throw new ArgumentNullException(nameof(parsingExpression));
            }

            if (parsingExpression.Segments.Count != 1)
            {
                return null;
            }

            return parsingExpression.Segments.Single() as NumericValueExpressionSegment;
        }

        /// <summary>
        /// This generates the calls to IBuildCallArgumentProviders (such as .Val or .Ref) based upon argument content (eg. an argument value that
        /// is the result of calling another function can never be passed ByRef whereas an argument that is a simple variable reference always
        /// CAN be passed ByRef). Note that this does not have to consider whether the target function describes arguments as ByVal or ByRef,
        /// this is just about setting up the IBuildCallArgumentProviders data so that any ByRef arguments CAN be updated on the caller
        /// where required.
        /// </summary>
        private TranslatedStatementContentDetails TranslateAsArgumentContent(
            ParsingExpression argumentValue,
            ScopeAccessInformation scopeAccessInformation,
            bool forceAllArgumentsToBeByVal)
        {
            if (argumentValue == null)
            {
                throw new ArgumentNullException(nameof(argumentValue));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            bool isConfirmedToBeByVal = forceAllArgumentsToBeByVal || ArgumentWouldBePassedByValBasedUponItsContent(argumentValue, scopeAccessInformation, _nameRewriter);
            if (isConfirmedToBeByVal)
            {
                TranslatedStatementContentDetails translatedCallExpressionByValArgumentContent = TranslateParsingExpression(
                    argumentValue,
                    scopeAccessInformation,
                    ExpressionReturnTypeOptions.NotSpecified
                );
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotVal,
                    string.Format(CultureInfo.InvariantCulture,
                        ".Val({0})",
                        translatedCallExpressionByValArgumentContent.TranslatedContent
                    ),
                    translatedCallExpressionByValArgumentContent.VariablesAccessed
                );
            }

            // If we've got this far then then argumentValue codeExpression has only a single segment. If it is a CallExpressionSegment or a CallSetExpression
            // then there won't be any nested member accessors (such as "a.Name" or "a(0).Name" since they would have been caught as a ByVal situation
            // above). On the other hand, there shouldn't be any other type of codeExpression segment that could get this far either! (Access of a variable
            // "a" is represented by a CallExpressionSegment with a single member accessor token and zero arguments). The only easy out we have at this
            // point is if we do indeed have a CallExpressionSegment with a single member accessor token and zero arguments since that will definitely
            // be passed ByRef. Otherwise there are arguments to consider which may be arguments on default functions or properties (in which case it
            // will be ByVal) or array indices (in which case it will be ByRef).
            if ((argumentValue.Segments.Single() is CallExpressionSegment) && ((CallExpressionSegment)argumentValue.Segments.Single()).Arguments.Count == 0)
            {
                TranslatedStatementContentDetails translatedCallExpressionByRefArgumentContent = TranslateParsingExpression(
                    argumentValue,
                    scopeAccessInformation,
                    ExpressionReturnTypeOptions.NotSpecified
                );
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotRef,
                    string.Format(CultureInfo.InvariantCulture,
                        ".Ref({0}, {1} => {{ {0} = {1}; }})",
                        translatedCallExpressionByRefArgumentContent.TranslatedContent,
                        _tempNameGenerator(new CSharpName("v"), scopeAccessInformation).Name
                    ),
                    translatedCallExpressionByRefArgumentContent.VariablesAccessed
                );
            }

            // The final scenario is a CallExpressionSegment with a single member accessor and one or more arguments or a CallSetExpressionSegment
            // where the first segment has a single member accessor and one or more arguments and the subsequent segments all have zero member
            // accessors but one or more arguments. It's impossible to know at this point whether those "arguments" are array accesses (which will
            // be passed ByRef) or default function or property calls (which will be passed ByVal).
            TranslatedStatementContentDetails possibleByRefTarget;
            IEnumerable<IEnumerable<ParsingExpression>> possibleByRefArgumentSets;
            CallExpressionSegment? possibleByRefCallExpressionSegment = argumentValue.Segments.Single() as CallExpressionSegment;
            if (possibleByRefCallExpressionSegment != null)
            {
                // Note: Know that there is at least one argument, so possibleByRefCallExpressionSegment's ZeroArgumentBracketsPresence value will
                // be null, but we need a non-null value since we'll be creating a new CallExpressionSegment that targets the by-ref alias but that
                // strips off the arguments for now. If the value we used was "Present" then we would risk introducing additional CALL logic that
                // we don't want, so specify it as "Absent".
                if (possibleByRefCallExpressionSegment.MemberAccessTokens.Count > 2)
                {
                    throw NotSupportedExceptionFactory.Create("Unexpected argumentValue content - didn't expect a CallExpressionSegment with multiple MemberAccessTokens at this point", possibleByRefCallExpressionSegment.LineIndex, possibleByRefCallExpressionSegment.RenderedContent);
                }

                if (possibleByRefCallExpressionSegment.MemberAccessTokens.Count == 0)
                {
                    throw NotSupportedExceptionFactory.Create("Unexpected argumentValue content - didn't expect a CallExpressionSegment without any arguments at this point", possibleByRefCallExpressionSegment.LineIndex, possibleByRefCallExpressionSegment.RenderedContent);
                }

                possibleByRefTarget = TranslateCallExpressionSegment(
                    new CallExpressionSegment(possibleByRefCallExpressionSegment.LineIndex,
                        possibleByRefCallExpressionSegment.MemberAccessTokens,
                        [],
                        CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent
                    ),
                    scopeAccessInformation
                );
                possibleByRefArgumentSets = new[] { possibleByRefCallExpressionSegment.Arguments };
            }
            else
            {
                IExpressionSegment argSegment = argumentValue.Segments.Single();
                if (argSegment is CallSetExpressionSegment possibleByRefCallSetExpressionSegment)
                {
                    if (possibleByRefCallSetExpressionSegment.CallExpressionSegments.First().MemberAccessTokens.Count > 2)
                    {
                        throw NotSupportedExceptionFactory.Create("Unexpected argumentValue content - didn't expect a CallSetExpressionSegment with multiple MemberAccessTokens in its first CallExpressionSegment at this point", possibleByRefCallSetExpressionSegment.LineIndex, possibleByRefCallSetExpressionSegment.RenderedContent);
                    }

                    if (possibleByRefCallSetExpressionSegment.CallExpressionSegments.Skip(1).Any(s => s.MemberAccessTokens.Count != 0))
                    {
                        throw NotSupportedExceptionFactory.Create("Unexpected argumentValue content - didn't expect a CallSetExpressionSegment with subsequent CallExpressionSegments that have MemberAccessTokens at this point", possibleByRefCallSetExpressionSegment.LineIndex, possibleByRefCallSetExpressionSegment.RenderedContent);
                    }

                    // Note: Specify CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent for the same reason as explain in the logic above
                    possibleByRefTarget = TranslateCallExpressionSegment(
                        new CallExpressionSegment(possibleByRefCallSetExpressionSegment.LineIndex,
                            possibleByRefCallSetExpressionSegment.CallExpressionSegments.First().MemberAccessTokens,
                            [],
                            CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent
                        ),
                        scopeAccessInformation
                    );
                    possibleByRefArgumentSets = possibleByRefCallSetExpressionSegment.CallExpressionSegments.Select(s => s.Arguments);
                }
                else
                {
                    throw NotSupportedExceptionFactory.Create($"Unexpected argumentValue content, unable to translate ({argSegment.GetType().Name})", argSegment.LineIndex, argSegment.RenderedContent);
                }
            }

            // For the "RefIfArray" call to determine the correct behaviour at runtime, we need to pass the initial target to the method and then
            // each set of arguments so that it can check at each point whether the arguments are for a default function/property call or whether
            // they are for array access (as soon as a function or property call is made, the value must be passed ByVal). This means that a call
            // "a(0, 1)(2)" is effectively passed as "RefIfArray(a, (0, 1), (2))". If it only checked whether the (2) argument was for an array
            // access or a function/property call then it would ignore whether the (0, 1) arguments were for array access or function/property.
            // - Note: This RefIfArray call relies upon the extension method that takes a param array instead of an IEnumerable
            TranslatedStatementContentDetails[] translatedContentForPossibleByRefArgumentSets = possibleByRefArgumentSets
                .Select(args => TranslateAsArgumentProvider(args, scopeAccessInformation, forceAllArgumentsToBeByVal: false)).ToArray();

            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotRefIfArray,
                    FormattableString.Invariant($".{nameof(IBuildCallArgumentProvidersExtensions.RefIfArray)}({possibleByRefTarget.TranslatedContent}, {string.Join(", ", translatedContentForPossibleByRefArgumentSets.Select(content => content.TranslatedContent))})"
                ),
                possibleByRefTarget.VariablesAccessed.ConcatCollection(translatedContentForPossibleByRefArgumentSets.SelectMany(content => content.VariablesAccessed).ToArray())
            );
        }
        internal static bool ArgumentsWouldBePassedByValBasedUponItsContent(ParsingExpression[] argumentValues, ScopeAccessInformation scopeAccessInformation, VBScriptNameRewriter nameRewriter)
        {
            for (var ixArg = 0; ixArg < argumentValues.Length; ixArg++)
            {
                var argumentValue = argumentValues[ixArg];
                bool isConfirmedToBeByVal = ArgumentWouldBePassedByValBasedUponItsContent(argumentValue, scopeAccessInformation, nameRewriter);
                if (!isConfirmedToBeByVal)
                {
                    return false;
                }
            }
            return true;
        }
        /// <summary>
        /// It is possible to determine by analysing the content of a function/property argument whether it will be passed ByVal even if the
        /// argument on the target function/property states ByRef. This will obviously be the case for constants but may also be the case for
        /// variables, depending upon how they are accessed - if an argument is "a" and "a" is a variable then it is not possible to determine
        /// from its content that it should be passed ByRef, but if the argument is "a.Name" then it can be seen that it must be passed ByVal
        /// since VBScript will not pass the "Name" property as ByRef to the function. The same goes for function/property calls such as
        /// "a.GetValue(0)" but not for default function/property calls such as "a(0)" since this may be a default member access or it
        /// may be an array access - in the case of an array element, that must be passed ByRef and so it is not safe to say that "a(0)"
        /// may definitely be passed ByVal.
        /// </summary>
        private static bool ArgumentWouldBePassedByValBasedUponItsContent(ParsingExpression argumentValue, ScopeAccessInformation scopeAccessInformation, VBScriptNameRewriter nameRewriter)
        {
            if (argumentValue == null)
            {
                throw new ArgumentNullException(nameof(argumentValue));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            if (argumentValue.Segments.Count > 1)
            {
                // If there are multiple segments here then it must be ByVal (it's fairly difficult to actually not be ByVal - it basically boils
                // down to being a simple variable reference - eg. "a" - or one or more array accesses - eg. "a(0)" or "a(0, 1)" or "a(0)(1)"
                // though differentiating between the case where "a(0)" is an array accessor and where it's a default function/property
                // access is where some of the difficulty comes in). All of the below will try to decide what to do.
                return true;
            }

            // If there is a single segment that is a constant then it must be ByVal, same if it's a bracketed segment (VBScript treats values
            // passed wrapped in extra brackets as being ByVal), same if it's a NewInstanceExpressionSegment (there is no point allowing the
            // reference to be changed since nothing has a reference to the new instance being passed in)
            IExpressionSegment? singleSegment = argumentValue.Segments.First();
            if ((singleSegment is DateValueExpressionSegment)
            || (singleSegment is NumericValueExpressionSegment)
            || (singleSegment is StringValueExpressionSegment)
            || (singleSegment is BuiltInValueExpressionSegment)
            || (singleSegment is NewInstanceExpressionSegment)
            || (singleSegment is MemberOfExpressionSegment) // "(New C).F(1)": the value of a member of an expression (issue #422 F50)
            || (singleSegment is RuntimeErrorExpressionSegment)
            || (singleSegment is MissingValueExpressionSegment)
            )
            {
                return true;
            }

            if (singleSegment is BracketedExpressionSegment)
            {
                // If this argument content is bracketed then it must be passed ByVal (a VBScript peculiarity) but if the brackets are present
                // for that purpose only then they needn't be included in the final output, so if there is a single term that has been wrapped
                // in brackets then unwrap the term (overwrite the argumentValue reference so that this change is reflected in the rendering
                // call further down).
                while ((singleSegment is BracketedExpressionSegment) && (((BracketedExpressionSegment)singleSegment).Segments.Count == 1))
                    singleSegment = ((BracketedExpressionSegment)singleSegment).Segments.First();
                argumentValue = new ParsingExpression(new[] { singleSegment });
                return true;
            }

            // If this is either a single CallExpressionSegment or a CallSetExpressionSegment then there are some conditions that will mean that
            // it should definitely be passed ByVal. If there are any nested member accessors (eg. "a.Name" or "a(0).Name") then pass ByVal. If
            // the first call segment is to a built-in function then pass ByVal
            bool isConfirmedToBeByVal;
            CallSetItemExpressionSegment? initialCallSetItemExpressionSegmentToCheckIfAny;
            CallExpressionSegment? callExpressionSegment = singleSegment as CallExpressionSegment;
            if (callExpressionSegment != null)
            {
                initialCallSetItemExpressionSegmentToCheckIfAny = callExpressionSegment;
                isConfirmedToBeByVal = false; // Note: This may be overridden below since we have a non-null initialCallSetItemExpressionSegmentToCheckIfAny
            }
            else
            {
                CallSetExpressionSegment? callSetExpressionSegment = singleSegment as CallSetExpressionSegment;
                if (callSetExpressionSegment != null)
                {
                    // The first call codeExpression segment must have at least one member access tokens (otherwise there would be no target) but
                    // if there are multiple (checked for further down) or if any of the subsequent segments have ANY accessors) then it's ByVal
                    // (a CallSetExpression would have segments without any member accessors if it was describing jagged array access - eg.
                    // "a(0)(1)" - or if the same source code was accessing default properties or members).
                    if (callSetExpressionSegment.CallExpressionSegments.Skip(1).Any(s => s.MemberAccessTokens.Count != 0))
                    {
                        isConfirmedToBeByVal = true;
                        initialCallSetItemExpressionSegmentToCheckIfAny = null; // No point doing any more checks so set this to null
                    }
                    else
                    {
                        initialCallSetItemExpressionSegmentToCheckIfAny = callSetExpressionSegment.CallExpressionSegments.First();
                        isConfirmedToBeByVal = false; // Note: This may be overridden below since we have a non-null initialCallSetItemExpressionSegmentToCheckIfAny
                    }
                }
                else
                {
                    initialCallSetItemExpressionSegmentToCheckIfAny = null;
                    isConfirmedToBeByVal = false;
                }
            }
            if (initialCallSetItemExpressionSegmentToCheckIfAny != null)
            {
                // If this is a call with multiple member accessors (indicating property access - eg. "a.Name") then it's passed ByVal. If it's
                // a built-in function then it's passed ByVal. If it's a known function within the current scope then it's passed ByVal.
                // - Check for multiple member accessor or built-in function access first, cos it's easy..
                // (a variable with the name of a built-in function hides it - Dim log : F log passes the variable ByRef, as VBScript - issue #197)
                IToken firstToken = initialCallSetItemExpressionSegmentToCheckIfAny.MemberAccessTokens.First();
                bool builtInFunctionHiddenByVariable = (firstToken is BuiltInFunctionToken builtInFunction)
                    && (scopeAccessInformation.TryToGetDeclaredReferenceDetails(builtInFunction, nameRewriter)?.ReferenceType == ReferenceTypeOptions.Variable);
                if ((initialCallSetItemExpressionSegmentToCheckIfAny.MemberAccessTokens.Count > 1)
                || ((firstToken is BuiltInFunctionToken) && !builtInFunctionHiddenByVariable))
                {
                    isConfirmedToBeByVal = true;
                }
                else
                {
                    // .. then check for a known function
                    DeclaredReferenceDetails? targetReferenceDetailsIfAvailable = scopeAccessInformation.TryToGetDeclaredReferenceDetails(
                        (AtomToken)initialCallSetItemExpressionSegmentToCheckIfAny.MemberAccessTokens.First(), // a NameToken, or a BuiltInFunctionToken that a variable hides
                        nameRewriter
                    );
                    if (targetReferenceDetailsIfAvailable == null)
                    {
                        // If this is an undeclared reference then it will be implicitly declared later as a variable and so will be eligible
                        // to be passed ByRef
                        isConfirmedToBeByVal = false;
                    }
                    else
                    {
                        if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Variable)
                        {
                            ///////////////
                            // lubo : test BookingUI_StayDetails all are ByVal
                            // * KnownVariablePassedAsArgumentToKnownFunctionIsPassedByRef
                            // * ByRefArgumentRequireByRefArgumentMappingWhenPassedIndirectlyToBuiltInFunction
                            //isConfirmedToBeByVal = true; Inspect function arguments if they are 'ByVal'
                            ////////////
                        }
                        else
                        {
                            isConfirmedToBeByVal = (
                                (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Constant) ||
                                (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Function) ||
                                (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property)
                            );
                        }
                    }
                }
            }
            return isConfirmedToBeByVal;
        }

        private TranslatedStatementContentDetailsWithContentType TranslateCallSetExpressionSegment(CallSetExpressionSegment callSetExpressionSegment, ScopeAccessInformation scopeAccessInformation)
        {
            if (callSetExpressionSegment == null)
            {
                throw new ArgumentNullException(nameof(callSetExpressionSegment));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            string content = "";
            NonNullImmutableList<NameToken> variablesAccessed = new NonNullImmutableList<NameToken>();
            int numberOfCallExpressions = callSetExpressionSegment.CallExpressionSegments.Count(); // This will always be at least two (see notes in CallSetExpressionSegment)
            for (int index = 0; index < numberOfCallExpressions; index++)
            {
                CallSetItemExpressionSegment callSetItemExpression = callSetExpressionSegment.CallExpressionSegments.ElementAt(index);
                TranslatedStatementContentDetailsWithContentType translatedContent;
                if (index == 0)
                {
                    // The first segment in a CallSetExpressionSegment will always have the data required to represent a CallExpressionSegment
                    // (the only difference in the types is that a CallSetItemExpressionSegment may have zero Member Access Tokens whereas the
                    // CallExpressionSegment must always have at least one - however, the first segment in a CallSetExpressionSegment will
                    // always have at least one as well)
                    translatedContent = TranslateCallExpressionSegment(
                        new CallExpressionSegment(callSetItemExpression.LineIndex,
                            callSetItemExpression.MemberAccessTokens,
                            callSetItemExpression.Arguments,
                            callSetItemExpression.ZeroArgumentBracketsPresence
                        ),
                        scopeAccessInformation
                    );
                }
                else
                {
                    translatedContent = TranslateCallExpressionSegment(
                        new DoNotRenameNameToken(content.ToUpperX(), ((IExpressionSegment)callSetExpressionSegment).AllTokens.First().LineIndex),
                        callSetItemExpression.MemberAccessTokens,
                        callSetItemExpression.Arguments,
                        callSetItemExpression.ZeroArgumentBracketsPresence,
                        scopeAccessInformation,
                        index,
                        targetIsKnownToBeBuiltInFunction: false,
                        isStatementCall: ReferenceEquals(callSetExpressionSegment, _statementCall) && (index == numberOfCallExpressions - 1) // "y(0)(1)" of an array in an array (issue #422 F22)
                    );
                }

                // Overwrite any previous string content since it effectively gets passed through as an accumulator
                content = translatedContent.TranslatedContent;
                variablesAccessed = variablesAccessed.AddRange(translatedContent.VariablesAccessed);
            }
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.CallText,
                content,
                ExpressionReturnTypeOptions.NotSpecified, // This could be anything so we have to report NotSpecified as the return type
                variablesAccessed
            );
        }

        /// <summary>
        /// New of a class that the script does not have is created by its name when the statement runs - the script has code of the run time that
        /// may define it (Execute / ExecuteGlobal), or this is code of the run time (issue #256); otherwise it stays an error of the translation
        /// </summary>
        internal bool ResolvesUnknownClassesAtRunTime { get; set; }

        private TranslatedStatementContentDetailsWithContentType TranslateNewInstanceExpressionSegment(
            NewInstanceExpressionSegment newInstanceExpressionSegment,
            ScopeLocationOptions scopeLocation,
            ScopeAccessInformation scopeAccessInformation)
        {
            if (newInstanceExpressionSegment == null)
            {
                throw new ArgumentNullException(nameof(newInstanceExpressionSegment));
            }

            if (!Enum.IsDefined(typeof(ScopeLocationOptions), scopeLocation))
            {
                throw new ArgumentOutOfRangeException(nameof(scopeLocation));
            }

            // Deal with the special case of "new RegExp" - this is a built-in class and not a class that will be translated (it is the
            // responsibility of the runtime support class to provide it)
            if (newInstanceExpressionSegment.ClassName.Content.Equals("RegExp", StringComparison.OrdinalIgnoreCase))
            {
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotNewRefExp,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.NEWREGEXP()",
                        _supportRefName.Name
                    ),
                    ExpressionReturnTypeOptions.Reference,
                    new NonNullImmutableList<NameToken>()
                );
            }

            if (ResolvesUnknownClassesAtRunTime
                && !scopeAccessInformation.Classes.Any(c => _nameRewriter.AreNamesEquivalent(c, newInstanceExpressionSegment.ClassName)))
            {
                // a class that the script does not have - code of the run time may define it (ExecuteGlobal "Class C .." - issue #256): the global
                // scope creates it by its name when the statement runs (506 Class not defined, as VBScript, if it does not exist)
                // (a procedure / method with code of the run time: the scope of its call - also a Class that Execute defined in this call)
                bool inScopeOfTheCall = (scopeAccessInformation.ScopeDefiningParent is AbstractFunctionBlock procedure) && BlockTranslators.FunctionBlockTranslator.HasCodeOfTheRunTime(procedure);
                return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotNewClassInstance,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.NEW({1}.CreateClassInstance({2}))",
                        _supportRefName.Name,
                        inScopeOfTheCall ? BlockTranslators.FunctionBlockTranslator.ProcedureScopeName : _outerRefName.Name,
                        newInstanceExpressionSegment.ClassName.Content.ToLiteral()
                    ),
                    ExpressionReturnTypeOptions.Reference,
                    new NonNullImmutableList<NameToken>()
                );
            }

            // Send the new instance to the NEW method so that it can be tracked and forcibly disposed of after ther request
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DotNewClassInstance,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.NEW(new {1}({0}, {2}, {3}))",
                    _supportRefName.Name,
                    _nameRewriter.GetClassTypeName(newInstanceExpressionSegment.ClassName),
                    _envRefName.Name,
                    _outerRefName.Name
                ),
                ExpressionReturnTypeOptions.Reference,
                new NonNullImmutableList<NameToken>()
            );
        }

        /// <summary>
        /// The name of a class as a value is error 500 (Variable is undefined) when the line runs, a call statement of it ("N", "N 1") 13 (Type
        /// mismatch), with the name as the class declares it, as VBScript - it was a translation error (issue #422 F24)
        /// </summary>
        private TranslatedStatementContentDetailsWithContentType TranslateClassNameAsValue(AtomToken target, ScopeAccessInformation scopeAccessInformation, bool isTypeMismatch)
        {
            string name = scopeAccessInformation.Classes.FirstOrDefault(c => string.Equals(c.Content, target.Content, StringComparison.OrdinalIgnoreCase))?.Content ?? target.Content;
            string exception = isTypeMismatch
                ? $"{typeof(TypeMismatchException).FullName}({("'" + name + "'").ToLiteral()})"
                : $"{typeof(VariableIsUndefinedException).FullName}({name.ToLiteral()}, {target.LineIndex})";
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DorRaiseError,
                $"{_supportRefName.Name}.RAISEERROR(new {exception})",
                ExpressionReturnTypeOptions.Reference,
                new NonNullImmutableList<NameToken>()
            );
        }

        private TranslatedStatementContentDetailsWithContentType TranslateRuntimeErrorExpressionSegment(RuntimeErrorExpressionSegment runtimeErrorExpressionSegment)
        {
            if (runtimeErrorExpressionSegment == null)
            {
                throw new ArgumentNullException(nameof(runtimeErrorExpressionSegment));
            }

            // This codeExpression segment is generated when there is VBScript that is known to cause a runtime error - an exception needs to be thrown when
            // the translated code is run, but not at compile time (since runtime errors can be trapped with ON ERROR RESUME NEXT, but not if they cause
            // the translation process to blow up!)
            // - eg. "WScript.Echo 1()" will result in a type mismatch since the numeric constant can not be called like a function
            // Note: Translated programs will include a "using" for the namespace containing the VBScript-specific exceptions, which are what are most
            // commonly expected here. If the required exception is within the same namespace as SpecificVBScriptException then it need only be specified
            // by name, otherwise its "FullName" will be required (which includes its namespace).
            return new TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind.DorRaiseError,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.RAISEERROR(new {1}({2}))",
                    _supportRefName.Name,
                    (runtimeErrorExpressionSegment.ExceptionType.Namespace == typeof(SpecificVBScriptException).Namespace)
                        ? runtimeErrorExpressionSegment.ExceptionType.Name
                        : runtimeErrorExpressionSegment.ExceptionType.FullName,
                    runtimeErrorExpressionSegment.Message.ToLiteral()
                ),
                ExpressionReturnTypeOptions.Reference,
                new NonNullImmutableList<NameToken>()
            );
        }

        /// <summary>
        /// The call segment that is the statement itself ("S 1", "S(1)", "Call S(1)") while it is translated
        /// </summary>
        private IExpressionSegment? _statementCall;

        /// <summary>
        /// A call of a Sub of the script by its name (not a method of a class, not a variable that hides it) that is not the statement itself
        /// </summary>
        private bool IsSubUsedAsValue(CallExpressionSegment segment, ScopeAccessInformation scopeAccessInformation)
        {
            if (ReferenceEquals(segment, _statementCall) || (segment.MemberAccessTokens.Count != 1))
                return false;
            if (!(segment.MemberAccessTokens.First() is AtomToken target))
                return false;
            if (!(scopeAccessInformation.TryToGetDeclaredReferenceDetails(target, _nameRewriter) is DeclaredReferenceDetails declared) || (declared.ReferenceType != ReferenceTypeOptions.Function))
                return false;
            return scopeAccessInformation.Functions.Any(f => f.IsSub && (f.ScopeLocation == ScopeLocationOptions.OutermostScope) && string.Equals(f.Content, target.Content, StringComparison.OrdinalIgnoreCase))
                && !scopeAccessInformation.Functions.Any(f => !f.IsSub && string.Equals(f.Content, target.Content, StringComparison.OrdinalIgnoreCase));
        }

        private static string GetSupportFunctionName(OperatorToken operatorToken)
        {
            if (operatorToken == null)
            {
                throw new ArgumentNullException(nameof(operatorToken));
            }

#pragma warning disable CA1304 // Specify CultureInfo
            switch (operatorToken.Content.ToUpper(CultureInfo.InvariantCulture))
            {
                // Arithmetic operators
                case "^": return "POW";
                case "/": return "DIV";
                case "*": return "MULT";
                case "\\": return "INTDIV";
                case "MOD": return "MOD";
                case "+": return "ADD";
                case "-": return "SUBT";

                // String concatenation
                case "&": return "CONCAT";

                // Logical operators
                case "NOT": return "NOT";
                case "AND": return nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND);
                case "OR": return "OR";
                case "XOR": return "XOR";

                // Comparison operators
                case "=": return "EQ";
                case "<>": return "NOTEQ";
                case "<": return "LT";
                case ">": return "GT";
                case "<=": return "LTE";
                case ">=": return "GTE";
                case "IS": return "IS";
                case "EQV": return "EQV";
                case "IMP": return "IMP";

                // Error
                default:
                    throw NotSupportedExceptionFactory.Create("Unsupported OperatorToken content: " + operatorToken.Content, operatorToken.LineIndex, operatorToken.Content);
            }
#pragma warning restore CA1304 // Specify CultureInfo
        }

        private string ApplyReturnTypeGuarantee(string translatedContent, ExpressionReturnTypeOptions contentType, ExpressionReturnTypeOptions requiredReturnType, int lineIndex)
        {
            if (string.IsNullOrWhiteSpace(translatedContent))
            {
                throw new ArgumentException("Null/blank translatedContent specified");
            }

            if (lineIndex < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");
            }

            switch (requiredReturnType)
            {
                case ExpressionReturnTypeOptions.Boolean:
                    return string.Format(CultureInfo.InvariantCulture,
                        "{0}.IF({1})",
                        _supportRefName.Name,
                        translatedContent
                    );

                case ExpressionReturnTypeOptions.NotSpecified:
                case ExpressionReturnTypeOptions.None:
                    return translatedContent;

                case ExpressionReturnTypeOptions.Reference:
                    // If we know that this returns a value type then we can tell at this point that it's not going to work. If it returns a Reference
                    // type then we're golden. If contentType is NotSpecified then we need to pass it through the OBJ method so that a runtime exception
                    // is raised if the codeExpression is NOT a reference type, in order to be consistent with VBScript's behaviour. (Previously, this would
                    // throw an exception at "translation time" - the runtime of the translator, as opposed to the runtime of the generated C# - that
                    // would indicate that the content was invalid for a Reference result if contentType was Boolean or Value, but this is inconsistent
                    // with VBScript, which would throw an exception at runtime - equivalent to the generated C#'s runtime. Now a log warning is
                    // recorded, which is hopefully a reasonable compromise).
                    if (contentType == ExpressionReturnTypeOptions.Reference)
                    {
                        return translatedContent;
                    }

                    if ((contentType == ExpressionReturnTypeOptions.Boolean)
                        || (contentType == ExpressionReturnTypeOptions.None)
                        || (contentType == ExpressionReturnTypeOptions.Value))
                    {
                        _logger.Warning("Request for an object reference at line " + (lineIndex + 1) + " but data type is " + contentType);
                    }

                    return string.Format(CultureInfo.InvariantCulture,
                        "{0}.OBJ({1})",
                        _supportRefName.Name,
                        translatedContent
                    );

                case ExpressionReturnTypeOptions.Value:
                    if ((contentType == ExpressionReturnTypeOptions.Boolean) || contentType == ExpressionReturnTypeOptions.Value)
                    {
                        return translatedContent;
                    }

                    return string.Format(CultureInfo.InvariantCulture,
                        "{0}.VAL({1})",
                        _supportRefName.Name,
                        translatedContent
                    );

                default:
                    throw NotSupportedExceptionFactory.Create("Unsupported requiredReturnType value: " + requiredReturnType);
            }
        }

        private TranslatedStatementContentDetails? TryToGetShortCutStatementResponse(
            ParsingExpression parsingExpression,
            ScopeAccessInformation scopeAccessInformation,
            ExpressionReturnTypeOptions returnRequirements)
        {
            if (parsingExpression == null)
            {
                throw new ArgumentNullException(nameof(parsingExpression));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            if (!Enum.IsDefined(typeof(ExpressionReturnTypeOptions), returnRequirements))
            {
                throw new ArgumentOutOfRangeException(nameof(returnRequirements));
            }

            // There are some special rules for Statements (expressions where the return type is None); if "o" is an object reference, then a statement "o" will have value-
            // type logic applied to it, so it will require a parameter-less default function or property otherwise an "Object doesn't support this property or method"
            // error will be raised. However, if "o" is a function which returns an object reference, the value-type logic will not be applied to it. If "o" has a property
            // "Child" which is an object reference, then "o.Child" will also not have value-type access logic applied to it. If "o" is an array, then a statement "o(0)"
            // will result in a "Type mismatch" error; "o(0).Name" would not, however (assuming that the first element of the "o" array was an object with a property
            // called "Name").
            // TODO: The logic applied here does not cover all error cases; if the single NameToken is a value (eg. 1 or "one") then an "Expected Statement" error is
            // raised. If the NameToken is a non-object value (eg. i where i is null or 1 or "one") then a "Type mistmatch" error is raised. If the NameToken is an
            // object reference without a default member then an "Object doesn't support this property or method" error is raised unless the object reference is to
            // Nothing, in which case a "Type mismatch error" is raised. If the NamToken is an object reference WITH a default member then no error occurs (the
            // default member is accessed / executed).

            // The specific case that we want to address with this "shortcut" avenue is where we have a statement (so return type is None) with a single call parsingExpression
            // segment with a single NameToken, which does not indicate a function or property. If these conditions are met then we can avoid all of the rest of the
            // translation process. Note: We can't do this if return type is anything other than None since in C# it's not valid to have a statement that is only an
            // instance of a class (if it's wrapped in a call to OBJ or VAL then it's ok since it's a method call, but that would be handled by the standard
            // translation process).
            if (returnRequirements != ExpressionReturnTypeOptions.None)
            {
                return null;
            }

            if (parsingExpression.Segments.Take(2).Count() > 1)
            {
                return null;
            }

            CallExpressionSegment? onlyExpressionSegmentAsCallExpression = parsingExpression.Segments.Single() as CallExpressionSegment;
            if (onlyExpressionSegmentAsCallExpression == null)
            {
                return null;
            }

            // If there are multiple member accessor tokens, arguments or if there were brackets following the single member accessor then this logic doesn't apply
            if ((onlyExpressionSegmentAsCallExpression.MemberAccessTokens.Take(2).Count() > 1)
            || onlyExpressionSegmentAsCallExpression.Arguments.Count != 0
            || onlyExpressionSegmentAsCallExpression.ZeroArgumentBracketsPresence == CallExpressionSegment.ArgumentBracketPresenceOptions.Present)
            {
                return null;
            }

            NameToken? onlyMemberAccessTokenAsName = onlyExpressionSegmentAsCallExpression.MemberAccessTokens.Single() as NameToken;
            if (onlyMemberAccessTokenAsName == null)
            {
                return null;
            }

            // If this is a function of property then we can't consider it for this shortcut
            string rewrittenName = _nameRewriter.GetMemberAccessTokenName(onlyMemberAccessTokenAsName);
            DeclaredReferenceDetails? targetReferenceDetailsIfAvailable = scopeAccessInformation.TryToGetDeclaredReferenceDetails(onlyMemberAccessTokenAsName, _nameRewriter);
            if ((targetReferenceDetailsIfAvailable == null) && (scopeAccessInformation.ScopeDefiningParent.Scope == ScopeLocationOptions.WithinFunctionOrPropertyOrWith))
            {
                // an undeclared name in a procedure is a local variable of it (declared at its top, as GetNameOfTargetContainerIfAnyRequired does) - it
                // was "_env.name", which does not exist, so the program did not compile (Sub T / se / End Sub - issue #422); calling it is Type mismatch
            }
            else if ((targetReferenceDetailsIfAvailable == null) || (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.ExternalDependency))
            {
                rewrittenName = _envRefName.Name + "." + rewrittenName;
            }
            else// if (targetReferenceDetailsIfAvailable != null)
            {
                if ((targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Function)
                || (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property)
                || (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Class)) // "N" of a class N: Type mismatch (issue #422 F24)
                {
                    return null;
                }

                if (targetReferenceDetailsIfAvailable.ScopeLocation == ScopeLocationOptions.OutermostScope)
                {
                    rewrittenName = _outerRefName.Name + "." + rewrittenName;
                }
            }

            // In fact, if we know there's only a single non-locally-scoped-function-or-property NameToken that needs to return a value type, we can just
            // return now. We can't do this if the return type is NotSpecified since in C# it's not valid to have a statement that is only an instance
            // of a class (but if it's wrapped in a call to OBJ or VAL then it's ok). This logic can only be applied to non-value-returning Statements,
            // Expressions that return values could exist as just "o" since that WOULD be valid C#.
            // VBScript calls it (issue #328): CALLSTATEMENT runs the parameter-less default member of an object (also a GetRef procedure) and reports
            // what VBScript reports for the others (Type mismatch, Object doesn't support this property or method)
            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.DotVal,
                string.Format(CultureInfo.InvariantCulture,
                    "{0}.{1}({2})",
                    _supportRefName.Name,
                    nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.CALLSTATEMENT),
                    rewrittenName
                ),
                new NonNullImmutableList<NameToken>(new[] { onlyMemberAccessTokenAsName })
            );
        }

        /// <summary>
        /// It's very common in VBScript code to get runs of string concatenations, so rather then making the translated code longer than it needs to be, by limiting
        /// the number of arguments takens by the CONCAT method to two (like the other operators - except for NOT, which takes only one argument), the CONCAT method
        /// may also take more than two arguments if it would make no difference to the enforcing of operator precedence. This methods tries to identify cases where
        /// that might be applicable and performs a "special mode translation".
        /// </summary>
        private TranslatedStatementContentDetails? TryToGetConcatFlattenedSpecialCaseResponse(
            ParsingExpression parsingExpression,
            ScopeAccessInformation scopeAccessInformation,
            ExpressionReturnTypeOptions returnRequirements)
        {
            if (parsingExpression == null)
            {
                throw new ArgumentNullException(nameof(parsingExpression));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            if (!Enum.IsDefined(typeof(ExpressionReturnTypeOptions), returnRequirements))
            {
                throw new ArgumentOutOfRangeException(nameof(returnRequirements));
            }

            // If there are three or less parsingExpression segments after any possible concat-flattening then this is not a special case, it can be handled
            // by the common flow for one, two or three segments
            IExpressionSegment[] expressionSegmentsArray = ConcatFlattener.Flatten(parsingExpression).Segments.ToArray();
            if (expressionSegmentsArray.Length <= 3)
            {
                return null;
            }

            // The even segments must be values and the odd segments must all be concat operators
            IExpressionSegment[] evenSegments = expressionSegmentsArray.Where((segment, index) => (index % 2) == 0).ToArray();
            if (evenSegments.Any(s => s is OperationExpressionSegment))
            {
                return null;
            }

            IExpressionSegment[] oddSegments = expressionSegmentsArray.Where((segment, index) => (index % 2) == 1).ToArray();
            if (!oddSegments.All(s => s is OperationExpressionSegment) || oddSegments.OfType<OperationExpressionSegment>().Any(s => s.Token.Content != "&"))
            {
                return null;
            }

            TranslatedStatementContentDetailsWithContentType[] translatedNonOperatorSegments = evenSegments.Select(segment => TranslateNonOperatorSegment(segment, scopeAccessInformation)).ToArray();
            string fnName3 = GetSupportFunctionName(((OperationExpressionSegment)oddSegments.First()).Token);
            string translateContentAND3;
            if (fnName3 == nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND))
            {
                translateContentAND3 = BuildContentAND(3, null, null, null, translatedNonOperatorSegments);
            }
            else
            {
                translateContentAND3 = string.Format(CultureInfo.InvariantCulture,
                        "{0}.{1}({2})",
                        _supportRefName.Name,
                        fnName3,
                        string.Join(", ", translatedNonOperatorSegments.Select(c => c.TranslatedContent))
                    );
            }
            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.ReturnType,
                ApplyReturnTypeGuarantee(
                    translateContentAND3,
                    ExpressionReturnTypeOptions.Value, // All VBScript operators return numeric (or boolean, which are also numeric in VBScript) values
                    returnRequirements,
                    expressionSegmentsArray[0].AllTokens.First().LineIndex
                ),
                translatedNonOperatorSegments.SelectMany(c => c.VariablesAccessed).ToArray()
            );
        }

        private string BuildContentAND(int useCaseNo, TranslatedStatementContentDetailsWithContentType? result1,
                        TranslatedStatementContentDetailsWithContentType? resultLeft, TranslatedStatementContentDetailsWithContentType? resultRight, TranslatedStatementContentDetailsWithContentType[]? translatedNonOperatorSegments)
        {
            string translatedContent = useCaseNo switch
            {
                1 => throw NotSupportedExceptionFactory.Create($"And with a single operand (use case {useCaseNo}) is not supported", vbsSource: result1!.TranslatedContent),
                10 => $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND)}({result1!.TranslatedContent})",

                // VBScript's And never short-circuits (both operands are always evaluated, so errors and side effects in the right operand are not
                // skipped) and it is a bitwise operation (6 And 3 = 2), so it must not be translated into C#'s "&&" (see issue #40)
                2 => $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND)}({resultLeft!.TranslatedContent}, {resultRight!.TranslatedContent})",

                3 => throw NotSupportedExceptionFactory.Create($"And with multiple operands (use case {useCaseNo}) is not supported", vbsSource: string.Join(", ", translatedNonOperatorSegments!.Select(c => c.TranslatedContent))),
                30 => $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.AND)}({(string.Join(", ", translatedNonOperatorSegments!.Select(c => c.TranslatedContent)))})",

                _ => throw NotSupportedExceptionFactory.Create($"Unknown And use case {useCaseNo}", vbsSource: result1?.TranslatedContent)
            };

            return translatedContent;
        }

        private sealed class TranslatedStatementContentDetailsWithContentType : TranslatedStatementContentDetails
        {
            public TranslatedStatementContentDetailsWithContentType(TranslatedStatementContentDetailsKind kind,
                string content,
                ExpressionReturnTypeOptions contentType,
                IReadOnlyCollection<NameToken> variablesAccessed) : base(kind, content, variablesAccessed)
            {
                if (!Enum.IsDefined(typeof(ExpressionReturnTypeOptions), contentType))
                {
                    throw new ArgumentOutOfRangeException(nameof(contentType));
                }

                ContentType = contentType;
            }

            /// <summary>
            /// This will never be null
            /// </summary>
            public ExpressionReturnTypeOptions ContentType { get; private set; }
        }

        [DebuggerDisplay("{SupportFunctionName}")]
        private sealed class BuiltInFunctionDetails
        {
            public BuiltInFunctionDetails(IToken token, string supportFunctionName, int? desiredNumberOfArgumentsMatchedAgainst, Type? returnTypeIfKnown, ExpressionReturnTypeOptions? returnExpressionReturnTypeOptionsIfKnown)
            {
                if (string.IsNullOrWhiteSpace(supportFunctionName))
                {
                    throw new ArgumentException("Null/blank name specified");
                }

                if (((desiredNumberOfArgumentsMatchedAgainst == null) && (returnTypeIfKnown != null))
                    || ((desiredNumberOfArgumentsMatchedAgainst != null) && (returnTypeIfKnown == null)))
                {
                    throw new ArgumentException("If one of desiredNumberOfArgumentsMatchedAgainst and returnTypeIfKnown is null then they both must be and vice versa");
                }

                Token = token ?? throw new ArgumentNullException(nameof(token));
                SupportFunctionName = supportFunctionName;
                DesiredNumberOfArgumentsMatchedAgainst = desiredNumberOfArgumentsMatchedAgainst;
                ReturnTypeIfKnown = returnTypeIfKnown;
                ReturnExpressionReturnTypeOptionsIfKnown = returnExpressionReturnTypeOptionsIfKnown;
            }

            /// <summary>
            /// This will never be null
            /// </summary>
            public IToken Token { get; private set; }

            /// <summary>
            /// This will never be null or blank
            /// </summary>
            public string SupportFunctionName { get; private set; }

            /// <summary>
            /// If details of this function were requested with a desired number of parameters to match, then this will be that number if it was possible
            /// to location a support function with the requested name and that number of parameters so long as every parameter was "in only" (not "out"
            /// and not "ref") and of type object. If a function with the requested name was available but not with the desired number of parameters,
            /// this will be null.
            /// </summary>
            public int? DesiredNumberOfArgumentsMatchedAgainst { get; private set; }

            /// <summary>
            /// This will be null if DesiredNumberOfArgumentsMatchedAgainst is null and non-null if not since it relies upon the same criteria when trying
            /// to identify a target support function.
            /// </summary>
            public Type? ReturnTypeIfKnown { get; }

            public ExpressionReturnTypeOptions? ReturnExpressionReturnTypeOptionsIfKnown { get; }
        }
    }
}
