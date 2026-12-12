using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport.Exceptions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using Skrypton.RuntimeSupport;

namespace Skrypton.StageTwoParser.ExpressionParsing
{
    public static class ExpressionGenerator
    {
        /// <summary>
        /// This will arrange a token set into an codeExpression tree where no codeExpression will have more than one operator, where multiple operators are
        /// present the terms will be bracketed up to apply the max-one-operator restriction and to enforce VBScript operator precedence. This will
        /// never return null nor a set containing any nulls, it will raise an exception for a null token set or a set containing any nulls.
        /// </summary>
        public static ParsingExpression[] GenerateExpressions(int minCount, int maxCount, IReadOnlyCollection<IToken> tokens, WithStatementInformation? directedWithReferenceIfAny, Action<string> warningLogger)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (warningLogger == null)
                throw new ArgumentNullException(nameof(warningLogger));

            ParsingExpression[] resultExpressions = GenerateCore(new TokenNavigator(tokens), 0, directedWithReferenceIfAny, warningLogger, []);
            if (resultExpressions.Length < minCount)
                throw new ArgumentException($"Expected min {minCount} codeExpression(s) to be generated but only {resultExpressions.Length} were");
            if (resultExpressions.Length > maxCount)
                throw new ArgumentException($"Expected max {maxCount} codeExpression(s) to be generated but {resultExpressions.Length} were");
            return resultExpressions;
        }

        /// <summary>
        /// This will never return null nor a set containing any nulls
        /// </summary>
        private static ParsingExpression[] GenerateCore(TokenNavigator tokenNavigator, int depth, WithStatementInformation? directedWithReferenceIfAny, Action<string> warningLogger, List<IToken> directedWithAccessors)
        {
            if (tokenNavigator == null)
                throw new ArgumentNullException(nameof(tokenNavigator));
            if (depth < 0)
                throw new ArgumentOutOfRangeException(nameof(depth), "must be zero or greater");
            if (warningLogger == null)
                throw new ArgumentNullException(nameof(warningLogger));

            List<ParsingExpression> expressions = new List<ParsingExpression>();
            List<IExpressionSegment> expressionSegments = new List<IExpressionSegment>();
            List<IToken> accessorBuffer = new List<IToken>();
            while (true)
            {
                IToken? token = tokenNavigator.Value;
                if (token == null)
                {
                    if (depth > 0) // "x = (1": Expected ')' after the last token, as VBScript - it was a message of Skrypton (issue #422 T3)
                        throw Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ErrorAt(Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedCloseBrace, null, tokenNavigator.Last);
                    break;
                }

                if (token is CloseBrace)
                {
                    if (depth == 0)
                        throw new ArgumentException("Unexpected CloseBrace - invalid content");
                    tokenNavigator.MoveNext(); // Move on since this token has been processed
                    if (expressionSegments.Count == 1)
                    {
                        CallExpressionSegment? callExpressionSegment = expressionSegments[0] as CallExpressionSegment;
                        if ((callExpressionSegment != null) && (callExpressionSegment.MemberAccessTokens.Count == 1) && callExpressionSegment.Arguments.Count == 0)
                        {
                            // VBScript gives special meaning to a reference wrapped in brackets when passing it to a function (or property); if
                            // the argument would otherwise be passed ByRef, it will be passed ByVal. If this close bracket terminates a section
                            // containing only a single CallExpressionSegment without property accesses or arguments, then the brackets have
                            // significance and the content must be represented by a BracketedExpressionSegment. (If it's a variable access with
                            // function / property accesses - meaning there would be multiple MemberAccessTokens - or if there are arguments -
                            // meaning that it's a function or property call - then the value would not be elligible for being passed ByRef anyway,
                            // so the extra brackets need not be maintained). There is chance that ths single token represents a non-argument call
                            // to a function, but we don't have enough information at this point to know that, so we have to presume the worst and
                            // keep the brackets here.
                            expressionSegments[0] = new BracketedExpressionSegment(new[] { callExpressionSegment });
                        }
                    }
                    break;
                }
                else if (token is OpenBrace)
                {
                    tokenNavigator.MoveNext(); // Move on since this token has been processed

                    // Get the content from inside the brackets (using a TokenNavigator here that is passed again into the Generate
                    // method means that when the below call returns, the tokenNavigator here will have been moved along to after
                    // the bracketed content that is about to be processed)
                    //List<IToken> xxx = directedWithAccessors.ToArray().Concat(accessorBuffer).ToList();
                    ParsingExpression[] bracketedExpressions = GenerateCore(tokenNavigator, depth + 1, directedWithReferenceIfAny, warningLogger, []);

                    // If the accessorBuffer isn't empty then the bracketed content should be arguments, if not then it's just a bracketed codeExpression
                    if (accessorBuffer.Count != 0)
                    {
                        List<IToken> ttt;
                        if (directedWithReferenceIfAny != null)// && bracketedExpressions.Length != 0)// && expressionSegments.Count != 0 && (expressionSegments.Last() is CallSetItemExpressionSegment))
                        {

                            //if (accessorBuffer.FirstOrDefault() is DoNotRenameNameToken accessor0With && string.Equals(accessor0With.ContentUpperX().UpperText, "WITH", StringComparison.Ordinal))
                            //{
                            //    ttt = accessorBuffer;// the 'WITH' is already at the begging.
                            //}
                            //else
                            {
                                if (directedWithAccessors.Count > 0) // WITH.Member?
                                {
                                    ttt = new IToken[] { directedWithReferenceIfAny.WithTokenRef }.Concat(accessorBuffer).ToList();
                                }
                                else
                                {
                                    ttt = accessorBuffer;
                                }
                            }
                        }
                        else
                        {
                            ttt = accessorBuffer;
                        }

                        expressionSegments.Add(
                            GetCallOrNewOrValueExpressionSegment(
                                ttt,
                                bracketedExpressions,
                                directedWithReferenceIfAny,
                                argumentsAreBracketed: true,
                                willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                                warningLogger: warningLogger
                            )
                        );
                        accessorBuffer.Clear();
                    }
                    else if (bracketedExpressions.Length != 0)
                    {
                        if (expressionSegments.Count != 0 && (expressionSegments.Last() is CallSetItemExpressionSegment))
                        {
                            // If the previous codeExpression segment was a CallExpressionSegment or CallSetItemExpressionSegment (the first
                            // is derived from the second so only a single type check is required) then this bracketed content should
                            // be considered a continuation of the call (these segments will later be grouped into a single
                            // CallSetExpression)
                            expressionSegments.Add(
                                new CallSetItemExpressionSegment(token.LineIndex,
                                    [],
                                    bracketedExpressions,
                                    null // ArgumentBracketPresenceOptions
                                )
                            );
                        }
                        else
                        {
                            if (bracketedExpressions.Length > 1)
                            {
                                // test: CT74_ClientComputer_Dialog_2_ButtonShowWebsite_Click
                                if (directedWithReferenceIfAny != null)// && directedWithReferenceIfAny.TokenWith is DoNotRenameNameToken donotrename && donotrename.ContentUpperX().UpperText == "WITH")
                                {
                                    //expressionSegments.Add(
                                    //    GetCallOrNewOrValueExpressionSegment(
                                    //        directedWithAccessors,//[directedWithReferenceIfAny.WithTokenRef],//accessorBuffer is empty => get memberAccessTokens for from the 'with',
                                    //        bracketedExpressions,
                                    //        directedWithReferenceIfAny,
                                    //        argumentsAreBracketed: true,
                                    //        willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                                    //        warningLogger: warningLogger
                                    //    )
                                    //);
                                    expressions.AddRange(bracketedExpressions);
                                }
                                else
                                {
                                    string additionalErrorText = $" Token '{token.GetType().Name}', line:{token.LineIndex}:{token.Content}. Expressions:";
                                    foreach (ParsingExpression bracketedExpression in bracketedExpressions)
                                    {
                                        additionalErrorText += ", " + bracketedExpression.RenderedContent;
                                    }

                                    throw new ArgumentException("If bracketed content is not for an argument list then it's invalid for there to be multiple expressions within it." + additionalErrorText);
                                }
                            }
                            else
                            {
                                expressionSegments.Add(
                                    WrapExpressionSegments(bracketedExpressions.Single().Segments, unwrapSingleBracketedTerm: false)
                                );
                            }
                        }
                    }
                }
                else if (token is ArgumentSeparatorToken argumentSeparator)
                {
                    if (depth == 0)
                    {
                        // test:XSelectCaseMultiple2
                        throw new ArgumentException($"Encountered ArgumentSeparatorToken in top-level content - invalid. Line:{token.LineIndex}:{token.Content}");
                    }

                    if (accessorBuffer.Count != 0)
                    {
                        expressionSegments.Add(
                            GetCallOrNewOrValueExpressionSegment(
                                accessorBuffer,
                                [],
                                directedWithReferenceIfAny,
                                argumentsAreBracketed: false,
                                willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                                warningLogger: warningLogger
                            )
                        );
                        accessorBuffer.Clear();
                    }
                    if (expressionSegments.Count == 0)
                    {
                        if (expressions.Count > 0)
                        {
                            // VBScript: oShell.Run "test.txt" , , False
                            // "Missing value for optional parameter"
                            // C# cannot use “empty commas”, but it can pass Type.Missing or default for optional COM parameters.
                            // null → Missing.Value
                            // test:XCallDefaultParamVal2
                            expressionSegments.Add(new MissingValueExpressionSegment(argumentSeparator));
                        }
                        else
                        {
                            // VBScript: Set Outlook = GetObject(, "Outlook.Application")
                            // "Missing value for optional parameter"
                            // C# cannot use “empty commas”, but it can pass Type.Missing or default for optional COM parameters.
                            // null → Missing.Value
                            // test:XCallDefaultParamVal1

                            //throw new ArgumentException($"Unexpected ArgumentSeparatorToken - invalid content. Line:{token.LineIndex}:{token.Content}");
                            expressionSegments.Add(new MissingValueExpressionSegment(argumentSeparator));
                        }
                    }

                    expressions.Add(GetExpression(expressionSegments));
                    expressionSegments.Clear();
                    tokenNavigator.MoveNext(); // Move on since this token has been processed
                }
                else if (token is OperatorToken operatorToken)
                {
                    if (accessorBuffer.Count != 0)
                    {
                        expressionSegments.Add(
                            GetCallOrNewOrValueExpressionSegment(
                                accessorBuffer,
                                [],
                                directedWithReferenceIfAny,
                                argumentsAreBracketed: false, // zero-argument content not bracketed
                                willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                                warningLogger: warningLogger
                            )
                        );
                        accessorBuffer.Clear();
                    }
                    expressionSegments.Add(
                        new OperationExpressionSegment(operatorToken)
                    );
                    tokenNavigator.MoveNext();
                }
                else
                {
                    IToken? lastTokenIfAny = accessorBuffer.LastOrDefault();
                    if (directedWithReferenceIfAny != null && accessorBuffer.Count > 0 && lastTokenIfAny != null && token is MemberAccessorOrDecimalPointToken mad && mad.HasLeadingWhiteSpace && lastTokenIfAny is not DoNotRenameNameToken && lastTokenIfAny is NameToken nt)
                    {
                        // start a method call access : PropertyGet or CALL. VBScript: WITH obj \r .Append .MethodA(...)

                        tokenNavigator.MoveNext(); // Move on since this token has been processed
                        ParsingExpression[] memberAccessExpressions = GenerateCore(tokenNavigator, 0, directedWithReferenceIfAny, warningLogger, [directedWithReferenceIfAny.WithTokenRef]);
                        ParsingExpression callExpr = memberAccessExpressions.Single();
                        //                        var expressionSegment0 = (//expressionSegments.Add(
                        //                            GetCallOrNewOrValueExpressionSegment(
                        //                                [directedWithReferenceIfAny.WithTokenRef], // empty
                        //                                bracketedExpressions,
                        //                                directedWithReferenceIfAny,
                        //                                argumentsAreBracketed: false,
                        //                                willBeFirstSegmentInCallExpression: true, //WillBeFirstSegmentInCallExpression(expressionSegments),
                        //                                warningLogger: warningLogger
                        //                            )
                        //                        );
                        //                        CallExpressionSegment? callExpressionSegment = memberAccessExpressions as CallExpressionSegment;
                        //if (accessorBuffer.Count > 0)
                        {
                            expressionSegments.Add(
                                GetCallOrNewOrValueExpressionSegment(
                                    accessorBuffer,
                                    [callExpr],
                                    directedWithReferenceIfAny,
                                    argumentsAreBracketed: false, // zero-argument content not bracketed
                                    willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                                    warningLogger: warningLogger
                                )
                            );
                            accessorBuffer.Clear();
                        }

                        //expressionSegments.Add()

                        //expressions.AddRange(memberAccessExpressions);
                        /*
Part1: 'Open'
                        tokenNavigator.MoveNext(); // Move on since this token has been processed

                            // Get the content from inside the brackets (using a TokenNavigator here that is passed again into the Generate
                            // method means that when the below call returns, the tokenNavigator here will have been moved along to after
                            // the bracketed content that is about to be processed)
                    ParsingExpression[] bracketedExpressions = Generate(tokenNavigatorX, 0, directedWithReferenceIfAny, warningLogger);

                        expressionSegments.Add(
                               GetCallOrNewOrValueExpressionSegment(
                                   accessorBuffer,
                                   bracketedExpressions,
                                   directedWithReferenceIfAny,
                                   argumentsAreBracketed: true,
                                   willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                                   warningLogger: warningLogger
                               )
                           );
                           accessorBuffer.Clear();
Part2: 'Close'

                           //if (expressionSegments.Count == 1)
                           {
                               CallExpressionSegment? callExpressionSegment = expressionSegments[0] as CallExpressionSegment;
                               if ((callExpressionSegment != null) && (callExpressionSegment.MemberAccessTokens.Count == 1) && callExpressionSegment.Arguments.Count == 0)
                               {
                                   // VBScript gives special meaning to a reference wrapped in brackets when passing it to a function (or property); if
                                   // the argument would otherwise be passed ByRef, it will be passed ByVal. If this close bracket terminates a section
                                   // containing only a single CallExpressionSegment without property accesses or arguments, then the brackets have
                                   // significance and the content must be represented by a BracketedExpressionSegment. (If it's a variable access with
                                   // function / property accesses - meaning there would be multiple MemberAccessTokens - or if there are arguments -
                                   // meaning that it's a function or property call - then the value would not be elligible for being passed ByRef anyway,
                                   // so the extra brackets need not be maintained). There is chance that ths single token represents a non-argument call
                                   // to a function, but we don't have enough information at this point to know that, so we have to presume the worst and
                                   // keep the brackets here.
                                   expressionSegments[0] = new BracketedExpressionSegment(new[] { callExpressionSegment });
                               }
                           }

                        //at the end: return expressions.Add(GetExpression(expressionSegments));
                         */
                    }
                    else
                    {
                        accessorBuffer.Add(token);
                        tokenNavigator.MoveNext();
                    }
                }
            } // while

            if (accessorBuffer.Count != 0)
            {
                expressionSegments.Add(
                    GetCallOrNewOrValueExpressionSegment(
                        accessorBuffer,
                        [],
                        directedWithReferenceIfAny,
                        argumentsAreBracketed: false, // zero-argument content not bracketed
                        willBeFirstSegmentInCallExpression: WillBeFirstSegmentInCallExpression(expressionSegments),
                        warningLogger: warningLogger
                    )
                );
                accessorBuffer.Clear();
            }
            if (expressionSegments.Count != 0)
            {
                expressions.Add(GetExpression(expressionSegments));
                expressionSegments.Clear();
            }
            return expressions.ToArray();
        }

        private static bool WillBeFirstSegmentInCallExpression(IEnumerable<IExpressionSegment> expressionSegmentBuffer)
        {
            if (expressionSegmentBuffer == null)
                throw new ArgumentNullException(nameof(expressionSegmentBuffer));

            // If the expressionSegmentBuffer is empty and the next segment to be to processed is a part of a call codeExpression then it will definitely be the
            // first of its segments. Same logic applies if the previous codeExpression segment was an operator since this will be the first part of an codeExpression
            // that contains multiple expressions - eg. "a * b". Otherwise, the next codeExpression segment must be part of a single codeExpression that is being
            // processed (eg. ".Name" from "a.Name").
            IExpressionSegment? lastExpressionSegmentIfAny = expressionSegmentBuffer.LastOrDefault();
            return (lastExpressionSegmentIfAny == null) || (lastExpressionSegmentIfAny is OperationExpressionSegment);
        }

        /// <summary>
        /// This applies bracketing to codeExpression segments to enforce VBScript's operator precedence rules
        /// </summary>
        private static ParsingExpression GetExpression(IReadOnlyCollection<IExpressionSegment> segments)
        {
            if (segments == null)
                throw new ArgumentNullException(nameof(segments));

            IExpressionSegment[] segmentsArray = segments.ToArray();
            if (segmentsArray.Length == 0)
                throw new ArgumentException("Empty segments set specified - invalid");
            if (segmentsArray.Any(s => s == null))
                throw new ArgumentException("Null reference encountered in segments set");

            // If there are zero or one operators in the codeExpression content then we don't need to do any bracketing to guarantee operator precedence
            Tuple<OperationExpressionSegment, int>[] operatorSegments = segmentsArray
                .Select((s, index) => Tuple.Create(s as OperationExpressionSegment, index))
                .Where(s => s.Item1 != null)
                .Select(x => Tuple.Create(x.Item1!, x.Item2))
                .ToArray();
            if (operatorSegments.Length < 2)
            {
                if (operatorSegments.Length != 0)
                {
                    // While it's true that we don't need to apply any more wrapping to expressions if there is only a single operator, we do want to UNWRAP any
                    // unnecessarily-wrapped segments, which the WrapExpressionSegments function achieves (when unwrapSingleBracketedTerm is true). This deals
                    // with cases such as
                    //   If (a = (1)) Then
                    // where the unnecessary brackets around the "1" need to be removed so that the comparison forces "a" into a number. This only needs to be
                    // done when there is an operator in the codeExpression and only CAN be done in there is an operator, so that the brackets are not deemed
                    // unnecessary in
                    //   a = Test((b))
                    // since the "extra" brackets around "b" are NOT extraneous and indicate that "b" must be passed ByVal into Test.
                    return GetCallExpressionSegmentGroupedExpression(
                        segmentsArray.Select(s => WrapExpressionSegments(new[] { s }, unwrapSingleBracketedTerm: true))
                    );
                }
                return GetCallExpressionSegmentGroupedExpression(segmentsArray);
            }

            // See http://msdn.microsoft.com/en-us/library/6s7zy3d1(v=vs.84).aspx: "arithmetic operators are evaluated first, comparison operators are evaluated
            // next, and logical operators are evaluated last". The information from that article is also incorporated into the AtomToken ComparisonTokenValues,
            // ComparisonTokenValues and ArithmeticAndStringOperatorTokenValues sets. Where there are multiple operations with the same precedence, they are
            // processed from left-to-right.
            // Note: There are two operations which only have a right-hand-side - arithmetic negation and logical inversion. The first is always applied
            // first but has the complication that it must not be confused with a subtraction (an operation with the same operation token but with both
            // a left and hand side). The NOT operator is the first of the logical operators to be applied but logical operations are only addressed
            // after arithmetic (and string concatenation) and comparisons.

            // First, check for an arithmetic and wrap that operation and the corresponding value, feeding back into this method (this is the first special case)
            Tuple<OperationExpressionSegment, int>? firstArithmeticNegationOperation = operatorSegments.FirstOrDefault(s =>
                (s.Item1!.Token.Content == "-") && ((s.Item2 == 0) || (segmentsArray[s.Item2 - 1] is OperationExpressionSegment))
            );
            if (firstArithmeticNegationOperation != null)
            {
                if (firstArithmeticNegationOperation.Item2 == (segmentsArray.Length - 1))
                    throw new ArgumentException("Encountered negation operator at end of codeExpression segment content - invalid");
                return GetExpression(
                    BracketOffTerms(segmentsArray, firstArithmeticNegationOperation.Item2, 2)
                );
            }

            // A NOT after another operator ("1 = Not y", "2 * Not 0 + 1", "a And Not b = c") applies to the rest of the expression up to the next
            // operator that binds less tightly than NOT (And, Or, Xor, Eqv, Imp): "2 * Not 0 + 1" is "2 * (Not (0 + 1))", as VBScript (issue #422)
            Tuple<OperationExpressionSegment, int>? notAfterAnOperator = operatorSegments.FirstOrDefault(s =>
                s.Item1!.Token.Content.Equals("NOT", StringComparison.OrdinalIgnoreCase) && (s.Item2 > 0) && (segmentsArray[s.Item2 - 1] is OperationExpressionSegment)
            );
            if (notAfterAnOperator != null)
            {
                if (notAfterAnOperator.Item2 == (segmentsArray.Length - 1))
                    throw new ArgumentException("Encountered NOT operator at end of codeExpression segment content - invalid");
                int end = segmentsArray.Length;
                for (int index = notAfterAnOperator.Item2 + 1; index < segmentsArray.Length; index++)
                {
                    if ((segmentsArray[index] is OperationExpressionSegment operation) && BindsLessTightlyThanNot(operation) && !(segmentsArray[index - 1] is OperationExpressionSegment))
                    {
                        end = index;
                        break;
                    }
                }
                // the NOT and its operand become one bracketed term - with the precedence of its own operators applied ("Not 0 + 1" is "Not (0 + 1)")
                IExpressionSegment notTerm = WrapExpressionSegments(
                    GetExpression(segmentsArray.Skip(notAfterAnOperator.Item2).Take(end - notAfterAnOperator.Item2).ToArray()).Segments,
                    unwrapSingleBracketedTerm: false
                );
                return GetExpression(
                    segmentsArray.Take(notAfterAnOperator.Item2).Concat(new[] { notTerm }).Concat(segmentsArray.Skip(end)).ToArray()
                );
            }

            // Next, check whether any NOT handling is required - this is only the case if the only operations are logical (boolean) operations
            // - This is to handle cases such as "a AND NOT b" where "NOT b" must be combined and then considered by the "a AND x" operation, in
            //   other cases, "NOT" takes lower precedence (eg. "NOT a IS Nothing" is dealt with by combining "a IS Nothing" and then applying
            //   the NOT operation, this is dealt with further down)
            if (operatorSegments.All(s => s.Item1!.Token is LogicalOperatorToken))
            {
                // Note: Group on the LAST operator, rather than the first, to ensure that expressions such as "NOT NOT a" get the "NOT" grouped
                // with the value. If the first NOT was grouped with the subsequent terms then "NOT NOT a" would become "(NOT NOT) a" instead of
                // "NOT(NOT(a))".
                Tuple<OperationExpressionSegment, int>? lastLogicalInversion = operatorSegments.LastOrDefault(s =>
                    s.Item1!.Token.Content.Equals("NOT", StringComparison.OrdinalIgnoreCase)
                );
                if (lastLogicalInversion != null)
                {
                    if (lastLogicalInversion.Item2 == (segmentsArray.Length - 1))
                        throw new ArgumentException("Encountered NOT operator at end of codeExpression segment content - invalid");
                    return GetExpression(
                        BracketOffTerms(segmentsArray, lastLogicalInversion.Item2, 2)
                    );
                }
            }

            // Now that the special cases are out of the way, we just need to determine which of the current operators needs addressing first
            // - We follow the VBScript rules of precedence and then reverse them in order to determine where to break on (if we have the codeExpression
            //   "a + b * c" then "b * c" should be bracketed since multiplication takes precedence, so we break on the "+" and bracket off the b,
            //   c multiplication against the remaining a token - so we had to break on the operator with the least precedence, hence taking the
            //   last element of the ordered set)
            Tuple<OperationExpressionSegment, int>? operatorSegmentToBreakOn = operatorSegments
                .OrderBy(s => s, new IndexerOperationExpressionSegmentSorter())
                .Last();

            IExpressionSegment[] left = segmentsArray.Take(operatorSegmentToBreakOn.Item2).ToArray();
            IExpressionSegment[] right = segmentsArray.Skip(operatorSegmentToBreakOn.Item2 + 1).ToArray();
            List<IExpressionSegment> expressionSegmentsToGroup = new List<IExpressionSegment>();
            if (left.Length != 0)
            {
                expressionSegmentsToGroup.Add(WrapExpressionSegments(GetExpression(left).Segments, unwrapSingleBracketedTerm: true));
            }
            else if (!operatorSegmentToBreakOn.Item1.Token.Content.Equals("NOT", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("The content to the left of an operator may only be empty if it is a \"NOT\" logical operator");
            }

            expressionSegmentsToGroup.Add(operatorSegmentToBreakOn.Item1);

            if (right.Length == 0)
            {
                throw new ArgumentException("The content to the right of an operator may not be empty");
            }
            expressionSegmentsToGroup.Add(WrapExpressionSegments(GetExpression(right).Segments, unwrapSingleBracketedTerm: true));

            return GetCallExpressionSegmentGroupedExpression(
                expressionSegmentsToGroup
            );
        }

        private static readonly string[] OperatorsBindingLessTightlyThanNot = { "AND", "OR", "XOR", "EQV", "IMP" };

        private static bool BindsLessTightlyThanNot(OperationExpressionSegment operation) => OperatorsBindingLessTightlyThanNot.Contains(operation.Token.Content.ToUpperInvariant());

        private static IExpressionSegment[] BracketOffTerms(IEnumerable<IExpressionSegment> segments, int index, int count)
        {
            if (segments == null)
                throw new ArgumentNullException(nameof(segments));
            if (index < 0)
                throw new ArgumentOutOfRangeException(nameof(index), "must be zero or greater");
            if (count < 2)
                throw new ArgumentOutOfRangeException(nameof(count), "must be at least two"); // Otherwise there's no point bracketing off the segments!

            IExpressionSegment[] segmentsArray = segments.ToArray();
            if (segmentsArray.Any(s => s == null))
                throw new ArgumentException("Null reference encountered in segments set");
            if (index > (segmentsArray.Length - 1))
                throw new ArgumentOutOfRangeException(nameof(index), "must refer to a location in the segments set");
            if ((index + count) > segmentsArray.Length)
                throw new ArgumentOutOfRangeException(nameof(count), "index + count must not go beyond the end of the segments set");

            return segmentsArray.Take(index)
                .Concat(new[] {
                    WrapExpressionSegments(segmentsArray.Skip(index).Take(count), unwrapSingleBracketedTerm: false)
                })
                .Concat(
                    segmentsArray.Skip(index + count)
                ).ToArray();
        }

        /// <summary>
        /// If a single token of type NumericValueToken or StringToken is specified then return a NumericValueExpressionSegment or StringValueExpressionSegment to
        /// represent the constant value (there should be zero arguments in this case). If there are two tokens, a KeyWordToken with content "new" and NameToken
        /// (with no arguments) then this can be represented by a NewInstanceExpressionSegment. Otherwise return a CallExpressionSegment. This will throw an
        /// exception if unable to process the content (including cases where the content would result in a compile time error in VBScript).
        /// </summary>
        private static IExpressionSegment GetCallOrNewOrValueExpressionSegment(
            IReadOnlyCollection<IToken> tokens,
            ParsingExpression[] arguments,
            WithStatementInformation? directedWithReferenceIfAny,
            bool argumentsAreBracketed,
            bool willBeFirstSegmentInCallExpression,
            Action<string> warningLogger)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (warningLogger == null)
                throw new ArgumentNullException(nameof(warningLogger));

            List<IToken> tokensList = tokens.ToList();
            if (tokensList.Count == 0)
                throw new ArgumentException("Empty tokens set specified, invalid");
            if (tokensList.Any(t => t == null))
                throw new ArgumentException("Null reference encountered in tokens set");

            // If the first segment in a call codeExpression and the first token is a "." then directedWithReferenceIfAny must be non-null (meaning this statement is
            // found within a "WITH x" construct) or the statement is invalid. The statement "a(0).Name" is broken down into two segments; "a(0)" and ".Name" -
            // clearly starting with a "." is acceptable (mandatory, in fact!) for ".Name" but would only be in the first segment if found within a WITH.
            if (tokensList[0] is MemberAccessorOrDecimalPointToken madpToken)
            {
                if (willBeFirstSegmentInCallExpression)
                {
                    if (directedWithReferenceIfAny == null)
                        throw new ArgumentException($"The first token in the first segment of an codeExpression can not be a MemberAccessorOrDecimalPointToken unless the statement is found within a WITH construct. Line:{madpToken.LineIndex}:{madpToken.Content}");
                    tokensList.Insert(0, directedWithReferenceIfAny.WithTokenRef);
                }
            }
            else if (!willBeFirstSegmentInCallExpression)
                throw new ArgumentException($"All segments in a call codeExpression after the first must start with a MemberAccessorOrDecimalPointToken. Line:{tokensList[0].LineIndex}:{tokensList[0].Content}");

            // Any member access involving a numeric literal will result in a compile time error - eg.
            //   WScript.Echo a.1
            //   WScript.Echo a.1()
            //   WScript.Echo 1.a
            if ((tokensList.Count > 1) && tokensList.Any(t => t is NumericValueToken))
            {
                IToken? tokenF = tokensList.First();
                throw new ArgumentException($"Invalid member access - involving numeric literal (this is VBScript compile time error \"Expected end of statement\"). LineIndex:{tokenF.LineIndex}: {tokenF.Content}");
            }

            // If there are no arguments and no brackets then there's a chance of representing this as a constant-type codeExpression or as a new instance request
            // - If there are brackets following a number literal then it's a runtime error ("Type mismatch")
            // - If there are brackets following a constant then it's a runtime error ("Type mismatch")
            // - If there are brackets following a class instantiation then it's a compile time error
            // Note: This only covers the zero-argument cases with brackets - runtime errors will be raised if "vbObjectError(F1())" or "vbObjectError(F1())"
            // calls were attempted, but these need to be dealt with by the "CALL" method since the arguments must be evaluated before the error raised.
            if (arguments.Length == 0)
            {
                if (tokensList.Count == 1)
                {
                    NumericValueToken? numericValue = tokensList[0] as NumericValueToken;
                    if (numericValue != null)
                    {
                        if (argumentsAreBracketed)
                        {
                            warningLogger("Numeric literal accessed as a method - this will result in a runtime error (line " + (numericValue.LineIndex + 1) + ")");
                            return new RuntimeErrorExpressionSegment(
                                numericValue.Content + "()",
                                new IToken[] { numericValue, new OpenBrace(numericValue.LineIndex), new CloseBrace(numericValue.LineIndex) },
                                typeof(TypeMismatchException),
                                "'[number: " + numericValue.Content + "]' is called like a function"
                            );
                        }
                        return new NumericValueExpressionSegment(numericValue);
                    }
                    StringToken? stringValue = tokensList[0] as StringToken;
                    if (stringValue != null)
                    {
                        if (argumentsAreBracketed)
                        {
                            warningLogger("String literal accessed as a method - this will result in a runtime error (line " + (stringValue.LineIndex + 1) + ")");
                            return new RuntimeErrorExpressionSegment(
                                "\"" + stringValue.Content + "\"()",
                                new IToken[] { stringValue, new OpenBrace(stringValue.LineIndex), new CloseBrace(stringValue.LineIndex) },
                                typeof(TypeMismatchException),
                                "'[string: \"" + stringValue.Content + "\"]' is called like a function"
                            );
                        }
                        return new StringValueExpressionSegment(stringValue);
                    }
                    DateLiteralToken? dateValue = tokensList[0] as DateLiteralToken;
                    if (dateValue != null)
                    {
                        if (argumentsAreBracketed)
                        {
                            warningLogger("Date literal accessed as a method - this will result in a runtime error (line " + (dateValue.LineIndex + 1) + ")");
                            return new RuntimeErrorExpressionSegment(
                                "#" + dateValue.Content + "#()",
                                new IToken[] { dateValue, new OpenBrace(dateValue.LineIndex), new CloseBrace(dateValue.LineIndex) },
                                typeof(TypeMismatchException),
                                "'[date: #" + dateValue.Content + "#]' is called like a function"
                            );
                        }
                        return new DateValueExpressionSegment(dateValue);
                    }
                    BuiltInValueToken? builtInValue = tokensList[0] as BuiltInValueToken;
                    if (builtInValue != null)
                    {
                        if (argumentsAreBracketed)
                        {
                            warningLogger("Built-in constant accessed as a method - this will result in a runtime error (line " + (builtInValue.LineIndex + 1) + ")");
                            return new RuntimeErrorExpressionSegment(
                                builtInValue.Content + "()",
                                new IToken[] { builtInValue, new OpenBrace(builtInValue.LineIndex), new CloseBrace(builtInValue.LineIndex) },
                                typeof(TypeMismatchException),
                                "'" + builtInValue.Content + "' is called like a function"
                            );
                        }
                        return new BuiltInValueExpressionSegment(builtInValue);
                    }
                }
                else if ((tokensList.Count == 2)
                && (tokensList[0] is KeyWordToken)
                && tokensList[0].Content.Equals("new", StringComparison.OrdinalIgnoreCase))
                {
                    NameToken? newInstanceName = tokensList[1] as NameToken;
                    if (newInstanceName != null)
                    {
                        if (argumentsAreBracketed)
                        {
                            // In VBScript, this is a compile time error (unlike the runtime errors from brackets following the token types above)
                            throw new InvalidOperationException("Invalid content - \"Expected end of statement\" (there may not be brackets following the class name when using \"new\")");
                        }
                        return new NewInstanceExpressionSegment(newInstanceName);
                    }
                }
            }

            CallExpressionSegment.ArgumentBracketPresenceOptions? zeroArgumentBracketsPresence;
            if (arguments.Length != 0)
                zeroArgumentBracketsPresence = null;
            else if (argumentsAreBracketed)
                zeroArgumentBracketsPresence = CallExpressionSegment.ArgumentBracketPresenceOptions.Present;
            else
                zeroArgumentBracketsPresence = CallExpressionSegment.ArgumentBracketPresenceOptions.Absent;
            return new CallExpressionSegment(tokens.First().LineIndex,
                tokensList.Where(t => !(t is MemberAccessorOrDecimalPointToken)).ToArray(),
                arguments,
                zeroArgumentBracketsPresence
            );
        }

        /// <summary>
		/// Generate a BracketedExpressionSegment instance - if there is only a single codeExpression segment, where that segment is a bracketed segment, then return
		/// that segment rather than wrapping it again (this is done recursively in case there are multiple layers of over-wrapped bracketed segments). Note: If
		/// it ends up that there's only one codeExpression segment in total then this will be returned, unwrapped.
		/// </summary>
        private static IExpressionSegment WrapExpressionSegments(IEnumerable<IExpressionSegment> segments, bool unwrapSingleBracketedTerm)
        {
            if (segments == null)
                throw new ArgumentNullException(nameof(segments));

            IExpressionSegment[] segmentsArray = segments.ToArray();
            if (segmentsArray.Any(s => s == null))
                throw new ArgumentException("Null reference encountered in segments set");

            while (true)
            {
                if (segmentsArray.Length != 1)
                    break;

                BracketedExpressionSegment? onlySegmentAsBracketedSegment = segmentsArray[0] as BracketedExpressionSegment;
                if (onlySegmentAsBracketedSegment == null)
                    break;

                segmentsArray = onlySegmentAsBracketedSegment.Segments.ToArray();
            }
            if ((segmentsArray.Length == 1) && (unwrapSingleBracketedTerm || (segmentsArray[0] is BracketedExpressionSegment)))
            {
                // If we've ended up with a single segment then we might not have to wrap it up further. This is the case if it is a BracketedExpressionSegment
                // (if this is the case then it brackets multiple segments). It may also be the case it the codeExpression is for a simple codeExpression (eg. "a") -
                // in this case we may or may not bracket it up, depending upon the unwrapSingleBracketedTerm argument value; this will vary depending upon
                // whether the simple codeExpression is one side of an operator (in which case bracketing will never be required and so unwrapSingleBracketedTerm
                // will be true) or if it is a function argument (in which case we can't be sure that removing bracketing will have no effect, it may force
                // an argument to be passed ByVal when it would otherwise be ByRef, for example - in this case unwrapSingleBracketedTerm will be false and
                // the single term WILL be bracketed up).
                return segmentsArray[0];
            }
            return new BracketedExpressionSegment(segmentsArray);
        }

        /// <summary>
        /// Consecutive CallExpressionSegments should not appear in an ParsingExpression as consecutive CallExpressionSegments are segments that represent part
        /// of the same operation - eg. "a(0).Test" is represented by two CallExpressionSegments, one for "a(0)" and one for "Test" - but really they
        /// describe two parts of a single retrieval. As such, they should be wrapped in a CallSetExpressionSegment (single CallExpressionSegments
        /// are fine).
        /// </summary>
        private static ParsingExpression GetCallExpressionSegmentGroupedExpression(IEnumerable<IExpressionSegment> segments)
        {
            if (segments == null)
                throw new ArgumentNullException(nameof(segments));

            List<CallSetItemExpressionSegment> callSetItemExpressionSegmentBuffer = new List<CallSetItemExpressionSegment>();
            List<IExpressionSegment> expressionSegments = new List<IExpressionSegment>();
            IExpressionSegment[] segmentsArray = segments.ToArray();
            for (int index = 0; index < segmentsArray.Length; index++)
            {
                IExpressionSegment segment = segmentsArray[index];
                if (segment == null)
                    throw new ArgumentException("Null reference encountered in segments set");

                // "(o).P", "(o).F(5)": the brackets around a name before a member do not matter (they keep a ByRef argument ByVal only) - the name
                // and the member are one call, as VBScript; it was "Expressions with multiple segments" (issue #422 F50)
                if ((segment is BracketedExpressionSegment bracketed) && (bracketed.Segments.Count == 1) && (bracketed.Segments.First() is CallExpressionSegment bracketedName)
                    && ((index + 1) < segmentsArray.Length) && (segmentsArray[index + 1] is CallSetItemExpressionSegment))
                    segment = bracketedName;
                else if (((segment is BracketedExpressionSegment) || (segment is NewInstanceExpressionSegment)) && ((index + 1) < segmentsArray.Length) && (segmentsArray[index + 1] is CallSetItemExpressionSegment))
                {
                    // "(New C).P", "(o.F(1)).P": the members are called on the value of the expression (issue #422 F50)
                    var members = new List<CallSetItemExpressionSegment>();
                    while (((index + 1) < segmentsArray.Length) && (segmentsArray[index + 1] is CallSetItemExpressionSegment member))
                    {
                        members.Add(member);
                        index++;
                    }
                    if (callSetItemExpressionSegmentBuffer.Count > 0)
                    {
                        expressionSegments.Add((callSetItemExpressionSegmentBuffer.Count == 1) ? callSetItemExpressionSegmentBuffer[0] : new CallSetExpressionSegment(callSetItemExpressionSegmentBuffer));
                        callSetItemExpressionSegmentBuffer.Clear();
                    }
                    expressionSegments.Add(new MemberOfExpressionSegment(segment, members));
                    continue;
                }

                CallSetItemExpressionSegment? callExpressionSegment = segment as CallSetItemExpressionSegment;
                if (callExpressionSegment != null)
                {
                    callSetItemExpressionSegmentBuffer.Add(callExpressionSegment);
                    continue;
                }

                if (callSetItemExpressionSegmentBuffer.Count > 0)
                {
                    if (callSetItemExpressionSegmentBuffer.Count == 1)
                        expressionSegments.Add(callSetItemExpressionSegmentBuffer[0]);
                    else
                        expressionSegments.Add(new CallSetExpressionSegment(callSetItemExpressionSegmentBuffer));
                    callSetItemExpressionSegmentBuffer.Clear();
                }
                expressionSegments.Add(segment);
            }
            if (callSetItemExpressionSegmentBuffer.Count > 0)
            {
                if (callSetItemExpressionSegmentBuffer.Count == 1)
                {
                    // A CallSetItemExpressionSegment should never exist in isolation, so if there is only one segment here it should
                    // be promoted to a CallExpressionSegment (if it wasn't one already)
                    CallSetItemExpressionSegment callExpressionSegment = callSetItemExpressionSegmentBuffer[0];
                    if (callExpressionSegment.MemberAccessTokens.Count == 0)
                        throw new ArgumentException("Encountered individual CallSetItemExpressionSegment with no Member Access Tokens, zero Member Access Tokens are only allowable with segments are part of a CallSetExpressionSegment (so long as it's not the first segment in that set's content)");
                    expressionSegments.Add(
                        new CallExpressionSegment(callExpressionSegment.LineIndex,
                            callExpressionSegment.MemberAccessTokens,
                            callExpressionSegment.Arguments,
                            callExpressionSegment.ZeroArgumentBracketsPresence
                        )
                    );
                }
                else
                    expressionSegments.Add(new CallSetExpressionSegment(callSetItemExpressionSegmentBuffer));
            }
            return new ParsingExpression(expressionSegments);
        }

        /// <summary>
        /// This is used to enforce VBScript's rules of precedence for operators (so that "a + b * c" can be represented as "a + (b * c)"
        /// </summary>
        private sealed class IndexerOperationExpressionSegmentSorter : IComparer<Tuple<OperationExpressionSegment, int>>
        {
            public int Compare(Tuple<OperationExpressionSegment, int> x, Tuple<OperationExpressionSegment, int> y)
            {
                if (x == null)
                    throw new ArgumentNullException(nameof(x));
                if (y == null)
                    throw new ArgumentNullException(nameof(y));

                int precedenceX = GetPrecedenceGroup(x.Item1);
                int precedenceY = GetPrecedenceGroup(y.Item1);
                if (precedenceX != precedenceY)
                    return precedenceX.CompareTo(precedenceY);

                // Operators in the same precedence group are evaluated left-to-right, so the right-most one is the last to be applied (and so is
                // the one to break on, which is the one sorted last)
                return x.Item2.CompareTo(y.Item2);
            }

            /// <summary>
            /// VBScript's operator precedence groups, from the most tightly-binding to the least (see
            /// https://learn.microsoft.com/en-us/previous-versions/6s7zy3d1(v=vs.85)). Operators within the same group have equal precedence and
            /// are evaluated left-to-right (eg. "+" and "-" are one group, so "a - b + c" is "(a - b) + c"). Unary negation is not included here
            /// since it is dealt with separately before this ordering is applied.
            /// </summary>
            private static readonly string[][] PrecedenceGroups = new[]
            {
                new[] { "^" },
                new[] { "*", "/" },
                new[] { "\\" },
                new[] { "\"" },
                new[] { "MOD" },
                new[] { "+", "-" },
                new[] { "&" },
                new[] { "=", "<>", "<", ">", "<=", ">=", "IS" },
                new[] { "NOT" },
                new[] { "AND" },
                new[] { "OR" },
                new[] { "XOR" },
                new[] { "EQV" },
                new[] { "IMP" }
            };

            private static int GetPrecedenceGroup(OperationExpressionSegment segment)
            {
                if (segment == null)
                    throw new ArgumentNullException(nameof(segment));

                for (int index = 0; index < PrecedenceGroups.Length; index++)
                {
                    if (PrecedenceGroups[index].Any(value => value.Equals(segment.Token.Content, StringComparison.OrdinalIgnoreCase)))
                        return index;
                }
                throw Skrypton.RuntimeSupport.NotSupportedExceptionFactory.Create(
                    $"Unrecognized operator token value '{segment.Token.Content}' (token type {segment.Token.GetType().Name})",
                    segment.Token.LineIndex,
                    segment.RenderedContent
                );
            }
        }

        private sealed class TokenNavigator
        {
            private readonly IToken[] _tokens;
            private int _index;
            public TokenNavigator(IEnumerable<IToken> tokens)
            {
                if (tokens == null)
                    throw new ArgumentNullException(nameof(tokens));

                _tokens = tokens.ToArray();
                if (_tokens.Any(t => t == null))
                    throw new ArgumentException("Null reference encountered in tokens set");
                _index = 0;
            }

            public IToken? Value
            {
                get { return PastEndOfContent ? null : _tokens[_index]; }
            }

            /// <summary>
            /// The last token of the content that has a column - not a bracket that was inserted ("F 1, (2" is "F(1, (2)") - null if there is none
            /// </summary>
            public IToken? Last => _tokens.LastOrDefault(token => Skrypton.LegacyParser.Tokens.TokenColumns.GetColumnIndex(token) >= 0) ?? _tokens.LastOrDefault();

            public void MoveNext()
            {
                if (!PastEndOfContent)
                    _index++;
            }

            private bool PastEndOfContent
            {
                get { return _index >= _tokens.Length; }
            }
        }
    }

    public sealed class WithStatementInformation
    {
        internal readonly IToken WithTokenRef;
        internal Skrypton.LegacyParser.CodeBlocks.Basic.CodeExpression WithTarget { get; }// => _withBlockContent.Target;
        public WithStatementInformation(WithBlock withBlockContent, IToken directedWithReference)
        {
            if (withBlockContent == null)
                throw new ArgumentNullException(nameof(withBlockContent));
            WithTokenRef = directedWithReference ?? throw new ArgumentNullException(nameof(directedWithReference));
            WithTarget = withBlockContent.Target;
        }
        //public WithStatementInformation(IfBlock withBlockContent, IToken directedWithReference)
        //{
        //    _withBlockContent = withBlockContent ?? throw new ArgumentNullException(nameof(withBlockContent));
        //    WithTokenRef = directedWithReference ?? throw new ArgumentNullException(nameof(directedWithReference));
        //    WithTarget = withBlockContent.target;
        //}

        internal static WithStatementInformation? TryGet(CSharpWriter.CodeTranslation.ScopeAccessInformation scopeAccessInformation)
        {
            if (scopeAccessInformation.DirectedWithReferenceIfAny == null)
                return null;
            // inside an If, a loop or a Select Case within the With block: the With block is further up (issue #249)
            if (!(scopeAccessInformation.Parent is WithBlock withBlock))
                return scopeAccessInformation.ParentScope == null ? null : TryGet(scopeAccessInformation.ParentScope);
            return new WithStatementInformation(withBlock, scopeAccessInformation.DirectedWithReferenceIfAny!.AsToken());
        }

        public static WithStatementInformation CreateForTest(WithBlock withBlockContent, IToken directedWithReference) => new WithStatementInformation(withBlockContent, directedWithReference);
    }
}
