using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    /// <summary>
    /// This will handle tokens only if they contain no keywords - if they do then they should have been picked up by one of the other handlers (unless
    /// these keywords are properties of an object, in which case it is valid - eg. Response.End is valid despite "End" being a VBScript keyword). For
    /// this reason, this should always be the last-resort handler.
    /// </summary>
    public sealed class StatementHandler : AbstractBlockHandler // public due to tests
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            // Input validation
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                return null;

            // A statement that begins with a value (a number, a string, a date, True / False / Nothing / Empty / Null, a bracket, a sign) is a compile error
            // in VBScript: "Expected statement" (1024) with its line - it was translated to C# that does not compile (CS0201) or that ran (issue #407).
            // A name (x, vbCrLf, o.Member) is a call: an error when it runs, as VBScript.
            if (BeginsWithAValue(tokens[0]))
                throw CompilationErrorLine.WithPosition(new SourceProcessingException(new SourceProcessingError(tokens[0].LineIndex, "Expected statement")), tokens[0]);

            int indexRemoveTo = -1;
            List<IToken> tokensToExtract = new List<IToken>();
            for (int index = 0; index < tokens.Count; index++)
            {
                IToken token = tokens[index];
                if (token == null)
                    throw new ArgumentException("Encountered null token in stream");

                bool addItToExtract = true;
                if (token is AtomToken atToken)
                {
                    IToken? prevToken = (index == 0 ? null : tokens[index - 1]);
                    if ((prevToken == null) || (!(prevToken is AtomToken)) || (prevToken.Content != "."))
                    {
                        // This is an AtomToken that does not appear to be a property of an object, so we need to ensure it's not a keyword that
                        // should have been handled already by this point
                        if (AtomToken.IsMustHandleKeyWord(atToken.ContentUpperX()))
                        {
                            IToken? nextToken = ((index + 1) == (tokens.Count - 1)) ? tokens[tokens.Count - 1] : null;  // is there one more token? (the last one?)
                            if (token is KeyWordToken kwToken && kwToken.KeyWordId == KnownKeyWordId.KeywordEnd && nextToken != null && nextToken is KeyWordToken kwLast && kwLast.KeyWordId == KnownKeyWordId.KeywordIf)
                            {
                                // lubo
                                // 'END IF'
                                // test: 'XIfSameLineZ'
                                addItToExtract = false;
                                break;
                            }
                            else
                            {
                                throw new SourceProcessingException("Encountered must-handle keyword in statement content, this should have been handled by a previous AbstractBlockHandler: \"" + token.Content + "\", line " + (token.LineIndex + 1) + " (this often indicates a mismatched block terminator, such as an END SUB when an END FUNCTION was expected)");
                            }
                        }
                    }
                }
                if (token is AbstractEndOfStatementToken)
                {
                    indexRemoveTo = index;
                    break;
                }

                if (addItToExtract)
                {
                    tokensToExtract.Add(token);
                }
            }

            if (indexRemoveTo == -1)
            {
                tokens.Clear();
            }
            else
            {
                tokens.RemoveRange(0, indexRemoveTo + 1);
            }

            return ReturnAppropriateStatement(tokensToExtract);
        }

        private static ICodeBlock ReturnAppropriateStatement(IEnumerable<IToken> tokens)
        {
            var hasCallPrefix = false;
            var isSetStatement = false;
            var initialTokens = tokens.ToList();
            var firstTokenAsKeyword = initialTokens.FirstOrDefault() as KeyWordToken;
            if (firstTokenAsKeyword != null)
            {
                bool cullFirstToken;
                if (firstTokenAsKeyword.Content.Equals("CALL", StringComparison.OrdinalIgnoreCase))
                {
                    cullFirstToken = true;
                    hasCallPrefix = true;
                }
                else if (firstTokenAsKeyword.Content.Equals("LET", StringComparison.OrdinalIgnoreCase))
                    cullFirstToken = true;
                else if (firstTokenAsKeyword.Content.Equals("SET", StringComparison.OrdinalIgnoreCase))
                {
                    cullFirstToken = true;
                    isSetStatement = true;
                }
                else
                    cullFirstToken = !firstTokenAsKeyword.Content.Equals("NEW", StringComparison.OrdinalIgnoreCase); // With New RegExp keeps "New" (issue #254)
                if (cullFirstToken)
                    initialTokens = initialTokens.Skip(1).ToList();
            }

            var bracketCount = 0;
            var valueToSetTokens = new List<IToken>();
            var expressionTokens = new List<IToken>();
            var inExpressionContent = false;
            for (var index = 0; index < initialTokens.Count; index++)
            {
                var token = initialTokens[index];
                if ((token is ComparisonOperatorToken) & (token.Content == "=") && (bracketCount == 0) && !inExpressionContent && IsAssignmentTarget(valueToSetTokens))
                {
                    // Taken an equals sign to indicate the break between a value-to-set and codeExpression-to-set in a value-setting-
                    // statement (eg. "a = 1") unless this has already been done, in which case it is a comparison operator (eg.
                    // the second equals sign in "a = b = c", meaning compare "b" to "c" and set "a" to be the result of that)
                    inExpressionContent = true;
                    continue;
                }

                if (token is OpenBrace)
                    bracketCount++;
                else if (token is CloseBrace)
                {
                    if (bracketCount == 0)
                        throw new ArgumentException("Invalid input, mismatched brackets");
                    bracketCount--;
                }

                if (inExpressionContent)
                    expressionTokens.Add(token);
                else
                    valueToSetTokens.Add(token);
            }

            // If we encountered a "=" which caused a switch from value-to-set tokens to codeExpression-to-set-value-to tokens then this
            // must be a ValueSettingStatement. Otherwise, it's a non-value-setting statement, all of the tokens for which will be
            // in the valueToSet set.
            if (inExpressionContent)
            {
                return new ValueSettingStatement(
                    new CodeExpression(valueToSetTokens),
                    new CodeExpression(expressionTokens),
                    isSetStatement ? ValueSetTypeOptions.Set : ValueSetTypeOptions.Let
                );
            }

            // Set without an assignment ("Set oMa ilRequest = session(...)" - a name with a space in it) is "Expected '='" (1011) in VBScript,
            // at the token after the target - it was a call of the first name with the rest as its argument, so it compiled (issue #420)
            if (isSetStatement)
            {
                int targetLength = 1;
                while ((targetLength < initialTokens.Count) && IsAssignmentTarget(initialTokens.Take(targetLength + 1).ToList()))
                    targetLength++;
                IToken? unexpected = (targetLength < initialTokens.Count) ? initialTokens[targetLength] : null;
                int lineIndex = (unexpected ?? initialTokens.LastOrDefault() ?? firstTokenAsKeyword!).LineIndex;
                SourceProcessingException expectedEquals = new SourceProcessingException(new SourceProcessingError(lineIndex, ExpectedEquals));
                expectedEquals.Data[ExpectedEqualsAtDataKey] = unexpected?.Content ?? "";
                if (unexpected != null)
                    throw CompilationErrorLine.WithPosition(expectedEquals, unexpected);
                IToken last = initialTokens.LastOrDefault() ?? firstTokenAsKeyword!;
                throw (last.GetColumnIndex() >= 0) ? CompilationErrorLine.WithPosition(expectedEquals, last, columnOffset: last.Content.Length) : expectedEquals; // "Set x": after x
            }
            return new Statement(
                valueToSetTokens,
                hasCallPrefix ? Statement.CallPrefixOptions.Present : Statement.CallPrefixOptions.Absent
            );
        }

        /// <summary>
        /// Can the tokens before a "=" be the target of an assignment ("a", "obj.Prop", "obj.Prop(1)", "a(1, 2)")? Not if they are a call without
        /// brackets that has arguments ("WScript.Echo 1 = 1", "WScript.Echo False, 1 = 1") - then the "=" is a comparison in an argument (issue
        /// #120): an argument separator outside of brackets, or a value directly after a name or a closing bracket
        /// </summary>
        private static bool IsAssignmentTarget(List<IToken> tokens)
        {
            int bracketCount = 0;
            IToken? previous = null;
            foreach (IToken token in tokens)
            {
                if (token is OpenBrace)
                {
                    bracketCount++;
                }
                else if (token is CloseBrace)
                {
                    bracketCount--;
                }
                else if (bracketCount == 0)
                {
                    if (token is ArgumentSeparatorToken)
                        return false;
                    bool previousEndsAnOperand = (previous != null) && !(previous is MemberAccessorOrDecimalPointToken) && !(previous is OperatorToken);
                    if (previousEndsAnOperand && !(token is MemberAccessorOrDecimalPointToken))
                        return false; // a name or value right after a name / ")" - the first argument of a call without brackets
                }
                previous = (bracketCount == 0) || (token is OpenBrace) ? token : previous;
            }
            return true;
        }

        /// <summary>
        /// The message of a Set statement without "=" (VBScript error 1011)
        /// </summary>
        internal const string ExpectedEquals = "Expected '='";

        /// <summary>
        /// The Data key of the exception "Expected '='": the token where the "=" was expected (empty at the end of the statement) - for the column
        /// </summary>
        internal const string ExpectedEqualsAtDataKey = "Skrypton.ExpectedEqualsAt";

        private static readonly string[] ValuesOfTheLanguage = { "TRUE", "FALSE", "NOTHING", "EMPTY", "NULL" };

        private static bool BeginsWithAValue(IToken token)
        {
            if ((token is NumericValueToken) || (token is StringToken) || (token is DateLiteralToken) || (token is OpenBrace))
                return true;
            if ((token is OperatorToken) && ((token.Content == "-") || (token.Content == "+")))
                return true;
            // the values of the language - not a constant such as vbCrLf (a call of it is an error when it runs, as VBScript)
            return (token is BuiltInValueToken) && ValuesOfTheLanguage.Contains(token.Content.ToUpperInvariant());
        }
    }
}
