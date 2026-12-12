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
                                // a terminator without its block, as VBScript: "Loop" 1038, "Next" 1055, "End If" / "Wend" / "Case" / "Else" 1024 at the
                                // keyword; a keyword inside a statement is "Expected end of statement" - it was a message of Skrypton (issue #422)
                                string message = (index != 0)
                                    ? ExpectedEndOfStatement
                                    : atToken.ContentUpperX().UpperText switch
                                    {
                                        "LOOP" => LoopWithoutDo,
                                        "NEXT" => UnexpectedNext,
                                        _ => ExpectedStatement,
                                    };
                                throw ErrorAt(message, token, null);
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

            IToken? end = null;
            if (indexRemoveTo == -1)
            {
                tokens.Clear();
            }
            else
            {
                end = tokens[indexRemoveTo];
                tokens.RemoveRange(0, indexRemoveTo + 1);
            }

            return ReturnAppropriateStatement(tokensToExtract, end);
        }

        private static ICodeBlock ReturnAppropriateStatement(IEnumerable<IToken> tokens, IToken? end)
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
            ThrowIfAValueIsMissing(valueToSetTokens, startsWithAValue: false, inExpressionContent ? null : end);
            if (inExpressionContent)
            {
                ThrowIfAValueIsMissing(expressionTokens, startsWithAValue: true, end);
                ThrowIfTwoOperandsAreAdjacent(expressionTokens);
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
                if ((targetLength == 1) && (unexpected is NameToken))
                    RecordSplitName(expectedEquals, initialTokens, 0); // "Set oMa ilRequest =": the fix removes the space (issue #422 T3d)
                IToken last = initialTokens.LastOrDefault() ?? firstTokenAsKeyword!;
                if (unexpected != null)
                    CompilationErrorLine.WithPosition(expectedEquals, unexpected);
                else if (last.GetColumnIndex() >= 0)
                    CompilationErrorLine.WithPosition(expectedEquals, last, columnOffset: last.Content.Length); // "Set x": after x
                if (!RecoverableCompilationErrors.TryRecord(expectedEquals))
                    throw expectedEquals;
                // the parse goes on with the statement as a call (issue #422 T3c)
            }
            else
            {
                ThrowIfAnOperatorFollowsTheTarget(valueToSetTokens, hasCallPrefix); // "f & 1", "Call f(1) & 2" (issue #422 T4)
                ThrowIfTwoOperandsAreAdjacent(valueToSetTokens, isCallStatement: !hasCallPrefix); // "f a b", "o .M 1" (issue #422 T4)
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
        /// The message of two values next to each other in an expression (VBScript error 1025): "x = a b", "Set o = s essi on(..)"
        /// </summary>
        internal const string ExpectedEndOfStatement = "Expected end of statement";

        /// <summary>
        /// The message of two values next to each other inside brackets (VBScript error 1006): "x = (a b)", "x = f(1, a b)"
        /// </summary>
        internal const string ExpectedCloseBrace = "Expected ')'";

        // The errors of the block structure, as VBScript (issue #422): a block that is not closed - If, Sub, Function, Class, Select, With 1014, Do 1019,
        // For 1020, While 1018 (reported at the first token of the block); a terminator without its block - Loop 1038, Next 1055, End / Wend / Case /
        // Else 1024 (Expected statement); a string that is not closed 1033; Exit outside of its block 1039; a second Else 1042
        internal const string ExpectedEnd = "Expected 'End'";
        internal const string ExpectedLoop = "Expected 'Loop'";
        internal const string ExpectedNext = "Expected 'Next'";
        internal const string ExpectedWend = "Expected 'Wend'";
        internal const string LoopWithoutDo = "'loop' without 'do'";
        internal const string UnexpectedNext = "Unexpected 'Next'";
        internal const string ExpectedStatement = "Expected statement";
        internal const string UnterminatedStringConstant = "Unterminated string constant";
        internal const string InvalidExitStatement = "Invalid 'exit' statement";
        internal const string MustBeFirstStatementOnTheLine = "Must be first statement on the line";

        /// <summary>
        /// Two values next to each other in the expression of an assignment, without an operator between them (a name with a space in it: "x = s essi
        /// on(..)"), is a compilation error in VBScript, at the second value: "Expected end of statement" (1025), inside brackets "Expected ')'"
        /// (1006) - it was read as a call of the first name, so it compiled (issue #422 T3d). A name before an opening bracket is a call ("x = a (b)").
        /// </summary>
        /// <remarks>
        /// Issue #422 T4: a "." with white space before it starts a member of the With object (".P") - a value: "x = o .P" is two values; a "." of a
        /// With member with white space after it (". P") is "Syntax error" at the name. In a call statement without brackets (isCallStatement) the
        /// first value after the name of the procedure starts its arguments ("f a", "o .M", "f (1)"); two values next to each other in the arguments
        /// are the error ("f a b", "f 1, a b", "o .M 1"), and so is a value after the brackets of the target ("f(1) 2", "o.Item(1) .M").
        /// </remarks>
        private static void ThrowIfTwoOperandsAreAdjacent(List<IToken> expressionTokens, bool isCallStatement = false, string adjacentMessage = ExpectedEndOfStatement, bool recoverable = true)
        {
            int depth = 0;
            bool argumentsStarted = !isCallStatement;
            bool recorded = false;
            for (int index = 0; index < expressionTokens.Count; index++)
            {
                IToken token = expressionTokens[index];
                IToken? previous = (index == 0) ? null : expressionTokens[index - 1];
                bool afterAName = (depth == 0) && ((previous is NameToken) || (previous is BuiltInFunctionToken) || (previous is BuiltInValueToken)); // "vbCrLf 1": a call (Type mismatch when it runs)
                if ((token is OpenBrace) && !argumentsStarted && afterAName && IsAfterWhiteSpace(previous!, token))
                    argumentsStarted = true; // "f (1)": the brackets of the argument, not of the call
                if (token is OpenBrace)
                    depth++;
                else if (token is CloseBrace)
                    depth--;
                bool startsAWithMember = (token is MemberAccessorOrDecimalPointToken) && ((previous == null) || IsWithMember(previous, token) || !EndsAValue(previous));
                bool isAdjacent = (previous != null) && EndsAValue(previous) && argumentsStarted; // "x = o . P": reported below, at the "."
                if (startsAWithMember && !isAdjacent && (index + 1 < expressionTokens.Count) && IsAfterWhiteSpace(token, expressionTokens[index + 1]))
                {
                    // ". P": a member of the With object with white space after the "." (the "." of "o. P" is after a name - valid)
                    SourceProcessingException syntaxError = new SourceProcessingException(new SourceProcessingError(token.LineIndex, IsWord(expressionTokens[index + 1]) ? SyntaxError : ExpectedIdentifier)); // ". 5": not a name
                    throw CompilationErrorLine.WithPosition(syntaxError, expressionTokens[index + 1]);
                }
                if ((previous == null) || !EndsAValue(previous) || !(StartsAValue(token) || IsWithMember(previous, token)))
                    continue;
                if (!argumentsStarted && (depth == 0) && afterAName)
                {
                    argumentsStarted = true; // "f a", "o .M": the first argument of the call
                    continue;
                }
                if (token.GetColumnIndex() < 0)
                    continue; // a token that a rewrite created: no position to report
                if (recorded)
                {
                    RecoverableCompilationErrors.AssumeAnOperatorBefore(token); // "x = 1 2 3": the error of the line is recorded
                    continue;
                }
                SourceProcessingException adjacent = new SourceProcessingException(new SourceProcessingError(token.LineIndex, (depth > 0) ? ExpectedCloseBrace : adjacentMessage));
                int start = index - 1;
                while ((start > 0) && IsWord(expressionTokens[start - 1]) && IsWord(expressionTokens[start]))
                    start--;
                if (IsName(expressionTokens[index - 1]) && IsName(token))
                    RecordSplitName(adjacent, expressionTokens, start);
                CompilationErrorLine.WithPosition(adjacent, token);
                if (!recoverable || !RecoverableCompilationErrors.TryRecord(adjacent))
                    throw adjacent;
                // the parse goes on (issue #422 T3c), with an operator assumed before the value: "1 2" does not fail again later (issue #422 F20)
                recorded = true;
                RecoverableCompilationErrors.AssumeAnOperatorBefore(token);
            }
        }

        /// <summary>
        /// The message of a condition of If / ElseIf that does not end with Then (VBScript error 1017): "If a = 1", "If a b Then"
        /// </summary>
        internal const string ExpectedThen = "Expected 'Then'";

        /// <summary>
        /// The message of a start value of For that does not end with To (VBScript error 1013): "For i = 1", "For i = 1 2 To 3"
        /// </summary>
        internal const string ExpectedTo = "Expected 'To'";

        /// <summary>
        /// The message of a name that is missing in a declaration (VBScript error 1010): "Dim a,", "Const = 1"
        /// </summary>
        internal const string ExpectedIdentifier = "Expected identifier";

        /// <summary>
        /// A name of a declaration (Dim, Const, Sub, Function, Property, Class, a parameter, the variable of For): a word that is not an operator ("And",
        /// "Mod") or a reserved word of VBScript ("If", "In", "Me", "True" - issue #422 F38), or a name in square brackets
        /// </summary>
        internal static bool IsIdentifier(IToken token) =>
            (token is AtomToken) && !(token is OperatorToken) && (token.Content.Length > 0) && (char.IsLetter(token.Content[0]) || (token.Content[0] == '['))
            && !ReservedWords.Contains(token.Content);

        /// <summary>
        /// The words that cscript does not take as a name ("Dim In": Expected identifier) - verified with cscript (issue #422 F38). "Step", "Error",
        /// "Property", "Default", "Explicit", "Erase", "Randomize" are names
        /// </summary>
        private static readonly HashSet<string> ReservedWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "AND", "BYREF", "BYVAL", "CALL", "CASE", "CLASS", "CONST", "DIM", "DO", "EACH", "ELSE", "ELSEIF", "EMPTY", "END", "EQV", "EXIT", "FALSE",
            "FOR", "FUNCTION", "GET", "GOTO", "IF", "IMP", "IN", "IS", "LET", "LOOP", "ME", "MOD", "NEW", "NEXT", "NOT", "NOTHING", "NULL", "ON",
            "OPTION", "OR", "PRESERVE", "PRIVATE", "PUBLIC", "REDIM", "REM", "RESUME", "SELECT", "SET", "STOP", "SUB", "THEN", "TO", "TRUE", "TYPEOF",
            "UNTIL", "WEND", "WHILE", "WITH", "XOR",
        };

        /// <summary>
        /// A token that is not a name where a declaration needs one is "Expected identifier" (1010) at it, as cscript - "Sub If", "Sub S(a, Loop)",
        /// "Class If", "For Each Sub In", "Sub (a)" (issue #422 F38); it was a message of Skrypton. Last is the token before it (for the end of the
        /// statement)
        /// </summary>
        internal static void ThrowIfNotAName(IToken? token, IToken last)
        {
            if ((token == null) || !IsIdentifier(token))
                throw ErrorAt(ExpectedIdentifier, token, last);
        }

        /// <summary>
        /// The checks of an expression of a statement (the condition of If / ElseIf / While / Do / Loop, a value of For / Select Case / Case), as
        /// cscript (issue #422 T4): a value that is missing is "Syntax error" ("If 1 + Then", "For i = 1 To", "While") - end is the token after the
        /// expression (Then, To, the end of the statement); two values next to each other are adjacentMessage ("If a b Then": "Expected 'Then'"),
        /// inside brackets "Expected ')'" - null where cscript reads the second value as the start of the next statement ("While a b", "Do While a b").
        /// Not recoverable: the error ends the condition (an If without Then).
        /// </summary>
        internal static void ThrowIfTheExpressionIsInvalid(List<IToken> tokens, IToken? end, string? adjacentMessage, bool recoverable = true)
        {
            ThrowIfAValueIsMissing(tokens, startsWithAValue: true, end);
            if (adjacentMessage != null)
                ThrowIfTwoOperandsAreAdjacent(tokens, adjacentMessage: adjacentMessage, recoverable: recoverable);
        }

        /// <summary>
        /// A compilation error at a token of a statement, with its line and column - at the end of the statement (last: the last token before it) the
        /// line of the last token, and after it when the end has no column
        /// </summary>
        internal static SourceProcessingException ErrorAt(string message, IToken? at, IToken? last)
        {
            int lineIndex = ((last != null) && ((at == null) || (at is AbstractEndOfStatementToken))) ? last.LineIndex : (at?.LineIndex ?? 0); // an end before a comment may have another line
            SourceProcessingException error = new SourceProcessingException(new SourceProcessingError(lineIndex, message));
            CompilationErrorLine.Record(error, lineIndex);
            if ((at != null) && (at.GetColumnIndex() >= 0))
                CompilationErrorLine.WithPosition(error, at);
            else if ((last != null) && (last.GetColumnIndex() >= 0))
                CompilationErrorLine.WithPosition(error, last, columnOffset: SourceLength(last));
            return error;
        }

        /// <summary>
        /// A binary operator after the target of a call statement, before its arguments: "Syntax error" at the operator ("f & 1", "o.M * 2", "Len &
        /// 1" - not after brackets: "f(1) & 2" is the value of f(1) joined with 2, valid); with Call "Expected end of statement", also after brackets
        /// ("Call f(1) & 2") - it was translated as a call with the operator in its argument (issue #422 T4)
        /// </summary>
        private static void ThrowIfAnOperatorFollowsTheTarget(List<IToken> tokens, bool hasCallPrefix)
        {
            int depth = 0;
            for (int index = 0; index < tokens.Count; index++)
            {
                IToken token = tokens[index];
                IToken? previous = (index == 0) ? null : tokens[index - 1];
                if (token is OpenBrace)
                {
                    if ((depth == 0) && (previous != null) && IsAfterWhiteSpace(previous, token))
                        return; // "f (1) & 2": the brackets of the argument
                    depth++;
                    continue;
                }
                if (token is CloseBrace)
                {
                    depth--;
                    continue;
                }
                if (depth > 0)
                    continue;
                if ((token is MemberAccessorOrDecimalPointToken) && ((previous == null) || !IsWithMember(previous, token)))
                    continue; // ".M" (a member of the With object), "o.M"
                bool isTheName = (previous == null) || ((previous is MemberAccessorOrDecimalPointToken) && !(token is OperatorToken));
                if (isTheName)
                    continue;
                bool afterAName = (previous is NameToken) || (previous is BuiltInFunctionToken) || (previous is BuiltInValueToken);
                if (IsBinaryOperator(token) && (hasCallPrefix || afterAName) && (token.GetColumnIndex() >= 0))
                    throw ErrorAt(hasCallPrefix ? ExpectedEndOfStatement : SyntaxError, token, null);
                return; // the first token after the target
            }
        }

        /// <summary>
        /// The message of a value that is missing (VBScript error 1002): "f 1,", "x = f(1, )", "x = 1 &", "x = * 2"
        /// </summary>
        internal const string SyntaxError = "Syntax error";

        /// <summary>
        /// The Data key of a fix that removes text: int[] { start column, end column } (0-based, end exclusive) on the line of the error - the comma of
        /// an empty last argument
        /// </summary>
        internal const string EmptyArgumentDataKey = "Skrypton.EmptyArgument";

        /// <summary>
        /// What the token before the current one leaves the expression expecting
        /// </summary>
        private enum ValueExpectation
        {
            Unknown = 0,

            /// <summary>
            /// After a name, a value or ")" - anything may follow
            /// </summary>
            None = 1,

            /// <summary>
            /// The start of an expression or of a bracket: a value, an unary operator or (a call) ")" / "," - not a binary operator
            /// </summary>
            Start = 2,

            /// <summary>
            /// After an operator: a value or an unary operator
            /// </summary>
            Operand = 3,

            /// <summary>
            /// After ",": an argument, or "," (an empty argument in the middle) - not ")" or the end of the statement
            /// </summary>
            Argument = 4,
        }

        /// <summary>
        /// A value that is missing is a compilation error of VBScript, "Syntax error" (1002), at the token where the value was expected - they were
        /// translated (an empty last argument) or failed later without the position of the error (issue #422 T4): an empty last argument ("f 1,",
        /// "x = f(1, )" - at the ")" or where the statement ends), an operator without its right operand ("x = 1 &", "x = Not", "x = 1 + * 2"), a binary
        /// operator without its left operand ("x = * 2", "x = (& 2)"). A "," in brackets that are not the arguments of a call or an index ("x = (1, 2)")
        /// is "Expected ')'" (1006) at the ",". Only tokens of the script (with a column) are reported, not tokens that a rewrite created.
        /// </summary>
        private static void ThrowIfAValueIsMissing(List<IToken> tokens, bool startsWithAValue, IToken? end)
        {
            ValueExpectation expectation = startsWithAValue ? ValueExpectation.Start : ValueExpectation.None;
            Stack<bool> groupings = new Stack<bool>(); // per open bracket: is it a grouping "(1 + 2)", not the brackets of a call or an index
            IToken? previous = null;
            for (int index = 0; index <= tokens.Count; index++)
            {
                bool isEnd = index == tokens.Count;
                if (isEnd && (end == null))
                    return;
                IToken token = isEnd ? end! : tokens[index];
                bool isCloseBrace = token is CloseBrace;
                if (IsAValueMissing(expectation, token, isEnd, previous))
                {
                    ThrowMissing(SyntaxError, token, previous, isEnd, tokens);
                    return;
                }
                if (isEnd)
                    return;
                if ((token is ArgumentSeparatorToken) && (groupings.Count > 0) && groupings.Peek())
                {
                    ThrowMissing(ExpectedCloseBrace, token, null, false, tokens);
                    return;
                }
                if (token is OpenBrace)
                {
                    groupings.Push(!((previous is NameToken) || (previous is BuiltInFunctionToken) || (previous is CloseBrace)));
                    expectation = ValueExpectation.Start;
                }
                else if (isCloseBrace)
                {
                    if (groupings.Count > 0)
                        groupings.Pop();
                    expectation = ValueExpectation.None;
                }
                else if (token is ArgumentSeparatorToken)
                {
                    expectation = ValueExpectation.Argument;
                }
                else if (token is OperatorToken)
                {
                    expectation = ValueExpectation.Operand;
                }
                else
                {
                    expectation = ValueExpectation.None;
                }
                previous = token;
            }
        }

        private static bool IsAValueMissing(ValueExpectation expectation, IToken token, bool isEnd, IToken? previous)
        {
            switch (expectation)
            {
                case ValueExpectation.Operand:
                    return isEnd || (token is CloseBrace) || (token is ArgumentSeparatorToken) || IsBinaryOperator(token);
                case ValueExpectation.Argument:
                    return isEnd || (token is CloseBrace);
                case ValueExpectation.Start:
                    return IsBinaryOperator(token) || (isEnd && (previous == null)); // "x = * 2", "x ="
                default:
                    return false;
            }
        }

        /// <summary>
        /// An operator that needs a value before it - all but "-", "+" and "Not"
        /// </summary>
        private static bool IsBinaryOperator(IToken token) =>
            (token is OperatorToken) && (token.Content != "-") && (token.Content != "+") && !token.Content.Equals("NOT", StringComparison.OrdinalIgnoreCase);

        private static void ThrowMissing(string message, IToken at, IToken? previous, bool isEnd, List<IToken> tokens)
        {
            IToken? last = tokens.LastOrDefault();
            bool hasColumn = at.GetColumnIndex() >= 0;
            if (!hasColumn && !(isEnd && (last != null) && (last.GetColumnIndex() >= 0)))
                return; // a token that a rewrite created: no position to report
            SourceProcessingException missing = ErrorAt(message, at, isEnd ? last : null);
            if ((previous is ArgumentSeparatorToken) && (previous.GetColumnIndex() >= 0))
            {
                // the fix removes the comma (up to a ")" after it): "x = f(1, )" -> "x = f(1)" - not preferred, an argument may be missing instead
                int start = previous.GetColumnIndex();
                int endColumn = ((at is CloseBrace) && hasColumn && (at.LineIndex == previous.LineIndex)) ? at.GetColumnIndex() : start + 1;
                missing.Data[EmptyArgumentDataKey] = new[] { start, endColumn };
            }
            throw missing;
        }

        /// <summary>
        /// A "." with white space before it: a member of the With object (".P"), not a member of the value before it
        /// </summary>
        private static bool IsWithMember(IToken? previous, IToken token) =>
            (token is MemberAccessorOrDecimalPointToken dot) && (dot.HasLeadingWhiteSpace || ((previous != null) && IsAfterWhiteSpace(previous, token)));

        /// <summary>
        /// Is there white space between the two tokens of a line (both with their column)?
        /// </summary>
        private static bool IsAfterWhiteSpace(IToken previous, IToken token)
        {
            int previousColumn = previous.GetColumnIndex();
            int column = token.GetColumnIndex();
            if ((previousColumn < 0) || (column < 0) || (previous.LineIndex != token.LineIndex))
                return false;
            return column > previousColumn + SourceLength(previous);
        }

        /// <summary>
        /// The length of a token in the script: a string with its quotes (doubled inside), a date with its "#"s
        /// </summary>
        private static int SourceLength(IToken token) =>
            (token is StringToken) ? token.Content.Replace("\"", "\"\"", StringComparison.Ordinal).Length + 2 : (token is DateLiteralToken) ? token.Content.Length + 2 : token.Content.Length;

        private static bool IsName(IToken token) => (token is NameToken) && !(token is TargetCurrentClassToken);

        /// <summary>
        /// A word of a split name - also a keyword ("s essi on": "on" is the keyword of On Error)
        /// </summary>
        private static bool IsWord(IToken token) => (token is AtomToken) && (token.Content.Length > 0) && char.IsLetter(token.Content[0]) && token.Content.All(c => char.IsLetterOrDigit(c) || (c == '_'));

        private static bool EndsAValue(IToken token) =>
            IsName(token) || (token is NumericValueToken) || (token is StringToken) || (token is DateLiteralToken) || (token is BuiltInValueToken) || (token is BuiltInFunctionToken) || (token is CloseBrace);

        private static bool StartsAValue(IToken token) =>
            IsName(token) || (token is NumericValueToken) || (token is StringToken) || (token is DateLiteralToken) || (token is BuiltInValueToken) || (token is BuiltInFunctionToken);

        /// <summary>
        /// The names next to each other from tokens[start] ("s essi on") - the range of the line that a fix replaces with the joined name
        /// </summary>
        private static void RecordSplitName(Exception exception, List<IToken> tokens, int start)
        {
            int end = start;
            while ((end + 1 < tokens.Count) && IsWord(tokens[end + 1]) && (tokens[end + 1].LineIndex == tokens[start].LineIndex))
                end++;
            int startColumn = tokens[start].GetColumnIndex();
            int endColumn = tokens[end].GetColumnIndex();
            if ((end > start) && (startColumn >= 0) && (endColumn >= 0))
                exception.Data[Skrypton.ScriptControlSupport.ScriptFixes.SplitNameDataKey] = new[] { startColumn, endColumn + tokens[end].Content.Length };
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
