using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class DoHandler : AbstractBlockHandler
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                return null;

            // Determine whether we've got a "DO", "DO WHILE" or "DO UNTIL"
            if (!checkAtomTokenPattern(tokens, "DO", false))
                return null;
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            if (tokens.Count < 3)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedLoop, blockStart, null); // "Do" at the end: not closed

            var lineIndexOfStartOfConstruct = tokens[0].LineIndex;
            var preConditionStartToken = getToken(tokens, 1, new List<Type> { typeof(AtomToken), typeof(AbstractEndOfStatementToken) });
            bool hasPreCondition, doUntil;
            if (preConditionStartToken is AtomToken)
            {
                var doWhile = (preConditionStartToken.Content.Equals("WHILE", StringComparison.OrdinalIgnoreCase));
                doUntil = (preConditionStartToken.Content.Equals("UNTIL", StringComparison.OrdinalIgnoreCase));
                hasPreCondition = doWhile || doUntil;
            }
            else
            {
                hasPreCondition = false;
                doUntil = false;
            }

            // Remove DO keyword and grab pre-condition content (if any)
            tokens.RemoveAt(0);
            CodeExpression? conditionStatement;
            if (!hasPreCondition)
                conditionStatement = null;
            else
            {
                tokens.RemoveAt(0); // Remove WHILE / UNTIL
                conditionStatement = ExtractConditionFromTokens(tokens, adjacentMessage: null); // "Do While a b": b starts the next statement in cscript
            }

            // If the token was a WHILE or UNTIL and we extracted a pre-condition following it, then the next token must be an end-of-statement. If there was
            // no pre-condition then we've only processed the "DO" and the next token must still be an end-of-statement.
            if (tokens.Count > 0)
            {
                if (tokens[0] is AbstractEndOfStatementToken)
                    tokens.RemoveAt(0);
                else
                    throw new ArgumentException("Expected end-of-statement token after DO keyword (relating to a construct without a pre-condition)");
            }

            // Get block content
            var codeBlockHandler = new CodeBlockHandler(["LOOP"]);
            var blockContent = codeBlockHandler.Process(tokens, out string[]? endSequenceMet);
            if (endSequenceMet == null)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedLoop, blockStart, null);
            tokens.RemoveAt(0); // Remove "LOOP"

            // Remove post-condition content (if any)
            if (!hasPreCondition)
            {
                // Note that it's valid in VBScript to have neither a pre- or post-condition and for the loop to continue until an EXIT DO
                // statement is encountered (in which case we will pass a null conditionStatement to the DoBlock). It's not valid for it
                // to have both a pre- and post-condition, so if a pre-condition has already been extracted, don't try to extract a
                // post-condition.
                // "Loop" can be the last token of the code (ExecuteStatement "Do ... Loop" without a line break after it)
                var postConditionStartToken = (tokens.Count == 0) ? null : getToken(tokens, 0, new List<Type> { typeof(AtomToken), typeof(AbstractEndOfStatementToken) });
                if (postConditionStartToken is AtomToken)
                {
                    var doWhile = (postConditionStartToken.Content.Equals("WHILE", StringComparison.OrdinalIgnoreCase));
                    doUntil = (postConditionStartToken.Content.Equals("UNTIL", StringComparison.OrdinalIgnoreCase));
                    if (doWhile || doUntil)
                    {
                        tokens.RemoveAt(0); // Remove WHILE / UNTIL
                        conditionStatement = ExtractConditionFromTokens(tokens, StatementHandler.ExpectedEndOfStatement); // "Loop While a b"
                    }
                }
            }

            // Whether a post-condition has been processed or the construct terminated at the "LOOP" keyword, the next token (if any)
            // must be an end-of-statement
            if (tokens.Count > 0)
            {
                if (tokens[0] is AbstractEndOfStatementToken)
                    tokens.RemoveAt(0);
                else
                    throw new InvalidOperationException("EndOfStatementToken missing after LOOP");
            }

            var supportsExit = true; // DO..LOOP supports EXIT DO (while WHILE..WEND loops have no corresponding exit statement)
            return new DoBlock(conditionStatement!, hasPreCondition, doUntil, supportsExit, blockContent, lineIndexOfStartOfConstruct);
        }

        private static CodeExpression ExtractConditionFromTokens(List<IToken> tokens, string? adjacentMessage)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                throw new ArgumentException("No tokens to extract content from");

            // Add AtomTokens to list until find EndOfStatement (so long as there are any tokens to consume)
            var tokensInCondition = new List<IToken>();
            while (tokens.Count > 0)
            {
                // Once the end-of-statement has been identified, don't try to remove it - leave that up to the caller
                if (isEndOfStatement(tokens, 0))
                    break;
                var tokenCondition = getTokenAtomOrDateStringLiteralOnly(tokens, 0);
                tokensInCondition.Add(tokenCondition);
                tokens.RemoveAt(0);
            }

            // a value that is missing is "Syntax error" ("Do Until", "Loop While a +" - issue #422 T4)
            StatementHandler.ThrowIfTheExpressionIsInvalid(tokensInCondition, (tokens.Count > 0) ? tokens[0] : null, adjacentMessage);
            return new CodeExpression(tokensInCondition);
        }
    }
}
