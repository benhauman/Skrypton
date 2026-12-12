using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class WhileHandler : AbstractBlockHandler
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// Note: This will return a DoBlock if it can process content, as the While structure is effecively just a restricted Do
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                return null;

            // Determine whether we've got a "WHILE" block
            if (!checkAtomTokenPattern(tokens, "WHILE", false))
                return null;
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            if (tokens.Count < 3)
                throw new ArgumentException("Insufficient tokens - invalid");

            // Remove WHILE keyword and grab conditional content
            var lineIndexOfStartOfConstruct = tokens[0].LineIndex;
            tokens.RemoveAt(0);

            // Loop for end of line..
            var tokensInCondition = new List<IToken>();
            while (true)
            {
                // Add AtomTokens to list until find EndOfStatement
                if (isEndOfStatement(tokens, 0))
                {
                    // a value that is missing is "Syntax error" ("While 1 +"); "While a b" is valid in cscript - b starts the next statement (issue #422 T4)
                    StatementHandler.ThrowIfTheExpressionIsInvalid(tokensInCondition, tokens[0], adjacentMessage: null);
                    tokens.RemoveAt(0);
                    break;
                }
                IToken tokenCondition = getTokenAtomOrDateStringLiteralOnly(tokens, 0);
                tokensInCondition.Add(tokenCondition);
                tokens.RemoveAt(0);
            }
            var conditionStatement = new CodeExpression(tokensInCondition);

            // Get block content
            var codeBlockHandler = new CodeBlockHandler(["WEND"]);
            var blockContent = codeBlockHandler.Process(tokens, out string[]? endSequenceMet);
            if (endSequenceMet == null)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedWend, blockStart, null);

            // Remove end sequence tokens
            tokens.RemoveRange(0, endSequenceMet.Length);
            if (tokens.Count > 0)
            {
                if (tokens[0] is AbstractEndOfStatementToken)
                    tokens.RemoveAt(0);
                else
                    throw new InvalidOperationException("EndOfStatementToken missing after WHILE");
            }

            // Return code block instance
            // - Note: While DO..LOOP support EXIT DO, WHILE..WEND loops have no corresponding exit statement (so supportsExit is false)
            return new DoBlock(conditionStatement, isPreCondition: true, doUntil: false, supportsExit: false, statements: blockContent, lineIndexOfStartOfConstruct: lineIndexOfStartOfConstruct);
        }
    }
}
