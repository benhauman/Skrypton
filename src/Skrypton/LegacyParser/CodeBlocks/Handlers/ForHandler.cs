using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class ForHandler : AbstractBlockHandler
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

            // Determine whether we've got a "FOR" or "FOR EACH" block
            if (checkAtomTokenPattern(tokens, ["FOR", "EACH"], false))
                return HandleForEach(tokens);
            else if (checkAtomTokenPattern(tokens, ["FOR"], false))
                return HandleForStandard(tokens);
            return null;
        }

        private static ForEachBlock HandleForEach(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));

            if (!checkAtomTokenPattern(tokens, ["FOR", "EACH"], false))
                throw new ArgumentException("Invalid tokens - doesn't start FOR EACH");
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            StatementHandler.ThrowIfNotAName((tokens.Count > 2) ? tokens[2] : null, tokens[1]); // "For Each Sub In" (issue #422 F38)
            if (!checkAtomTokenPattern(tokens, 3, ["IN"], false))
                throw new ArgumentException("Invalid tokens - doesn't start have IN keyword");
            if (!(tokens[2] is AtomToken))
                throw new ArgumentException("Invalid content - variable name is not AtomToken");

            // Grab loop variable name
            var loopVarToken = tokens[2];

            // Grab loop "base" (the collection to be looped through)
            List<IToken> loopSrc = getExpressionContent(tokens, 4);
            StatementHandler.ThrowIfTheExpressionIsInvalid(loopSrc, TokenAt(tokens, 4 + loopSrc.Count), StatementHandler.ExpectedEndOfStatement); // "For Each a In", "For Each a In b 1" (issue #422 T4)

            // Removed process content (loopSrc tokens + FOR + EACH + loopVar + IN + end-of-statement)
            if (!isEndOfStatement(tokens, loopSrc.Count + 4))
                throw new ArgumentException("Invalid content - didn't encounter end-of-statement after FOR EACH declaration");
            tokens.RemoveRange(0, loopSrc.Count + 5);

            // Get block content
            var blockContent = getForBlockContent(tokens, blockStart);
            return new ForEachBlock(
                new NameToken(false, loopVarToken.ContentUpperX(), loopVarToken.LineIndex),
                new CodeExpression(loopSrc),
                blockContent
            );
        }

        private static ForBlock HandleForStandard(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));

            if (!checkAtomTokenPattern(tokens, ["FOR"], false))
                throw new ArgumentException("Invalid tokens - doesn't start FOR EACH");
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            StatementHandler.ThrowIfNotAName((tokens.Count > 1) ? tokens[1] : null, tokens[0]); // "For If = 1" (issue #422 F38)
            if (!checkAtomTokenPattern(tokens, 2, ["="], false))
                throw new ArgumentException("Invalid tokens - doesn't start have \"=\" comparison");
            if (!(tokens[2] is AtomToken))
                throw new ArgumentException("Invalid content - variable name is not AtomToken");

            // Grab loop variable name
            var loopVarToken = tokens[1];

            // Grab "from" codeExpression - the values are checked as cscript (issue #422 T4): a value that is missing is "Syntax error" ("For i = To 2",
            // "For i = 1 To", "Step" at the end), a start value without To or two values next to each other in it "Expected 'To'" ("For i = 1",
            // "For i = 1 2 To 3"), two values in the end or the step value "Expected end of statement"
            List<IToken> loopFrom = getExpressionContent(tokens, 3, "TO");
            IToken? afterFrom = TokenAt(tokens, 3 + loopFrom.Count);
            StatementHandler.ThrowIfTheExpressionIsInvalid(loopFrom, afterFrom, StatementHandler.ExpectedTo);
            if (!(afterFrom is AtomToken) || !afterFrom.Content.Equals("TO", StringComparison.OrdinalIgnoreCase))
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedTo, afterFrom, loopFrom.LastOrDefault() ?? tokens[2]);

            // Grab "to" codeExpression
            List<IToken> loopTo = getExpressionContent(tokens, 4 + loopFrom.Count, "STEP");
            StatementHandler.ThrowIfTheExpressionIsInvalid(loopTo, TokenAt(tokens, 4 + loopFrom.Count + loopTo.Count), StatementHandler.ExpectedEndOfStatement);

            // Ensure we hit either end-of-statement or "STEP"??
            if (tokens.Count < 4 + loopFrom.Count + loopTo.Count)
                throw new ArgumentException("Insufficient token content");
            IToken tokenNext = tokens[4 + loopFrom.Count + loopTo.Count];
            List<IToken>? stepExpr;
            if (tokenNext is AbstractEndOfStatementToken)
            {
                stepExpr = null;
            }
            else
            {
                stepExpr = getExpressionContent(tokens, 5 + loopFrom.Count + loopTo.Count);
                StatementHandler.ThrowIfTheExpressionIsInvalid(stepExpr, TokenAt(tokens, 5 + loopFrom.Count + loopTo.Count + stepExpr.Count), StatementHandler.ExpectedEndOfStatement);
            }

            // Remove processed tokens then get block content
            tokens.RemoveRange(0, 1); // "FOR"
            tokens.RemoveRange(0, 1); // loopVar
            tokens.RemoveRange(0, 1); // "="
            tokens.RemoveRange(0, loopFrom.Count);
            tokens.RemoveRange(0, 1); // "TO"
            tokens.RemoveRange(0, loopTo.Count);
            if (stepExpr != null)
            {
                tokens.RemoveRange(0, 1); // "STEP"
                tokens.RemoveRange(0, stepExpr.Count);
            }
            tokens.RemoveRange(0, 1); // End-of-statement
            var blockContent = getForBlockContent(tokens, blockStart);

            // All done!
            return new ForBlock(
                new NameToken(false, loopVarToken.ContentUpperX(), loopVarToken.LineIndex),
                new CodeExpression(loopFrom),
                new CodeExpression(loopTo),
                (stepExpr == null ? null : new CodeExpression(stepExpr)),
                blockContent
            );
        }

        private static List<IToken> getExpressionContent(List<IToken> tokens, int offset, string? endMarkerContent)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if ((offset < 0) || (offset >= tokens.Count))
                throw new ArgumentException("Invalid offset value [" + offset.ToString(CultureInfo.InvariantCulture) + "]");
#pragma warning disable CA1820 // Test for empty strings using string length
            if ((endMarkerContent != null) && (endMarkerContent.Trim() == ""))
                throw new ArgumentException("Blank endMarkerContent value - null is acceptable, blank is not");
#pragma warning restore CA1820 // Test for empty strings using string length
            List<IToken> exprTokens = new List<IToken>();
            for (int index = offset; index < tokens.Count; index++)
            {
                if (tokens[index] is AbstractEndOfStatementToken)
                    break;
                IToken token = getTokenAtomOrDateStringLiteralOnly(tokens, index);
                if ((token is AtomToken) && (endMarkerContent != null))
                {
                    if (((AtomToken)token).Content.Equals(endMarkerContent, StringComparison.OrdinalIgnoreCase))
                        break;
                }
                exprTokens.Add(token);
            }
            return exprTokens;
        }
        private static IToken? TokenAt(List<IToken> tokens, int index) => (index < tokens.Count) ? tokens[index] : null;

        private static List<IToken> getExpressionContent(List<IToken> tokens, int offset)
        {
            return getExpressionContent(tokens, offset, null);
        }

        /// <summary>
        /// Note: The "FOR.." OR "FOR EACH".. content should have been removed from the
        /// token stream before calling this method
        /// </summary>
        private static List<ICodeBlock> getForBlockContent(List<IToken> tokens, IToken blockStart)
        {
            CodeBlockHandler codeBlockHandler = new CodeBlockHandler(["NEXT"]);
            List<ICodeBlock> blockContent = codeBlockHandler.Process(tokens, out string[]? endSequenceMet);
            if (endSequenceMet == null)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedNext, blockStart, null);

            // Remove end sequence tokens
            tokens.RemoveRange(0, endSequenceMet.Length);
            if (tokens.Count > 0)
            {
                if (tokens[0] is AbstractEndOfStatementToken)
                    tokens.RemoveAt(0);
                else
                    throw new InvalidOperationException("EndOfStatementToken missing after NEXT");
            }

            // Return code block instance
            return blockContent;
        }
    }
}
