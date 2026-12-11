using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.StageTwoParser.TokenCombining.NumberRebuilding.States
{
    internal static class CommonUtilities
    {
        /// <summary>
        /// If a processor has encountered a token that has invalidated the assumptions it was making that it would be able to rebuild a number
        /// token, then it can pass the current tokens and PartialNumberContent to this to get back a TokenProcessResult which will return the
        /// unprocessed token content and select an appropriate processor to restart with.
        /// </summary>
        public static TokenProcessResult Reset(IEnumerable<IToken> tokens, PartialNumberContent numberContent)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (numberContent == null)
                throw new ArgumentNullException(nameof(numberContent));

            var token = tokens.First();
            if (token == null)
                throw new ArgumentException("Null reference encountered in tokens set");

            return new TokenProcessResult(
                new PartialNumberContent([]),
                numberContent.Tokens.Concat(new[] { token }),
                GetDefaultProcessor(tokens)
            );
        }

        public static IAmLookingForNumberContent GetDefaultProcessor(IEnumerable<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));

            var token = tokens.First();
            if (token == null)
                throw new ArgumentException("Null reference encountered in tokens set");

            return CouldPrecedeDecimalPointOrNegativeSign(token)
                ? (IAmLookingForNumberContent)PeriodOrMinusSignOrNumberCouldIndicateStartOfNumber.Instance
                : NoNumberContentYet.Instance;
        }

        /// <summary>
        /// Is there white space between the two tokens of a line (both with their column)? A "." with white space before or after it is not the
        /// decimal point of a number: "x = 1 .5" and "x = 1. 5" are two values (VBScript error "Expected end of statement" - issue #422 T4)
        /// </summary>
        public static bool IsAfterWhiteSpace(IToken previous, IToken token)
        {
            if (previous == null)
                throw new ArgumentNullException(nameof(previous));
            if (token == null)
                throw new ArgumentNullException(nameof(token));
            int previousColumn = previous.GetColumnIndex();
            int column = token.GetColumnIndex();
            return (previousColumn >= 0) && (column >= 0) && (previous.LineIndex == token.LineIndex) && (column > previousColumn + previous.Content.Length);
        }

        private static bool CouldPrecedeDecimalPointOrNegativeSign(IToken token)
        {
            if (token == null)
                throw new ArgumentNullException(nameof(token));

            // Note: The "Is" method requires a precise match, which is why Is<ComparisonOperatorToken> is required as well as Is<OperatorToken>
            return (token.Is<OpenBrace>() || token.Is<OperatorToken>() || token.Is<ComparisonOperatorToken>() || token.Is<KeyWordToken>());
        }
    }
}
