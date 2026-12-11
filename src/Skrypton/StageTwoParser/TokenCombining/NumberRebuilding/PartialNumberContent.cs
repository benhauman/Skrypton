using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.StageTwoParser.TokenCombining.NumberRebuilding
{
    public class PartialNumberContent
    {
        public PartialNumberContent(IEnumerable<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));

            Tokens = tokens.ToList().AsReadOnly();
            if (Tokens.Any(t => t == null))
                throw new ArgumentException("Null reference encountered in tokens set");
            if (Tokens.Any(t => !IsValidToken(t)))
                throw new ArgumentException("The only allowable tokens are minus sign OperatorTokens, numeric AtomTokens and MemberAccessorOrDecimalPointTokens");
        }
        public PartialNumberContent() : this([]) { }

        /// <summary>
        /// This will never be null nor contain any null references. All tokens will be a MemberAccessorOrDecimalPointTokens, of a minus sign OperatorToken or
        /// a NumericValueToken - when flattened into a string, they will always be parseable into a numeric value.
        /// </summary>
        public IEnumerable<IToken> Tokens { get; private set; }

        /// <summary>
        /// If this returns a number then all of the tokens represented by this instance will be used to describe it. If this returns null then this was only
        /// a partial attempt at constructing a number and, if there are are no more tokens to process, then all of the tokens may be pulled back out as
        /// unprocessed
        /// </summary>
        public NumericValueToken? TryToExpressNumericValueTokenFromCurrentTokens()
        {
            double value;
            var combinedTokenContent = string.Join("", Tokens.Select(t => t.Content));
            if (combinedTokenContent.StartsWith("--", StringComparison.Ordinal))
                combinedTokenContent = combinedTokenContent.Substring(2); // the negation of a negative literal (-&H8000 is 32768 - issue #169)
            else if ((Tokens.Skip(1).Any()) && (combinedTokenContent == "-2147483648"))
                combinedTokenContent += ".0"; // VBScript negates the literal 2147483648, a Double (&H80000000 is the Long -2147483648) - issue #241
            if (double.TryParse(combinedTokenContent, out value))
                return new NumericValueToken(combinedTokenContent.ToUpperX(), Tokens.First().LineIndex).WithColumnOf(Tokens.First()); // the column of its first token (issue #422 T4)
            return null;
        }

        /// <summary>
        /// This will return a new instance with a new token set consisting of the current instance's tokens and that specified by the token argument
        /// </summary>
        public PartialNumberContent AddToken(IToken token)
        {
            if (token == null)
                throw new ArgumentNullException(nameof(token));
            if (!IsValidToken(token))
                throw new ArgumentException("The only allowable tokens are minus sign OperatorTokens, numeric AtomTokens and MemberAccessorOrDecimalPointTokens");

            return new PartialNumberContent(Tokens.Concat(new[] { token }));
        }

        private static bool IsValidToken(IToken token)
        {
            if (token == null)
                throw new ArgumentNullException(nameof(token));

            return token.IsMinusSignOperator() || (token is NumericValueToken) || token.Is<MemberAccessorOrDecimalPointToken>();
        }
    }
}
