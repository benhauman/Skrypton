using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.StageTwoParser.TokenCombining.NumberRebuilding.States
{
    internal sealed class GotSomeDecimalNumberContent : IAmLookingForNumberContent
    {
        public static GotSomeDecimalNumberContent Instance { get { return new GotSomeDecimalNumberContent(); } }
        private GotSomeDecimalNumberContent() { }

        public TokenProcessResult Process(IReadOnlyCollection<IToken> tokens, PartialNumberContent numberContent)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (numberContent == null)
                throw new ArgumentNullException(nameof(numberContent));

            var token = tokens.First();
            if (token == null)
                throw new ArgumentException("Null reference encountered in tokens set");

            // If we've already got tokens describing a decimal number and we encounter another decimal point then things are going badly
            // (this can't represent a valid number)
            if (token.Is<MemberAccessorOrDecimalPointToken>())
                throw new InvalidOperationException("Encountered a MemberAccessorOrDecimalPointToken while part way through processing a decimal value - invalid content");

            // If we hit a numeric token, though, then things ARE going well and we can conclude the number search and incorporate the current token
            if ((token is NumericValueToken) && !CommonUtilities.IsAfterWhiteSpace(numberContent.Tokens.Last(), token)) // not "1. 5"
            {
                var numbericValueToken = numberContent.AddToken(token).TryToExpressNumericValueTokenFromCurrentTokens();
                if (numbericValueToken == null)
                    throw new InvalidOperationException("numberContent should describe a number, null was returned from TryToExpressNumberFromTokens - invalid content");
                return new TokenProcessResult(
                    new PartialNumberContent(),
                    new[] { numbericValueToken },
                    CommonUtilities.GetDefaultProcessor(tokens)
                );
            }
            else
            {
                // If we hit any other token then hopefully things have gone well and we extracted a number, but not have processed the current
                // token (we don't have to try to process it as number content since it's not valid for two number tokens to exist adjacently)
                var numbericValueToken = numberContent.TryToExpressNumericValueTokenFromCurrentTokens();
                if (numbericValueToken == null)
                {
                    if ((numberContent.Tokens.Count() == 1) && numberContent.Tokens.Single().Is<MemberAccessorOrDecimalPointToken>())
                    {
                        // If we've hit what appears to be a decimal point, but it's the current token does not result in a successful numeric
                        // parse, then presumably it's actually a property or method access within a "WITH" construct. As such, don't try to
                        // treat it as numeric content - return the tokens as "processed" (meaning there is no NumberRebuilder processing
                        // to be done to them).
                        return new TokenProcessResult(
                            new PartialNumberContent(),
                            new[] { numberContent.Tokens.Single(), token },
                            CommonUtilities.GetDefaultProcessor(tokens)
                        );
                    }
                    else
                        throw new InvalidOperationException("numberContent should describe a number, null was returned from TryToExpressNumberFromTokens - invalid content");
                }
                return new TokenProcessResult(
                    new PartialNumberContent(),
                    new[] { numbericValueToken, token },
                    CommonUtilities.GetDefaultProcessor(tokens)
                );
            }
        }
    }
}
