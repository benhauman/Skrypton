using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class RandomizeHandler : AbstractBlockHandler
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

            // Determine whether we've got a "RANDOMIZE" statement
            if (!checkAtomTokenPattern(tokens, "RANDOMIZE", false))
                return null;
            if ((tokens.Count > 1) && (tokens[1].Content == "="))
                return null; // an assignment to a variable Randomize ("Dim Randomize : Randomize = 2" - issue #422 F39)

            // Try to grab the tokens used to declare the seed (this is optional - if not specified, VBScript uses a time-based value). This
            // section will throw an exception if invalid tokens are encountered.
            var lineIndex = tokens[0].LineIndex; // We'll need this value, so get it before throwing any tokens away
            int tokensProcessed = 1;
            var seedTokens = new List<IToken>();
            for (int index = 1; index < tokens.Count; index++)
            {
                if (isEndOfStatement(tokens, index))
                {
                    tokensProcessed++;
                    break;
                }
                seedTokens.Add(getTokenAtomOrDateStringLiteralOnly(tokens, index));
                tokensProcessed++;
            }
            if ((seedTokens.Count == 2) && (seedTokens[0] is OpenBrace) && (seedTokens[1] is CloseBrace))
            {
                // Randomize may have optional brackets in its invocation - if it has a seed argument then this will be fine but if there
                // is no seed and there are brackets then the translator will get confused, so just strip them out in that case
                seedTokens.Clear();
            }

            // Pull processed tokens from stream and return statement
            tokens.RemoveRange(0, tokensProcessed);
            CodeExpression? seedIfAny = (seedTokens.Count == 0 ? null : new CodeExpression(seedTokens));
            return new RandomizeStatement(lineIndex, seedIfAny: seedIfAny);
        }
    }
}