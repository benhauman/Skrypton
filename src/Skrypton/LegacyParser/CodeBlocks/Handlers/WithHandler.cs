using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class WithHandler : AbstractBlockHandler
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

            if (!checkAtomTokenPattern(tokens, "WITH", matchCase: false))
                return null;
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            if (tokens.Count < 4)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedEnd, blockStart, null); // "With x" at the end: not closed

            // The WITH target will normally be a NameToken - eg. "WITH a" - but may also be wrapped in brackets - eg. "WITH (a)" - or may even
            // be another redirected reference (from an ancester WITH) - eg. "WITH .Item". We'll use the StatementHandler to determine what
            // content is part of the WITH target, but we don't directly require the returned Statement - we just needs its tokens (to
            // generate an ParsingExpression for the WithBlock).
            var token = getToken(tokens, offset: 1, allowedTokenTypes: new Type[] { typeof(OpenBrace), typeof(MemberAccessorOrDecimalPointToken), typeof(NameToken)
                , typeof(BuiltInFunctionToken)  // 'CreateObject' immediately after WITH. With accepts any object codeExpression! Test:CT130_ClientComputer_Dialog_567_Button1_Click
                , typeof(KeyWordToken) // With New RegExp (issue #254)
            });
            var targetTokensSource = tokens.Skip(1).ToList();
            var numberOfItemsInTargetTokensSource = targetTokensSource.Count;
            var target = new StatementHandler().Process(targetTokensSource) as Statement;
            if (target == null)
                throw new ArgumentException("The WITH target must be parseable as a (non-value-setting) statement");
            else if (target.CallPrefix == Statement.CallPrefixOptions.Present)
                throw new ArgumentException("The WITH target must be parseable as a statement without a CALL prefix");
            var numberOfItemsProcessedInTarget = numberOfItemsInTargetTokensSource - targetTokensSource.Count;
            tokens.RemoveRange(0, 1 + numberOfItemsProcessedInTarget); // Remove the "WITH" plus the tokens in the target reference

            // Get block content
            var codeBlockHandler = new CodeBlockHandler(["END", "WITH"]);
            var blockContent = codeBlockHandler.Process(tokens, out string[]? endSequenceMet);
            if (endSequenceMet == null)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedEnd, blockStart, null);

            // Remove end sequence tokens
            tokens.RemoveRange(0, endSequenceMet.Length);
            if (tokens.Count > 0)
            {
                if (tokens[0] is AbstractEndOfStatementToken)
                    tokens.RemoveAt(0);
                else
                    throw new InvalidOperationException("EndOfStatementToken missing after END WITH");
            }

            // Return code block instance
            return new WithBlock(new CodeExpression(target.Tokens.ToArray()), blockContent);
        }
    }
}
