using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class SelectHandler : AbstractBlockHandler
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            if (tokens == null)
            {
                throw new ArgumentNullException(nameof(tokens));
            }

            if (tokens.Count == 0)
            {
                return null;
            }

            if (!checkAtomTokenPattern(tokens, ["SELECT", "CASE"], false))
            {
                return null;
            }

            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            // Trim out "SELECT CASE" tokens
            tokens.RemoveRange(0, 2);

            // Grab content for the case codeExpression
            List<IToken> expressionTokens = new List<IToken>();
            for (int index = 0; index < tokens.Count; index++)
            {
                IToken token = getToken(tokens, index, null);
                if (isEndOfStatement(token))
                {
                    // a value that is missing is "Syntax error" ("Select Case", "Select Case a +" - issue #422 T4)
                    StatementHandler.ThrowIfTheExpressionIsInvalid(expressionTokens, token, adjacentMessage: null);

                    // Remove codeExpression tokens (plus end-of-statement) from stream
                    tokens.RemoveRange(0, expressionTokens.Count + 1);
                    break;
                }

                if (index >= 1)
                {
                    // VBScript: Select Case hlObj.GetValue("CaseClassificationAttribute.Priority",0,0,0,0)
                    // Test: XSelectCaseOnCall1
                    expressionTokens.Add(token);
                }
                else
                {
                    // Add token to codeExpression (must be Atom or String)
                    expressionTokens.Add(getTokenAtomOrDateStringLiteralOnly(tokens, index));
                }
            }

            // Look for the first CASE entry (note: it's allowable for there to be no
            // CASE entries at all, and case entries can be empty). It is also valid
            // to have comments outside of the CASE entries, though no other tokens
            // are valid in those areas.
            List<CommentStatement> openingComments = new List<CommentStatement>();
            List<IToken> tokensIgnored = new List<IToken>();
            for (int index = 0; index < tokens.Count; index++)
            {
                IToken token = tokens[index];
                if (token is CommentToken)
                {
                    openingComments.Add(new CommentStatement(token.Content, token.LineIndex));
                }
                else if (token is AbstractEndOfStatementToken)
                {
                    // Ignore blank lines
                    tokensIgnored.Add(token);
                }
                else if (token is AtomToken)
                {
                    if (token.Content.Equals("CASE", StringComparison.OrdinalIgnoreCase))
                    {
                        break;
                    }
                    else if (token.Content.Equals("END", StringComparison.OrdinalIgnoreCase))
                    {
                        if (index == (tokens.Count - 1))
                        {
                            throw new InvalidOperationException("Error processing SELECT CASE block - reached end of token stream");
                        }

                        IToken tokenNext = tokens[index + 1];
                        if (!(tokenNext is AtomToken))
                        {
                            throw new InvalidOperationException("Error processing SELECT CASE block - reached END followed invalid token [" + tokenNext.GetType().ToString() + "]");
                        }

                        if (!tokenNext.Content.Equals("SELECT", StringComparison.OrdinalIgnoreCase))
                        {
                            throw new InvalidOperationException("Error processing SELECT CASE block - reached non-SELECT END tokens");
                        }

                        break;
                    }
                    else
                    {
                        throw StatementHandler.ErrorAt(StatementHandler.SyntaxError, token, null); // a statement before the first Case (issue #422)
                    }
                }
                else
                {
                    // a statement before the first Case is "Syntax error", as VBScript - it was a message of Skrypton (issue #422)
                    throw StatementHandler.ErrorAt(StatementHandler.SyntaxError, token, null);
                }
            }
            tokens.RemoveRange(0, openingComments.Count + tokensIgnored.Count);
            if (tokens.Count == 0)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedEnd, blockStart, null); // no Case and no End Select: not closed (issue #422)

            // Unless we hit "END SELECT" straight away, process CASE blocks
            SelectBlock.CaseBlockElseSegment? caseElseContent = null;
            List <SelectBlock.CaseBlockSegment> content = new List<SelectBlock.CaseBlockSegment>();
            if (!tokens[0].Content.Equals("END", StringComparison.OrdinalIgnoreCase))
            {
                string[]? endSequenceMet;
                CodeBlockHandler codeBlockHandler = new CodeBlockHandler([["CASE"], ["END", "SELECT"]]);
                while (true)
                {
                    // The values of the CASE (issue #246): expressions separated by commas (Case 1 To 4, 7, Is > 9, x + 2, (x > 2)) up to the end of the
                    // statement - or up to a statement on the same line without a ":" (VBScript accepts "Case 1 hlObj.SetValue ..."): the values end where
                    // an operand follows an operand. "Case Else" may be followed by a statement on the same line too.
                    tokens.RemoveAt(0); // CASE
                    bool caseElse = (tokens.Count > 0) && (tokens[0] is AtomToken) && tokens[0].Content.Equals("ELSE", StringComparison.OrdinalIgnoreCase);
                    List<List<IToken>> exprValues = new List<List<IToken>>();
                    if (caseElse)
                    {
                        tokens.RemoveAt(0);
                    }
                    else
                    {
                        int valueTokenCount = GetCaseValuesLength(tokens);
                        if (valueTokenCount == 0)
                            throw new InvalidOperationException($"CASE block with no comparison value. Line:{tokens.FirstOrDefault()?.LineIndex}");
                        List<IToken> buffer = new List<IToken>();
                        int bracketDepth = 0;
                        foreach (IToken valueToken in tokens.Take(valueTokenCount))
                        {
                            if (valueToken is OpenBrace)
                                bracketDepth++;
                            else if (valueToken is CloseBrace)
                                bracketDepth--;
                            if ((bracketDepth == 0) && (valueToken is ArgumentSeparatorToken))
                            {
                                // a value that is missing is "Syntax error" where it was expected ("Case , 2", "Case 1, , 2", "Case 1 +", "Case Is > 1" -
                                // Is is not a value of Case in VBScript - issue #422 T4)
                                StatementHandler.ThrowIfTheExpressionIsInvalid(buffer, valueToken, adjacentMessage: null);
                                exprValues.Add(buffer);
                                buffer = new List<IToken>();
                            }
                            else
                            {
                                buffer.Add(valueToken);
                            }
                        }
                        StatementHandler.ThrowIfTheExpressionIsInvalid(buffer, (valueTokenCount < tokens.Count) ? tokens[valueTokenCount] : null, adjacentMessage: null); // "Case 1,"
                        exprValues.Add(buffer);
                        if (exprValues.Any(v => v.Count == 0))
                            throw new InvalidOperationException($"CASE block with an empty comparison value. Line:{tokens[0].LineIndex}");
                        tokens.RemoveRange(0, valueTokenCount);
                    }
                    if ((tokens.Count > 0) && (tokens[0] is AbstractEndOfStatementToken))
                        tokens.RemoveAt(0);

                    // Try to grab single CASE block content
                    List<ICodeBlock> blockContent = codeBlockHandler.Process(tokens, out endSequenceMet);
                    if (endSequenceMet == null)
                    {
                        throw StatementHandler.ErrorAt(StatementHandler.ExpectedEnd, blockStart, null);
                    }

                    // Add to CASE block list
                    if (caseElse)
                    {
                        // keep it for later . try recover from 'not last' see 'XSelectCaseEnd1'
                        if (caseElseContent == null)
                        {
                            caseElseContent = new SelectBlock.CaseBlockElseSegment(blockContent);
                        }
                        else
                        {
                            throw new InvalidOperationException($"CASE ELSE already specified. Line:{tokens.FirstOrDefault()?.LineIndex}");
                        }
                    }
                    else
                    {
                        List<CodeExpression> values = new List<CodeExpression>();
                        foreach (List<IToken> valueTokens in exprValues)
                        {
                            values.Add(new CodeExpression(valueTokens));
                        }

                        content.Add(new SelectBlock.CaseBlockExpressionSegment(values, blockContent));
                    }

                    // If we hit END SELECT then break out of loop, otherwise
                    // go back round to get the next block
                    if (endSequenceMet.Length == 2)
                    {
                        tokens.RemoveRange(0, endSequenceMet.Length);
                        if (tokens.Count > 0)
                        {
                            if (!(tokens[0] is AbstractEndOfStatementToken))
                            {
                                throw new InvalidOperationException("EndOfStatementToken missing after END FUNCTION");
                            }
                            else
                            {
                                tokens.RemoveAt(0);
                            }
                        }
                        break;
                    }

                }
            }

            if (caseElseContent != null)
            {
                content.Add(caseElseContent);
            }


            // All done!
            return new SelectBlock(new CodeExpression(expressionTokens), openingComments, content);
        }

        /// <summary>
        /// The number of tokens of the values of a CASE (after the CASE token): up to the end of the statement or a comment, or up to the first token of a
        /// statement on the same line - an operand that follows an operand outside of brackets (issue #246)
        /// </summary>
        private static int GetCaseValuesLength(List<IToken> tokens)
        {
            int bracketDepth = 0;
            bool expectOperand = true;
            int index = 0;
            for (; index < tokens.Count; index++)
            {
                IToken token = tokens[index];
                if ((bracketDepth == 0) && ((token is AbstractEndOfStatementToken) || (token is CommentToken)))
                    break;
                if (token is OpenBrace)
                {
                    bracketDepth++;
                    expectOperand = true;
                    continue;
                }
                if (token is CloseBrace)
                {
                    bracketDepth--;
                    expectOperand = false;
                    continue;
                }
                if (bracketDepth > 0)
                    continue;
                if ((token is ArgumentSeparatorToken) || (token is OperatorToken) || (token is MemberAccessorOrDecimalPointToken)
                || ((token is AtomToken) && token.Content.Equals("TO", StringComparison.OrdinalIgnoreCase)))
                {
                    expectOperand = true;
                    continue;
                }
                if (!expectOperand)
                    break; // a statement on the same line
                expectOperand = false;
            }
            return index;
        }
    }
}
