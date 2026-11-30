using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;
using Skrypton.LegacyParser.CodeBlocks.Handlers;

namespace Skrypton.LegacyParser.ContentBreaking
{
    public static class TokenBreaker
    {
        private const string TokenBreakChars = ",.*&+-/\\=!(){}[]<>:;^\n"; // "^" too: 2^3 (issue #218)

        /// <summary>
        /// Break down an UnprocessedContentToken into a combination of AtomToken and AbstractEndOfStatementToken references. This will never return null nor a set
        /// containing any null references.
        /// </summary>
        public static IReadOnlyCollection<IToken> BreakUnprocessedToken(UnprocessedContentToken token)
        {
#pragma warning disable CA1820 // Test for empty strings using string length
            if (token == null)
                throw new ArgumentNullException(nameof(token));

            var lineIndex = token.LineIndex;
            var buffer = "";
            var content = token.Content;
            var tokens = new List<IToken>();
            bool? last_chr0IsWhitespace = null;
            for (var index = 0; index < content.Length; index++)
            {
                string debug_remaining_text = content.Substring(index);
                string chr = content.Substring(index, 1);
                bool chr0IsWhitespace = char.IsWhiteSpace(chr, 0);
                if (char.IsWhiteSpace(chr, 0) && (chr != "\n"))
                {
                    // If we've found a (non-line-return) whitespace character, push content retrieved from the token so far (if any), into a fresh token on the
                    // list and clear the buffer to accept following data.
                    if (buffer != "")
                    {
                        var tkn = AtomToken.GetNewToken(buffer.ToUpperX(), hasLeadingWhiteSpace: true, lineIndex);
                        var prevToken = tokens.LastOrDefault();
                        tokens.Add(tkn);
                        //if (prevToken is MemberAccessorOrDecimalPointToken && tkn is NameToken)
                        if (buffer == "") // false
                        {
                            tokens.Add(new WhiteSpaceToken(lineIndex)); //  inside of a WITH statement:  .MethodX .PropertyA
                        }
                    }
                    buffer = "";
                }
                else
                {
                    bool characterIsTokenBreaker;
                    if (TokenBreakChars.Contains(chr, StringComparison.Ordinal))
                    {
                        characterIsTokenBreaker = true;
                    }
                    else if (chr == "_")
                    {
                        // An underscore is a line return continuation character if it follows whitespace, but it must be part of a variable name if it is not
                        // preceded by whitespace (and line return continuation is a token-breaker, as opposed to an underscore that is part of the current
                        // token)
                        characterIsTokenBreaker = (index > 0) && char.IsWhiteSpace(content, index - 1);
                    }
                    else
                    {
                        characterIsTokenBreaker = false;
                    }

                    if (characterIsTokenBreaker)
                    {
                        // If the current character is a "&" then it may be a string concatenation or it may be the start of a hex number (eg. "&h001"), if it's
                        // the latter then we want to represent the content as a single token "&h001" not break the "&" out.
                        if ((chr == "&") && (index <= (content.Length - 3)))
                        {
                            var chrNext = content.Substring(index + 1, 1);
                            var chrNextNext = content.Substring(index + 2, 1);
                            if ((chrNext.Equals("H", StringComparison.OrdinalIgnoreCase) && ("0123456789ABCDEFabcdef".Contains(chrNextNext, StringComparison.Ordinal))) // eg. &HDFFC (issue #169)
                                || (chrNext.Equals("O", StringComparison.OrdinalIgnoreCase) && ("01234567".Contains(chrNextNext, StringComparison.Ordinal)))) // octal, eg. &O177777
                            {
                                buffer += chr;
                                continue;
                            }
                        }

                        // The sign of the exponent of a number belongs to the number: 1E-5, 1.5E+3, .5e-1 (issue #217) - the buffer is the digits (after a decimal
                        // point, which is a token of its own) followed by "E"
                        if (((chr == "-") || (chr == "+")) && (buffer.Length > 1) && ((buffer[buffer.Length - 1] == 'E') || (buffer[buffer.Length - 1] == 'e')) && buffer.Substring(0, buffer.Length - 1).All(char.IsDigit))
                        {
                            buffer += chr;
                            continue;
                        }

                        // A "&" straight after the digits of a hex / octal number makes it a Long (eg. "&H8000&" - issue #169)
                        if ((chr == "&") && (buffer.Length > 2) && (buffer.StartsWith("&H", StringComparison.OrdinalIgnoreCase) || buffer.StartsWith("&O", StringComparison.OrdinalIgnoreCase))
                            && !buffer.EndsWith("&", StringComparison.Ordinal))
                        {
                            buffer += chr;
                            continue;
                        }

                        // If we've found another "break" character (which means a token split is identified, but that we want to keep the break character itself,
                        // unlike with whitespace breaks), then do similar to above.
                        if (buffer != "")
                        {
                            IToken newTkn = AtomToken.GetNewToken(buffer.ToUpperX(), last_chr0IsWhitespace ?? false, lineIndex);
                            tokens.Add(newTkn);
                        }

                        bool hasLeadingWhiteSpace;
                        if (last_chr0IsWhitespace != null && last_chr0IsWhitespace.Value && !chr.ToUpperX().containsWhiteSpace() && AtomToken.isMemberAccessorUpper(chr.ToUpperX())) // isMemberAccessorUpper
                        {
                            IToken? lastTokenIfAny = tokens.LastOrDefault();
                            if (lastTokenIfAny == null)
                            {
                                hasLeadingWhiteSpace = false;
                            }
                            else
                            {
                                if (lastTokenIfAny is NameToken)
                                {
                                    hasLeadingWhiteSpace = true; // VBScript:
                                }
                                else if (lastTokenIfAny is KeyWordToken kw && kw.KeyWordId == KnownKeyWordId.KeywordSet)
                                {
                                    hasLeadingWhiteSpace = true; // VBScript: Set .ActiveConnection = oConn
                                }
                                else
                                {
                                    hasLeadingWhiteSpace = false;
                                }
                            }
                        }
                        else
                        {
                            hasLeadingWhiteSpace = false;// last_chr0IsWhitespace ?? false;
                        }

                        if (chr == "=" && tokens.Count > 0 && tokens[tokens.Count - 1] is ComparisonOperatorToken cmpToken && (cmpToken.ContentUpperX().UpperText == "<" || cmpToken.ContentUpperX().UpperText == ">"))
                        {
                            // replace ('<' with '<=') or ('>' with '>=')
                            tokens.RemoveRange(tokens.Count - 1, 1); // remove last
                            string cmpText = cmpToken.Content + "=";
                            tokens.Add(AtomToken.GetNewToken(new StringUpper(cmpText), hasLeadingWhiteSpace, cmpToken.LineIndex));
                        }
                        else
                        {
                            tokens.Add(AtomToken.GetNewToken(chr.ToUpperX(), hasLeadingWhiteSpace, lineIndex));
                        }
                        buffer = "";
                    }
                    else
                    {
                        buffer += chr;
                    }
                }
                if (chr == "\n")
                {
                    lineIndex++;
                }

                last_chr0IsWhitespace = chr0IsWhitespace;
            }// while
            if (buffer != "")
            {
                tokens.Add(AtomToken.GetNewToken(buffer.ToUpperX(), hasLeadingWhiteSpace: false, lineIndex));
            }
#pragma warning restore CA1820 // Test for empty strings using string length

            // Handle ignore-line-return / end-of-statement combinations
            tokens = handleLineReturnCancels(tokens);

            return tokens;
        }

        /// <summary>
        /// Look for any "_" character AtomTokens and ensure they are followed by a line return - if so, drop both (if not, raise exception - invalid VBScript)
        /// </summary>
        private static List<IToken> handleLineReturnCancels(List<IToken> tokens)
        {
            var tokensOut = new List<IToken>();
            for (int index = 0; index < tokens.Count; index++)
            {
                var token = tokens[index];
                if ((token is AtomToken) && (token.Content == "_"))
                {
                    // Ensure followed by line return, then ignore both tokens
                    if (index == (tokens.Count - 1))
                        throw new InvalidOperationException($"Encountered line-return cancellation that isn't followed by a line return - invalid. Line:{token.LineIndex}");
                    var tokenNext = tokens[index + 1];
                    if (!(tokenNext is EndOfStatementNewLineToken))
                        throw new InvalidOperationException($"Encountered line-return cancellation that isn't followed by a line return - invalid. Line:{token.LineIndex}. Next ({tokenNext.LineIndex} {tokenNext.GetType().Name}):{tokenNext.Content}");
                    index++;
                }
                else
                    tokensOut.Add(token);
            }
            return tokensOut;
        }
    }
}
