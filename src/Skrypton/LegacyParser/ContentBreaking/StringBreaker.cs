using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Skrypton.LegacyParser.ContentBreaking
{
    public static class StringBreaker
    {
        private static char[] _whiteSpaceCharsExceptLineReturn
            = Enumerable.Range((int)char.MinValue, (int)char.MaxValue)
                .Select(v => (char)v)
                .Where(c => (c != '\n') && char.IsWhiteSpace(c))
                .ToArray();

        /// <summary>
        /// We don't know what culture the translated program will be running in, so we can't do full date literal validation here (if we're running the
        /// translation process in English then #1 May 2015# will be a valid date, but if the translated program runs in French then it won't be). With
        /// VBScript, date literals will be parsed each time the script is read and a syntax error raised if any of them are invalid, before any of the
        /// script is executed - this means that the script may behave differently in different cultures. This means that we can not assume any culture
        /// here and so can't fully verify date literals if they have a month name in them. What we CAN do is check the validity of date literals that
        /// are composed solely of numeric segments and we can check for some invalid date literals that contain month names (eg. #May June# is invalid
        /// since there are TWO months and #42 May 99# is invalid since the numbers 42 and 99 can not be used in any combination to represent a valid
        /// date). We can do this by returning 1 for any month name. It won't catch invalid dates such as "30 Feb 2012" and it won't catch invalid month
        /// names, but it's better than nothing. This compromise means that runtime checks are required at the start of the translated program, ensuring
        /// that an exception is raised before any work is performed if there are any invalid date literals present, considering the runtime culture.
        /// </summary>
        private static DateParser CreateLimitedDateParser(CultureInfo culture) => new DateParser(monthNameTranslator: new DateParser.DateMonthNameTranslatorLimited(culture, (monthName, idx) => 1), defaultYearOverride: 2015);

        public static IEnumerable<IToken> TestSegmentStringTest(CultureInfo culture, string scriptContent)
        {
            return SegmentString(culture, scriptContent);
        }
        /// <summary>
        /// Break down scriptContent into a combination of StringToken, CommentToken, UnprocessedContentToken and EndOfStatementNewLine instances (the
        /// end of statement tokens will not have been comprehensively handled).  This will never return null nor a set containing any null references.
        /// The first line of scriptContent has the line index firstLineIndex (a part of a program - issue #464).
        /// </summary>
        internal static List<IToken> SegmentString(CultureInfo culture, string scriptContent, int firstLineIndex = 1)
        {
            if (scriptContent == null)
                throw new ArgumentNullException(nameof(scriptContent));

            DateParser limitedDateParser = CreateLimitedDateParser(culture);

            // Normalise line returns
            scriptContent = scriptContent.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');

            int index = 0;
            StringBuilder tokenContent = new StringBuilder(); // a builder: appending a character to a string was quadratic in the length of the code between strings and comments (issue #464)
            List<IToken> tokens = new List<IToken>();
            int lineIndex = firstLineIndex;
            int lineIndexForStartOfContent = firstLineIndex;
            while (index < scriptContent.Length)
            {
                string chr = scriptContent.Substring(index, 1);

                // Check for comment
                bool isComment;
                if (chr == "'")
                {
                    isComment = true;
                }
                else if (index <= (scriptContent.Length - 3))
                {
                    string threeChars = scriptContent.Substring(index, 3);
                    char? fourthChar = (index == scriptContent.Length - 3) ? (char?)null : scriptContent[index + 3];
                    if (threeChars.Equals("REM", StringComparison.OrdinalIgnoreCase)
                    && ((fourthChar == null) || _whiteSpaceCharsExceptLineReturn.Contains(fourthChar.Value)))
                    {
                        isComment = true;
                        index += 2;
                    }
                    else
                    {
                        isComment = false;
                    }
                }
                else
                {
                    isComment = false;
                }

                if (isComment)
                {
                    // Store any previous token content
                    bool isInlineComment;
#pragma warning disable CA1820 // Test for empty strings using string length
                    if (tokenContent.Length != 0)
                    {
                        // If there has been any one the same line as this comment, then this is an inline comment
                        string contentAfterLastLineReturn = tokenContent.ToString().Split('\n').Last();
                        isInlineComment = (contentAfterLastLineReturn.Trim() != "");
                        tokens.Add(new UnprocessedContentToken(tokenContent.ToString(), lineIndexForStartOfContent));
                        tokenContent.Clear();
                    }
                    else
                    {
                        isInlineComment = false;
                    }
#pragma warning restore CA1820 // Test for empty strings using string length

                    // Move past comment marker and look for end of comment (end of the line) then store in a CommentToken instance
                    // - Note: Always want an EndOfStatementNewLineToken to appear before comments, so ensure this is the case (if the previous token was
                    //   a Comment it doesn't matter, if the previous statement was a String we'll definitely need an end-of-statement, if the previous
                    //   was Unprocessed, we only need end-of-statement if the content didn't end with a line-return)
                    lineIndexForStartOfContent = lineIndex;
                    index++;
                    int breakPoint = scriptContent.IndexOf('\n', index);
                    if (breakPoint == -1)
                    {
                        breakPoint = scriptContent.Length;
                    }

                    if (tokens.Count > 0)
                    {
                        IToken? prevToken = tokens[tokens.Count - 1];
                        if (prevToken is UnprocessedContentToken)
                        {
                            // UnprocessedContentToken MAY conclude with end-of-statement content, we'll need to check
                            if (!prevToken.Content.TrimEnd(_whiteSpaceCharsExceptLineReturn).EndsWith('\n', StringComparison.Ordinal))
                            {
                                tokens.RemoveAt(tokens.Count - 1);
                                string unprocessedContentToRecord = prevToken.Content.TrimEnd('\t', ' ');
#pragma warning disable CA1820 // Test for empty strings using string length
                                if (unprocessedContentToRecord != "")
                                {
                                    tokens.Add(new UnprocessedContentToken(unprocessedContentToRecord, prevToken.LineIndex));
                                    tokens.Add(new EndOfStatementSameLineToken(prevToken.LineIndex));
                                }
#pragma warning restore CA1820 // Test for empty strings using string length
                            }
                        }
                    }
                    if (tokens.Count != 0 && ((tokens.Last() is DateLiteralToken) || (tokens.Last() is StringToken)))
                    {
                        // Quoted literals (ie. string or date) CAN'T contain end-of-statement content so we'll definitely need an EndOfStatementNewLineToken
                        // Note: This has to be done after the above work in case there was a literal token then some whitespace (which is removed above)
                        // then a Comment. If the work above wasn't done before this check then "prevToken" would not be a StringToken, it would be the
                        // whitespace - but that would be removed and then the literal would be arranged right next to the Comment, without an end-
                        // of-statement token between them!
                        tokens.Add(new EndOfStatementSameLineToken(lineIndexForStartOfContent));
                    }
                    string commentContent = scriptContent.Substring(index, breakPoint - index);
                    if (isInlineComment)
                    {
                        tokens.Add(new InlineCommentToken(commentContent, lineIndexForStartOfContent));
                    }
                    else
                    {
                        tokens.Add(new CommentToken(commentContent, lineIndexForStartOfContent));
                    }

                    index = breakPoint;
                    lineIndex++;
                    lineIndexForStartOfContent = lineIndex;
                }

                // Check for string content
                else if (chr == "\"")
                {
                    // Store any previous token content
#pragma warning disable CA1820 // Test for empty strings using string length
                    if (tokenContent.Length != 0)
                    {
                        tokens.Add(new UnprocessedContentToken(tokenContent.ToString(), lineIndexForStartOfContent));
                        tokenContent.Clear();
                    }
#pragma warning restore CA1820 // Test for empty strings using string length

                    // Try to grab string content
                    lineIndexForStartOfContent = lineIndex;
                    int indexString = index + 1;
                    while (true)
                    {
                        if ((indexString >= scriptContent.Length) || (scriptContent[indexString] == '\n'))
                        {
                            // a string that is not closed on its line: "Unterminated string constant" (1033) at the end of the line, as VBScript - it was a
                            // message of Skrypton (issue #422)
                            int lineStart = scriptContent.LastIndexOf('\n', index) + 1;
                            int lineEnd = ((indexString > 0) && (indexString <= scriptContent.Length) && (scriptContent[indexString - 1] == '\r')) ? indexString - 1 : indexString;
                            throw CompilationErrorLine.WithColumn(
                                new SourceProcessingException(new SourceProcessingError(lineIndexForStartOfContent, CodeBlocks.Handlers.StatementHandler.UnterminatedStringConstant)),
                                lineIndexForStartOfContent,
                                lineEnd - lineStart);
                        }
                        chr = scriptContent.Substring(indexString, 1);

                        if (chr != "\"")
                        {
                            tokenContent.Append(chr);
                        }
                        else
                        {
                            // Quote character - is it doubled (ie. escaped quote)?
                            string? chrNext;
                            if (indexString < (scriptContent.Length - 1))
                            {
                                chrNext = scriptContent.Substring(indexString + 1, 1);
                            }
                            else
                            {
                                chrNext = null;
                            }

                            if (chrNext == "\"")
                            {
                                // Escaped quote: push past and add singe chr to content
                                indexString++;
                                tokenContent.Append('"');
                            }
                            else
                            {
                                // Non-escaped quote: string end
                                // a string literal is a String, also "&H10" (it was taken as the number 16 - issue #241)
                                tokens.Add(new StringToken(tokenContent.ToString(), lineIndexForStartOfContent));
                                tokenContent.Clear();
                                lineIndexForStartOfContent = lineIndex;
                                index = indexString;
                                break;
                            }
                        }
                        indexString++;
                    }
                }

                // Check for crazy VBScript escaped-name variable content
                // - It's acceptable to name a variable pretty much anything if it's wrapped in square brackets; seems to be any character other than
                //   line returns and a closing square bracket (since there is no support for escaping the closing bracket). This includes single and
                //   double quotes, whitespace, colons, numbers, underscores, anything - in fact a valid variable name is [ ], meaning a single space
                //   wrapped in square brackets! This is a little-known feature but it shouldn't be too hard to parse out at this point.
                else if (chr == "[")
                {
                    // Store any previous token content
#pragma warning disable CA1820 // Test for empty strings using string length
                    if (tokenContent.Length != 0)
                    {
                        tokens.Add(new UnprocessedContentToken(tokenContent.ToString(), lineIndexForStartOfContent));
                    }
#pragma warning restore CA1820 // Test for empty strings using string length

                    lineIndexForStartOfContent = lineIndex;
                    tokenContent.Clear().Append('[');
                    int indexString = index + 1;
                    while (true)
                    {
                        chr = scriptContent.Substring(indexString, 1);
                        if (chr == "\n")
                        {
                            throw new InvalidOperationException("Encountered line return in escaped-content variable name");
                        }

                        tokenContent.Append(chr);
                        if (chr == "]")
                        {
                            tokens.Add(AtomToken.GetNewToken(tokenContent.ToString().ToUpperX(), hasLeadingWhiteSpace: false, lineIndexForStartOfContent));
                            tokenContent.Clear();
                            lineIndexForStartOfContent = lineIndex;
                            index = indexString;
                            break;
                        }
                        indexString++;
                    }
                }

                // VBScript supports date literals, wrapped in hashes. These introduce a range of complications - such as literal comparisons requiring
                // special logic, as string and number literals do - eg. ("a" = #2015-5-27#) will fail at runtime as "a" must be parse-able as a date,
                // and it isn't. It also has complications around culture - so the value #1 5 2015# must be parsed as 2015-5-1 in the UK when the
                // translated output is executed but as 2015-1-5 in the US. On top of that, VBScript is very flexible in its acceptance of date formats -
                // amongst these problems is that the year is optional and so #1 5# means 1st of May or 5th of January (depending upon culture) in the
                // current year - however, once a date literal has had a default year set for a given request it must stick to that year; so if the request
                // is unfortunate enough to be slow and cross years, a given date literal must consistently stick to using the year from when the request
                // started. When a new request starts, however, if the year has changed then that new request must default to that new year, it would be no
                // good if the year was determined once (at translation time) and then never changed, since this would be inconsistent with VBScript's behaviour
                // of treating each request as a whole new start-up / serve / tear-down process. This means that the value #29 2# will change by year, being
                // the 29th of February if the current year is a leap year and the 1st of February 2029 if not (since #29 2# will be interpreted as year 29
                // and month 2 since 29 could not be a valid month - and then 29 will be treated as a two-digit year which must be bumped up to 2029). Also
                // note that even in the US #29 2# will be interpreted as the 29th of February (or 1st of February 2029) since there is no way to parse that
                // as a month-then-day format).
                // - Note: This gets the lowest priority in terms of wrapping characters, so [#1 1#] is a variable name and not something containing a
                //   date, likewise "#1 1#" is a string and nothing to do with a date. There are no escape characters. If the wrapped value can not
                //   possibly be valid then an exception will be raised at this point.
                else if (chr == "#")
                {
                    // Store any previous token content
#pragma warning disable CA1820 // Test for empty strings using string length
                    if (tokenContent.Length != 0)
                    {
                        tokens.Add(new UnprocessedContentToken(tokenContent.ToString(), lineIndexForStartOfContent));
                    }
#pragma warning restore CA1820 // Test for empty strings using string length

                    lineIndexForStartOfContent = lineIndex;
                    tokenContent.Clear();
                    int indexString = index + 1;
                    while (true)
                    {
                        chr = scriptContent.Substring(indexString, 1);
                        if (chr == "\n")
                        {
                            throw new InvalidOperationException("Encountered line return in date literal content");
                        }

                        if (chr == "#")
                        {
                            // We can only catch certain kinds of invalid date literal format here since some formats are culture-dependent (eg. "1 May 2010" is
                            // valid in English but not in French) and I don't want to assume that translated programs are running with the same culture as the
                            // translation process. The "limitedDateParser" can catch some invalid formats, which is better than nothing, but others will have
                            // to checked at runtime (see the notes around the instantiation of the limitedDateParser).
                            try
                            {
                                limitedDateParser.Parse(tokenContent.ToString(), culture);
                            }
                            catch (Exception e)
                            {
                                throw CompilationErrorLine.WithLine(new ArgumentException("Invalid date literal content encountered on line " + lineIndex + ": #" + tokenContent.ToString() + "#", e), lineIndex);
                            }
                            tokens.Add(new DateLiteralToken(tokenContent.ToString(), lineIndexForStartOfContent, culture));
                            tokenContent.Clear();
                            lineIndexForStartOfContent = lineIndex;
                            index = indexString;
                            break;
                        }
                        else
                        {
                            tokenContent.Append(chr);
                        }

                        indexString++;
                    }
                }

                // Mustn't be neither comment, string, date nor VBScript-escaped-variable-name..
                else
                {
                    tokenContent.Append(chr);
                }

                // Move to next character (if any)..
                index++;
                if (chr == "\n")
                    lineIndex++;
            }

            // Don't let any unhandled content get away!
#pragma warning disable CA1820 // Test for empty strings using string length
            if (tokenContent.Length != 0)
            {
                tokens.Add(new UnprocessedContentToken(tokenContent.ToString(), lineIndexForStartOfContent));
            }
#pragma warning restore CA1820 // Test for empty strings using string length

            return tokens;
        }
    }
}
