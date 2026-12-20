using System;
using System.Collections.Generic;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.LegacyParser.Tokens
{
    /// <summary>
    /// The 0-based column of a token on its line in the script (issue #422 T2) - set by TokenColumns.Assign after the script is broken into tokens;
    /// -1 for a token that a rewrite created (an inserted bracket, a CInt wrapper)
    /// </summary>
    internal interface ITokenColumn
    {
        int ColumnIndex { get; set; }
    }

    internal static class TokenColumns
    {
        /// <summary>
        /// The 0-based column of the token on its line (-1 if unknown)
        /// </summary>
        internal static int GetColumnIndex(this IToken token) => (token as ITokenColumn)?.ColumnIndex ?? -1;

        /// <summary>
        /// The 0-based column after the token on its line - a string with its quotes, a date with its hashes (-1 if its column is unknown)
        /// </summary>
        internal static int GetEndColumnIndex(this IToken token)
        {
            int column = token.GetColumnIndex();
            if (column < 0)
                return -1;
            switch (token)
            {
                case StringToken _:
                    return column + token.Content.Replace("\"", "\"\"", StringComparison.Ordinal).Length + 2;
                case DateLiteralToken _:
                    return column + token.Content.Length + 2;
                default:
                    return column + token.Content.Length;
            }
        }

        /// <summary>
        /// A token that a rewrite created for a token of the script keeps the column of that token
        /// </summary>
        internal static TToken WithColumnOf<TToken>(this TToken token, IToken source)
            where TToken : IToken
        {
            if (token is ITokenColumn column)
                column.ColumnIndex = source.GetColumnIndex();
            return token;
        }

        /// <summary>
        /// Find each token on its line of the script, in the order of the tokens (they are in the order of the script), and record its column. The
        /// tokens of a line are searched from the end of the previous one, so that "x = x" gives each "x" its own column; a token that is not found
        /// (content that the tokenizer rewrote) keeps -1 and does not move the search on.
        /// </summary>
        internal static void Assign(string scriptContent, IEnumerable<IToken> tokens, int firstLineIndex = 1)
        {
            string[] lines = scriptContent.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n');
            int currentLine = 0;
            int searchFrom = 0;
            foreach (IToken token in tokens)
            {
                if (!(token is ITokenColumn column) || (token.LineIndex < firstLineIndex) || (token.LineIndex - firstLineIndex >= lines.Length))
                    continue;
                if (token is AbstractEndOfStatementToken)
                {
                    // the end of the statement of the token before it - on its line (the line index of an end before a comment may be the one where
                    // the content before it started)
                    if (currentLine > 0)
                    {
                        string current = lines[currentLine - firstLineIndex];
                        column.ColumnIndex = EndOfStatementColumn(current, searchFrom);
                        if ((column.ColumnIndex >= 0) && (column.ColumnIndex < current.Length) && (current[column.ColumnIndex] == ':'))
                            searchFrom = column.ColumnIndex + 1;
                    }
                    continue;
                }
                if (token.LineIndex != currentLine)
                {
                    currentLine = token.LineIndex;
                    searchFrom = 0;
                }
                string line = lines[currentLine - firstLineIndex];
                (string text, int length) = Searched(token, line, searchFrom);
                int index = (text.Length == 0) ? -1 : line.IndexOf(text, Math.Min(searchFrom, line.Length), StringComparison.OrdinalIgnoreCase);
                if (index < 0)
                    continue;
                column.ColumnIndex = index;
                searchFrom = index + length;
            }
        }

        /// <summary>
        /// The column where a statement ends, as cscript reports a missing value there ("f 1," - issue #422 T4): the ":" or the comment after the last
        /// token, else the end of the line (after its trailing white space); -1 if there is other content
        /// </summary>
        private static int EndOfStatementColumn(string line, int searchFrom)
        {
            int index = Math.Min(searchFrom, line.Length);
            while ((index < line.Length) && char.IsWhiteSpace(line[index]))
                index++;
            if (index == line.Length)
                return index;
            bool isRem = (string.Compare(line, index, "REM", 0, 3, StringComparison.OrdinalIgnoreCase) == 0) && ((index + 3 == line.Length) || char.IsWhiteSpace(line[index + 3]));
            return ((line[index] == ':') || (line[index] == '\'') || isRem) ? index : -1;
        }

        /// <summary>
        /// The text of the token in the script and its length there: a string with its quotes (doubled quotes inside), a date with its hashes, a
        /// comment with its marker
        /// </summary>
        private static (string Text, int Length) Searched(IToken token, string line, int searchFrom)
        {
            switch (token)
            {
                case StringToken _:
                    string quoted = "\"" + token.Content.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
                    return (quoted, quoted.Length);
                case DateLiteralToken _:
                    return ("#" + token.Content + "#", token.Content.Length + 2);
                case CommentToken _:
                    int apostrophe = line.IndexOf('\'', Math.Min(searchFrom, line.Length));
                    int rem = line.IndexOf("REM", Math.Min(searchFrom, line.Length), StringComparison.OrdinalIgnoreCase);
                    bool isRem = (rem >= 0) && ((apostrophe < 0) || (rem < apostrophe));
                    return isRem ? ("REM", line.Length) : ("'", line.Length);
                default:
                    return (token.Content, token.Content.Length);
            }
        }
    }
}
