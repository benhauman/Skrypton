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
        internal static void Assign(string scriptContent, IEnumerable<IToken> tokens)
        {
            string[] lines = scriptContent.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n');
            int currentLine = 0;
            int searchFrom = 0;
            foreach (IToken token in tokens)
            {
                if (!(token is ITokenColumn column) || (token is AbstractEndOfStatementToken) || (token.LineIndex < 1) || (token.LineIndex > lines.Length))
                    continue;
                if (token.LineIndex != currentLine)
                {
                    currentLine = token.LineIndex;
                    searchFrom = 0;
                }
                string line = lines[currentLine - 1];
                (string text, int length) = Searched(token, line, searchFrom);
                int index = (text.Length == 0) ? -1 : line.IndexOf(text, Math.Min(searchFrom, line.Length), StringComparison.OrdinalIgnoreCase);
                if (index < 0)
                    continue;
                column.ColumnIndex = index;
                searchFrom = index + length;
            }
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
