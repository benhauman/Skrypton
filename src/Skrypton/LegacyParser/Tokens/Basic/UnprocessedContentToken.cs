using System;
using System.Diagnostics;

namespace Skrypton.LegacyParser.Tokens.Basic
{
    /// <summary>
    /// This token represents a section of script content (not string or comment) that
    /// has not been broken down into its constituent parts yet
    /// </summary>
    [DebuggerDisplay("Ln:{LineIndex} UNPROCESSED:{Content}")]
    public sealed class UnprocessedContentToken : IToken, ITokenColumn
    {
        public UnprocessedContentToken(string content, int lineIndex)
        {
            if (string.IsNullOrEmpty(content))
                throw new ArgumentException("Null/blank content specified");
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");

            LineIndex = lineIndex;
            Content = content;
        }

        public string Content { get; }

        [NonSerialized] StringUpper? contentUpper;
        public StringUpper ContentUpperX()

        {
            if (contentUpper == null)
                contentUpper = Content.ToUpperX();
            return contentUpper;
        }

        /// <summary>
        /// This will always be zero or greater
        /// </summary>
        public int LineIndex { get; }

        /// <summary>
        /// The 0-based column of the token on its line in the script (-1 if unknown - a token that a rewrite created) - issue #422 T2
        /// </summary>
        int ITokenColumn.ColumnIndex { get => _columnIndex; set => _columnIndex = value; }

        private int _columnIndex = -1;
    }
}
