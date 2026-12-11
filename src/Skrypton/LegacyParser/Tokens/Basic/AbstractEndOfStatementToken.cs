using System;

namespace Skrypton.LegacyParser.Tokens.Basic
{
    [Serializable]
    public abstract class AbstractEndOfStatementToken : IToken, ITokenColumn
    {
        protected AbstractEndOfStatementToken(int lineIndex)
        {
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");

            LineIndex = lineIndex;
        }

        public abstract string Content { get; }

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
