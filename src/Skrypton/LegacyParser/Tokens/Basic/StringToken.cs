using System;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Skrypton.LegacyParser.Tokens.Basic
{
    /// <summary>
    /// This represents a single string section
    /// </summary>
    [Serializable]
    [DataContract(Namespace = "http://vbs")]
    [DebuggerDisplay("{Content}")]
    public sealed class StringToken : IToken, ITokenColumn
    {
        public StringToken(string content, int lineIndex)
        {
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");

            Content = content ?? throw new ArgumentNullException(nameof(content));
            LineIndex = lineIndex;
        }

        /// <summary>
        /// This will not include the quotes in the value
        /// </summary>
        [DataMember] public string Content { get; private set; }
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
        [DataMember] public int LineIndex { get; private set; }

        /// <summary>
        /// The 0-based column of the token on its line in the script (-1 if unknown - a token that a rewrite created) - issue #422 T2
        /// </summary>
        int ITokenColumn.ColumnIndex { get => _columnIndex; set => _columnIndex = value; }

        private int _columnIndex = -1;

        public override string ToString()
        {
            return base.ToString() + ":" + Content;
        }
    }
}
