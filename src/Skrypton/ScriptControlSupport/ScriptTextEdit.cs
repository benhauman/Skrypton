using System;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// An edit of a ScriptFix: replace Length characters from Column of Line (1-based line, 0-based column, as Error) with NewText - an insertion when
    /// Length is 0 (issue #422 T3d)
    /// </summary>
    public sealed class ScriptTextEdit
    {
        public ScriptTextEdit(int line, int column, int length, string newText)
        {
            if (line < 1) throw new ArgumentOutOfRangeException(nameof(line), "The line is 1-based");
            if (column < 0) throw new ArgumentOutOfRangeException(nameof(column), "The column must not be negative");
            if (length < 0) throw new ArgumentOutOfRangeException(nameof(length), "The length must not be negative");
            Line = line;
            Column = column;
            Length = length;
            NewText = newText ?? throw new ArgumentNullException(nameof(newText));
        }

        public int Line { get; }

        public int Column { get; }

        public int Length { get; }

        public string NewText { get; }
    }
}
