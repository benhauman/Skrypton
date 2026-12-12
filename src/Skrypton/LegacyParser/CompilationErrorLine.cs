using System;

namespace Skrypton.LegacyParser
{
    /// <summary>
    /// The script line of the statement whose parsing or translation failed, recorded on the exception (in Exception.Data, so that the type of the
    /// exception does not change) and reported as Error.Line of the compilation error (issue #200). The innermost statement records it first.
    /// </summary>
    internal static class CompilationErrorLine
    {
        private const string DataKey = "Skrypton.CompilationErrorLine";

        /// <summary>
        /// Records the 1-based line on the exception unless a statement within this one has recorded its line already. Always returns false, so that
        /// it can be used as an exception filter that leaves the exception and its stack trace as they are.
        /// </summary>
        internal static bool Record(Exception exception, int lineIndex)
        {
            if ((lineIndex > 0) && !exception.Data.Contains(DataKey))
                exception.Data[DataKey] = lineIndex;
            return false;
        }

        /// <summary>
        /// Records the 1-based line on a new exception and returns it (to throw it)
        /// </summary>
        internal static TException WithLine<TException>(TException exception, int lineIndex)
            where TException : Exception
        {
            Record(exception, lineIndex);
            return exception;
        }

        private const string ColumnDataKey = "Skrypton.CompilationErrorColumn";
        private const string LengthDataKey = "Skrypton.CompilationErrorLength";

        /// <summary>
        /// The Data key of the code of a rule of Skrypton ("SKY102") - Error.Code; without it the code is the VBScript number
        /// </summary>
        internal const string CodeDataKey = "Skrypton.DiagnosticCode";

        /// <summary>
        /// Records the 1-based line and the 0-based column of the token where the error is (issue #422 T2: the column of the token, not one searched
        /// again on the line) on a new exception and returns it (to throw it)
        /// </summary>
        internal static TException WithPosition<TException>(TException exception, Skrypton.LegacyParser.Tokens.IToken token, int columnOffset = 0)
            where TException : Exception
        {
            Record(exception, token.LineIndex);
            int column = Skrypton.LegacyParser.Tokens.TokenColumns.GetColumnIndex(token);
            if ((column >= 0) && !exception.Data.Contains(ColumnDataKey))
            {
                exception.Data[ColumnDataKey] = column + columnOffset;
                exception.Data[LengthDataKey] = ((columnOffset == 0) && !(token is Skrypton.LegacyParser.Tokens.Basic.AbstractEndOfStatementToken)) ? token.Content.Length : 0; // after the token, at the end of the statement: no length
            }
            return exception;
        }

        /// <summary>
        /// Records the 1-based line and the 0-based column of a position without a token (the end of a line: a string that is not closed - issue #422)
        /// on a new exception and returns it (to throw it)
        /// </summary>
        internal static TException WithColumn<TException>(TException exception, int lineIndex, int column)
            where TException : Exception
        {
            Record(exception, lineIndex);
            if ((column >= 0) && !exception.Data.Contains(ColumnDataKey))
            {
                exception.Data[ColumnDataKey] = column;
                exception.Data[LengthDataKey] = 0;
            }
            return exception;
        }

        /// <summary>
        /// The recorded 0-based column, -1 if there is none
        /// </summary>
        internal static int GetColumn(Exception exception) => (exception.Data[ColumnDataKey] is int column) ? column : -1;

        /// <summary>
        /// The recorded length of the token, 0 if there is none
        /// </summary>
        internal static int GetLength(Exception exception) => (exception.Data[LengthDataKey] is int length) ? length : 0;

        /// <summary>
        /// The recorded 1-based line, 0 if there is none
        /// </summary>
        internal static int Get(Exception exception) => (exception.Data[DataKey] is int lineIndex) ? lineIndex : 0;
    }
}
