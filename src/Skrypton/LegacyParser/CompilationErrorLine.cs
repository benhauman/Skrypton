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

        /// <summary>
        /// The recorded 1-based line, 0 if there is none
        /// </summary>
        internal static int Get(Exception exception) => (exception.Data[DataKey] is int lineIndex) ? lineIndex : 0;
    }
}
