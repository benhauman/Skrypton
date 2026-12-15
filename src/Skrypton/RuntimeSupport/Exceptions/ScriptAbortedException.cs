using System;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// Aborts a running script: its execution time limit is exceeded or the host cancelled it (issue #202). It is not a script error: On Error Resume
    /// Next does not trap it, it ends the run and the host gets it (Error describes it: number 0x80004005 as with the Windows ScriptControl)
    /// </summary>
#pragma warning disable CA1032 // an abort always has its reason
    public sealed class ScriptAbortedException : Exception
#pragma warning restore CA1032
    {
        internal const string TimedOutMessage = "The script was aborted because execution exceeded the specified timeout period.";
        internal const string CancelledMessage = "The script was aborted because the host cancelled it.";

        /// <summary>
        /// An abort: the execution time limit was exceeded (timedOut) or the host cancelled the run - also the abort of a run in a script domain, raised
        /// again in the domain of the host by the proxy of its engine (issue #457)
        /// </summary>
        internal ScriptAbortedException(bool timedOut) : base(timedOut ? TimedOutMessage : CancelledMessage)
        {
            TimedOut = timedOut;
            HResult = unchecked((int)0x80004005); // E_FAIL, as the Windows ScriptControl reports a timeout
        }

        /// <summary>
        /// True if the execution time limit was exceeded, false if the host cancelled the run
        /// </summary>
        public bool TimedOut { get; }

        /// <summary>
        /// The ScriptAbortedException in the exception or its inner exceptions (reflection wraps it), or null
        /// </summary>
        public static ScriptAbortedException? Find(Exception? exception)
        {
            for (Exception? e = exception; e != null; e = e.InnerException)
            {
                if (e is ScriptAbortedException aborted)
                    return aborted;
            }
            return null;
        }
    }
}
