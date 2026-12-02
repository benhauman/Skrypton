#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WshShell.Exec of an application that runs while the script goes on: the script runs with cscript and with the command line tool - the
        /// outputs must be the same (Status, StdIn, StdOut / StdErr while it runs, ExitCode, Terminate, the errors of the streams, AppActivate of a title)
        /// </summary>
        [TestMethod]
        public void WshExecAsWindows() => AssertSameOutputAsCscriptForThisRun("WshExec.vbs");
    }
}
