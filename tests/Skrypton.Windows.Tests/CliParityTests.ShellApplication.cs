#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WshShell.CreateShortcut: the script runs with cscript and with the command line tool (a folder of its own in the temporary
        /// folder, which it removes) - the outputs must be the same (the properties of .lnk and .url shortcuts as the shell writes and reads them, the errors of WSH)
        /// </summary>
        [TestMethod]
        public void ShellApplicationAsWindows()
        {
            AssertSameOutputAsCscriptForThisRun("ShellApplication.vbs");
        }
    }
}
