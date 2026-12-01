#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WshShell.RegWrite / RegDelete: the script runs with cscript and with the command line tool (the same registry, a key of its own under
        /// HKCU\Software that it removes) - the outputs must be the same (the types and conversions of the values, the errors of WSH)
        /// </summary>
        [TestMethod]
        public void RegWriteAndRegDeleteAsWsh()
        {
            AssertSameOutputAsCscriptForThisRun("RegWrite.vbs");
        }
    }
}
