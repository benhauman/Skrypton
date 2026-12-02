#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WbemScripting (WMI): the script runs with cscript and with the command line tool on the WMI of the machine - the
        /// outputs must be the same (SWbemLocator, services, object sets, objects, paths, security, SWbemDateTime, the errors of WMI)
        /// </summary>
        [TestMethod]
        public void WbemScriptingAsWindows()
        {
            AssertSameOutputAsCscriptForThisRun("WbemScripting.vbs");
        }
    }
}
