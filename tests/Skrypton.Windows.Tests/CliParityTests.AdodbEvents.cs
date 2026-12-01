#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WScript.CreateObject(ProgID, Prefix) - the events of ADODB.Recordset and ADODB.Connection: the script runs with cscript and with the command line tool -
        /// the outputs must be the same
        /// </summary>
        [TestMethod]
        public void AdodbEventsAsAdo()
        {
            AssertSameOutputAsCscriptForThisRun("AdodbEvents.vbs");
        }
    }
}
