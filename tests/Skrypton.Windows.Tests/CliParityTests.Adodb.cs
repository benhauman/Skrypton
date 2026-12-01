#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// ADODB.Stream, Command and Connection (the providers of the machine): the script runs with cscript and with the command line tool -
        /// the outputs must be the same
        /// </summary>
        [TestMethod]
        public void AdodbAsAdo()
        {
            AssertSameOutputAsCscriptForThisRun("Adodb.vbs");
        }
    }
}
