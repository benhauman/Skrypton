#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// ADO with the provider of ADSI (ADsDSOObject) on the directory of the machine: the script runs with cscript and with the command line
        /// tool - the outputs must be the same (the LDAP and SQL dialects, RecordCount, attributes of several values, the properties of the
        /// connection and the command, the errors of a query; on a machine without a domain the same errors)
        /// </summary>
        [TestMethod]
        public void AdoAdsDsoObjectAsWindows() => AssertSameOutputAsCscriptForThisRun("AdoAdsDsoObject.vbs");
    }
}
