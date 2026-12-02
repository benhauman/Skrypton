#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// GetObject("LDAP://RootDSE") on the ADSI of the machine: the script runs with cscript and with the command line tool - the outputs must be
        /// the same (the attributes of the domain, or the error of a machine without one)
        /// </summary>
        [TestMethod]
        public void LdapRootDseAsWindows() => AssertSameOutputAsCscriptForThisRun("LdapRootDse.vbs");
    }
}
