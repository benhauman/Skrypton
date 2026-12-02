#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// The WScript object: the script runs with cscript and with the command line tool with the same arguments - the outputs must be the same
        /// (Arguments, Named, Unnamed, ShowUsage, BuildVersion, StdOut / StdErr Line and Column, ConnectObject / DisconnectObject, TypeName)
        /// </summary>
        [TestMethod]
        public void WScriptObjectAsWsh()
        {
            AssertSameOutputAsCscriptForThisRun("WScriptObject.vbs", "/foo:bar", "/q", "/x:a b", "one", "/Big:1", "two", "-c:3", "th ree", "/foo:again", "/e:", "/f+", "/g-", "/h:x:y", "1");
        }
    }
}
