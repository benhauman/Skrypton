#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Scriptlet.TypeLib: the script runs with cscript and with the command line tool (a folder of its own in the temporary
        /// folder, which it removes) - the outputs must be the same (the properties, GUID, the type library that Write generates)
        /// </summary>
        [TestMethod]
        public void ScriptletTypeLibAsWindows()
        {
            AssertSameOutputAsCscriptForThisRun("ScriptletTypeLib.vbs");
        }
    }
}
