#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Erase and Randomize are names where a name is expected, as VBScript (issue #422 F39): a variable (Dim Erase, Erase = 1), a Function / Sub, a
        /// parameter - they were a compilation error ("Invalid content for a NameToken"); the statements Erase a / Randomize / Randomize 5 stay. The
        /// output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim Erase, Randomize\r\nErase = 1\r\nRandomize = 2\r\nWScript.Echo Erase, Randomize")]
        [DataRow("Dim a(1)\r\na(1) = 3\r\nErase a\r\nWScript.Echo UBound(a), IsEmpty(a(1))\r\nRandomize\r\nRandomize 5\r\nWScript.Echo \"done\"")]
        [DataRow("Function Randomize(n)\r\n    Randomize = n * 2\r\nEnd Function\r\nSub S(Erase)\r\n    WScript.Echo Erase\r\nEnd Sub\r\nWScript.Echo Randomize(3)\r\nS 4")]
        public void EraseAndRandomizeAsNamesAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
