#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// StrComp / InStr / InStrRev with vbTextCompare: the rules of Windows (punctuation, ß = ss), cscript vs the command line tool (issue #399)
        /// </summary>
        [TestMethod]
        public void TextCompareAsCscript()
        {
            AssertSameOutputAsCscriptForThisRun("TextCompare.vbs");
        }
    }
}
