#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// An index of an array with the rules of VBScript (issue #422 F45): Empty is 0, a Boolean -1 / 0, a number or a numeric string is rounded to
        /// even; Null and another string are error 13 - they were a message of .NET (FormatException, NullReferenceException). The output must be
        /// cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim a(3), m(1, 1), x\r\na(0) = \"zero\" : a(2) = \"two\"\r\nWScript.Echo a(Empty), a(\"2\"), a(1.5), a(2.5), a(\"1.5\"), a(True + 1)\r\nm(\"1\", 0.4) = 5\r\nWScript.Echo m(1, 0)\r\nOn Error Resume Next\r\nx = a(Null)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = a(\"x\")\r\nWScript.Echo Err.Number : Err.Clear\r\na(\"\") = 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx = a(\"9\")\r\nWScript.Echo Err.Number : Err.Clear\r\nx = a(Nothing)\r\nWScript.Echo Err.Number : Err.Clear\r\nDim n : Set n = Nothing\r\na(n) = 1\r\nWScript.Echo Err.Number : Err.Clear")] // a(Nothing): issue #422 T7a
        public void ArrayIndexesAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
