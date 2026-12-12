#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Empty is not an object (issue #422 T7, decision D1-B): Set of Empty (a variable, an element, a missing key of a Dictionary, a Function
        /// without a value) is error 424, "e Is Nothing" of an Empty e is 424 - they were valid; Set of Nothing and Is of objects stay valid. The output
        /// must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("On Error Resume Next\r\nDim e, r, a(1), d, x\r\nFunction F()\r\nEnd Function\r\nSet d = CreateObject(\"Scripting.Dictionary\")\r\nSet r = e : WScript.Echo \"Set r = e\", Err.Number, Err.Description, TypeName(r) : Err.Clear\r\nSet r = Empty : WScript.Echo \"Set r = Empty\", Err.Number : Err.Clear\r\nSet r = a(0) : WScript.Echo \"Set r = a(0)\", Err.Number : Err.Clear\r\nSet r = d(\"x\") : WScript.Echo \"Set r = d(x)\", Err.Number : Err.Clear\r\nSet r = F() : WScript.Echo \"Set r = F()\", Err.Number : Err.Clear\r\nx = (e Is Nothing) : WScript.Echo \"e Is Nothing\", Err.Number : Err.Clear\r\nx = (Nothing Is e) : WScript.Echo \"Nothing Is e\", Err.Number : Err.Clear\r\nSet r = Nothing : WScript.Echo \"Set r = Nothing\", Err.Number, r Is Nothing : Err.Clear\r\nSet r = d : WScript.Echo \"Set r = d\", Err.Number, r Is d : Err.Clear")]
        public void SetOfEmptyAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
