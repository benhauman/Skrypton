#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Two values next to each other in an expression (a name with a space in it: Set oMailRequest = s essi on("mailrequest")) is the compilation
        /// error "Expected end of statement", inside brackets "Expected ')'", at the second value - it compiled as a call of the first name (issue #422
        /// T3d); the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Sub ProcessIn\r\n    Dim oMailRequest\r\n    Set oMailRequest     = s essi on(\"mailrequest\")\r\nEnd Sub")]
        [DataRow("Dim x, a, b\r\nx = a b")]
        [DataRow("Dim x, a, b\r\nx = (a b) * 2")]
        [DataRow("Dim x, a, b\r\nx = Left(a b, 1)")]
        [DataRow("Dim x\r\nx = 1 2")]
        [DataRow("Dim x, a\r\nx = \"s\" a")]
        [DataRow("Dim x, a\r\nx = a (1)")] // a call of a: no compilation error
        [DataRow("Sub S\r\n    f a b\r\nEnd Sub")] // issue #422 T4: in the arguments of a call statement
        [DataRow("Sub S\r\n    f 1 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f 1, a b\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f (1) 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f(1) 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Call f a\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Call f (1) 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    o.M \"a\", (1) 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    MsgBox \"a\" \"b\"\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f a(1) b\r\nEnd Sub")]
        [DataRow("Sub S\r\n    o .Method 1, 2\r\nEnd Sub")] // a "." after white space: a member of the With object
        [DataRow("Sub S\r\n    o . Method 1, 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = o .Prop\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = o . Prop\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = o .5\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = f(o .Prop)\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = 1 .5\r\nEnd Sub")] // a "." with white space around it is not the decimal point of the number (it was 1.5)
        [DataRow("Sub S\r\n    x = 1 . 5\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = 1. 5\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = 1 .a\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f 1 .5\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = . 5\r\nEnd Sub")] // "Expected identifier": a With member is a name
        [DataRow("Dim x\r\nx = .5 + 1. + 2.25 - -.5 * (1.5)\r\nWScript.Echo x")] // valid
        [DataRow("Sub S\r\n    o.Item(1) .Method\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = o.Item(1) . P\r\nEnd Sub")]
        [DataRow("Sub S\r\n    With o : x = . P : End With\r\nEnd Sub")]
        [DataRow("Sub S\r\n    With o : . M : End With\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f \"a\" & \"b\", 2\r\n    f (1), 2\r\n    f (1) + 2\r\n    o. Method 1, 2\r\n    f Not a\r\n    With o : .M : x = .P : x = f( .P) : x = 1 + .P : End With\r\nEnd Sub")] // valid
        public void AdjacentValuesAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
