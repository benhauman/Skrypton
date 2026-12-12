#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WScript.Echo of Nothing is error 13, as Windows Script Host (issue #288) - it wrote an empty line (a host method received Nothing as null,
        /// as Empty; WScript receives it as it is: ReceivesNothing). A Const of a procedure with the name of a built-in constant is a constant of the
        /// procedure that hides the built-in one in it (issue #422) - it was "Invalid input - encountered invalid CONST statement". The output must be
        /// cscript's
        /// </summary>
        [TestMethod]
        [DataRow("On Error Resume Next\r\nDim n\r\nSet n = Nothing\r\nWScript.Echo Nothing\r\nWScript.Echo Err.Number, Err.Description : Err.Clear\r\nWScript.Echo 1, n\r\nWScript.Echo Err.Number : Err.Clear\r\nWScript.Echo Empty, 2")]
        [DataRow("Sub S\r\n    Const vbCrLf = 3, vbTab = \"x\"\r\n    WScript.Echo vbCrLf, vbTab\r\nEnd Sub\r\nFunction F\r\n    Const vbTextCompare = 1\r\n    F = vbTextCompare\r\nEnd Function\r\nClass C\r\n    Sub M\r\n        Const vbOK = 9\r\n        WScript.Echo vbOK\r\n    End Sub\r\nEnd Class\r\nS\r\nWScript.Echo F, Len(vbCrLf), vbOK\r\nDim o : Set o = New C\r\no.M")]
        public void EchoOfNothingAndConstantsNamedLikeBuiltInsAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
