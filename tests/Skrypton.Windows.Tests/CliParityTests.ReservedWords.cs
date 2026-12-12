#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A reserved word of VBScript where a declaration needs a name (Dim, Const, ReDim, Sub, Function, Property, Class, a parameter, the variable
        /// of For) and a missing name ("Sub (a)", "Sub S(a, )") is the compilation error "Expected identifier" (1010) at it (issue #422 F38) - it was
        /// a message of Skrypton or it compiled ("Dim In", "Dim Me"); "Step", "Error", "Property", "Default" are names. The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim Class")]
        [DataRow("Dim x, In")]
        [DataRow("Dim Me")]
        [DataRow("Dim Stop")]
        [DataRow("Dim True")]
        [DataRow("Const ByVal = 1")]
        [DataRow("ReDim Wend(2)")]
        [DataRow("Class If\r\nEnd Class")]
        [DataRow("Sub Class\r\nEnd Sub")]
        [DataRow("Function Next()\r\nEnd Function")]
        [DataRow("Function\r\nEnd Function")]
        [DataRow("Sub (a)\r\nEnd Sub")]
        [DataRow("Sub S(If)\r\nEnd Sub")]
        [DataRow("Sub S(a, Loop)\r\nEnd Sub")]
        [DataRow("Sub S(a, )\r\nEnd Sub")]
        [DataRow("Function F(ByVal Then)\r\nEnd Function")]
        [DataRow("Class C\r\n    Public Sub\r\n    End Sub\r\nEnd Class")]
        [DataRow("Class C\r\n    Private Next\r\nEnd Class")]
        [DataRow("Class C\r\n    Public Property Get Set\r\n    End Property\r\nEnd Class")]
        [DataRow("For If = 1 To 2\r\nNext")]
        [DataRow("For Each Sub In Array(1)\r\nNext")]
        [DataRow("Dim step, error, property, default, explicit\r\nstep = 1 : error = 2 : property = 3 : default = 4 : explicit = 5\r\nWScript.Echo step + error + property + default + explicit")] // valid
        [DataRow("Sub S(a, ByVal b, ByRef c())\r\n    WScript.Echo a + b + c(0)\r\nEnd Sub\r\nS 1, 2, Array(3)")] // valid: ByVal / ByRef after a ","
        [DataRow("Sub Error\r\n    WScript.Echo \"Error\"\r\nEnd Sub\r\nClass Step\r\nEnd Class\r\nError\r\nWScript.Echo TypeName(New Step)")] // valid
        [DataRow("Class C\r\n    Private Default, x\r\n    Public Sub S\r\n        Default = 1\r\n        WScript.Echo Default\r\n    End Sub\r\nEnd Class\r\nDim o\r\nSet o = New C\r\no.S")] // valid: a variable "Default" (it was error 1057)
        public void ReservedWordsAsNamesAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
