#nullable enable
using System;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A binary operator after the target of a call statement is "Syntax error" at the operator (not after brackets: "f(1) &amp; 2" is valid), with
        /// Call "Expected end of statement" (issue #422 T4) - it was translated as a call with the operator in its argument; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Sub S\r\n    f & 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f * 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f Is Nothing\r\nEnd Sub")]
        [DataRow("Sub S\r\n    o.M.N & 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    o.M(1).N & 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    vbCrLf & 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Len & 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    With o : .M & 1 : End With\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Call f & 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Call o.M & 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Call f(1) & 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    f a & 2\r\n    f(1) & 2\r\n    f (1) & 2\r\n    f - 1\r\n    f Not a\r\nEnd Sub")] // valid
        public void OperatorAfterTheTargetOfACallAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// Brackets after the brackets of the target of a call statement: the value of the target is called with them - "o(1)(2) &amp; 3" calls o(1)
        /// with the argument "(2) &amp; 3" (issue #422 F19); it failed to translate ("Expressions with more than three segments are invalid")
        /// </summary>
        [TestMethod]
        [DataRow("Class C\r\n    Public Default Function F(a)\r\n        WScript.Echo \"F \" & a\r\n        Set F = Me\r\n    End Function\r\nEnd Class\r\nDim o\r\nSet o = New C\r\no(1)(2)\r\no(1)(2) & 3\r\no(1)(2)(3)\r\no(1)(2).F 4\r\no(1)(2).F(5)(6) + 1\r\nCall o(1)(7)\r\nWScript.Echo \"ok\"")]
        public void CallOfTheValueOfACallAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// The conditions of If / ElseIf / While / Do / Loop and the values of For / Select Case / Case are checked as the expression of an assignment
        /// (issue #422 T4): a value that is missing is "Syntax error"; a condition without Then, or with two values next to each other, is "Expected
        /// 'Then'" - an If found the Then of a later statement; a start value of For without To "Expected 'To'". They compiled or failed with an
        /// internal message; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Sub S\r\n    If f(1, ) Then x = 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If 1 + Then x = 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If Then\r\n    End If\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If a +\r\n    End If\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If a b Then x = 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If s essi on Then\r\n    End If\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If (a b) Then\r\n    End If\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If (a, b) Then\r\n    End If\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If a = 1\r\n    End If\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If a = 1 x = 2\r\nEnd Sub")]
        [DataRow("Sub S\r\n    If a = 1 ' a comment\r\n    End If\r\nEnd Sub")]
        [DataRow("If a Then\r\nElseIf a b Then\r\nEnd If")]
        [DataRow("If a Then\r\nElseIf a + Then\r\nEnd If")]
        [DataRow("Sub S\r\n    While 1 +\r\n    Wend\r\nEnd Sub")]
        [DataRow("Sub S\r\n    While\r\n    Wend\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Do Until\r\n    Loop\r\nEnd Sub")]
        [DataRow("Do\r\nLoop While a b")]
        [DataRow("Do\r\nLoop Until a +")]
        [DataRow("Sub S\r\n    For i = 1\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For i = 1 2 To 3\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For i = To 2\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For i = 1 To\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For i = 1 To 2 3\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For i = 1 To 3 Step\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For i = 1 To 3 Step 1 2\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For Each a In\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    For Each a In b 1\r\n    Next\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case\r\n    End Select\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case a +\r\n    End Select\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case a\r\n    Case 1,\r\n    End Select\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case a\r\n    Case 1, , 2\r\n    End Select\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case a\r\n    Case , 2\r\n    End Select\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case a\r\n    Case 1 +\r\n    End Select\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Select Case a\r\n    Case Is > 1\r\n    End Select\r\nEnd Sub")] // Is is not a value of Case in VBScript
        [DataRow("Dim a, b\r\nIf a = 1 Then\r\nb = 2\r\nElseIf a = 2 Then b = 3\r\nElse\r\nb = 4\r\nEnd If\r\nIf a Then b = 1 Else b = 2\r\nFor a = 1 To 3 Step 1\r\nNext\r\nFor Each a In Array(1)\r\nNext\r\nDo While a < 0\r\nLoop\r\nWhile a < 0\r\nWend\r\nSelect Case a\r\nCase 1, 2, b + 1\r\nCase Else\r\nEnd Select\r\nWScript.Echo \"ok\"")] // valid
        public void ConditionsAndLoopValuesAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// The names of Dim / Private / Public / ReDim and the constants of Const are checked as cscript (issue #422 T4): "Expected identifier",
        /// "Expected integer constant" (a dimension of Dim), "Expected '('" (ReDim), "Expected '='" (Const) - they compiled ("Dim a,") or failed
        /// with a message of Skrypton; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim a,")]
        [DataRow("Dim a, , b")]
        [DataRow("Dim , a")]
        [DataRow("Dim 1")]
        [DataRow("Dim")]
        [DataRow("Dim a b")]
        [DataRow("Dim a.b")]
        [DataRow("Dim a() b")]
        [DataRow("Dim a(")]
        [DataRow("Dim a(1")]
        [DataRow("Dim a(1,)")]
        [DataRow("Dim a(,1)")]
        [DataRow("Dim a(x)")]
        [DataRow("Dim a(1 2)")]
        [DataRow("Private a,")]
        [DataRow("Public 1")]
        [DataRow("Class C\r\n    Private a,\r\nEnd Class")]
        [DataRow("Sub S\r\n    ReDim a(1,)\r\nEnd Sub")]
        [DataRow("Sub S\r\n    ReDim a(1 2)\r\nEnd Sub")]
        [DataRow("Sub S\r\n    ReDim a(1 +)\r\nEnd Sub")]
        [DataRow("Sub S\r\n    ReDim a,\r\nEnd Sub")]
        [DataRow("Sub S\r\n    ReDim a()\r\nEnd Sub")]
        [DataRow("Sub S\r\n    ReDim a(\r\nEnd Sub")]
        [DataRow("Sub S\r\n    ReDim Preserve a(1), \r\nEnd Sub")]
        [DataRow("Const c 1")]
        [DataRow("Const c")]
        [DataRow("Const c =")]
        [DataRow("Const c = 1 +")]
        [DataRow("Const c = 1 2")]
        [DataRow("Const = 1")]
        [DataRow("Const 1 = 2")]
        [DataRow("Const c = 1,")]
        [DataRow("Const c = 1, d")]
        [DataRow("Dim a, b(2), c(1, 2), d() ' a comment\r\nReDim d(b(0) + 1, 2)\r\nConst x = 1, y = (2), z = \"s\" ' a comment\r\nClass C\r\n    Private p, q(3)\r\n    Public r\r\nEnd Class\r\nWScript.Echo UBound(d, 1), x, y, z")] // valid
        public void DeclarationsAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// Runs the script with cscript and with the CLI: the output (a compilation error with its position, or what the script writes) must be the same
        /// </summary>
        private static void AssertSameOutputAsCscript(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_statement_" + Guid.NewGuid().ToString("N") + ".vbs");
            File.WriteAllText(path, script + "\r\n");
            try
            {
                string expected = CscriptOutput(path);
                CliRunner.Result result = CliRunner.Run(new[] { path });
                Assert.AreEqual(WithoutScriptPath(expected), WithoutScriptPath(result.StandardError + result.StandardOutput), script);
            }
            finally
            {
                File.Delete(path);
            }
        }

        /// <summary>
        /// What cscript writes for the script file: its errors, then its output
        /// </summary>
        private static string CscriptOutput(string path)
        {
            var cscript = new System.Diagnostics.ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cscript.exe"), "//NoLogo \"" + path + "\"")
            {
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true,
            };
            using System.Diagnostics.Process process = System.Diagnostics.Process.Start(cscript)!;
            string output = process.StandardError.ReadToEnd() + process.StandardOutput.ReadToEnd();
            process.WaitForExit();
            return output;
        }
    }
}
