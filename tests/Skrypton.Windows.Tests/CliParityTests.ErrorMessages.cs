#nullable enable
using System;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// The message of an unhandled error (issue #258): the script runs with cscript and with the command line tool - the error lines must be the
        /// same (what VBScript names: the built-in function, the value, the source "(null)" and the system message of an HRESULT)
        /// </summary>
        [TestMethod]
        [DataRow("x = Mid(\"abc\", 0)")]
        [DataRow("x = CLng(\"a\")")]
        [DataRow("x = CInt(1E10)")]
        [DataRow("x = Sqr(-1)")]
        [DataRow("x = String(-1, \"a\")")]
        [DataRow("Set x = 5")]
        [DataRow("x = CInt(Null)")]
        [DataRow("Err.Raise vbObjectError + 5")]
        [DataRow("Err.Raise 1000")]
        [DataRow("Dim a : a = 5 : a.Foo")]
        [DataRow("x = Array(1)(5)")]
        [DataRow("Err.Raise 5, \"MySrc\", \"My description\"")]
        [DataRow("x = Right(\"a\", -1)")] // issue #422 F41: it was 'LEFT'
        [DataRow("x = Left(\"a\", -1)")]
        [DataRow("x = Chr(256)")]
        [DataRow("x = InStr(0, \"a\", \"a\")")]
        [DataRow("x = InStrRev(\"a\", \"a\", 0)")]
        [DataRow("x = Asc(\"\")")]
        [DataRow("x = Asc(Null)")]
        [DataRow("x = AscW(\"\")")]
        [DataRow("x = WeekdayName(0)")]
        [DataRow("x = Escape(Null)")]
        [DataRow("x = Unescape(Null)")]
        [DataRow("x = CBool(\"abc\")")]
        [DataRow("x = Chr(Null)")] // issue #422 F42: it was Chr(0)
        [DataRow("x = Eval(\"1 +\")")] // issue #422 F43: it was a message of Skrypton
        [DataRow("x = 2 * Eval(\"1 2\")")]
        [DataRow("WScript.Echo \"a\" + 1")] // issue #422 F44: it was 'a'
        [DataRow("WScript.Echo \"\" + 1")]
        [DataRow("WScript.Echo -\"b\"")]
        [DataRow("WScript.Echo Not \"a\"")] // it was 'Not'
        [DataRow("WScript.Echo 1 Or \"x y\"")]
        [DataRow("If \"a\" > 1 Then WScript.Echo 1")]
        [DataRow("Dim a(2) : x = a(Null)")] // issue #422 F45: it was a message of .NET
        [DataRow("Dim a(2) : a(\"x\") = 1")]
        [DataRow("x = Array(1)(\"a\")")]
        [DataRow("Dim a(2) : x = a(\"5\")")]
        [DataRow("x = Abs(\"a\")")] // issue #422 F46: an argument names its value, not the function (it was 'Abs')
        [DataRow("x = Mid(\"abc\", \"x\")")]
        [DataRow("x = Left(\"a\", Null)")] // it had no name
        [DataRow("x = Space(Null)")] // it was 'Space'
        [DataRow("x = String(2, Null)")]
        [DataRow("x = InStr(Null, \"a\", \"a\")")]
        [DataRow("x = StrComp(\"a\", \"b\", Null)")]
        [DataRow("x = ChrW(Null)")]
        [DataRow("x = MonthName(Null)")]
        [DataRow("x = DateValue(Null)")]
        [DataRow("x = Rnd(Null)")]
        [DataRow("x = CBool(Null)")] // a conversion function names itself
        [DataRow("Sub S(a)\r\nEnd Sub\r\ns 1, 2")] // issue #422 T1: 450 names the procedure as it is declared
        [DataRow("Function F()\r\nEnd Function\r\nx = f(1)")]
        [DataRow("Function Add(a)\r\nEnd Function\r\nx = Add()")]
        [DataRow("x = Array(1)(Nothing)")] // issue #422 T7a: it was element 0
        [DataRow("Set f = CreateObject(\"Scripting.FileSystemObject\") : x = f.Drives(1)")] // issue #422 T2: it was 438
        [DataRow("Set f = CreateObject(\"Scripting.FileSystemObject\") : x = f.Drives(\"Q\")")]
        [DataRow("Set f = CreateObject(\"Scripting.FileSystemObject\") : x = f.GetFolder(\"C:\\Windows\").Files(1)")] // it was 53
        [DataRow("WScript.Echo 1\r\nClass Len\r\nEnd Class")] // issue #422 F48: a class with the name of a built-in function / value / object of the host is Name redefined before the first statement
        [DataRow("On Error Resume Next\r\nClass vbCrLf\r\nEnd Class")]
        [DataRow("Class Err\r\nEnd Class")]
        [DataRow("Class [Now]\r\nEnd Class")]
        [DataRow("Class WScript\r\nEnd Class")]
        [DataRow("Dim c : c = \"x = (1\" : Execute c")] // issue #422 T3: a compilation error of code of the run time, it was a runtime error 1002
        [DataRow("Dim c, x : c = \"(1\" : x = Eval(c)")]
        [DataRow("x = (1")] // it was a message of Skrypton
        [DataRow("Sub F(x, y)\r\nEnd Sub\r\nF 1, (2")]
        [DataRow("Dim r : Set r = Empty")] // issue #422 T7: Set of Empty is 424 '[undefined]', it was valid
        [DataRow("Dim e : WScript.Echo e Is Nothing")] // 424 without a name
        [DataRow("Dim r : Set r = Null")] // 'Null', it had no name
        public void UnhandledErrorMessageAsCscript(string statement)
        {
            string script = Path.Combine(Path.GetTempPath(), "skrypton_error_" + Guid.NewGuid().ToString("N") + ".vbs");
            File.WriteAllText(script, statement + "\r\n");
            try
            {
                var cscript = new System.Diagnostics.ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cscript.exe"), "//NoLogo \"" + script + "\"")
                {
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true,
                };
                string expected;
                using (System.Diagnostics.Process process = System.Diagnostics.Process.Start(cscript)!)
                {
                    expected = process.StandardError.ReadToEnd() + process.StandardOutput.ReadToEnd();
                    process.WaitForExit();
                }
                CliRunner.Result result = CliRunner.Run(new[] { script });
                Assert.AreEqual(ErrorLine(expected), ErrorLine(result.StandardError + result.StandardOutput), statement);
            }
            finally
            {
                File.Delete(script);
            }
        }

        /// <summary>
        /// The first line of the error without the path of the script: "(1, 1) Microsoft VBScript runtime error: ..."
        /// </summary>
        private static string ErrorLine(string output)
        {
            string line = CliRunner.Lines(output)[0];
            int end = line.IndexOf(".vbs", StringComparison.OrdinalIgnoreCase);
            return (end < 0) ? line : line.Substring(end + 4);
        }
    }
}
