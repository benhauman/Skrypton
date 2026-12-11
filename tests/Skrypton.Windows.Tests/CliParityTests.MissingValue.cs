#nullable enable
using System;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A value that is missing is the compilation error "Syntax error" at the token where the value was expected - an empty last argument, an
        /// operator without an operand; a "," in a grouping bracket is "Expected ')'" (issue #422 T4). They compiled (an empty last argument) or failed
        /// without the position of the error; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Sub S\r\n    o.Method 1,\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = f(1, )\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = Array(\"a\", )\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = f(1,)\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = f(, )\r\nEnd Sub")]
        [DataRow("Sub S\r\n    x = f(1, , )\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Call f(1, )\r\nEnd Sub")]
        [DataRow("Sub S\r\n    o.M(1, )\r\nEnd Sub")]
        [DataRow("Sub S\r\n    o.M 1, 2,\r\nEnd Sub")]
        [DataRow("f 1,   ' a comment")]
        [DataRow("f 1, : x = 1")]
        [DataRow("Dim x\r\nFunction f(a)\r\nEnd Function\r\nf 1, 2,   ' a comment on line 4")]
        [DataRow("x = 1 &")]
        [DataRow("x = 1 &   ")]
        [DataRow("x = Not")]
        [DataRow("x = -")]
        [DataRow("x = 1 And")]
        [DataRow("x = * 2")]
        [DataRow("x = (& 2)")]
        [DataRow("x = f(* 2)")]
        [DataRow("x = 1 + * 2")]
        [DataRow("x = f(1 &)")]
        [DataRow("x = (1, )")]
        [DataRow("x = (1, 2)")]
        public void MissingValueAsCscript(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_missing_value_" + Guid.NewGuid().ToString("N") + ".vbs");
            File.WriteAllText(path, script + "\r\n");
            try
            {
                var cscript = new System.Diagnostics.ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cscript.exe"), "//NoLogo \"" + path + "\"")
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
                StringAssert.Contains(expected, "compilation error", "cscript reports the script as invalid");
                CliRunner.Result result = CliRunner.Run(new[] { path });
                Assert.AreEqual(WithoutScriptPath(expected), WithoutScriptPath(result.StandardError + result.StandardOutput), script);
            }
            finally
            {
                File.Delete(path);
            }
        }

        /// <summary>
        /// Empty arguments in the middle are valid VBScript (issue #422 T4: only the last one is an error)
        /// </summary>
        [TestMethod]
        [DataRow("Sub M(a, b, c)\r\nWScript.Echo IsEmpty(b)\r\nEnd Sub\r\nM 1, , 2")]
        [DataRow("Function F(a, b)\r\nF = IsEmpty(a) & \" \" & b\r\nEnd Function\r\nWScript.Echo F(, 2)")]
        [DataRow("x = -1 + -2 * - (3)\r\nWScript.Echo x, Not Not True, 1 - - 1")]
        [DataRow("WScript.Echo (1 + 2), ((3))")]
        public void ValidValuesAsCscript(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_valid_values_" + Guid.NewGuid().ToString("N") + ".vbs");
            File.WriteAllText(path, script + "\r\n");
            try
            {
                var cscript = new System.Diagnostics.ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cscript.exe"), "//NoLogo \"" + path + "\"")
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
                CliRunner.Result result = CliRunner.Run(new[] { path });
                Assert.AreEqual(expected, result.StandardError + result.StandardOutput, script);
            }
            finally
            {
                File.Delete(path);
            }
        }
    }
}
