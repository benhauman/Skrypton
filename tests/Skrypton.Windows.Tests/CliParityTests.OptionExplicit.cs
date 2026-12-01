#nullable enable
using System;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Option Explicit: an undeclared name is the same error as with cscript.exe - "Variable is undefined" (500) at the same line and column.
        /// Skrypton reports it when the script is translated (before the script runs - decided), cscript when the line runs: the output before the
        /// error is not compared, the error is. See https://learn.microsoft.com/en-us/previous-versions/bw9t3484(v=vs.85)
        /// </summary>
        [TestMethod]
        [DataRow("global", "Option Explicit\r\nDim a\r\na = 1\r\nb = 2\r\n")]
        [DataRow("procedure", "Option Explicit\r\nSub P\r\n  Dim x : x = 1\r\n  y = 2\r\nEnd Sub\r\nP\r\n")]
        [DataRow("read", "Option Explicit\r\nWScript.Echo zz\r\n")]
        [DataRow("for", "Option Explicit\r\nFor i = 1 To 2 : Next\r\n")]
        [DataRow("for each", "Option Explicit\r\nFor Each q In Array(1) : Next\r\nWScript.Echo \"after\"\r\n")]
        [DataRow("for each in a procedure", "Option Explicit\r\nSub P\r\n  For Each q In Array(1) : Next\r\nEnd Sub\r\nP\r\n")]
        public void OptionExplicitErrorIsTheOneOfCscript(string name, string content)
        {
            string script = Path.Combine(Path.GetTempPath(), "skrypton_optionexplicit_" + Guid.NewGuid().ToString("N") + ".vbs");
            File.WriteAllText(script, content);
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
                    expected = process.StandardOutput.ReadToEnd() + process.StandardError.ReadToEnd();
                    process.WaitForExit();
                }
                CliRunner.Result result = CliRunner.Run(new[] { script });
                string details = $"{name}: cscript:{Environment.NewLine}{expected}{Environment.NewLine}Skrypton:{Environment.NewLine}{result.StandardOutput}{result.StandardError}";
                Assert.AreEqual(ErrorOf(expected), ErrorOf(result.StandardOutput + result.StandardError), details);
                StringAssert.Contains(ErrorOf(expected), "Variable is undefined", details);
            }
            finally
            {
                File.Delete(script);
            }
        }

        /// <summary>
        /// The error line without the path of the script: "(4, 1) Microsoft VBScript runtime error: Variable is undefined: 'b'"
        /// </summary>
        private static string ErrorOf(string output)
        {
            string line = CliRunner.Lines(output).FirstOrDefault(l => l.Contains("Microsoft VBScript", StringComparison.Ordinal)) ?? "";
            int position = line.IndexOf(".vbs(", StringComparison.OrdinalIgnoreCase);
            return (position < 0) ? line : line.Substring(position + ".vbs".Length).Trim();
        }
    }
}
