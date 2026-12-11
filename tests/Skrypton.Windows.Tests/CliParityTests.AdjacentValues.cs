#nullable enable
using System;
using System.IO;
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
        public void AdjacentValuesAsCscript(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_adjacent_" + Guid.NewGuid().ToString("N") + ".vbs");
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
                Assert.AreEqual(WithoutScriptPath(expected), WithoutScriptPath(result.StandardError + result.StandardOutput), script);
            }
            finally
            {
                File.Delete(path);
            }
        }
    }
}
