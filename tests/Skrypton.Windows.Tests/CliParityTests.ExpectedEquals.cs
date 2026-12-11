#nullable enable
using System;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Set without "=" (a name with a space in it: Set oMa ilRequest = session("mailrequest")) is the compilation error "Expected '='" at the
        /// token where the "=" was expected - it compiled as a call of the first name (issue #420); the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Sub ProcessIn\r\n    Dim oMailRequest\r\n    Set oMa ilRequest     = sessi on(\"mailrequest\")\r\nEnd Sub")]
        [DataRow("Dim oMailRequest\r\nSet oMa ilRequest     = sessi on(\"mailrequest\")")]
        [DataRow("Dim x\r\nSet x")]
        [DataRow("Dim o\r\nSet o.Item(1) q = Nothing")]
        [DataRow("Dim a\r\nWScript.Echo 1 : Set a  b = Nothing")]
        [DataRow("Dim s : s = \"Set s\" : Set s")] // after the last token, not after a "Set s" in a string (issue #422 T2)
        public void SetWithoutEqualsAsCscript(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_expected_equals_" + Guid.NewGuid().ToString("N") + ".vbs");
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
                StringAssert.Contains(expected, "Expected '='", "cscript reports the script as invalid");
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
