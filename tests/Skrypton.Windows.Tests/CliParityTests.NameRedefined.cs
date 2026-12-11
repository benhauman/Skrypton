#nullable enable
using System;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// The compilation error "Name redefined" (issues #268, #288): the script runs with cscript and with the command line tool - the error lines must
        /// be the same (the line and the column of the name that is redefined)
        /// </summary>
        [TestMethod]
        [DataRow("Dim r\r\nWScript.Echo 1\r\nDim r")]
        [DataRow("Const c = 1\r\nConst c = 2")]
        [DataRow("Dim x\r\n  Dim y, x")]
        [DataRow("Class Node\r\nEnd Class\r\nDim node")]
        [DataRow("Sub S\r\nEnd Sub\r\nDim s")]
        [DataRow("Function F\r\nEnd Function\r\nDim a, f")]
        [DataRow("Dim A\r\nSub A()\r\nEnd Sub")] // the redefinition is the Sub, not the Dim above it (issue #416)
        [DataRow("Dim F\r\nFunction F()\r\nEnd Function")]
        [DataRow("Dim Node\r\nClass Node\r\nEnd Class")]
        [DataRow("Dim x, y : Dim y")] // the column of the name token, not the first "y" on the line (issue #422 T2)
        [DataRow("Dim yy, y : Dim y")]
        [DataRow("Dim a : Dim b, a")]
        public void NameRedefinedAsCscript(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_redefined_" + Guid.NewGuid().ToString("N") + ".vbs");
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

        /// <summary>
        /// The first line of the output without the path of the script: "(3, 5) Microsoft VBScript compilation error: Name redefined"
        /// </summary>
        private static string WithoutScriptPath(string output)
        {
            string line = CliRunner.Lines(output)[0];
            int end = line.IndexOf(".vbs", StringComparison.OrdinalIgnoreCase);
            return (end < 0) ? line : line.Substring(end + 4);
        }
    }
}
