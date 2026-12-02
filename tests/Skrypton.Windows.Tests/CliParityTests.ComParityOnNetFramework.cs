#nullable enable
#if NETFRAMEWORK
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        private static string ParityFolder => Path.Combine(CliRunner.RepositoryRoot, "tests", "Skrypton.Tests", "VbsResources");

        private static string? _temporaryFolder;

        /// <summary>
        /// A temporary folder of this test run: the parity scripts write files of fixed names there (GetSpecialFolder(2)), and Skrypton.Tests runs the
        /// same scripts at the same time (the test projects run in parallel)
        /// </summary>
        [AssemblyInitialize]
        public static void UseTemporaryFolderOfTheRun(TestContext context)
        {
            _ = context;
            _temporaryFolder = Path.Combine(Path.GetTempPath(), "skrypton_netfx_tests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_temporaryFolder);
            Environment.SetEnvironmentVariable("TEMP", _temporaryFolder);
            Environment.SetEnvironmentVariable("TMP", _temporaryFolder);
        }

        [AssemblyCleanup]
        public static void DeleteTemporaryFolderOfTheRun()
        {
            if (_temporaryFolder == null)
                return;
            try
            {
                Directory.Delete(_temporaryFolder, recursive: true);
            }
            catch (IOException)
            {
                // a file that a process of a test still has open - the folder of the system removes it later
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

        /// <summary>
        /// Every parity script (tests\Skrypton.Tests\VbsResources\ComParity_*.vbs, the expected output captured with cscript) also on .NET Framework:
        /// Skrypton.Tests runs them on .NET only, but Skrypton.Windows.NetFx runs on .NET Framework in production - where the reflection and the
        /// formatting of .NET Framework differ (element.attributes was "Subscript out of range" there only - issue #388)
        /// </summary>
        public static IEnumerable<object[]> ParityScripts => Directory.GetFiles(ParityFolder, "ComParity_*.vbs")
            .Select(path => Path.GetFileNameWithoutExtension(path))
            .Where(name => File.Exists(Path.Combine(ParityFolder, name + ".expected.txt")))
            // Outlook: here it would be the Outlook of the machine (busy, or not installed on the build agent) - Skrypton.Tests runs the script
            // with its test service of Outlook
            .Where(name => name != "ComParity_OutlookApplication")
            .OrderBy(name => name, StringComparer.Ordinal)
            .Select(name => new object[] { name });

        [TestMethod]
        [DynamicData(nameof(ParityScripts))]
        public void ParityScriptOnNetFramework(string name)
        {
            string script = Path.Combine(Path.GetTempPath(), "skrypton_netfx_" + Guid.NewGuid().ToString("N") + ".vbs");
            var environment = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["SKRYPTON_PARITY_VAR"] = "parity-value" };
            var templates = new List<string>();
            foreach (string extension in new[] { "docx", "xlsx" })
            {
                // an Office template of the script is passed as a file (as for cscript and in Skrypton.Tests)
                string template = Path.Combine(ParityFolder, name + ".template." + extension);
                if (!File.Exists(template))
                    continue;
                string copy = Path.Combine(Path.GetTempPath(), "skrypton_netfx_template_" + Guid.NewGuid().ToString("N") + "." + extension);
                File.Copy(template, copy);
                templates.Add(copy);
                environment["SKRYPTON_PARITY_" + extension.ToUpperInvariant()] = copy;
            }

            // the parity scripts write with Out (cscript: WScript.Echo)
            string text = File.ReadAllText(Path.Combine(ParityFolder, name + ".vbs"));
            File.WriteAllText(script, "Sub Out(s) : WScript.Echo \"\" & s : End Sub\r\n" + text);
            // a script that sets WshShell.CurrentDirectory changes the directory of the process: it runs in a process of its own (the tests in this
            // process start cscript, which would start in that directory)
            bool changesCurrentDirectory = text.IndexOf(".CurrentDirectory =", StringComparison.OrdinalIgnoreCase) >= 0;
            bool usesClipboard = name.Contains("HtmlFile"); // one test of the clipboard at a time (they run in parallel)
            if (usesClipboard)
                System.Threading.Monitor.Enter(SharedMachineState.Clipboard);
            string? clipboard = usesClipboard ? new WindowsHostClipboardHostService().GetText("Text") : null;
            try
            {
                CliRunner.Result result;
                if (changesCurrentDirectory)
                {
                    foreach (KeyValuePair<string, string> variable in environment)
                        Environment.SetEnvironmentVariable(variable.Key, variable.Value); // the process inherits them
                    result = CliRunner.RunProcess(new[] { "/culture:en-US", script });
                }
                else
                {
                    result = CliRunner.Run(new[] { "/culture:en-US", script }, environment);
                }
                AssertSameOutput(name, File.ReadAllText(Path.Combine(ParityFolder, name + ".expected.txt")), result);
            }
            finally
            {
                File.Delete(script);
                foreach (string template in templates)
                    File.Delete(template);
                if (clipboard != null)
                    new WindowsHostClipboardHostService().SetText("Text", clipboard);
                if (usesClipboard)
                    System.Threading.Monitor.Exit(SharedMachineState.Clipboard);
            }
        }
    }
}
#endif
