#nullable enable
using System;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        private sealed class NoLogger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        /// <summary>
        /// Issue #455: the fix of a variable that is never read (SKY209) keeps what the script does - cscript writes the same for the script before and
        /// after the fix (a call that stays a call statement, with its ByRef arguments), and the CLI writes what cscript writes for the fixed script
        /// </summary>
        [TestMethod]
        [DataRow("Function G(p)\r\n    Dim retval: retval = 0\r\n    G = p + 1\r\nEnd Function\r\nWScript.Echo G(1)", 1)]
        [DataRow("Class Thing\r\n    Public Saved\r\n    Function Save()\r\n        Saved = Saved + 1\r\n        Save = True\r\n    End Function\r\n    Function M(a, b)\r\n        WScript.Echo \"M\", a, b\r\n    End Function\r\nEnd Class\r\nFunction F(ByRef a)\r\n    a = a + 1\r\n    F = a\r\nEnd Function\r\nSub S(obj, n)\r\n    Dim r: r = obj.Save()\r\n    Dim q\r\n    q = 0 : q = obj.M(1, (n)) : WScript.Echo \"after\"\r\n    Dim t\r\n    t = F(n)\r\n    WScript.Echo n\r\nEnd Sub\r\nDim o, k : Set o = New Thing : k = 1\r\nS o, k\r\nWScript.Echo o.Saved, k", 3)]
        [DataRow("Sub S(p)\r\n    Dim a, b\r\n    a = 1 : b = 2\r\n    a = \"x\" & 2 ' why\r\n    Set a = Nothing\r\n    WScript.Echo \"p\" : a = vbCrLf\r\n    a = -1 : WScript.Echo \"q\"\r\n    Dim o\r\n    Set o = p\r\nEnd Sub\r\nS CreateObject(\"Scripting.Dictionary\")", 3)]
        public void TheFixOfAVariableThatIsNeverReadKeepsWhatTheScriptDoesAsCscript(string script, int fixes)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(WindowsRuntimeHost.CreateDefault(), new NoLogger(), CultureInfo.InvariantCulture,
                new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            using (engine)
            {
                engine.VerificationMode = ScriptVerificationMode.CollectAllIssues;
                engine.SetCode(script);
                engine.CompileCode().Dispose();
                ScriptFix[] all = engine.Errors.Where(e => e.Code == "SKY209").SelectMany(e => e.Fixes).ToArray();
                Assert.HasCount(fixes, all, string.Join(" | ", engine.Errors.Select(e => e.Line + ":" + e.Code + " " + e.Description)));
                string expected = CscriptOutputOf(script);
                foreach (ScriptFix fix in all)
                {
                    string[] lines = script.Split(new[] { "\r\n" }, StringSplitOptions.None);
                    foreach (ScriptTextEdit edit in fix.Edits.OrderByDescending(e => e.Line).ThenByDescending(e => e.Column))
                        lines[edit.Line - 1] = lines[edit.Line - 1].Remove(edit.Column, edit.Length).Insert(edit.Column, edit.NewText);
                    string fixedScript = string.Join("\r\n", lines);
                    Assert.AreEqual(WithoutScriptPath(expected), WithoutScriptPath(CscriptOutputOf(fixedScript)), fix.Title + ":\r\n" + fixedScript);
                    AssertSameOutputAsCscript(fixedScript);
                }
            }
        }

        private static string CscriptOutputOf(string script)
        {
            string path = Path.Combine(Path.GetTempPath(), "skrypton_neverread_" + Guid.NewGuid().ToString("N") + ".vbs");
            File.WriteAllText(path, script + "\r\n");
            try
            {
                return CscriptOutput(path);
            }
            finally
            {
                File.Delete(path);
            }
        }
    }
}
