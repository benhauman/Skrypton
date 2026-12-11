#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 T3d - an Error proposes fixes: text edits that a script editor can offer as "fix" / "auto
    /// fix" (IsPreferred)
    /// </summary>
    [TestClass]
    public sealed class Issue422FixesTests : TestBase
    {
        private Error CompileError(string body)
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            engine.SetCode(body + "\r\n' " + Guid.NewGuid().ToString("N")); // a new version every time (the comment last: the lines keep their numbers)
            Assert.Throws<Exception>(() => engine.CompileCode());
            return engine.Error;
        }

        private static string Apply(string script, ScriptFix fix)
        {
            string[] lines = script.Split(new[] { "\r\n" }, StringSplitOptions.None);
            foreach (ScriptTextEdit edit in fix.Edits.OrderByDescending(e => e.Line).ThenByDescending(e => e.Column))
                lines[edit.Line - 1] = lines[edit.Line - 1].Substring(0, edit.Column) + edit.NewText + lines[edit.Line - 1].Substring(edit.Column + edit.Length);
            return string.Join("\r\n", lines);
        }

        [TestMethod]
        public void ANameWithASpaceInASetStatementIsJoined()
        {
            const string script = "Dim oMailRequest, session\r\nSet oMa ilRequest     = session(\"mailrequest\")";
            Error error = CompileError(script);
            Assert.AreEqual(1011, error.Number);
            ScriptFix fix = error.Fixes.Single();
            Assert.AreEqual("Remove the space: oMailRequest", fix.Title);
            Assert.IsTrue(fix.IsPreferred, "the joined name is declared - an editor may apply it without asking");
            Assert.AreEqual("Dim oMailRequest, session\r\nSet oMailRequest     = session(\"mailrequest\")", Apply(script, fix));
        }

        [TestMethod]
        public void ANameWithSpacesInAnExpressionIsJoined()
        {
            const string script = "Dim oMailRequest, x\r\nSub ProcessIn\r\n    Set oMailRequest     = s essi on(\"mailrequest\")\r\n    x = session(\"serverconnection\")\r\nEnd Sub";
            Error error = CompileError(script);
            Assert.AreEqual(1025, error.Number);
            Assert.AreEqual(3, error.Line);
            Assert.AreEqual(29, error.Column, "essi (0-based)");
            ScriptFix fix = error.Fixes.Single();
            Assert.AreEqual("Remove the space: session", fix.Title);
            Assert.IsTrue(fix.IsPreferred);
            StringAssert.Contains(Apply(script, fix), "    Set oMailRequest     = session(\"mailrequest\")");
        }

        [TestMethod]
        public void NoFixWhenTheJoinedNameIsNotAName()
        {
            Error error = CompileError("Dim x, a, b\r\nx = a b");
            Assert.AreEqual(1025, error.Number);
            Assert.IsEmpty(error.Fixes, "\"ab\" is not a name of the script - \"x = a b\" may as well be \"x = a + b\"");
        }

        [TestMethod]
        public void AnUndefinedVariableProposesTheClosestNameOrADim()
        {
            const string script = "Option Explicit\r\nDim session\r\nSub ProcessIn\r\n    Dim oMailRequest\r\n    Set oMailRequestXXX = session\r\nEnd Sub";
            Error error = CompileError(script);
            Assert.AreEqual(500, error.Number);
            Assert.HasCount(2, error.Fixes);
            ScriptFix rename = error.Fixes[0];
            Assert.AreEqual("Use oMailRequest", rename.Title);
            Assert.IsTrue(rename.IsPreferred, "exactly one close name");
            StringAssert.Contains(Apply(script, rename), "    Set oMailRequest = session");
            ScriptFix declare = error.Fixes[1];
            Assert.AreEqual("Declare oMailRequestXXX with Dim", declare.Title);
            Assert.IsFalse(declare.IsPreferred);
            StringAssert.Contains(Apply(script, declare), "    Dim oMailRequestXXX\r\n    Set oMailRequestXXX = session");
        }

        /// <summary>
        /// Accepting every preferred fix ("auto fix") turns the script into one that compiles: each fix removes its error and adds none - the three
        /// line-22 mistakes of the CNCIn script (a space in a name in a Set, a space in a name in an expression, a typing error with Option Explicit)
        /// </summary>
        [TestMethod]
        public void AcceptingThePreferredFixesGivesAScriptThatCompiles()
        {
            string script =
                "Option Explicit\r\n" +
                "Dim session\r\n" +
                "Sub ProcessIn\r\n" +
                "    Dim oMailRequest, oHLServer\r\n" +
                "    Set oMa ilRequest     = session(\"mailrequest\")\r\n" +
                "    Set oHLServer       = s essi on(\"serverconnection\")\r\n" +
                "    Set oMailRequestXXX = session(\"mailrequest\")\r\n" +
                "End Sub";
            string[] fixed1 = new string[0];
            for (int round = 0; round < 10; round++)
            {
                using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
                engine.SetCode(script + "\r\n' " + Guid.NewGuid().ToString("N"));
                try
                {
                    engine.CompileCode().Dispose();
                    Assert.AreEqual(3, fixed1.Length, "three fixes were applied: " + string.Join(", ", fixed1));
                    StringAssert.Contains(script, "    Set oMailRequest     = session(\"mailrequest\")");
                    StringAssert.Contains(script, "    Set oHLServer       = session(\"serverconnection\")");
                    StringAssert.Contains(script, "    Set oMailRequest = session(\"mailrequest\")");
                    return;
                }
                catch (Exception)
                {
                    ScriptFix preferred = engine.Error.Fixes.SingleOrDefault(f => f.IsPreferred)
                        ?? throw new AssertFailedException($"no preferred fix for {engine.Error.Line}:{engine.Error.Column} {engine.Error.Description}");
                    script = Apply(script, preferred);
                    fixed1 = fixed1.Concat(new[] { preferred.Title }).ToArray();
                }
            }
            Assert.Fail("the fixes did not converge");
        }

        [TestMethod]
        public void AnErrorWithoutAFixHasNone()
        {
            Error error = CompileError("Dim abc\r\nDim abc");
            Assert.AreEqual(1041, error.Number);
            Assert.IsEmpty(error.Fixes);
        }
    }
}
