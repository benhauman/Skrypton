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
        [DataRow("x = f(1, )", 9, 1, "x = f(1)")]
        [DataRow("x = f(1,)", 8, 1, "x = f(1)")]
        [DataRow("o.Method 1, 2,", 14, 0, "o.Method 1, 2")]
        [DataRow("o.Method 1, 2,   ' a comment", 17, 0, "o.Method 1, 2   ' a comment")]
        [DataRow("Call f(1, ) : x = 1", 10, 1, "Call f(1) : x = 1")]
        public void AnEmptyLastArgumentProposesToRemoveTheComma(string line, int column, int length, string fixedLine)
        {
            // issue #422 T4: "Syntax error" where the argument was expected (the ")", the end of the statement), the fix is not preferred - an
            // argument may be missing instead
            Error error = CompileError("Dim x, o\r\nFunction f(a)\r\nEnd Function\r\n" + line);
            Assert.AreEqual(1002, error.Number);
            Assert.AreEqual("Syntax error", error.Description);
            Assert.AreEqual(4, error.Line);
            Assert.AreEqual(column, error.Column);
            Assert.AreEqual(length, error.Length);
            ScriptFix fix = error.Fixes.Single();
            Assert.AreEqual("Remove the empty last argument", fix.Title);
            Assert.IsFalse(fix.IsPreferred);
            Assert.AreEqual(fixedLine, ApplyToLine(line, fix.Edits));
        }

        [TestMethod]
        [DataRow("x = 1 &", 7)]
        [DataRow("x = * 2", 4)]
        [DataRow("x = (1, 2)", 6)]
        public void AMissingOperandHasNoFix(string line, int column)
        {
            Error error = CompileError("Dim x\r\n" + line);
            Assert.AreEqual(2, error.Line);
            Assert.AreEqual(column, error.Column);
            Assert.IsEmpty(error.Fixes, "the operand that is missing is not known");
        }

        private static string ApplyToLine(string line, System.Collections.Generic.IEnumerable<ScriptTextEdit> edits) =>
            edits.OrderByDescending(e => e.Column).Aggregate(line, (text, edit) => text.Substring(0, edit.Column) + edit.NewText + text.Substring(edit.Column + edit.Length));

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
            (string result, string[] applied, Error? remaining) = AcceptPreferredFixes(script);
            Assert.IsNull(remaining, "every error had a preferred fix: " + remaining?.Description);
            CollectionAssert.AreEqual(new[] { "Remove the space: oMailRequest", "Remove the space: session", "Use oMailRequest" }, applied);
            StringAssert.Contains(result, "    Set oMailRequest     = session(\"mailrequest\")");
            StringAssert.Contains(result, "    Set oHLServer       = session(\"serverconnection\")");
            StringAssert.Contains(result, "    Set oMailRequest = session(\"mailrequest\")");
        }

        /// <summary>
        /// Not every error has a preferred fix: "auto fix" applies the safe ones and stops at the first error without one, which stays reported (the
        /// script does not compile) - "x = a b" may as well be "x = a + b"
        /// </summary>
        [TestMethod]
        public void AcceptingThePreferredFixesStopsAtAnErrorWithoutOne()
        {
            string script =
                "Option Explicit\r\n" +
                "Dim session, a, b, x\r\n" +
                "Sub ProcessIn\r\n" +
                "    Dim oMailRequest\r\n" +
                "    Set oMa ilRequest = session(\"mailrequest\")\r\n" +
                "    x = a b\r\n" +
                "End Sub";
            (string result, string[] applied, Error? remaining) = AcceptPreferredFixes(script);
            CollectionAssert.AreEqual(new[] { "Remove the space: oMailRequest" }, applied, "the safe fix is applied");
            StringAssert.Contains(result, "    Set oMailRequest = session(\"mailrequest\")");
            Assert.IsNotNull(remaining, "the script does not compile");
            Assert.AreEqual(1025, remaining.Number);
            Assert.AreEqual(6, remaining.Line);
            Assert.IsFalse(remaining.Fixes.Any(f => f.IsPreferred), "no preferred fix - the author decides");
            StringAssert.Contains(result, "    x = a b", "the line without a fix is unchanged");
        }

        /// <summary>
        /// "Auto fix": compile, apply the preferred fix of the error, compile again - until the script compiles or an error has no preferred fix (that
        /// error is returned); each round must remove its error, so it ends
        /// </summary>
        private (string Script, string[] Applied, Error? Remaining) AcceptPreferredFixes(string script)
        {
            string[] applied = Array.Empty<string>();
            for (int round = 0; round < 10; round++)
            {
                using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
                engine.SetCode(script + "\r\n' " + Guid.NewGuid().ToString("N"));
                try
                {
                    engine.CompileCode().Dispose();
                    return (script, applied, null);
                }
                catch (Exception)
                {
                    ScriptFix? preferred = engine.Error.Fixes.SingleOrDefault(f => f.IsPreferred);
                    if (preferred == null)
                        return (script, applied, engine.Error);
                    script = Apply(script, preferred);
                    applied = applied.Concat(new[] { preferred.Title }).ToArray();
                }
            }
            throw new AssertFailedException("the fixes did not converge: " + string.Join(", ", applied));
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
