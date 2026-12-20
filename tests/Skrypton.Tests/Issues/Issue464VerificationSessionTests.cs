#nullable enable
using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.Application;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// Issue #464 D13-A: a verification session takes the parts of a program (D15-A, D19-A: as the host joins them - the generated parts, the global
    /// script, each handler with its SUB and END SUB lines) and reports the errors of CompileCode with CollectAllIssues, by part (D20-A), without an
    /// assembly (D12-A); a block that is not closed in a part gives errors in that part only (F31); a "Variable is undefined" error is at its name
    /// (D18-B)
    /// </summary>
    [TestClass]
    public sealed class Issue464VerificationSessionTests : TestBase
    {
        private static readonly ScriptEngineConfiguration HostConfiguration = new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript);

        private IScriptVerificationSession StartSession()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, HostConfiguration);
            return engine.StartVerificationSession();
        }

        private IReadOnlyList<Error> ErrorsOfCompileCode(string code)
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, HostConfiguration);
            engine.VerificationMode = ScriptVerificationMode.CollectAllIssues;
            engine.SetCode(code);
            try
            {
                using CompiledCodeHandle handle = engine.CompileCode();
            }
            catch (Exception e) when (!(e is OutOfMemoryException))
            {
                // the errors are in Errors
            }
            return engine.Errors;
        }

        private static string Describe(Error e) => $"{e.Line}|{e.Severity}|{e.Code}|{e.Description}";

        private static ScriptPart[] HostProgram(params (string Name, string Code)[] handlers) =>
            new[] { new ScriptPart("INTERNAL", "' ===== module:INTERNAL line:0\r\nOPTION EXPLICIT"), new ScriptPart("GLOBAL", "' ===== module:GLOBAL line:1\r\nDim g\r\ng = 1") }
                .Concat(handlers.Select(h => new ScriptPart(h.Name, h.Code)))
                .ToArray();

        [TestMethod]
        [DataRow("CT127_Dialog_1305.vbs")]
        [DataRow("CT125_DialogGlobalScript.vbs")]
        [DataRow("db_TrumpfData_script_609_117971_5.vbs")]
        public void OnePartHasTheErrorsOfCompileCode(string file)
        {
            string code = TextResourceHelper.LoadResourceText<CncIn>("Skrypton.Tests.VbsResources." + file);
            using IScriptVerificationSession session = StartSession();
            ScriptVerification verification = session.Verify(new[] { new ScriptPart("Program", code) });
            // the same errors, warnings and hints - D18-B moves a "Variable is undefined" error to its name, so the column is not compared
            CollectionAssert.AreEqual(ErrorsOfCompileCode(code).Select(Describe).ToArray(), verification.Errors.Select(Describe).ToArray());
            Assert.IsTrue(verification.Errors.All(e => e.Part == "Program"));
            Assert.AreEqual(ScriptWeight.Measure(code, TestCulture).Weight, verification.Weight);
        }

        [TestMethod]
        [DataRow("DC_DATA__hlsysscript_cncIN.generated.vbs")]
        [DataRow("CT127_Dialog_1305.vbs")]
        public void ThePositionsOfAPartAreKeptWhenThePartsAroundItChange(string file)
        {
            // O3: a part that does not change keeps its tokens; they are the tokens of its lines in the program also when a part before it gets
            // more lines (its line in the program changes) or a part after it changes
            string script = TextResourceHelper.LoadResourceText<CncIn>("Skrypton.Tests.VbsResources." + file);
            int scriptLines = script.Replace("\r\n", "\n").Split('\n').Length;
            using IScriptVerificationSession session = StartSession();
            foreach ((int before, int after) in new[] { (0, 0), (0, 1), (2, 1), (2, 3), (5, 3) })
            {
                string first = "' before\r\n" + string.Concat(Enumerable.Repeat("g0 = \"a: b\" ' c\r\n", before)) + "g0 = 1";
                string last = "SUB ZZ()\r\n  Dim a\r\n  a = " + after + " : a = a + #2026-12-20#\r\nEND SUB";
                int firstLines = before + 2;
                ScriptVerification verification = session.Verify(new[] { new ScriptPart("First", first), new ScriptPart("Script", script), new ScriptPart("Last", last) });
                string[] expected = ErrorsOfCompileCode(first + "\r\n" + script + "\r\n" + last)
                    .Select(e => $"{e.Line}|{((e.Code == "500") ? -1 : e.Column)}|{e.Code}|{e.Description}")
                    .ToArray();
                string[] actual = verification.Errors
                    .Select(e => $"{e.Line + ((e.Part == "Script") ? firstLines : (e.Part == "Last") ? firstLines + scriptLines : 0)}|{((e.Code == "500") ? -1 : e.Column)}|{e.Code}|{e.Description}")
                    .ToArray();
                CollectionAssert.AreEqual(expected, actual, $"{before} lines before, {after} after: " + string.Join(" | ", actual.Zip(expected, (a, x) => a + " / " + x).Where(p => p.Split('/')[0].Trim() != p.Split('/')[1].Trim()).Take(3)));
            }
        }

        [TestMethod]
        public void AnErrorIsAtItsLineInItsPart()
        {
            using IScriptVerificationSession session = StartSession();
            ScriptVerification verification = session.Verify(HostProgram(("O1_OnSave", "SUB O1_OnSave()\r\n  g = 2\r\n  x = g\r\nEND SUB")));
            ScriptPartError error = verification.Errors.Single(e => e.Severity == ScriptDiagnosticSeverity.Error);
            // (the O2 test below shows all errors when one fails)
            Assert.AreEqual("O1_OnSave", error.Part);
            Assert.AreEqual(3, error.Line, "the line in the part");
            Assert.AreEqual("Variable is undefined: 'x'", error.Description);
            Assert.AreEqual(2, error.Column, "at the name (D18-B)");
            Assert.AreEqual(1, error.Length);
            ScriptTextEdit declare = error.Fixes.Single(f => f.Title == "Declare x with Dim").Edits.Single();
            Assert.AreEqual(3, declare.Line, "the edit of a fix is in the part too");
        }

        [TestMethod]
        public void EachUndefinedNameOfAStatementIsAtItsColumn()
        {
            using IScriptVerificationSession session = StartSession();
            ScriptVerification verification = session.Verify(HostProgram(("O1_OnSave", "SUB O1_OnSave()\r\na = b + c\r\nEND SUB")));
            CollectionAssert.AreEqual(
                new[] { "2:0:1 'a'", "2:4:1 'b'", "2:8:1 'c'" },
                verification.Errors.Where(e => e.Code == "500").Select(e => $"{e.Line}:{e.Column}:{e.Length} {e.Description.Substring(e.Description.IndexOf('\'', StringComparison.Ordinal))}").ToArray());
        }

        [TestMethod]
        public void ABlockThatIsNotClosedGivesErrorsInItsPartOnly()
        {
            // F31: before, an If without its End If gave errors in the handlers after it (at their SUB and END SUB lines); D21-B: one error, at the If
            using IScriptVerificationSession session = StartSession();
            ScriptVerification verification = session.Verify(HostProgram(
                ("O1_OnSave", "SUB O1_OnSave()\r\n  g = 2\r\nEND SUB"),
                ("O2_OnSave", "SUB O2_OnSave()\r\n  If g = 1 Then\r\n    g = 3\r\nEND SUB"),
                ("O3_OnSave", "SUB O3_OnSave()\r\n  g = 4\r\nEND SUB"),
                ("O4_OnSave", "SUB O4_OnSave()\r\n  x = 5\r\nEND SUB")));
            ScriptPartError[] errors = verification.Errors.Where(e => e.Severity == ScriptDiagnosticSeverity.Error).ToArray();
            CollectionAssert.AreEqual(new[] { "O2_OnSave", "O4_OnSave" }, errors.Select(e => e.Part).Distinct().ToArray(), string.Join(" | ", errors.Select(e => e.Part + " " + e.Line + " " + e.Description)));
            CollectionAssert.AreEqual(new[] { "2:1014 Expected 'End'" }, errors.Where(e => e.Part == "O2_OnSave").Select(e => e.Line + ":" + e.Code + " " + e.Description).ToArray(), "once, at the If that is not closed (D21-B): " + string.Join(" | ", errors.Select(e => e.Part + " " + e.Line + " " + e.Description)));
            Assert.AreEqual("Variable is undefined: 'x'", errors.Single(e => e.Part == "O4_OnSave").Description, "the other parts are verified");
        }

        [TestMethod]
        public void ALineThatDoesNotParseHidesNoOtherErrorOfItsPart()
        {
            // F45: only the line of the error is empty in the program, as CompileCode does it - the rest of the part is verified
            using IScriptVerificationSession session = StartSession();
            ScriptVerification verification = session.Verify(HostProgram(("H1", "SUB H1()\r\n  g = \"a\"b\"\r\n  y = 1\r\nEND SUB")));
            CollectionAssert.AreEqual(
                new[] { "H1 2 1033", "H1 3 500" },
                verification.Errors.Where(e => e.Severity == ScriptDiagnosticSeverity.Error).Select(e => $"{e.Part} {e.Line} {e.Code}").ToArray(),
                string.Join(" | ", verification.Errors.Select(e => $"{e.Part} {e.Line} {e.Code} {e.Description}")));
        }

        [TestMethod]
        public void AnErrorOfTheCSharpCompilerStaysInItsPartWhileAnotherPartChanges()
        {
            // O4: a procedure that is not changed keeps the diagnostics of its C# syntax tree; its errors move with its part
            using IScriptVerificationSession session = StartSession();
            const string H2 = "SUB H2()\r\n  Exit Sub\r\n  g = 1\r\nEND SUB"; // a statement after Exit Sub: CS0162, an error with TreatWarningsAsErrors
            for (int i = 0; i < 3; i++)
            {
                string h1 = "SUB H1()\r\n" + string.Concat(Enumerable.Repeat("  g = " + i + "\r\n", i + 1)) + "END SUB";
                ScriptVerification verification = session.Verify(HostProgram(("H1", h1), ("H2", H2)));
                ScriptPartError error = verification.Errors.Single(e => e.Severity == ScriptDiagnosticSeverity.Error);
                Assert.AreEqual("H2", error.Part, error.Description);
                Assert.AreEqual(3, error.Line, error.Description);
                Assert.StartsWith("Compilation failed - CS0162: ", error.Description);
            }
            Assert.IsFalse(session.Verify(HostProgram(("H1", "SUB H1()\r\nEND SUB"), ("H2", H2.Replace("Exit Sub", "g = 2")))).Errors.Any(e => e.Severity == ScriptDiagnosticSeverity.Error), "fixed");
        }

        [TestMethod]
        public void TheSamePartsAreNotVerifiedAgain()
        {
            using IScriptVerificationSession session = StartSession();
            ScriptPart[] parts = HostProgram(("O1_OnSave", "SUB O1_OnSave()\r\n  x = 1\r\nEND SUB"));
            ScriptVerification first = session.Verify(parts);
            ScriptVerification second = session.Verify(parts.Select(p => new ScriptPart(p.Name, p.Code)).ToArray());
            Assert.AreEqual(0m, first.ReusedWeight);
            Assert.AreEqual(first.Weight, second.ReusedWeight, "nothing changed");
            CollectionAssert.AreEqual(first.Errors.Select(Describe).ToArray(), second.Errors.Select(Describe).ToArray());
            Assert.AreEqual(parts.Sum(p => ScriptWeight.Measure(p.Code, TestCulture).Weight), first.Weight, "the weight of the program is the sum of its parts");
        }

        [TestMethod]
        [DoNotParallelize]
        public void ADisposedSessionKeepsNoCompilation()
        {
            // F47: a script domain keeps the dispatcher of a closed session (its lease does not end) - the session must not keep its C# compilation
            // (about 8 MB per session here before; the bound leaves room for the caches that are shared)
            string global = string.Concat(Enumerable.Range(0, 2000).Select(i => $"Dim v{i}\r\nv{i} = \"{i}\" & Len(\"abc\")\r\n"));
            ScriptPart[] parts = new[] { new ScriptPart("GLOBAL", global) }
                .Concat(Enumerable.Range(0, 20).Select(h => new ScriptPart("H" + h, $"SUB H{h}()\r\n  v{h} = {h}\r\nEND SUB")))
                .ToArray();
            for (int warmUp = 0; warmUp < 3; warmUp++)
            {
                using IScriptVerificationSession warm = StartSession();
                _ = warm.Verify(parts); // the caches that sessions share (references, JIT) are not the memory of a session
            }
            long Live()
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                return GC.GetTotalMemory(true);
            }

            long before = Live();
            List<IScriptVerificationSession> closed = new List<IScriptVerificationSession>();
            for (int s = 0; s < 3; s++)
            {
                IScriptVerificationSession session = StartSession();
                _ = session.Verify(parts);
                session.Dispose();
                closed.Add(session);
            }
            long kept = Live() - before;
            GC.KeepAlive(closed);
            Assert.IsLessThan(8L * 1024L * 1024L, kept, $"{kept / 1024} KB kept by 3 disposed sessions");
        }

        [TestMethod]
        public void PartsAreChecked()
        {
            using IScriptVerificationSession session = StartSession();
            _ = Assert.ThrowsExactly<ArgumentException>(() => session.Verify(new[] { new ScriptPart("A", "x = 1"), new ScriptPart("a", "y = 1") }), "two parts of a name");
            _ = Assert.ThrowsExactly<ArgumentNullException>(() => session.Verify(null!));
            _ = Assert.ThrowsExactly<ArgumentException>(() => new ScriptPart("", "x = 1"));
            session.Dispose();
            _ = Assert.ThrowsExactly<ObjectDisposedException>(() => session.Verify(new[] { new ScriptPart("A", "x = 1") }));
        }

        [TestMethod]
        public void TheSessionStartsBeforeTheCodeIsCompiled()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, HostConfiguration);
            engine.SetCode("x = 1");
            using (IScriptVerificationSession session = engine.StartVerificationSession())
                Assert.IsEmpty(session.Verify(new[] { new ScriptPart("A", "x = 1") }).Errors);
            using CompiledCodeHandle handle = engine.CompileCode(); // the engine is not changed by the session
            _ = Assert.ThrowsExactly<InvalidOperationException>(() => engine.StartVerificationSession());
        }
    }
}
