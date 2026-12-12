#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 T3c - the translation records the errors that it can go on after (Set without "=", two values
    /// next to each other, a redefined name) and CompileCode reports them all from one translation; only after a fatal error is the script
    /// translated again without that line
    /// </summary>
    [TestClass]
    public sealed class Issue422CollectedErrorsTests : TestBase
    {
        private IEagerScriptEngine CreateEngine(string body)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            engine.VerificationMode = ScriptVerificationMode.CollectAllIssues;
            engine.SetCode(body + "\r\n' " + Guid.NewGuid().ToString("N")); // a new version every time (the comment last: the lines keep their numbers)
            return engine;
        }

        /// <summary>
        /// The default (FastFailOnFirstErrors, to execute a script) stops at the first error - no further translation
        /// </summary>
        [TestMethod]
        public void FastFailStopsAtTheFirstError()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            Assert.AreEqual(ScriptVerificationMode.FastFailOnFirstErrors, engine.VerificationMode, "the default");
            engine.SetCode("Dim x, a, b\r\nx = a b\r\nx = 1 : 42\r\n' " + Guid.NewGuid().ToString("N"));
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.HasCount(1, engine.Errors);
            Assert.AreEqual(2, engine.Error.Line);
        }

        [TestMethod]
        public void TheVerificationModeIsSetBeforeCompileCode()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => engine.VerificationMode = ScriptVerificationMode.Unknown);
            engine.SetCode("Dim x\r\n' " + Guid.NewGuid().ToString("N"));
            engine.VerificationMode = ScriptVerificationMode.CollectAllIssues;
            engine.CompileCode().Dispose();
            Assert.ThrowsExactly<InvalidOperationException>(() => engine.VerificationMode = ScriptVerificationMode.FastFailOnFirstErrors);
        }

        private static string[] Positions(IEagerScriptEngine engine) => engine.Errors.Where(e => e.Severity == ScriptDiagnosticSeverity.Error).Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Number).ToArray();

        /// <summary>
        /// A redefined name at a Sub line is recorded and the translation goes on - the Sub line is not blanked, so its End Sub is no error of its own
        /// (it was "3:1 1002 ... End Sub" after the Sub line was blanked)
        /// </summary>
        [TestMethod]
        public void ARedefinedNameAtASubLineDoesNotMakeItsEndSubAnError()
        {
            using IEagerScriptEngine engine = CreateEngine("Dim A\r\nSub A()\r\nEnd Sub\r\nDim x\r\nx = 1 : 42");
            Assert.Throws<Exception>(() => engine.CompileCode());
            CollectionAssert.AreEqual(new[] { "2:5 1041", "5:9 1024" }, Positions(engine), string.Join(" | ", engine.Errors.Select(e => e.Line + ": " + e.Description)));
        }

        [TestMethod]
        public void TheRecoverableErrorsOfAScriptAreFoundInOneTranslation()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Dim oMailRequest, session, x, a, b, q\r\n" +
                "Set oMa ilRequest = session\r\n" +
                "x = a b\r\n" +
                "Dim q\r\n" +
                "Set x = s essi on(1)");
            Assert.Throws<Exception>(() => engine.CompileCode());
            CollectionAssert.AreEqual(new[] { "2:9 1011", "3:7 1025", "4:5 1041", "5:11 1025" }, Positions(engine), string.Join(" | ", engine.Errors.Select(e => e.Line + ": " + e.Description)));
            Assert.AreEqual(2, engine.Error.Line, "Error is the first one");
        }

        /// <summary>
        /// Issue #422 T4: two values next to each other in a condition of If ("Expected 'Then'", 1017), in the start value of For ("Expected 'To'", 1013)
        /// and in the condition of Loop While (1025) are recorded at the second value, and the translation goes on
        /// </summary>
        [TestMethod]
        public void TheRecoverableErrorsOfConditionsAreFoundInOneTranslation()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Dim a, b, i\r\n" +
                "If a b Then\r\n" +
                "End If\r\n" +
                "For i = a b To 3\r\n" +
                "Next\r\n" +
                "Do\r\n" +
                "Loop While a b");
            Assert.Throws<Exception>(() => engine.CompileCode());
            CollectionAssert.AreEqual(new[] { "2:6 1017", "4:11 1013", "7:14 1025" }, Positions(engine), string.Join(" | ", engine.Errors.Select(e => e.Line + ": " + e.Description)));
        }

        /// <summary>
        /// Two literals next to each other are recorded at the second one ("Expected end of statement") and the translation goes on - the recovered
        /// statement failed again later with a message of the translator (issue #422 F20)
        /// </summary>
        [TestMethod]
        [DataRow("Dim x\r\nx = 1 2\r\nx = 3 : 4", new[] { "2:7 1025", "3:9 1024" })]
        [DataRow("Dim x\r\nx = \"s\" 2", new[] { "2:9 1025" })]
        [DataRow("Dim x\r\nx = (1 2) * 3", new[] { "2:8 1006" })]
        [DataRow("Dim x\r\nx = 1 2 3\r\nx = 1 a", new[] { "2:7 1025", "3:7 1025" })]
        [DataRow("Sub f(a)\r\nEnd Sub\r\nf 1 2\r\nf 1, \"s\" 2.5", new[] { "3:5 1025", "4:10 1025" })]
        [DataRow("Dim x\r\nIf 1 2 Then\r\nEnd If\r\nFor x = 1 2 To 3\r\nNext\r\nDo\r\nLoop While 1 2", new[] { "2:6 1017", "4:11 1013", "7:14 1025" })]
        public void TwoLiteralsNextToEachOtherAreRecordedOnce(string body, string[] expected)
        {
            using IEagerScriptEngine engine = CreateEngine(body);
            Assert.Throws<Exception>(() => engine.CompileCode());
            CollectionAssert.AreEqual(expected, Positions(engine), string.Join(" | ", engine.Errors.Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Description)));
        }

        /// <summary>
        /// A second Default member of a class (1052, issue #422 F30) is recorded and the translation goes on
        /// </summary>
        [TestMethod]
        public void ASecondDefaultMemberIsRecorded()
        {
            using IEagerScriptEngine engine = CreateEngine("Class C\r\n    Public Default Function F\r\n    End Function\r\n    Public Default Function G\r\n    End Function\r\nEnd Class\r\nDim x\r\nx = 1 : 42");
            Assert.Throws<Exception>(() => engine.CompileCode());
            CollectionAssert.AreEqual(new[] { "4:20 1052", "8:9 1024" }, Positions(engine), string.Join(" | ", engine.Errors.Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Description)));
        }

        [TestMethod]
        public void AScriptWithoutErrorsStillCompiles()
        {
            using IEagerScriptEngine engine = CreateEngine("Dim x, a, b\r\nx = a + b\r\nSet x = Nothing");
            engine.CompileCode().Dispose();
            Assert.IsEmpty(engine.Errors);
        }
    }
}
