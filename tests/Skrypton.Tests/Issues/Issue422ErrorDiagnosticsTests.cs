#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 T3 - an Error carries its Severity, Code, Length (of the token) and Stage, so that
    /// IEagerScriptEngine.Errors can list the errors, warnings and hints of a verification
    /// </summary>
    [TestClass]
    public sealed class Issue422ErrorDiagnosticsTests : TestBase
    {
        private IEagerScriptEngine CreateEngine(string body)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            engine.SetCode("' " + Guid.NewGuid().ToString("N") + "\r\n" + body); // a new version every time
            return engine;
        }

        [TestMethod]
        public void AParseErrorHasItsCodeTokenLengthAndStage()
        {
            using IEagerScriptEngine engine = CreateEngine("Dim oMailRequest\r\nSet oMa ilRequest = session(\"mailrequest\")\r\n");
            Assert.Throws<Exception>(() => engine.CompileCode());
            Error error = engine.Errors.Single();
            Assert.AreEqual(ScriptDiagnosticSeverity.Error, error.Severity);
            Assert.AreEqual("1011", error.Code);
            Assert.AreEqual(1011, error.Number);
            Assert.AreEqual(8, error.Column, "ilRequest (0-based)");
            Assert.AreEqual("ilRequest".Length, error.Length);
            Assert.AreEqual(ScriptDiagnosticStage.Parse, error.Stage);
        }

        [TestMethod]
        public void ATranslationErrorHasItsStage()
        {
            using IEagerScriptEngine engine = CreateEngine("Dim abc\r\nDim abc\r\n");
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual("1041", engine.Error.Code);
            Assert.AreEqual(3, engine.Error.Length);
            Assert.AreEqual(ScriptDiagnosticStage.Translate, engine.Error.Stage);
            Assert.AreSame(engine.Error, engine.Errors.Single());
        }

        [TestMethod]
        public void AnUndeclaredVariableInStrictModeIsAtItsNameWithItsSkryptonCode()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: true, mode: ScriptEngineMode.EagerScript));
            engine.SetCode("' " + Guid.NewGuid().ToString("N") + "\r\nDim session\r\nSub ProcessIn\r\n    Dim oMailRequest\r\n    Set oMailRequestXXX = session\r\nEnd Sub\r\n");
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual(5, engine.Error.Line, "it was line 0");
            Assert.AreEqual(8, engine.Error.Column, "oMailRequestXXX (0-based)");
            Assert.AreEqual("oMailRequestXXX".Length, engine.Error.Length);
            Assert.AreEqual("SKY102", engine.Error.Code);
            Assert.AreEqual(ScriptDiagnosticStage.Translate, engine.Error.Stage);
        }

        [TestMethod]
        public void ARunErrorHasTheStageRun()
        {
            using IEagerScriptEngine engine = CreateEngine("Function Divide(a)\r\n    Divide = a / 0\r\nEnd Function\r\n");
            engine.CompileCode().Dispose();
            Assert.IsEmpty(engine.Errors);
            Assert.Throws<Exception>(() => engine.CallProcedure("Divide", 1));
            Assert.AreEqual("11", engine.Error.Code);
            Assert.AreEqual(ScriptDiagnosticSeverity.Error, engine.Error.Severity);
            Assert.AreEqual(ScriptDiagnosticStage.Run, engine.Error.Stage);
        }
    }
}
