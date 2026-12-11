#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/420 - Set without "=" (Set oMa ilRequest = session("mailrequest")) is the compilation error
    /// "Expected '='" (1011) at the token where the "=" was expected, as cscript; it compiled as a call of the first name
    /// </summary>
    [TestClass]
    public sealed class Issue420SetWithoutEqualsTests : TestBase
    {
        private IEagerScriptEngine CreateEngine() => new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));

        [TestMethod]
        [DataRow("Sub ProcessIn\r\n    Dim oMailRequest\r\n    Set oMa ilRequest     = sessi on(\"mailrequest\")\r\nEnd Sub\r\n", 3, 13)]
        [DataRow("Dim oMailRequest\r\nSet oMa ilRequest     = sessi on(\"mailrequest\")\r\n", 2, 9)]
        [DataRow("Dim x\r\nSet x\r\n", 2, 6)]
        [DataRow("Dim o\r\nSet o.Item(1) q = Nothing\r\n", 2, 15)]
        [DataRow("Dim a\r\nWScript.Echo 1 : Set a  b = Nothing\r\n", 2, 25)]
        public void SetWithoutEqualsIsExpectedEquals(string body, int line, int column)
        {
            // every test compiles its own script text (a comment line first), so that the tests do not depend on versions that other tests compiled
            string code = "' " + Guid.NewGuid().ToString("N") + "\r\n" + body;
            using IEagerScriptEngine engine = CreateEngine();
            engine.SetCode(code);
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual("Expected '='", engine.Error.Description);
            Assert.AreEqual(1011, engine.Error.Number);
            Assert.AreEqual(line + 1, engine.Error.Line, "line 1 is the comment of the test");
            Assert.AreEqual(column, engine.Error.Column + 1, "Column is 0-based");
            Assert.AreEqual("Microsoft VBScript compilation error", engine.Error.Source);
            Assert.HasCount(1, engine.Errors.Where(e => e.Number == 1011));
        }

        [TestMethod]
        public void SetWithEqualsStillCompiles()
        {
            using IEagerScriptEngine engine = CreateEngine();
            engine.SetCode("' " + Guid.NewGuid().ToString("N") + "\r\nDim o, d\r\nSet d = Nothing\r\nSet o = d\r\n");
            engine.CompileCode().Dispose();
            Assert.AreEqual(0, engine.Error.Number);
        }
    }
}
