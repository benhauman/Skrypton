#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/416 - "Name redefined" is reported at the redefinition (the later of the two declarations) with
    /// number 1041, as cscript: (2, 5) for Dim A / Sub A(), (3, 5) for Sub A() / End Sub / Dim A, (2, 5) for Dim x / Dim x
    /// </summary>
    [TestClass]
    public sealed class Issue416NameRedefinedTests : TestBase
    {
        private IEagerScriptEngine CreateEngine() => new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript));

        [TestMethod]
        [DataRow("Dim A\r\nSub A()\r\nEnd Sub\r\n", 2, 5)]
        [DataRow("Sub A()\r\nEnd Sub\r\nDim A\r\n", 3, 5)]
        [DataRow("Dim x\r\nDim x\r\n", 2, 5)]
        [DataRow("Dim EblPerson_OnSave\r\nSub EblPerson_OnSave()\r\nEnd Sub\r\n", 2, 5)]
        [DataRow("Dim F\r\nFunction F()\r\nEnd Function\r\n", 2, 10)]
        [DataRow("Dim Node\r\nClass Node\r\nEnd Class\r\n", 2, 7)]
        [DataRow("Const c = 1\r\nConst c = 2\r\n", 2, 7)]
        public void NameRedefinedIsAtTheRedefinitionWithNumber1041(string body, int line, int column)
        {
            // every test compiles its own script text (a comment line first), so that the tests do not depend on versions that other tests compiled
            string code = "' " + Guid.NewGuid().ToString("N") + "\r\n" + body;
            using IEagerScriptEngine engine = CreateEngine();
            engine.SetCode(code);
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual("Name redefined", engine.Error.Description);
            Assert.AreEqual(1041, engine.Error.Number);
            Assert.AreEqual(line + 1, engine.Error.Line, "line 1 is the comment of the test");
            Assert.AreEqual(column, engine.Error.Column + 1, "Column is 0-based");
            Assert.AreEqual(engine.Error.Line, engine.Errors.Single(e => e.Number == 1041).Line);
        }
    }
}
