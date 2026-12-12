#nullable enable
using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 - a block that is not closed is the compilation error of VBScript with its number and message
    /// (Expected 'End' 1014, Expected 'Loop' 1019, Expected 'Next' 1020, Expected 'Wend' 1018), at the first line of the block (cscript reports it at the
    /// end of the script; the block is where the author fixes it) - it was "Didn't find end sequence!" with 1002
    /// </summary>
    [TestClass]
    public sealed class Issue422BlockStructureErrorTests : TestBase
    {
        [TestMethod]
        [DataRow("If x Then", 1014, "Expected 'End'")]
        [DataRow("Sub S", 1014, "Expected 'End'")]
        [DataRow("Function F", 1014, "Expected 'End'")]
        [DataRow("Class C", 1014, "Expected 'End'")]
        [DataRow("With x", 1014, "Expected 'End'")]
        [DataRow("Do", 1019, "Expected 'Loop'")]
        [DataRow("Do While x", 1019, "Expected 'Loop'")]
        [DataRow("For i = 1 To 2", 1020, "Expected 'Next'")]
        [DataRow("For Each i In x", 1020, "Expected 'Next'")]
        [DataRow("While x", 1018, "Expected 'Wend'")]
        public void ABlockThatIsNotClosedIsTheErrorOfVBScriptAtTheBlock(string block, int number, string description)
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            engine.SetCode("Dim x, i\r\n" + block + "\r\n    x = 1\r\n' " + Guid.NewGuid().ToString("N"));
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual(number, engine.Error.Number, engine.Error.Description);
            Assert.AreEqual(description, engine.Error.Description);
            Assert.AreEqual(2, engine.Error.Line, "the line of the block");
        }
    }
}
