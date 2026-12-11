#nullable enable
using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 T5 - an error of the C# compiler (code that the translation does not support yet) is reported at
    /// the line of the script that the failing C# line was translated from, with the first error of the compiler as the description - it was line 0
    /// with all the diagnostics of the compiler
    /// </summary>
    [TestClass]
    public sealed class Issue422CSharpErrorLineTests : TestBase
    {
        /// <summary>
        /// A Sub with the name of its class (valid VBScript, #422 F29) is a C# member with the name of its type (CS0542) - reported at the Sub
        /// </summary>
        [TestMethod]
        public void AnErrorOfTheCSharpCompilerIsAtTheLineOfTheScript()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            engine.SetCode("Dim x\r\nClass C\r\n    Sub C\r\n    End Sub\r\nEnd Class\r\n' " + Guid.NewGuid().ToString("N"));
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual(3, engine.Error.Line, engine.Error.Description);
            Assert.StartsWith("Compilation failed - CS0542: ", engine.Error.Description);
        }
    }
}
