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
        /// A statement after Exit Sub can not be reached: a warning of the C# compiler (CS0162) that is an error with TreatWarningsAsErrors (the default
        /// here) - reported at the statement
        /// </summary>
        [TestMethod]
        public void AnErrorOfTheCSharpCompilerIsAtTheLineOfTheScript()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            engine.SetCode("Dim x\r\nSub S\r\n    Exit Sub\r\n    x = 1\r\nEnd Sub\r\n' " + Guid.NewGuid().ToString("N"));
            Assert.Throws<Exception>(() => engine.CompileCode());
            Assert.AreEqual(4, engine.Error.Line, engine.Error.Description);
            Assert.StartsWith("Compilation failed - CS0162: ", engine.Error.Description);
        }
    }
}
