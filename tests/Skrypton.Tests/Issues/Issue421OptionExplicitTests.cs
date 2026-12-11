#nullable enable
using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/421 - with Option Explicit an undeclared variable is VBScript's error 500 "Variable is undefined:
    /// 'name'" of CompileCode, at the name, also in a procedure - with either rule for undeclared variables (the strict mode reported it as the
    /// translation error SKY101 / SKY102, number 1002). Without Option Explicit the rule decides: VBScript's rule compiles, the strict mode (the
    /// default) reports SKY10x
    /// </summary>
    [TestClass]
    public sealed class Issue421OptionExplicitTests : TestBase
    {
        private static string Compile(IEagerScriptEngine engine)
        {
            try
            {
                engine.CompileCode().Dispose();
                return "compiles";
            }
            catch (Exception e) when (engine.Error.Number != 0)
            {
                _ = e;
                return engine.Error.Number + " " + engine.Error.Line + ":" + (engine.Error.Column + 1) + " " + engine.Error.Code + " " + engine.Error.Description;
            }
        }

        [TestMethod]
        [DataRow(true, "x = 1", "1002 1:1 SKY101 Error SKY101: Undeclared variable: 'x' (line:1) used by 'ValueSettingStatement' in 'Runner'")]
        [DataRow(false, "x = 1", "compiles")]
        [DataRow(true, "Option Explicit\r\nx = 1", "500 2:1 500 Variable is undefined: 'x'")]
        [DataRow(false, "Option Explicit\r\nx = 1", "500 2:1 500 Variable is undefined: 'x'")]
        [DataRow(true, "Option Explicit\r\nDim x\r\nx = 1", "compiles")]
        [DataRow(true, "Option Explicit\r\nSub S()\r\n  y = 1\r\nEnd Sub", "500 3:3 500 Variable is undefined: 'y'")]
        [DataRow(false, "Option Explicit\r\nSub S()\r\n  y = 1\r\nEnd Sub", "500 3:3 500 Variable is undefined: 'y'")]
        [DataRow(true, "Option Explicit\r\nDim oMailRequest, session\r\nSet oMailRequestXXX = session", "500 3:1 500 Variable is undefined: 'oMailRequestXXX'")]
        public void AnUndeclaredVariableWithOptionExplicitIsError500(bool undeclaredVariablesAreErrors, string body, string expected)
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], treatWarningsAsErrors: false, undeclaredVariablesAreErrors: undeclaredVariablesAreErrors, mode: ScriptEngineMode.EagerScript));
            engine.SetCode(body + "\r\n' " + Guid.NewGuid().ToString("N"));
            Assert.AreEqual(expected, Compile(engine));
        }
    }
}
