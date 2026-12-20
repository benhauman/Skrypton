#nullable enable
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// Issue #464 O8: CompileCode with CollectAllIssues finds the variables that Option Explicit does not know in one translation - each statement that uses one is an error
    /// (as in the details of the error). Before, the script was translated again without the line of each error: slow, and the removed line could cause an error of
    /// its own (an "End If" without its "If").
    /// </summary>
    [TestClass]
    public sealed class Issue464FurtherErrorsTests : TestBase
    {
        private Error[] ErrorsOf(string code)
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript));
            engine.VerificationMode = ScriptVerificationMode.CollectAllIssues;
            engine.SetCode(code);
            _ = Assert.ThrowsExactly<Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException>(() => engine.CompileCode());
            return engine.Errors.Where(e => e.Severity == ScriptDiagnosticSeverity.Error).ToArray();
        }

        [TestMethod]
        public void EachUseOfAnUndefinedVariableIsAnError()
        {
            Error[] errors = ErrorsOf("Option Explicit\r\nDim a\r\na = b + c\r\nb = 1\r\nSub S()\r\n  d = 2\r\nEnd Sub");
            CollectionAssert.AreEqual(new[] { "3 Variable is undefined: 'b'", "3 Variable is undefined: 'c'", "4 Variable is undefined: 'b'", "6 Variable is undefined: 'd'" }, errors.Select(e => e.Line + " " + e.Description).ToArray());
            Assert.IsTrue(errors.All(e => e.Number == 500), "Variable is undefined");
        }

        [TestMethod]
        public void TheLineOfAnUndefinedVariableIsNotRemovedFromTheBlockAroundIt()
        {
            Error[] errors = ErrorsOf("Option Explicit\r\nx = 1\r\nIf z Then\r\nEnd If");
            CollectionAssert.AreEqual(new[] { "2 Variable is undefined: 'x'", "3 Variable is undefined: 'z'" }, errors.Select(e => e.Line + " " + e.Description).ToArray(), "no \"Expected statement\" at the End If");
        }
    }
}
