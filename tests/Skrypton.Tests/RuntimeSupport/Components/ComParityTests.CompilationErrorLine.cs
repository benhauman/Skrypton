#nullable enable
using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// A compilation error reports the line of the failing statement (the line that cscript reports), the column of the statement on the line and
        /// its text - for errors of the tokenizer, the parser and the translation (issue #200)
        /// </summary>
        [TestMethod]
        [DataRow("x = 1 * / 2", 10)] // a missing operand: at the token, as cscript (issue #422 T4)
        [DataRow("q = (1 + 2", 12)] // brackets: Expected ')' after the last token, as cscript (issue #422 T3)
        [DataRow("q = = 2", 6)]
        [DataRow("WScript.Echo (1", 17)]
        [DataRow("Call")] // parser
        [DataRow("ReDim x(", 10)] // at the end, as cscript (issue #422 T4)
        [DataRow("Exit For", 7)] // translation of the block: Invalid 'exit' statement at the kind, as cscript (issue #422)
        [DataRow("x = #99/99/99#")] // tokenizer
        [DataRow("x = \"abc", 10)] // Unterminated string constant at the end of the line, as cscript (issue #422)
        public void CompilationErrorReportsTheLineOfTheFailingStatement(string statement, int column = 2)
        {
            string script = "Dim x, q\r\n\r\nSub S\r\n  x = 1\r\n  " + statement + "\r\nEnd Sub\r\n";
            IScriptControl scriptengine = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), VBScriptRuleConfiguration());
            Assert.Throws<Exception>(() => scriptengine.ExecuteStatement(script));
            Error error = scriptengine.Error!;
            Assert.AreEqual("Microsoft VBScript compilation error", error.Source);
            Assert.AreEqual(5, error.Line);
            Assert.AreEqual(column, error.Column); // 0-based: the statement, or the token where the error is
            Assert.AreEqual(statement, error.Text);
        }
    }
}
