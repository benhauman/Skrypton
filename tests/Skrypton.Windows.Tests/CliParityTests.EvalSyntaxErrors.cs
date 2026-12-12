#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Eval without an expression ("", "   ") is error 1002 when it runs, which On Error Resume Next traps (issue #422 F43) - it was error 450;
        /// Chr(Null) is 94 and Chr("") 13 (F42). The output must be cscript's. A literal expression with a syntax error (Eval("1 +")) is an error of
        /// the script before it runs (strict default, #256): UnhandledErrorMessageAsCscript
        /// </summary>
        [TestMethod]
        [DataRow("Dim x, c\r\nOn Error Resume Next\r\nx = Eval(\"\")\r\nWScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"   \"\r\nx = Eval(c)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = Eval(Empty)\r\nWScript.Echo Err.Number, TypeName(x) : Err.Clear\r\nx = Eval(\"1 + 2\")\r\nWScript.Echo x, Err.Number\r\nx = Chr(Null)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = Chr(\"\")\r\nWScript.Echo Err.Number : Err.Clear\r\nx = Chr(Empty)\r\nWScript.Echo Asc(x), Err.Number")]
        public void EvalWithoutAnExpressionAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
