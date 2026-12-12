#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A syntax error in code of the run time (Execute / ExecuteGlobal / Eval of a variable) is a compilation error of VBScript with its number and
        /// description (issue #422 T3): 1006 Expected ')', 1025 Expected end of statement, 1024 Expected statement, 1011 Expected '=', 1010 Expected
        /// identifier, 1026, 1041 Name redefined - it was always 1002 Syntax error of the run time; two values next to each other in the expression of
        /// Eval are 1002, inside its brackets 1006. A Dim of the code is checked as VBScript checks it (Dim 1, Dim a, a: they ran - F51). Err.Source is
        /// "Microsoft VBScript compilation error". The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim c, x\r\nOn Error Resume Next\r\nc = \"x = (1\" : Execute c : WScript.Echo Err.Number, Err.Source, Err.Description : Err.Clear\r\nc = \"x = 1 2\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"1\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Set a b\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Sub\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"x = 1 +\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"F (1\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear")]
        [DataRow("Dim c, x\r\nOn Error Resume Next\r\nc = \"1 2\" : x = Eval(c) : WScript.Echo Err.Number, Err.Source, Err.Description : Err.Clear\r\nc = \"(1 2)\" : x = Eval(c) : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"(1\" : x = Eval(c) : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"1)\" : x = Eval(c) : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"f(1 2)\" : x = Eval(c) : WScript.Echo Err.Number, Err.Description : Err.Clear")]
        [DataRow("Dim c\r\nOn Error Resume Next\r\nc = \"Dim 1\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Dim a, a\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Dim b : Dim B\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Dim d(x)\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Dim e f\" : Execute c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Dim g\" : Execute c : Execute c : WScript.Echo Err.Number\r\nSub S\r\n    Dim c\r\n    c = \"Dim q : Dim q\"\r\n    Execute c\r\n    WScript.Echo \"not here\"\r\nEnd Sub\r\nS\r\nWScript.Echo Err.Number")]
        public void SyntaxErrorsOfCodeOfTheRunTimeAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
