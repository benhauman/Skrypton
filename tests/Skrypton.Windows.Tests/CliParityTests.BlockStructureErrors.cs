#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// The errors of the block structure have the message, the line and the column of cscript (issue #422): a terminator without its block ("Loop"
        /// 'loop' without 'do', "Next" Unexpected 'Next', "End If" / "Wend" / "Case" / "Else" Expected statement), a keyword inside a statement (Expected
        /// end of statement), a string that is not closed (Unterminated string constant, at the end of the line), Exit outside of its block (Invalid
        /// 'exit' statement, at the kind), a second Else (Must be first statement on the line; on a line of its own Expected 'End'), a procedure in a
        /// procedure and a class in a procedure or a class (Syntax error) - they were messages of Skrypton. A block that is not closed has the message
        /// of cscript too, at the first line of the block (cscript: at the end of the script - see SyntaxErrorsOfCodeOfTheRunTimeAsCscript for the
        /// numbers)
        /// </summary>
        [TestMethod]
        [DataRow("Loop")]
        [DataRow("Next")]
        [DataRow("End If")]
        [DataRow("Wend")]
        [DataRow("End Sub")]
        [DataRow("Case 1")]
        [DataRow("Else")]
        [DataRow("x = 1 Loop")]
        [DataRow("x = \"abc")]
        [DataRow("Exit Do")]
        [DataRow("Exit Sub")]
        [DataRow("If 1 Then : Else : Else : End If")]
        [DataRow("If 1 Then\r\nElse\r\nElse\r\nEnd If")]
        [DataRow("Sub S : Sub T : End Sub : End Sub")]
        [DataRow("Sub S\r\n  Class C\r\n  End Class\r\nEnd Sub")]
        [DataRow("Class C : Class D : End Class : End Class")]
        public void BlockStructureErrorsAsCscript(string statement) => UnhandledErrorMessageAsCscript(statement);

        /// <summary>
        /// A block that is not closed in code of the run time (without a line break at its end) is the error of VBScript with its number: Expected 'End'
        /// (If, Sub, Class, With, Select), 'Loop', 'Next', 'Wend' - it was "Insufficient tokens" or a message of Skrypton (issue #422). The output must be
        /// cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim c\r\nOn Error Resume Next\r\nc = \"If 1 Then\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Do\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Do : x = 1\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"For i = 1 To 2\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"While 1\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Sub S\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Class C\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"With x\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Select Case 1\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Loop\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Next\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"Exit Do\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear\r\nc = \"x = \"\"abc\" : ExecuteGlobal c : WScript.Echo Err.Number, Err.Description : Err.Clear")]
        public void BlocksThatAreNotClosedInCodeOfTheRunTimeAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
