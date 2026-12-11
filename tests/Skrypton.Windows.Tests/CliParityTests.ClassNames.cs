#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// The name of a class used as a variable is an error when the line runs (issue #422 F24): an assignment to it ("Set n = New N") 501 Illegal
        /// assignment, its value or a member of it 500 Variable is undefined, a call of it or with arguments 13 Type mismatch - with the name as the
        /// class declares it. It was a translation error ("Invalid CallExpressionSegment, target is a Class"); the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Class Nx\r\n    Public V\r\nEnd Class\r\nDim x\r\nOn Error Resume Next\r\nnX = 1\r\nWScript.Echo Err.Number : Err.Clear\r\nSet nX = New Nx\r\nWScript.Echo Err.Number : Err.Clear\r\nx = nX\r\nWScript.Echo Err.Number : Err.Clear\r\nSet x = nX\r\nWScript.Echo Err.Number : Err.Clear\r\nWScript.Echo TypeName(nX)\r\nWScript.Echo Err.Number : Err.Clear\r\nnX.V = 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx = nX.V\r\nWScript.Echo Err.Number : Err.Clear\r\nnX.V\r\nWScript.Echo Err.Number : Err.Clear\r\nnX\r\nWScript.Echo Err.Number : Err.Clear\r\nnX 1\r\nWScript.Echo Err.Number : Err.Clear\r\nCall nX\r\nWScript.Echo Err.Number : Err.Clear\r\nnX(1) = 2\r\nWScript.Echo Err.Number : Err.Clear\r\nx = nX(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nSet x = New Nx\r\nWScript.Echo TypeName(x), Err.Number")]
        [DataRow("Class Nx\r\nEnd Class\r\nnX = 1")]
        [DataRow("Class Nx\r\nEnd Class\r\nDim x\r\nx = nX")]
        [DataRow("Class Nx\r\nEnd Class\r\nnX")]
        [DataRow("Class Nx\r\nEnd Class\r\nSub S\r\n    Set nX = New Nx\r\nEnd Sub\r\nS")]
        public void NameOfAClassAsAVariableAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// A Class, Sub, Function or Const with the name of a Class, Sub, Function or Const before it is "Name redefined" (1041) at its name - in a class
        /// a Sub or Function with the name of a procedure before it (issue #422 F25); they compiled or failed with a message of the C# compiler. Two
        /// Subs of a name in the script and a Property Get / Let / Set of a name stay valid. The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Class N\r\nEnd Class\r\nFunction N()\r\nEnd Function")]
        [DataRow("Class N\r\nEnd Class\r\nSub N\r\nEnd Sub")]
        [DataRow("Class N\r\nEnd Class\r\nConst N = 1")]
        [DataRow("Class N\r\nEnd Class\r\nClass N\r\nEnd Class")]
        [DataRow("Function N()\r\nEnd Function\r\nClass N\r\nEnd Class")]
        [DataRow("Sub A\r\nEnd Sub\r\nConst A = 1")]
        [DataRow("Const A = 1\r\nSub A\r\nEnd Sub")]
        [DataRow("Const A = 1\r\nClass A\r\nEnd Class")]
        [DataRow("Class C\r\n    Sub M\r\n    End Sub\r\n    Sub M\r\n    End Sub\r\nEnd Class")]
        [DataRow("Class C\r\n    Public Property Get P\r\n    End Property\r\n    Function P\r\n    End Function\r\nEnd Class")]
        [DataRow("Sub A\r\n    WScript.Echo 1\r\nEnd Sub\r\nSub A\r\n    WScript.Echo 2\r\nEnd Sub\r\nClass C\r\n    Public Property Get P\r\n        P = 3\r\n    End Property\r\n    Public Property Let P(v)\r\n    End Property\r\n    Public Property Set P(v)\r\n    End Property\r\nEnd Class\r\nSub S\r\n    Const A = 4\r\n    WScript.Echo A\r\nEnd Sub\r\nA\r\nS\r\nWScript.Echo (New C).P")] // valid
        public void NameRedefinedByAClassProcedureOrConstAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
