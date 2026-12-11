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

        /// <summary>
        /// A Sub or Function of a class with a Property of its name after it is replaced by the Property (issue #422 F26) - it was a compilation error
        /// of C# (CS0111); reading a Property Let / Set only (write-only) is 438, not 450 (issue #422 F27). The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Class C\r\n    Function M\r\n        WScript.Echo \"fn\"\r\n        M = 2\r\n    End Function\r\n    Property Get M\r\n        WScript.Echo \"get\"\r\n        M = 1\r\n    End Property\r\n    Property Let M(v)\r\n        WScript.Echo \"let \" & v\r\n    End Property\r\n    Sub T\r\n        M\r\n        x = M\r\n        WScript.Echo x\r\n    End Sub\r\nEnd Class\r\nDim o, x\r\nSet o = New C\r\no.M\r\nx = o.M\r\nWScript.Echo x\r\nCall o.M()\r\no.M = 5\r\no.T")]
        [DataRow("Class C\r\n    Sub M\r\n        WScript.Echo \"sub\"\r\n    End Sub\r\n    Property Let M(v)\r\n        WScript.Echo \"let \" & v\r\n    End Property\r\nEnd Class\r\nDim o\r\nSet o = New C\r\no.M = 3\r\nOn Error Resume Next\r\no.M\r\nWScript.Echo Err.Number")]
        [DataRow("Class C\r\n    Property Let M(v)\r\n    End Property\r\nEnd Class\r\nClass D\r\n    Property Get P(a)\r\n    End Property\r\n    Property Let M(v)\r\n    End Property\r\n    Property Let Q(a, v)\r\n    End Property\r\n    Sub S(a)\r\n    End Sub\r\nEnd Class\r\nDim o, d, x\r\nSet o = New C\r\nSet d = New D\r\nOn Error Resume Next\r\nx = o.M\r\nWScript.Echo Err.Number : Err.Clear\r\no.M\r\nWScript.Echo Err.Number : Err.Clear\r\no.M = 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx = d.M\r\nWScript.Echo Err.Number : Err.Clear\r\nd.M\r\nWScript.Echo Err.Number : Err.Clear\r\nd.M = 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx = d.Q(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nd.Q(1) = 2\r\nWScript.Echo Err.Number : Err.Clear\r\nd.S 1, 2\r\nWScript.Echo Err.Number")]
        public void ProcedureAndPropertyOfANameInAClassAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// The Default members of a class as cscript (issue #422 F30, F31): a second one is "Cannot have multiple default property/method in a Class" (1052),
        /// Default without Public "'Default' specification must also specify 'Public'" (1057), on a Property Let / Set "'Default' specification can only be
        /// on Property Get" (1058) - the second compiled, the others failed with a message of Skrypton; a Default Sub is valid ("o" calls it - it was
        /// "Expected end of statement")
        /// </summary>
        [TestMethod]
        [DataRow("Class C\r\n    Public Default Function F\r\n    End Function\r\n    Public Default Property Get P\r\n    End Property\r\nEnd Class")]
        [DataRow("Class C\r\n    Public Default Function F\r\n    End Function\r\n    Public  Default   Sub S\r\n    End Sub\r\nEnd Class")]
        [DataRow("Class C\r\n    Public Default Property Let P(v)\r\n    End Property\r\nEnd Class")]
        [DataRow("Class C\r\n    Public Default Property Set P(v)\r\n    End Property\r\nEnd Class")]
        [DataRow("Class C\r\n    Private Default Function F\r\n    End Function\r\nEnd Class")]
        [DataRow("Class C\r\n    Default Function F\r\n    End Function\r\nEnd Class")]
        [DataRow("Class C\r\n    Public Default Sub S(a)\r\n        WScript.Echo \"s\" & a\r\n    End Sub\r\nEnd Class\r\nClass D\r\n    Public Default Property Get P\r\n        P = 1\r\n    End Property\r\n    Public Property Let P(v)\r\n    End Property\r\nEnd Class\r\nDim o, x\r\nSet o = New C\r\no 1\r\no(2)\r\nCall o(3)\r\nWScript.Echo (New D)")] // valid
        public void DefaultMembersOfAClassAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
