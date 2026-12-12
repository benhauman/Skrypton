#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A call statement of a variable that holds an array ("x(1)", "x 1", "x()", "Call x(1)", "y(0)(1)" of an array in an array) is error 13
        /// (Type mismatch) after its arguments are evaluated (issue #422 F22) - it read the element; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Function f()\r\n    WScript.Echo \"f\"\r\n    f = 1\r\nEnd Function\r\nDim x, y\r\nx = Array(1, 2)\r\ny = Array(x)\r\nOn Error Resume Next\r\nx(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nx 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx()\r\nWScript.Echo Err.Number : Err.Clear\r\nx(f())\r\nWScript.Echo Err.Number : Err.Clear\r\nCall x(f())\r\nWScript.Echo Err.Number : Err.Clear\r\nx f(), 2\r\nWScript.Echo Err.Number : Err.Clear\r\ny(0)(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nx(1) = 5\r\nWScript.Echo x(1), y(0)(1), Err.Number")]
        [DataRow("Dim x(2)\r\nx(1)")]
        [DataRow("Class C\r\n    Public Default Function F(a)\r\n        WScript.Echo \"F \" & a\r\n        Set F = Me\r\n    End Function\r\n    Public Function G(a)\r\n        G = Array(1, 2)\r\n    End Function\r\nEnd Class\r\nDim o, y\r\nSet o = New C\r\ny = Array(o)\r\no(1)\r\no 2\r\nCall o(3)\r\ny(0)(4)\r\nOn Error Resume Next\r\no.G(1)(0)\r\nWScript.Echo Err.Number")] // a call of an object: valid
        public void CallStatementOfAnArrayAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// A member of a class of the script with an indexed property (Property Get with an argument) called with another number of arguments is error
        /// 450, its default member without one 438 (issue #422 F23) - they were 438, a message of .NET (Parameter count mismatch) or the ToString of
        /// the object; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Class C\r\n    Public Default Property Get P(a)\r\n        P = a\r\n    End Property\r\n    Public Function F(a)\r\n        F = a\r\n    End Function\r\n    Public Function G(a, b)\r\n    End Function\r\n    Public Property Get Q\r\n        Q = 7\r\n    End Property\r\nEnd Class\r\nClass N\r\n    Public Property Get P(a)\r\n        P = a\r\n    End Property\r\nEnd Class\r\nDim o, m, x\r\nSet o = New C\r\nSet m = New N\r\nWScript.Echo o(3), o.F(4), o.Q, o.P(5), m.P(6)\r\nOn Error Resume Next\r\no.F 1, 2\r\nWScript.Echo Err.Number : Err.Clear\r\nx = o.F(1, 2)\r\nWScript.Echo Err.Number : Err.Clear\r\no.G 1\r\nWScript.Echo Err.Number : Err.Clear\r\no.F\r\nWScript.Echo Err.Number : Err.Clear\r\nx = o.F\r\nWScript.Echo Err.Number : Err.Clear\r\no\r\nWScript.Echo Err.Number : Err.Clear\r\nx = o()\r\nWScript.Echo Err.Number : Err.Clear\r\no.P\r\nWScript.Echo Err.Number : Err.Clear\r\nx = o.Q(1)\r\nWScript.Echo Err.Number : Err.Clear\r\no.NoSuch 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx = m\r\nWScript.Echo Err.Number, TypeName(x) : Err.Clear\r\nm\r\nWScript.Echo Err.Number : Err.Clear")]
        public void WrongNumberOfArgumentsOfAClassWithAnIndexedPropertyAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// A method of a component called with another number of arguments (d.Add 1, d.Exists(), r.Test()) is error 450 (issue #422 F33) - it was a
        /// message of .NET (Parameter count mismatch); the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim d, r, f, x\r\nSet d = CreateObject(\"Scripting.Dictionary\")\r\nSet r = New RegExp\r\nSet f = CreateObject(\"Scripting.FileSystemObject\")\r\nOn Error Resume Next\r\nd.Add 1\r\nWScript.Echo Err.Number : Err.Clear\r\nd.Add 1, 2, 3\r\nWScript.Echo Err.Number : Err.Clear\r\nx = d.Exists()\r\nWScript.Echo Err.Number : Err.Clear\r\nd.RemoveAll 1\r\nWScript.Echo Err.Number : Err.Clear\r\nx = r.Test()\r\nWScript.Echo Err.Number : Err.Clear\r\nx = f.GetFolder()\r\nWScript.Echo Err.Number : Err.Clear\r\nd.Add 1, 2\r\nWScript.Echo d.Exists(1), d.Count")]
        public void WrongNumberOfArgumentsOfAComponentAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// A property of a component without parameters whose value is not an object, called with arguments (d.Count(1), r.Pattern(1)), is error 451
        /// Object not a collection (issue #422 F35) - it was 438; the output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim d, r, m, w, x\r\nSet d = CreateObject(\"Scripting.Dictionary\")\r\nSet r = New RegExp\r\nr.Pattern = \"a\"\r\nSet m = r.Execute(\"a\")\r\nSet w = CreateObject(\"WScript.Shell\")\r\nOn Error Resume Next\r\nx = d.Count(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = d.CompareMode(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = r.Pattern(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = r.Global(0)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = m.Count(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = m(0).Value(0)\r\nWScript.Echo Err.Number : Err.Clear\r\nx = w.CurrentDirectory(1)\r\nWScript.Echo Err.Number : Err.Clear\r\nWScript.Echo m(0).SubMatches.Count, m.Item(0)")]
        public void ArgumentsOfAPropertyOfAComponentThatIsAValueAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
