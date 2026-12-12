#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A runtime error names what VBScript names (issue #422 D5-B): in a procedure the variable of an operand ("Type mismatch: 'p'" of a parameter,
        /// a local and a global variable - arithmetic, comparison, And, Not, negation) and the variable of a member target ("Object required: 'l'",
        /// "Object doesn't support this property or method: 'p.NoSuch'", "Wrong number of arguments or invalid property assignment: 'l.M'"); at the top
        /// level an undeclared name ("Object required: 'u'", 'u.NoSuch'), a declared variable by its value or the member alone ('NoSuch', 'Add');
        /// a member before a member that is not an object ("o.V.W": 'V'); a value called with brackets ("s()") is a Type mismatch. They named the
        /// value, nothing or a message of .NET
        /// </summary>
        [TestMethod]
        [DataRow("Sub S(p)\r\n    y = p + 1\r\nEnd Sub\r\nS \"z\"")]
        [DataRow("Sub S(p, q)\r\n    y = p * q\r\nEnd Sub\r\nS 1, \"z\"")]
        [DataRow("Sub S(p)\r\n    y = (p = 1)\r\nEnd Sub\r\nS \"z\"")]
        [DataRow("Sub S(p)\r\n    y = p > 1\r\nEnd Sub\r\nS \"z\"")]
        [DataRow("Sub S(p)\r\n    y = p And 1\r\nEnd Sub\r\nS \"z\"")]
        [DataRow("Sub S(p)\r\n    y = Not p\r\nEnd Sub\r\nS \"z\"")]
        [DataRow("Sub S(p)\r\n    y = -p\r\nEnd Sub\r\nS \"z\"")]
        [DataRow("Dim g : g = \"a\"\r\nSub S\r\n    y = g + 1\r\nEnd Sub\r\nS")]
        [DataRow("Sub S\r\n    Dim l\r\n    l = 1\r\n    l.Foo\r\nEnd Sub\r\nS")]
        [DataRow("Dim g : g = \"a\"\r\nSub S\r\n    g.Foo\r\nEnd Sub\r\nS")]
        [DataRow("Dim g : g = \"a\"\r\ng.Foo")]
        [DataRow("y = undefinedVar.P")]
        [DataRow("Dim d : Set d = CreateObject(\"Scripting.Dictionary\")\r\nSub S(p)\r\n    x = p.NoSuch\r\nEnd Sub\r\nS d")]
        [DataRow("Class C\r\n    Sub M(a)\r\n    End Sub\r\nEnd Class\r\nSub S\r\n    Dim l\r\n    Set l = New C\r\n    l.M 1, 2\r\nEnd Sub\r\nS")]
        [DataRow("Class C\r\n    Sub M(a)\r\n    End Sub\r\nEnd Class\r\nDim o : Set o = New C\r\no.M 1, 2")]
        [DataRow("Set u = CreateObject(\"Scripting.Dictionary\")\r\nu.NoSuch")]
        [DataRow("Dim d : Set d = CreateObject(\"Scripting.Dictionary\")\r\nx = d.NoSuch")]
        [DataRow("Dim d : Set d = CreateObject(\"Scripting.Dictionary\")\r\nd.Add")]
        [DataRow("Class C\r\n    Public V, N\r\nEnd Class\r\nDim o : Set o = New C\r\nx = o.V.W")]
        [DataRow("Class C\r\n    Public V, N\r\nEnd Class\r\nDim o : Set o = New C\r\no.N = 5\r\nx = o.N.W(1)")]
        [DataRow("Dim s : s = \"a\"\r\ns()")]
        [DataRow("Dim n : n = 5\r\nCall n()")]
        [DataRow("u = \"b\"\r\ny = u + 1")] // issue #422 D6-B: an undeclared name at the top level
        [DataRow("u = \"b\"\r\ny = Not u")]
        [DataRow("Class C\r\n    Public V\r\nEnd Class\r\nDim o : Set o = New C\r\no.V.W = 1")]
        [DataRow("Sub S\r\n    Dim l\r\n    l = 1\r\n    l()\r\nEnd Sub\r\nS")]
        [DataRow("Dim d : Set d = CreateObject(\"Scripting.Dictionary\")\r\nd()")]
        public void RuntimeErrorNamesAsCscript(string statement) => UnhandledErrorMessageAsCscript(statement);
    }
}
