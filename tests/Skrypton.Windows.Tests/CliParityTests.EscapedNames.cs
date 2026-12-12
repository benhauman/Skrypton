#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A name in square brackets is the name without them (issue #422 F53): [x] is x (a variable, a Sub, a member: o.[v], d.[Count]) - it was another
        /// variable; a name in square brackets may have white space in it (F40: [a b], [ ], a Class [x y] - TypeName "x y") - it was "Whitespace
        /// encountered in atomContent". The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Dim [x], y\r\nx = 2\r\n[y] = 3\r\nWScript.Echo [x], [X], y, [Y]\r\nSub [S]\r\n    WScript.Echo \"s\"\r\nEnd Sub\r\nS\r\n[s]\r\nClass C\r\n    Public [V]\r\nEnd Class\r\nDim o : Set o = New C\r\no.[V] = 1\r\nWScript.Echo o.[v], o.V\r\nDim d : Set d = CreateObject(\"Scripting.Dictionary\")\r\nd.[Add] \"a\", 1\r\nWScript.Echo d.[Count]")]
        [DataRow("Dim [a b], [a  b], [ ]\r\n[a b] = 1\r\n[a  b] = 2\r\n[ ] = 3\r\nWScript.Echo [a b], [a  b], [ ]\r\nSub [do it]\r\n    WScript.Echo \"d\"\r\nEnd Sub\r\n[do it]\r\nClass [x y]\r\n    Public [my v]\r\nEnd Class\r\nDim o : Set o = New [x y]\r\no.[my v] = 7\r\nWScript.Echo TypeName(o), o.[my v]\r\nClass [C]\r\nEnd Class\r\nWScript.Echo TypeName(New C), TypeName(New [c])")]
        public void NamesInSquareBracketsAsCscript(string script) => AssertSameOutputAsCscript(script);

        /// <summary>
        /// A member of a name in brackets ("(o).P", "(o).F(5)") is the member of the name - it was "Expressions with multiple segments are not invalid if
        /// there is no operator" (issue #422 F50); a Dim with dimensions in code of the run time (Execute "Dim a(2)") creates the array in the variable of
        /// the scope that runs it - it was a variable of the code, the script saw Empty (F52). The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Class C\r\n    Public P\r\n    Function F(a)\r\n        F = a\r\n    End Function\r\nEnd Class\r\nDim o, x : Set o = New C\r\no.P = 3\r\nx = (o).P\r\nWScript.Echo x, (o).F(5), 1 + (o).P")]
        [DataRow("Class C\r\n    Public P\r\n    Function F(a)\r\n        F = a\r\n    End Function\r\n    Function Self\r\n        Set Self = Me\r\n    End Function\r\nEnd Class\r\nDim o, x : Set o = New C\r\no.P = 3\r\nx = (New C).P\r\nWScript.Echo IsEmpty(x), (New C).F(3), 1 + (New C).F(2)\r\nWScript.Echo (o.Self()).P, (o.Self).Self.P, UCase((New C).F(\"q\"))\r\nCall (New C).F(1)\r\nOn Error Resume Next\r\nCall (1)\r\nWScript.Echo Err.Number")] // a member of any expression in brackets (issue #422 F50)
        [DataRow("Dim c, a\r\nc = \"Dim a(2) : a(1) = 5\"\r\nExecute c\r\nWScript.Echo a(1), TypeName(a), UBound(a)\r\nc = \"Dim z(1)\"\r\nExecuteGlobal c\r\nz(1) = 4\r\nWScript.Echo z(1)\r\nSub S\r\n    Dim c\r\n    c = \"Dim b(1) : b(0) = 7\"\r\n    Execute c\r\n    WScript.Echo b(0)\r\nEnd Sub\r\nS")]
        public void MembersOfBracketsAndArraysOfCodeOfTheRunTimeAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
