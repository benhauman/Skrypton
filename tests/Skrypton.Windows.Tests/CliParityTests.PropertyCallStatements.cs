#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A statement that only names a member calls it as a method, as VBScript (issue #422 T5, decision D2-B): a property of a component, of WScript
        /// and of Err is 438 (also through the default member: d("a"), m(0)), of ADODB 450, of htmlfile 445; a Public variable of a class of the script
        /// is 5; a method, a Function, a Property Get and the default member of a class of the script run - they read the value without an error. The
        /// output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("On Error Resume Next\r\nDim d, r, m, f, sh\r\nSet d = CreateObject(\"Scripting.Dictionary\") : d.Add \"a\", 1\r\nSet r = New RegExp : r.Pattern = \"a\"\r\nSet m = r.Execute(\"a\")\r\nSet f = CreateObject(\"Scripting.FileSystemObject\")\r\nSet sh = CreateObject(\"WScript.Shell\")\r\nd.Count : WScript.Echo \"d.Count\", Err.Number : Err.Clear\r\nd.Item(\"a\") : WScript.Echo \"d.Item\", Err.Number : Err.Clear\r\nd(\"a\") : WScript.Echo \"d()\", Err.Number : Err.Clear\r\nd.CompareMode : WScript.Echo \"d.CompareMode\", Err.Number : Err.Clear\r\nd.Keys : WScript.Echo \"d.Keys\", Err.Number : Err.Clear\r\nd.Exists \"a\" : WScript.Echo \"d.Exists\", Err.Number : Err.Clear\r\nCall d.Count : WScript.Echo \"Call d.Count\", Err.Number : Err.Clear\r\nd.Count() : WScript.Echo \"d.Count()\", Err.Number : Err.Clear\r\nr.Pattern : WScript.Echo \"r.Pattern\", Err.Number : Err.Clear\r\nr.Test \"a\" : WScript.Echo \"r.Test\", Err.Number : Err.Clear\r\nm.Count : WScript.Echo \"m.Count\", Err.Number : Err.Clear\r\nm(0) : WScript.Echo \"m(0)\", Err.Number : Err.Clear\r\nm(0).Value : WScript.Echo \"m(0).Value\", Err.Number : Err.Clear\r\nf.Drives : WScript.Echo \"f.Drives\", Err.Number : Err.Clear\r\nf.GetTempName : WScript.Echo \"f.GetTempName\", Err.Number : Err.Clear\r\nsh.CurrentDirectory : WScript.Echo \"sh.CurrentDirectory\", Err.Number : Err.Clear\r\nWScript.ScriptName : WScript.Echo \"WScript.ScriptName\", Err.Number : Err.Clear\r\nWScript.Arguments.Count : WScript.Echo \"WScript.Arguments.Count\", Err.Number : Err.Clear\r\nErr.Number : WScript.Echo \"Err.Number\", Err.Number : Err.Clear")]
        [DataRow("On Error Resume Next\r\nClass C\r\n    Public V\r\n    Property Get P\r\n        WScript.Echo \"P\"\r\n    End Property\r\n    Property Get Q(i)\r\n        WScript.Echo \"Q\" & i\r\n    End Property\r\n    Function M\r\n        WScript.Echo \"M\"\r\n    End Function\r\n    Public Default Property Get D\r\n        WScript.Echo \"D\"\r\n    End Property\r\n    Sub T\r\n        Me.V\r\n        WScript.Echo \"Me.V\", Err.Number : Err.Clear\r\n    End Sub\r\nEnd Class\r\nDim o : Set o = New C\r\no.V : WScript.Echo \"o.V\", Err.Number : Err.Clear\r\nCall o.V : WScript.Echo \"Call o.V\", Err.Number : Err.Clear\r\no.P : WScript.Echo \"o.P\", Err.Number : Err.Clear\r\no.Q 1 : WScript.Echo \"o.Q\", Err.Number : Err.Clear\r\no.M : WScript.Echo \"o.M\", Err.Number : Err.Clear\r\no : WScript.Echo \"o\", Err.Number : Err.Clear\r\no.T")]
        [DataRow("On Error Resume Next\r\nDim rs, doc\r\nSet rs = CreateObject(\"ADODB.Recordset\")\r\nrs.State : WScript.Echo \"rs.State\", Err.Number, Err.Description : Err.Clear\r\nSet doc = CreateObject(\"htmlfile\")\r\ndoc.title : WScript.Echo \"doc.title\", Err.Number, Err.Description : Err.Clear")]
        public void PropertyCallStatementsAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
