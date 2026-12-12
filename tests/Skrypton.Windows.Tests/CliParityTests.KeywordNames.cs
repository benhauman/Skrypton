#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// A name of the script that is a C# keyword is a verbatim identifier of C# (@base, @int - issue #422 F49): a Sub base next to a Sub
        /// rewritten_base is valid (it was "rewritten_base" twice, CS0111); variables, parameters, procedures, members, GetRef and code of the run time
        /// with such names (a Sub Out called from Execute in a procedure). The output must be cscript's
        /// </summary>
        [TestMethod]
        [DataRow("Class C\r\n    Sub rewritten_base\r\n        WScript.Echo 1\r\n    End Sub\r\n    Sub base\r\n        WScript.Echo 2\r\n    End Sub\r\n    Public lock\r\nEnd Class\r\nDim o : Set o = New C\r\no.base\r\no.rewritten_base\r\no.lock = 3\r\nWScript.Echo o.lock")]
        [DataRow("Dim int, string, out\r\nint = 1 : string = 2 : out = 3\r\nWScript.Echo int + string + out\r\nFunction Add(a)\r\n    Add = a * 2\r\nEnd Function\r\nSub S(this, namespace)\r\n    WScript.Echo this + namespace\r\nEnd Sub\r\nWScript.Echo Add(4)\r\nS 1, 2\r\nDim f : Set f = GetRef(\"Add\")\r\nWScript.Echo f(9)")]
        [DataRow("Sub Out(s)\r\n    WScript.Echo s\r\nEnd Sub\r\nSub P\r\n    Dim c\r\n    c = \"Out \"\"z\"\"\"\r\n    Execute c\r\nEnd Sub\r\nP\r\nDim d : d = \"Sub Hello : Out \"\"x\"\" : End Sub\"\r\nExecuteGlobal d\r\nHello")]
        public void NamesThatAreCSharpKeywordsAsCscript(string script) => AssertSameOutputAsCscript(script);
    }
}
