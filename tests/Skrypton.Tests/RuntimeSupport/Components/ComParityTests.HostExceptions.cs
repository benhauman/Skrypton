#nullable enable
using System;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        public sealed class ThrowingHost
        {
            private readonly List<int> _items = new List<int>();

            public void OutOfRange() => throw new ArgumentOutOfRangeException("index", "host index out of range");

            public object Format() => throw new FormatException("host format");

            public int Item(int index) => _items[index]; // thrown by List<T> (in the base library) for the host

            public string Text
            {
                get => "";
                set => throw new InvalidCastException("host cast");
            }

            public int Plain => 5;
        }

        /// <summary>
        /// An exception thrown by a host object reaches the script with its HRESULT and message, as with the Windows engine (ScriptControl); the
        /// mapping by type (ArgumentOutOfRangeException: 9, FormatException / InvalidCastException: 13) applies only to Skrypton's own run-time
        /// errors (issue #201)
        /// </summary>
        [TestMethod]
        public void HostObjectExceptionKeepsItsHResult()
        {
            var output = new Output();
            IScriptControl scriptengine = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), VBScriptRuleConfiguration());
            scriptengine.AddObject("output", output, false);
            scriptengine.AddObject("host", new ThrowingHost(), false);
            scriptengine.ExecuteStatement(
                "On Error Resume Next\r\n" +
                "host.OutOfRange\r\n" +
                "output.Write Hex(Err.Number) & \"|\" & Err.Description : Err.Clear\r\n" +
                "Dim v : v = host.Format()\r\n" +
                "output.Write Hex(Err.Number) & \"|\" & Err.Description : Err.Clear\r\n" +
                "v = host.Item(3)\r\n" +
                "output.Write Hex(Err.Number) : Err.Clear\r\n" +
                "host.Text = \"x\"\r\n" +
                "output.Write Hex(Err.Number) & \"|\" & Err.Description : Err.Clear\r\n" +
                "output.Write host.Plain & \"|\" & Err.Number\r\n" +
                "Dim a : a = Array(1)\r\n" +
                "v = a(5)\r\n" +
                "output.Write Err.Number & \"|\" & Err.Description : Err.Clear\r\n" +
                "v = 1 / 0\r\n" +
                "output.Write Err.Number & \"|\" & Err.Description : Err.Clear\r\n" +
                "v = CInt(\"x\")\r\n" +
                "output.Write Err.Number & \"|\" & Err.Description : Err.Clear\r\n");
            CollectionAssert.AreEqual(
                new[]
                {
                    "80131502|host index out of range (Parameter 'index')",
                    "80131537|host format",
                    "80131502",
                    "80004002|host cast",
                    "5|0",
                    "9|Subscript out of range",
                    "11|Division by zero",
                    "13|Type mismatch",
                },
                output.Lines,
                string.Join(Environment.NewLine, output.Lines));
        }
    }
}
