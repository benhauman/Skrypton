#nullable enable
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// The built-in Scriptlet.TypeLib: its properties on every platform; Write through the host's IHostScriptletTypeLibHostService (an error
    /// without one; CliParityTests.ScriptletTypeLibAsWindows compares the system's type libraries with cscript)
    /// </summary>
    [TestClass]
    public sealed class ScriptonScriptletTypeLibTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();

            public void Report(object value) => Values.Add(value);
        }

        private sealed class TestTypeLibWriter : IHostScriptletTypeLibHostService
        {
            public List<HostScriptletTypeLib> Written { get; } = new List<HostScriptletTypeLib>();

            public int Write(HostScriptletTypeLib typeLib)
            {
                Written.Add(typeLib);
                return (typeLib.Urls.Count == 0) ? unchecked((int)0x800C0005) : 0;
            }
        }

        private List<object> Run(string vbs, IHostScriptletTypeLibHostService? writer)
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    if (writer != null)
                        s.RegisterHostService<IHostScriptletTypeLibHostService>(() => writer);
                })),
                CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement(
                "Dim t : Set t = CreateObject(\"Scriptlet.TypeLib\")\r\n" +
                "Sub R(label) : collector.Report label & \" \" & Err.Number : Err.Clear : End Sub\r\n" + vbs);
            return collector.Values;
        }

        [TestMethod]
        public void PropertiesAreThoseOfWindows()
        {
            CollectionAssert.AreEqual(
                new object[]
                {
                    "Scriptlet Type Library|ScriptletTypeLib|scriptlet.tlb|1|0",
                    "40 True True",
                    "{ABCDEFAB-2222-3333-4444-555555555555}",
                    "set GUID -2147467259",
                    "2 65535",
                    "x 13",
                    "70000 6",
                    "-2.6 6",
                },
                Run(
                    "collector.Report t.Doc & \"|\" & t.Name & \"|\" & t.Path & \"|\" & t.MajorVersion & \"|\" & t.MinorVersion\r\n" +
                    "Dim g : g = t.GUID\r\n" +
                    "collector.Report Len(g) & \" \" & (Left(g, 38) = Left(t.GUID, 38)) & \" \" & (Left(g, 38) <> Left(CreateObject(\"Scriptlet.TypeLib\").GUID, 38))\r\n" +
                    "t.GUID = \"{abcdefab-2222-3333-4444-555555555555}\" : collector.Report Left(t.GUID, 38)\r\n" +
                    "On Error Resume Next\r\n" +
                    "t.GUID = \"abcdefab-2222-3333-4444-555555555555\" : R \"set GUID\"\r\n" +
                    "t.MajorVersion = 2 : t.MinorVersion = -1 : collector.Report t.MajorVersion & \" \" & t.MinorVersion\r\n" +
                    "t.MajorVersion = \"x\" : R \"x\"\r\n" +
                    "t.MajorVersion = 70000 : R \"70000\"\r\n" +
                    "t.MajorVersion = -2.6 : R \"-2.6\"\r\n",
                    writer: null).ToArray());
        }

        [TestMethod]
        public void WriteGoesThroughTheHostService()
        {
            var writer = new TestTypeLibWriter();
            CollectionAssert.AreEqual(
                new object[] { "Write 0", "Write -2146697211" },
                Run(
                    "On Error Resume Next\r\n" +
                    "t.Path = \"x.tlb\" : t.Name = \"Lib\" : t.MajorVersion = 3 : t.AddURL \"a.wsc\" : t.AddURL \"b.wsc\"\r\n" +
                    "t.Write : R \"Write\"\r\n" +
                    "t.Reset : t.Write : R \"Write\"\r\n",
                    writer).ToArray());
            Assert.HasCount(2, writer.Written);
            Assert.AreEqual("x.tlb|Lib|3|a.wsc,b.wsc", writer.Written[0].Path + "|" + writer.Written[0].Name + "|" + writer.Written[0].MajorVersion + "|" + string.Join(",", writer.Written[0].Urls));
            Assert.IsEmpty(writer.Written[1].Urls);
        }

        [TestMethod]
        public void WithoutAHostServiceWriteRaisesAnError()
        {
            CollectionAssert.AreEqual(
                new object[] { "Write True" },
                Run("On Error Resume Next\r\nt.Write : collector.Report \"Write \" & (Err.Number <> 0)\r\n", writer: null).ToArray());
        }
    }
}
