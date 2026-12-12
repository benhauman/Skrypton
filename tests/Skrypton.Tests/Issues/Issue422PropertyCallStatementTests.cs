#nullable enable
using System.Collections.Generic;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 T5 (decision D2-B) - a statement that only names a member ("host.Name" alone on its line)
    /// calls it as a method, as VBScript (COM: DISPATCH_METHOD): a property of an object of the host is error 438, as a property of a component;
    /// a method runs. The components whose COM objects raise another error (Excel 1004, Word 5863) raise it (PropertyCallStatementError)
    /// </summary>
    [TestClass]
    public sealed class Issue422PropertyCallStatementTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object?> Values { get; } = new List<object?>();
            public void Report(object? value) => Values.Add(value);
        }

        public sealed class HostObject
        {
            public int Calls { get; private set; }
            public string Name => "host";
            public void Refresh() => Calls++;
            public string Describe() => "described";
        }

        private List<object?> Run(string code, HostObject? host = null)
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.AddObject("host", host ?? new HostObject(), false);
            scriptengine.ExecuteStatement(code);
            return collector.Values;
        }

        [TestMethod]
        public void APropertyOfAnObjectOfTheHostAsACallStatementIs438()
        {
            var host = new HostObject();
            List<object?> values = Run("On Error Resume Next\r\nhost.Name\r\ncollector.Report Err.Number : Err.Clear\r\nCall host.Name\r\ncollector.Report Err.Number : Err.Clear\r\nhost.Refresh\r\ncollector.Report Err.Number\r\nhost.Describe\r\ncollector.Report Err.Number\r\ncollector.Report host.Name\r\n", host);
            CollectionAssert.AreEqual(new object?[] { 438, 438, 0, 0, "host" }, values.ToArray(), string.Join(", ", values));
            Assert.AreEqual(1, host.Calls, "the method runs");
        }

        [TestMethod]
        [DataRow("Excel.Application", "Version", 1004, "Microsoft Excel", "Version method of Application class failed")]
        [DataRow("Word.Application", "Name", 5863, "Microsoft Word", "'Name' is not a method.")]
        public void APropertyOfAnOfficeApplicationAsACallStatementIsTheErrorOfTheApplication(string progId, string property, int number, string source, string description)
        {
            List<object?> values = Run($"On Error Resume Next\r\nDim o : Set o = CreateObject(\"{progId}\")\r\no.{property}\r\ncollector.Report Err.Number\r\ncollector.Report Err.Source\r\ncollector.Report Err.Description\r\n");
            CollectionAssert.AreEqual(new object?[] { number, source, description }, values.ToArray(), string.Join(", ", values));
        }

        [TestMethod]
        public void APropertyOfOutlookAsACallStatementReadsIt()
        {
            List<object?> values = Run("On Error Resume Next\r\nDim o : Set o = CreateObject(\"Outlook.Application\")\r\no.Name\r\ncollector.Report Err.Number\r\n");
            Assert.AreEqual(0, values.Single());
        }
    }
}
