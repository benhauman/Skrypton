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

        public sealed class Finder
        {
            public HostObject? Find() => null;
            public object? Text => null;
        }

        /// <summary>
        /// Issue #422 T7 (decision D1-B): a member of the host declared to return a class returns Nothing for null (as COM marshals it), so "Set x =
        /// host.Find()" then "x Is Nothing" works; a member declared as object returns Empty for null (VT_EMPTY, as COM) - a value, Set of it is 424
        /// </summary>
        [TestMethod]
        public void ANullOfTheHostIsNothingForAClassAndEmptyForAnObject()
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.AddObject("finder", new Finder(), false);
            scriptengine.ExecuteStatement("On Error Resume Next\r\nDim x\r\nSet x = finder.Find()\r\ncollector.Report Err.Number & \"|\" & (x Is Nothing) & \"|\" & VarType(x)\r\ncollector.Report IsEmpty(finder.Text) & \"|\" & (\"a\" & finder.Text)\r\nSet x = finder.Text\r\ncollector.Report Err.Number\r\n");
            CollectionAssert.AreEqual(new object?[] { "0|True|9", "True|a", 424 }, collector.Values.ToArray(), string.Join(", ", collector.Values));
        }

        [TestMethod]
        public void APropertyOfOutlookAsACallStatementReadsIt()
        {
            List<object?> values = Run("On Error Resume Next\r\nDim o : Set o = CreateObject(\"Outlook.Application\")\r\no.Name\r\ncollector.Report Err.Number\r\n");
            Assert.AreEqual(0, values.Single());
        }
    }
}
