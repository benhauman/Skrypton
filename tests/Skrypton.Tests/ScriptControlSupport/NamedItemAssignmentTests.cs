using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.RuntimeSupport.Implementations;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// A name added with AddObject is a named item of the host, not a variable (issue #299, compared with MSScriptControl): "ext = value" and
    /// "Set ext = value" - in a procedure or in the script - are applied to the default property of the object, the reference stays. A default
    /// property that needs arguments (Scripting.Dictionary Item(key)) is error 450, an object without a default property error 438.
    /// </summary>
    [TestClass]
    public sealed class NamedItemAssignmentTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        public sealed class WithoutDefaultProperty
        {
            public string Name => "plain";
        }

        [DefaultMember(nameof(Value))]
        public sealed class WithSettableDefaultProperty
        {
            public object Value { get; set; } = "initial";
        }

        private List<string> Run(object hostObject, string code)
        {
            var collector = new Collector();
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject("col", collector, false);
            scriptControl.AddObject("ext", hostObject, false);
            scriptControl.ExecuteStatement(code);
            return collector.Lines;
        }

        [TestMethod]
        public void AssignmentToADictionaryIsError450AndKeepsTheReference()
        {
            List<string> lines = Run(TestBuiltInComponents.Create(),
                "Sub P\r\n" +
                "  On Error Resume Next\r\n" +
                "  ext = 5 : col.Report \"proc let \" & Err.Number & \" \" & TypeName(ext) : Err.Clear\r\n" +
                "  Set ext = Nothing : col.Report \"proc set \" & Err.Number & \" \" & TypeName(ext) : Err.Clear\r\n" +
                "End Sub\r\n" +
                "P\r\n" +
                "On Error Resume Next\r\n" +
                "ext = 7 : col.Report \"script let \" & Err.Number & \" \" & TypeName(ext) : Err.Clear\r\n" +
                "ext = Empty : col.Report \"script empty \" & Err.Number & \" \" & TypeName(ext) : Err.Clear\r\n");
            CollectionAssert.AreEqual(new[] { "proc let 450 Dictionary", "proc set 450 Dictionary", "script let 450 Dictionary", "script empty 450 Dictionary" }, lines);
        }

        [TestMethod]
        public void AssignmentToAnObjectWithoutDefaultPropertyIsError438()
        {
            List<string> lines = Run(new WithoutDefaultProperty(),
                "On Error Resume Next\r\n" +
                "ext = 5 : col.Report \"let \" & Err.Number & \" \" & ext.Name : Err.Clear\r\n" +
                "Set ext = Nothing : col.Report \"set \" & Err.Number & \" \" & ext.Name : Err.Clear\r\n");
            CollectionAssert.AreEqual(new[] { "let 438 plain", "set 438 plain" }, lines);
        }

        [TestMethod]
        public void AssignmentToAnObjectWithASettableDefaultPropertySetsIt()
        {
            var hostObject = new WithSettableDefaultProperty();
            List<string> lines = Run(hostObject, "ext = 5 : col.Report Err.Number & \" \" & ext.Value\r\n");
            CollectionAssert.AreEqual(new[] { "0 5" }, lines);
            Assert.AreEqual((short)5, hostObject.Value);
        }
    }
}
