using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// AddObject accepts any name, also a C# keyword (issue #301, as MSScriptControl): the translation renames such a name ("out" is the C#
    /// property "@out", whose name is "out" - issue #422 F49), the host object must be found under it
    /// </summary>
    [TestClass]
    public sealed class AddObjectNameTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        [TestMethod]
        [DataRow("out")]
        [DataRow("object")]
        [DataRow("this")]
        [DataRow("lock")]
        [DataRow("params")]
        [DataRow("base")]
        [DataRow("Out")]
        [DataRow("collector")]
        public void HostObjectWithAnyName(string name)
        {
            var collector = new Collector();
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject(name, collector, false);
            scriptControl.ExecuteStatement(name + ".Report \"script\"\r\nSub P : " + name + ".Report \"procedure\" : End Sub\r\nP\r\n");
            CollectionAssert.AreEqual(new[] { "script", "procedure" }, collector.Lines);
        }
    }
}
