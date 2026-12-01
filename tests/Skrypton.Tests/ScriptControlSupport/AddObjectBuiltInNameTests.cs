using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// A named item (AddObject) with the name of a built-in function of VBScript hides the function in the script (issue #305, as MSScriptControl)
    /// </summary>
    [TestClass]
    public sealed class AddObjectBuiltInNameTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
            public int Count => Lines.Count;
        }

        [TestMethod]
        [DataRow("int")]
        [DataRow("string")]
        [DataRow("Len")]
        [DataRow("space")]
        public void HostObjectHidesTheBuiltInFunction(string name)
        {
            var collector = new Collector();
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject(name, collector, false);
            scriptControl.ExecuteStatement(
                name + ".Report \"script\"\r\n" +
                "Sub P : " + name + ".Report \"procedure \" & " + name + ".Count : End Sub\r\n" +
                "P\r\n");
            CollectionAssert.AreEqual(new[] { "script", "procedure 1" }, collector.Lines);
        }
    }
}
