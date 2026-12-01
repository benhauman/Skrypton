#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// The code of Execute / Eval that is known at translation time (a literal) is translated with the script (issue #256): a syntax error in it
    /// is an error of the script, reported before any statement runs
    /// </summary>
    [TestClass]
    public sealed class ExecuteLiteralSyntaxErrorTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        [TestMethod]
        [DataRow("Execute \"x = (1\"")]
        [DataRow("ExecuteGlobal \"Sub S : x = (1 : End Sub\"")]
        [DataRow("collector.Report Eval(\"1 +\")")]
        public void SyntaxErrorInTheLiteralIsReportedBeforeTheScriptRuns(string statement)
        {
            var collector = new Collector();
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject("collector", collector, false);
            Exception? error = null;
            try
            {
                scriptControl.ExecuteStatement("collector.Report \"before\"\r\n" + statement + "\r\n");
            }
            catch (Exception e)
            {
                error = e;
            }
            Assert.IsNotNull(error);
            Assert.IsEmpty(collector.Lines);
        }

        [TestMethod]
        public void LiteralCodeRuns()
        {
            var collector = new Collector();
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject("collector", collector, false);
            scriptControl.ExecuteStatement(
                "Execute \"x = 5\"\r\n" +
                "collector.Report Eval(\"x * 2\")\r\n" +
                "Sub P : Execute \"y = x + 1\" : End Sub\r\n" +
                "P\r\n" +
                "collector.Report y\r\n");
            CollectionAssert.AreEqual(new[] { "10", "6" }, collector.Lines);
        }
    }
}
