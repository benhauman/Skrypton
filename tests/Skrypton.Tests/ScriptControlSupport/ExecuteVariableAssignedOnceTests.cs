#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// Execute with a variable of the script that is assigned once from a constant (issue #256): its code is translated with the script only when
    /// nothing else can change the variable - a procedure that uses the name may assign it (the code is then the code of the run time)
    /// </summary>
    [TestClass]
    public sealed class ExecuteVariableAssignedOnceTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        [TestMethod]
        public void VariableAssignedOnceIsTranslated()
        {
            var collector = new Collector();
            CreateScriptControl(collector).ExecuteStatement(
                "code = \"v = 11\"\r\n" +
                "Execute code\r\n" +
                "collector.Report v\r\n");
            CollectionAssert.AreEqual(new[] { "11" }, collector.Lines);
        }

        [TestMethod]
        public void VariableThatAProcedureChangesIsNotTheConstant()
        {
            var collector = new Collector();
            CreateScriptControl(collector).ExecuteStatement(
                "code = \"v = 11\"\r\n" +
                "Sub P : code = \"v = 22\" : End Sub\r\n" +
                "P\r\n" +
                "Execute code\r\n" +
                "collector.Report v\r\n");
            // not "11" (the first value): the value of the run time - one of the known values (C2)
            CollectionAssert.AreEqual(new[] { "22" }, collector.Lines);
        }

        [TestMethod]
        public void ValueThatIsNotKnownIsCodeOfTheRunTime()
        {
            var collector = new Collector();
            Exception? error = null;
            try
            {
                CreateScriptControl(collector).ExecuteStatement(
                    "code = \"v = 11\"\r\n" +
                    "code = code & \" + 1\"\r\n" +
                    "Execute code\r\n" +
                    "collector.Report v\r\n");
            }
            catch (Exception e)
            {
                error = e;
            }
            // "v = 11 + 1" is built when the script runs: not translated yet (#256)
            Assert.IsNotNull(error);
            StringAssert.Contains(error.Message, "v = 11 + 1");
            Assert.IsEmpty(collector.Lines);
        }

        private IScriptControl CreateScriptControl(Collector collector)
        {
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject("collector", collector, false);
            return scriptControl;
        }
    }
}
