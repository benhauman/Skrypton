using System;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport
{
    /// <summary>
    /// NotSupportedException messages say where the problem is: the VBScript line and source and the Skrypton source location that raised it
    /// </summary>
    [TestClass]
    public sealed class NotSupportedExceptionMessageTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();
            public void Report(object value) => Values.Add(value);
            public TimeSpan Span => TimeSpan.Zero; // a value which VBScript can not compare
        }

        [TestMethod]
        public void RuntimeErrorNamesTheValuesAndTheSkryptonSourceLocation()
        {
            IScriptControl scriptengine = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", new ValueCollector(), false);
            var exception = Assert.Throws<NotSupportedException>(() => scriptengine.ExecuteStatement("Dim s : s = collector.Span\r\ncollector.Report (s = s)\r\n"));

            StringAssert.Contains(exception.Message, "Don't know how to compare values of type");
            StringAssert.Matches(exception.Message, new System.Text.RegularExpressions.Regex(@"\[DefaultRuntimeFunctionalityProvider\.cs:\d+ EQ_Internal\]$"));
        }
    }
}
