#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// The session of a ScriptControl (KeepSession - issue #302) and ScriptControl.Eval (issue #300) - the expected values are the ones of
    /// MSScriptControl.ScriptControl (verified with the real control in 32-bit cscript.exe): AddCode runs its statements once and keeps the
    /// variables and procedures, ExecuteStatement / Eval / Run use them, Reset ends the session.
    /// </summary>
    [TestClass]
    public sealed class ScriptControlSessionTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        private IScriptControl CreateSession(Collector collector, bool keepSession = true)
        {
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false, keepSession: keepSession);
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), configuration);
            scriptControl.AddObject("collector", collector, false);
            return scriptControl;
        }

        [TestMethod]
        public void AddCodeRunsOnceAndTheSessionKeepsTheVariables()
        {
            var collector = new Collector();
            IScriptControl sc = CreateSession(collector);
            sc.AddCode("Dim counter : counter = 0 : collector.Report \"AddCode ran\"");
            sc.ExecuteStatement("counter = counter + 1");
            sc.ExecuteStatement("counter = counter + 1");
            CollectionAssert.AreEqual(new[] { "AddCode ran" }, collector.Lines, "the statements of AddCode run once");
            Assert.AreEqual(2, Convert.ToInt32(sc.Eval("counter"), CultureInfo.InvariantCulture));
            Assert.AreEqual(21, Convert.ToInt32(sc.Eval("counter * 10 + 1"), CultureInfo.InvariantCulture));
            Assert.AreEqual(true, sc.Eval("counter = 2"), "= is a comparison in Eval");
            sc.ExecuteStatement("implicitVar = 5");
            Assert.AreEqual(5, Convert.ToInt32(sc.Eval("implicitVar"), CultureInfo.InvariantCulture));
        }

        [TestMethod]
        public void ProceduresOfALaterAddCodeAndRun()
        {
            var collector = new Collector();
            IScriptControl sc = CreateSession(collector);
            sc.AddCode("Dim counter : counter = 2");
            sc.AddCode("Function Twice(n) : Twice = n * 2 : End Function");
            object[] arguments = { 21 };
            Assert.AreEqual(42, Convert.ToInt32(sc.Run("Twice", ref arguments), CultureInfo.InvariantCulture));
            Assert.AreEqual(4, Convert.ToInt32(sc.Eval("Twice(counter)"), CultureInfo.InvariantCulture), "the variables stay when the program of the session changes");
            sc.AddCode("counter = 100");
            Assert.AreEqual(100, Convert.ToInt32(sc.Eval("counter"), CultureInfo.InvariantCulture));
            sc.ExecuteStatement("Dim newDim : newDim = 7");
            Assert.AreEqual(7, Convert.ToInt32(sc.Eval("newDim"), CultureInfo.InvariantCulture));
        }

        [TestMethod]
        public void ResetEndsTheSession()
        {
            var collector = new Collector();
            IScriptControl sc = CreateSession(collector);
            sc.AddCode("Dim counter : counter = 5 : Function Twice(n) : Twice = n * 2 : End Function");
            sc.Reset();
            Assert.IsNull(sc.Eval("counter"), "after Reset the variable is Empty, no error");
            object[] arguments = { 1 };
            Assert.Throws<Exception>(() => sc.Run("Twice", ref arguments), "the procedure is gone");
            Assert.AreEqual(438, sc.Error!.Number);
        }

        [TestMethod]
        public void ErrorsOfTheSession()
        {
            var collector = new Collector();
            IScriptControl sc = CreateSession(collector);
            Assert.Throws<Exception>(() => sc.Eval("1 +"));
            Assert.AreEqual(1002, sc.Error!.Number, "Syntax error");
            Assert.Throws<Exception>(() => sc.ExecuteStatement("x = 1 / 0"));
            Assert.AreEqual(11, sc.Error!.Number, "Division by zero");
        }

        [TestMethod]
        public void WithoutTheSessionEvalIsNotSupported()
        {
            IScriptControl sc = CreateSession(new Collector(), keepSession: false);
            Assert.ThrowsExactly<NotImplementedException>(() => sc.Eval("1 + 1"));
        }
    }
}
