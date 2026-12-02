#nullable enable
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// State, Timeout, AllowUI, UseSafeSubset and the events Error / Timeout of the ScriptControl - the expected values are the ones of
    /// MSScriptControl.ScriptControl (verified with the real control in 32-bit cscript.exe)
    /// </summary>
    [TestClass]
    public sealed class ScriptControlPropertiesTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        private ScriptControlClass Create(Collector collector, bool keepSession)
        {
            var configuration = new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false, keepSession: keepSession);
            ScriptControlClass scriptControl = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    s.RegisterHostService<IHostMessageBoxHostService>(() => new TestMessageBoxHostService());
                    s.RegisterHostService<IHostInputBoxHostService>(() => new TestInputBoxHostService());
                })),
                configuration);
            ((IScriptControl)scriptControl).AddObject("collector", collector, false);
            return scriptControl;
        }

        [TestMethod]
        public void TheDefaultsAndTheValuesOfStateAndTimeout()
        {
            IScriptControl sc = new ScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, CreateScriptControlConfiguration(false, [], []));
            Assert.IsTrue(sc.AllowUI);
            Assert.IsFalse(sc.UseSafeSubset);
            Assert.AreEqual(ScriptControlStates.Initialized, sc.State);
            Assert.AreEqual(ScriptControlConstants.NoTimeout, sc.Timeout, "Skrypton sets no time limit of its own (MSScriptControl: 10000)");

            sc.State = ScriptControlStates.Connected;
            Assert.AreEqual(ScriptControlStates.Connected, sc.State);
            var state = Assert.Throws<ArgumentOutOfRangeException>(() => sc.State = (ScriptControlStates)2);
            StringAssert.Contains(state.Message, "The value is not a valid state.");

            sc.Timeout = 0;
            Assert.AreEqual(0, sc.Timeout);
            var timeout = Assert.Throws<ArgumentOutOfRangeException>(() => sc.Timeout = -2);
            StringAssert.Contains(timeout.Message, "The timeout value must be greater than or equal to 0.");
            Assert.AreEqual(0, sc.Timeout);
        }

        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void AllowUIFalseDeniesMsgBoxAndInputBox(bool keepSession)
        {
            var collector = new Collector();
            IScriptControl sc = Create(collector, keepSession);
            sc.ExecuteStatement("collector.Report MsgBox(\"x\")");
            sc.ExecuteStatement("collector.Report \"[\" & InputBox(\"p\") & \"|\" & InputBox(\"p\", \"t\") & \"|\" & InputBox(\"p\", \"t\", \"default\") & \"]\""); // the test host returns the default text
            sc.AllowUI = false;
            Assert.Throws<Exception>(() => sc.ExecuteStatement("MsgBox \"x\""));
            Assert.AreEqual(70, sc.Error!.Number);
            Assert.AreEqual("Permission denied: 'MsgBox'", sc.Error.Description);
            Assert.AreEqual("Microsoft VBScript runtime error", sc.Error.Source);
            Assert.Throws<Exception>(() => sc.ExecuteStatement("x = InputBox(\"x\")"));
            Assert.AreEqual("Permission denied: 'InputBox'", sc.Error!.Description);
            sc.ExecuteStatement("On Error Resume Next : MsgBox 1 : collector.Report Err.Number & \" \" & Err.Description");
            sc.AllowUI = true;
            sc.ExecuteStatement("collector.Report MsgBox(\"x\")");
            CollectionAssert.AreEqual(new[] { "1", "[||default]", "70 Permission denied", "1" }, collector.Lines);
        }

        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void UseSafeSubsetCreatesOnlyObjectsThatAreSafeForScripting(bool keepSession)
        {
            var collector = new Collector();
            IScriptControl sc = Create(collector, keepSession);
            sc.UseSafeSubset = true;
            sc.ExecuteStatement(
                "On Error Resume Next\r\n" +
                "Dim p, o\r\n" +
                "For Each p In Array(\"Scripting.Dictionary\", \"VBScript.RegExp\", \"Msxml2.DOMDocument.6.0\", \"Microsoft.XMLHTTP\", \"Scripting.FileSystemObject\", \"WScript.Shell\", \"ADODB.Stream\", \"WinHttp.WinHttpRequest.5.1\")\r\n" +
                "    Set o = CreateObject(p) : collector.Report p & \" \" & Err.Number : Err.Clear\r\n" +
                "Next\r\n" +
                "Set o = GetObject(\"winmgmts:\") : collector.Report \"GetObject \" & Err.Number\r\n");
            CollectionAssert.AreEqual(
                new[]
                {
                    "Scripting.Dictionary 0", "VBScript.RegExp 0", "Msxml2.DOMDocument.6.0 0", "Microsoft.XMLHTTP 0",
                    "Scripting.FileSystemObject 429", "WScript.Shell 429", "ADODB.Stream 429", "WinHttp.WinHttpRequest.5.1 429", "GetObject 429",
                },
                collector.Lines);
            Assert.Throws<Exception>(() => sc.ExecuteStatement("Set o = CreateObject(\"Scripting.FileSystemObject\")"));
            Assert.AreEqual("ActiveX component can't create object: 'Scripting.FileSystemObject'", sc.Error!.Description);

            // once code ran it cannot be changed (the same value can be set), until Reset
            var change = Assert.Throws<InvalidOperationException>(() => sc.UseSafeSubset = false);
            Assert.AreEqual("Cannot set safety options for engine.", change.Message);
            sc.UseSafeSubset = true;
            sc.Reset();
            sc.UseSafeSubset = false;
            sc.AddCode("Dim x");
            Assert.Throws<InvalidOperationException>(() => sc.UseSafeSubset = true);
        }

        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void TimeoutAbortsTheScriptWithTheEventsErrorAndTimeout(bool keepSession)
        {
            var collector = new Collector();
            ScriptControlClass control = Create(collector, keepSession);
            IScriptControl sc = control;
            var events = new List<string>();
            control.Error += (sender, e) => events.Add("Error " + sc.Error!.Number.ToString("X", CultureInfo.InvariantCulture));
            control.Timeout += (sender, e) => events.Add("Timeout");

            sc.Timeout = 300;
            var watch = Stopwatch.StartNew();
            var aborted = Assert.Throws<ScriptAbortedException>(() => sc.ExecuteStatement("On Error Resume Next : Do : Loop"));
            Assert.IsTrue(aborted.TimedOut);
            Assert.IsTrue(watch.ElapsedMilliseconds < 20000);
            Assert.AreEqual(unchecked((int)0x80004005), sc.Error!.Number);
            Assert.AreEqual("The script was aborted because execution exceeded the specified timeout period.", sc.Error.Description);
            Assert.AreEqual("ScriptControl", sc.Error.Source);
            CollectionAssert.AreEqual(new[] { "Error 80004005", "Timeout" }, events);

            sc.AddCode("Sub Wait\r\nDo\r\nLoop\r\nEnd Sub");
            object[] none = Array.Empty<object>();
            Assert.Throws<ScriptAbortedException>(() => sc.Run("Wait", ref none));

            // a script that ends in time; an error that is not a timeout raises only the Error event
            events.Clear();
            sc.ExecuteStatement("collector.Report 1");
            Assert.Throws<Exception>(() => sc.ExecuteStatement("x = 1 / 0"));
            CollectionAssert.AreEqual(new[] { "Error B" }, events);
            sc.ExecuteStatement("On Error Resume Next : x = 1 / 0");
            CollectionAssert.AreEqual(new[] { "Error B" }, events, "a trapped error does not reach the host");
            CollectionAssert.AreEqual(new[] { "1" }, collector.Lines);
        }

        /// <summary>
        /// The Timeout holds also when the thread pool is busy: the timer of the abort token runs on the thread pool, so a busy pool (tests that run in
        /// parallel on a build agent, a busy server) delayed it - a loop of 300 ms ran 64 s; the script checks the end of its time itself
        /// </summary>
        [TestMethod]
        [DoNotParallelize] // it occupies the thread pool of the process
        public void TimeoutHoldsWhenTheThreadPoolIsBusy()
        {
            var collector = new Collector();
            ScriptControlClass control = Create(collector, keepSession: true);
            IScriptControl sc = control;
            sc.AddCode("Sub Wait\r\nDo\r\nLoop\r\nEnd Sub"); // compiled before the pool is busy
            sc.Timeout = 300;

            System.Threading.ThreadPool.GetMaxThreads(out int maxWorkers, out int maxIo);
            System.Threading.ThreadPool.GetMinThreads(out int minWorkers, out int minIo);
            int workers = Environment.ProcessorCount;
            using var release = new System.Threading.ManualResetEventSlim(false);
            var blockers = new List<System.Threading.Tasks.Task>();
            try
            {
                System.Threading.ThreadPool.SetMinThreads(1, minIo);
                Assert.IsTrue(System.Threading.ThreadPool.SetMaxThreads(workers, maxIo));
                for (int i = 0; i < workers + 2; i++)
                    blockers.Add(System.Threading.Tasks.Task.Run(() => release.Wait()));

                // the script runs on a thread of its own: without the check of the end of the time it would wait for the busy pool for good
                Exception? result = null;
                var run = new System.Threading.Thread(() =>
                {
                    try
                    {
                        object[] none = Array.Empty<object>();
                        sc.Run("Wait", ref none);
                    }
                    catch (Exception e)
                    {
                        result = e;
                    }
                });
                var watch = Stopwatch.StartNew();
                run.Start();
                bool ended = run.Join(10000);
                release.Set(); // the pool is free again (also for the script, if it did not end)
                Assert.IsTrue(ended, "the Timeout of 300 ms must not wait for the thread pool");
                Assert.IsInstanceOfType<ScriptAbortedException>(result);
                Assert.IsTrue(((ScriptAbortedException)result!).TimedOut);
                Assert.IsLessThan(10000L, watch.ElapsedMilliseconds);
            }
            finally
            {
                release.Set();
                System.Threading.ThreadPool.SetMaxThreads(maxWorkers, maxIo);
                System.Threading.ThreadPool.SetMinThreads(minWorkers, minIo);
                System.Threading.Tasks.Task.WaitAll(blockers.ToArray());
            }
        }
    }
}
