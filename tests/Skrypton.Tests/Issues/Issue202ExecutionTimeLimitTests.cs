#nullable enable
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/202 - an execution time limit and cancellation for a running script of the eager engine: the
    /// translated code checks the abort token at every loop iteration and procedure entry; On Error Resume Next does not trap the abort; Error
    /// describes it; the compiled version and the engine stay usable
    /// </summary>
    [TestClass]
    public sealed class Issue202ExecutionTimeLimitTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object?> Values { get; } = new List<object?>();
            public void Report(object? value) => Values.Add(value);
        }

        // every test compiles its own script text, so that the tests do not depend on versions that other tests compiled
        private static string Script(string body) => "' " + Guid.NewGuid().ToString("N") + "\r\n" + body;

        private const string Loops =
            "Dim n\r\n" +
            "n = 0\r\n" +
            "Sub EmptyLoop()\r\n" +
            "    Do : Loop\r\n" +
            "End Sub\r\n" +
            "Sub TrappedLoop()\r\n" +
            "    On Error Resume Next\r\n" +
            "    Do While True\r\n" +
            "        n = n + 1\r\n" +
            "    Loop\r\n" +
            "    collector.Report \"after the loop\"\r\n" +
            "End Sub\r\n" +
            "Sub ForLoop()\r\n" +
            "    Dim i\r\n" +
            "    For i = 1 To 2000000000\r\n" +
            "    Next\r\n" +
            "End Sub\r\n" +
            "Sub ForEachLoop()\r\n" +
            "    Dim x\r\n" +
            "    Do\r\n" +
            "        For Each x In Array(1, 2)\r\n" +
            "        Next\r\n" +
            "    Loop\r\n" +
            "End Sub\r\n" +
            "Sub Recurse()\r\n" +
            "    n = n + 1\r\n" +
            "    If n Mod 1000 = 0 Then n = 0\r\n" +
            "    If n >= 0 Then Recurse2\r\n" +
            "End Sub\r\n" +
            "Sub Recurse2()\r\n" +
            "    n = n - 1\r\n" +
            "End Sub\r\n" +
            "Sub WhileWend()\r\n" +
            "    While True\r\n" +
            "    Wend\r\n" +
            "End Sub\r\n" +
            "Function Quick(a)\r\n" +
            "    Dim i\r\n" +
            "    For i = 1 To 10\r\n" +
            "        a = a + 1\r\n" +
            "    Next\r\n" +
            "    Quick = a\r\n" +
            "End Function\r\n";

        private static ScriptEngineConfiguration EagerConfiguration() => new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript);

        private IEagerScriptEngine CompiledEngine(string code, out CompiledCodeHandle handle, out ValueCollector collector)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, EagerConfiguration());
            engine.DeclareObject("collector", typeof(ValueCollector));
            engine.SetCode(code);
            handle = engine.CompileCode();
            collector = new ValueCollector();
            engine.BindObject("collector", collector);
            return engine;
        }

        [TestMethod]
        [DataRow("EmptyLoop")]
        [DataRow("TrappedLoop")]
        [DataRow("ForLoop")]
        [DataRow("ForEachLoop")]
        [DataRow("WhileWend")]
        public void TimeLimitAbortsTheLoopAndOnErrorResumeNextDoesNotTrapIt(string procedure)
        {
            using IEagerScriptEngine engine = CompiledEngine(Script(Loops), out CompiledCodeHandle handle, out ValueCollector collector);
            using (handle)
            {
                engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(200);
                Stopwatch watch = Stopwatch.StartNew();
                ScriptAbortedException aborted = Assert.Throws<ScriptAbortedException>(() => engine.CallProcedure(procedure));
                Assert.IsTrue(watch.Elapsed < TimeSpan.FromSeconds(20), "aborted after " + watch.Elapsed);
                Assert.IsTrue(aborted.TimedOut);
                Assert.AreEqual(unchecked((int)0x80004005), engine.Error.Number);
                Assert.AreEqual("The script was aborted because execution exceeded the specified timeout period.", engine.Error.Description);
                Assert.IsTrue(engine.Error.Line > 0, "the line of the loop");
                CollectionAssert.DoesNotContain(collector.Values, "after the loop", "On Error Resume Next does not trap the abort");

                // the engine and the compiled version stay usable
                Assert.AreEqual(11, Convert.ToInt32(engine.CallProcedure("Quick", 1)));
                Assert.AreEqual(0, engine.Error.Number);
            }
        }

        [TestMethod]
        public void TimeLimitAbortsDeepCallsAtProcedureEntry()
        {
            using IEagerScriptEngine engine = CompiledEngine(Script(Loops + "Sub Calls()\r\n    Do\r\n        Recurse\r\n    Loop\r\nEnd Sub\r\n"), out CompiledCodeHandle handle, out ValueCollector _);
            using (handle)
            {
                engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(100);
                Assert.Throws<ScriptAbortedException>(() => engine.CallProcedure("Calls"));
            }
        }

        [TestMethod]
        public void CancellationTokenAbortsTheRun()
        {
            using IEagerScriptEngine engine = CompiledEngine(Script(Loops), out CompiledCodeHandle handle, out ValueCollector _);
            using (handle)
            using (var cancellation = new CancellationTokenSource(TimeSpan.FromMilliseconds(100)))
            {
                ScriptAbortedException aborted = Assert.Throws<ScriptAbortedException>(() => engine.CallProcedure("EmptyLoop", cancellation.Token));
                Assert.IsFalse(aborted.TimedOut, "cancelled by the host, not timed out");
                Assert.AreEqual("The script was aborted because the host cancelled it.", engine.Error.Description);
                Assert.AreEqual(11, Convert.ToInt32(engine.CallProcedure("Quick", CancellationToken.None, 1)));
            }
        }

        [TestMethod]
        public void TimeLimitAbortsTheGlobalCodeAndTheVersionStaysUsable()
        {
            string code = Script(Loops + "Do : Loop\r\n");
            using IEagerScriptEngine engine = CompiledEngine(code, out CompiledCodeHandle handle, out ValueCollector _);
            using (handle)
            {
                engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(100);
                Assert.Throws<ScriptAbortedException>(() => engine.RunGlobalCode());
                Assert.AreEqual(unchecked((int)0x80004005), engine.Error.Number);
                Assert.AreEqual(Loops.Split('\n').Length + 1, engine.Error.Line, "the line of the global loop");

                // another engine of the same compiled version
                using IEagerScriptEngine second = handle.CreateEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger);
                second.BindObject("collector", new ValueCollector());
                second.ExecutionTimeLimit = TimeSpan.FromMilliseconds(100);
                Assert.Throws<ScriptAbortedException>(() => second.RunGlobalCode());
            }
        }

        [TestMethod]
        public void WithoutALimitTheScriptRunsToTheEnd()
        {
            using IEagerScriptEngine engine = CompiledEngine(Script(Loops), out CompiledCodeHandle handle, out ValueCollector _);
            using (handle)
            {
                Assert.AreEqual(System.Threading.Timeout.InfiniteTimeSpan, engine.ExecutionTimeLimit);
                Assert.AreEqual(11, Convert.ToInt32(engine.CallProcedure("Quick", 1)));
                Assert.Throws<ArgumentOutOfRangeException>(() => engine.ExecutionTimeLimit = TimeSpan.Zero);
            }
        }
    }
}
