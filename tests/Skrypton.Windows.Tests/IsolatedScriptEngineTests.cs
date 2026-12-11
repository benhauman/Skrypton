#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// Issue #419: IsolatedScriptDomain / IsolatedScriptEngine - the whole engine in a domain of its own that the host creates and unloads (an AppDomain
    /// on the .NET Framework, a collectible AssemblyLoadContext on .NET)
    /// </summary>
    [TestClass]
    public sealed class IsolatedScriptEngineTests
    {
        /// <summary>
        /// A host object - a MarshalByRefObject, so that on the .NET Framework the script calls it in the domain of the host
        /// </summary>
        public sealed class Recorder : MarshalByRefObject
        {
            private readonly List<object?> _values = new List<object?>();

            public void Report(object? value) => _values.Add(value);

            public object?[] GetValues() => _values.ToArray();
        }

        private static readonly IsolatedScriptEngineOptions Options = new IsolatedScriptEngineOptions();

        private const string Script =
            "Dim n\r\n" +
            "n = 100\r\n" +
            "recorder.Report \"global\"\r\n" +
            "Function Inc()\r\n" +
            "    n = n + 1\r\n" +
            "    Inc = n\r\n" +
            "End Function\r\n" +
            "Sub Twice(ByRef x)\r\n" +
            "    x = x * 2\r\n" +
            "    recorder.Report x\r\n" +
            "End Sub\r\n";

        private static IsolatedScriptDomain CreateDomain() => IsolatedScriptDomain.CreateScriptDomain(new IsolatedScriptDomainSetup { Name = "Skrypton test " + Guid.NewGuid().ToString("N") });

        [TestMethod]
        public void TheEngineCompilesAndRunsInTheDomain()
        {
            using IsolatedScriptDomain domain = CreateDomain();
            using IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            engine.DeclareObject("recorder", typeof(Recorder));
            engine.SetCode(Script);
            engine.CompileCode();
            Assert.IsTrue(engine.ContainsProcedure("inc"));
            CollectionAssert.AreEqual(new[] { "Inc", "Twice" }, engine.Procedures.Select(p => p.Name).ToArray());
            Assert.IsTrue(engine.Procedures["Inc"].HasReturnValue);
            Assert.AreEqual(1, engine.Procedures[2].NumArgs);

            Recorder recorder = new Recorder();
            engine.BindObject("recorder", recorder);
            engine.RunGlobalCode();
            Assert.AreEqual(101, Convert.ToInt32(engine.CallProcedure("Inc"), CultureInfo.InvariantCulture));
            Assert.AreEqual(102, Convert.ToInt32(engine.CallProcedure("Inc"), CultureInfo.InvariantCulture), "the module state is kept between calls");
            object?[] args = { 21 };
            engine.CallProcedure("Twice", args);
            Assert.AreEqual(42, Convert.ToInt32(args[0], CultureInfo.InvariantCulture), "a ByRef argument comes back");
            CollectionAssert.AreEqual(new[] { "global", "42" }, recorder.GetValues().Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)).ToArray(), "the script called the host object");
            Assert.AreEqual(0, engine.Error.Number);
        }

        [TestMethod]
        public void TheErrorsOfTheScriptAreReported()
        {
            using IsolatedScriptDomain domain = CreateDomain();
            using IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            engine.VerificationMode = ScriptVerificationMode.CollectAllIssues; // forwarded into the domain (issue #422)
            engine.SetCode("Dim A\r\nDim A\r\nDim x\r\nx = 1 : 42\r\n");
            IsolatedScriptException exception = Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CompileCode());
            StringAssert.StartsWith(exception.ExceptionTypeName, "Skrypton.");
            CollectionAssert.AreEqual(new[] { "2:1041", "4:1024" }, engine.Errors.Select(e => e.Line + ":" + e.Number).ToArray(), string.Join(" | ", engine.Errors.Select(e => e.Line + ":" + e.Number + " " + e.Description)));
            Assert.AreEqual(4, engine.Error.Line, "Error is the error found first (the parser meets the statement 42 before the translation)");
            Assert.AreEqual("Microsoft VBScript compilation error", engine.Error.Source);
            Error redefined = engine.Errors.First();
            Assert.AreEqual("1041", redefined.Code, "Severity, Code, Length and Stage are copied to the host (issue #422 T3)");
            Assert.AreEqual(ScriptDiagnosticSeverity.Error, redefined.Severity);
            Assert.AreEqual(1, redefined.Length);
            Assert.AreEqual(ScriptDiagnosticStage.Translate, redefined.Stage);
            Assert.ThrowsExactly<InvalidOperationException>(() => engine.RunGlobalCode(), "the phases of the engine");

            // the fixes are copied to the host too (issue #422 T3d)
            using IEagerScriptEngine split = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            split.SetCode("Dim oMailRequest\r\nSet oMa ilRequest = Nothing\r\n");
            Assert.ThrowsExactly<IsolatedScriptException>(() => split.CompileCode());
            ScriptFix fix = split.Error.Fixes.Single();
            Assert.AreEqual("Remove the space: oMailRequest", fix.Title);
            Assert.IsTrue(fix.IsPreferred);
            ScriptTextEdit edit = fix.Edits.Single();
            Assert.AreEqual(2, edit.Line);
            Assert.AreEqual(4, edit.Column);
            Assert.AreEqual("oMa ilRequest".Length, edit.Length);
            Assert.AreEqual("oMailRequest", edit.NewText);
        }

        [TestMethod]
        public void ARuntimeErrorAndTheTimeLimit()
        {
            using IsolatedScriptDomain domain = CreateDomain();
            using IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            engine.SetCode("Function Divide(a)\r\n    Divide = a / 0\r\nEnd Function\r\nSub Forever()\r\n    Do\r\n    Loop\r\nEnd Sub\r\n");
            engine.CompileCode();
            Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CallProcedure("Divide", 1));
            Assert.AreEqual(11, engine.Error.Number);
            Assert.AreEqual(2, engine.Error.Line);

            engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(200);
            Assert.AreEqual(TimeSpan.FromMilliseconds(200), engine.ExecutionTimeLimit);
            Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CallProcedure("Forever"));
            Assert.AreEqual(unchecked((int)0x80004005), engine.Error.Number, "aborted by the time limit");
        }

        [TestMethod]
        public void AfterUnloadTheEnginesCanNotBeUsedAndTheDomainIsGone()
        {
            string name = UseAndUnload();
#if NETFRAMEWORK
            Assert.IsFalse(string.IsNullOrEmpty(name));
#else
            for (int i = 0; (i < 50) && LoadContextExists(name); i++)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                Thread.Sleep(10);
            }
            Assert.IsFalse(LoadContextExists(name), "the load context of the unloaded domain (with its copy of Skrypton) is collected");
#endif
        }

        [MethodImpl(MethodImplOptions.NoInlining)] // so that nothing of the domain stays on the stack of the test
        private static string UseAndUnload()
        {
            IsolatedScriptDomain domain = CreateDomain();
            IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            engine.SetCode("Dim x\r\nx = 1 : 42\r\n");
            Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CompileCode());
#if !NETFRAMEWORK
            Assert.IsTrue(System.Runtime.Loader.AssemblyLoadContext.All.Single(c => c.Name == domain.Name).Assemblies.Any(assembly => assembly.GetName().Name == "Skrypton"), "the domain has its own copy of Skrypton");
#endif
            domain.Unload();
            Assert.IsTrue(domain.IsUnloaded);
            Assert.ThrowsExactly<ObjectDisposedException>(() => engine.RunGlobalCode());
            Assert.ThrowsExactly<ObjectDisposedException>(() => domain.CreateEngine(CultureInfo.InvariantCulture, Options));
            Assert.AreEqual(1024, engine.Error.Number, "the last error stays readable");
            engine.Dispose();
            domain.Dispose();
            return domain.Name;
        }

        [TestMethod]
        public void TheHandleCreatesEnginesOfTheVersionInTheDomain()
        {
            using IsolatedScriptDomain domain = CreateDomain();
            IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options); // an IEagerScriptEngine for the host
            engine.DeclareObject("recorder", typeof(Recorder));
            engine.SetCode(Script);
            using (CompiledCodeHandle handle = engine.CompileCode())
            {
                Assert.IsFalse(handle.Reused);
                Assert.AreEqual(64, handle.Key.Length);
                Assert.AreEqual(2, handle.Procedures.Count);
                engine.Dispose();
                using IEagerScriptEngine second = handle.CreateEngine(WindowsRuntimeHost.CreateDefault(), new NoLogger());
                Recorder recorder = new Recorder();
                second.BindObject("recorder", recorder);
                Assert.AreEqual(101, Convert.ToInt32(second.CallProcedure("Inc"), CultureInfo.InvariantCulture), "the global code ran first, in the domain");
                CollectionAssert.AreEqual(new[] { "global" }, recorder.GetValues().Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)).ToArray());
            }
            domain.Unload();
        }

        [TestMethod]
        public void TheTokenOfTheHostCancelsTheRunInTheDomain()
        {
            using IsolatedScriptDomain domain = CreateDomain();
            using IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            engine.SetCode("Sub Forever()\r\n    Do\r\n    Loop\r\nEnd Sub\r\nFunction One()\r\n    One = 1\r\nEnd Function\r\n");
            engine.CompileCode().Dispose();
            using (CancellationTokenSource cancellation = new CancellationTokenSource(TimeSpan.FromMilliseconds(200)))
                Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CallProcedure("Forever", cancellation.Token));
            Assert.AreEqual("ScriptControl", engine.Error.Source, "aborted, not a VBScript error");
            using (CancellationTokenSource cancelled = new CancellationTokenSource())
            {
                cancelled.Cancel();
                Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CallProcedure("Forever", cancelled.Token), "a token cancelled before the call");
            }
            Assert.AreEqual(1, Convert.ToInt32(engine.CallProcedure("One"), CultureInfo.InvariantCulture), "the engine is usable after a cancelled call");
        }

        [TestMethod]
        public void TheExceptionHasTheStandardConstructors()
        {
            InvalidOperationException inner = new InvalidOperationException("inner");
            Assert.AreSame(inner, new IsolatedScriptException("outer", inner).InnerException);
            Assert.AreEqual("message", new IsolatedScriptException("message").Message);
            Assert.AreEqual("", new IsolatedScriptException().ExceptionTypeName);
#if NETFRAMEWORK
            // serializable, so that it crosses AppDomains with the name of the type in the domain
            using IsolatedScriptDomain domain = CreateDomain();
            using IEagerScriptEngine engine = domain.CreateEngine(CultureInfo.InvariantCulture, Options);
            engine.SetCode("Dim x\r\nx = 1 : 42\r\n");
            IsolatedScriptException raised = Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CompileCode());
            System.Runtime.Serialization.Formatters.Binary.BinaryFormatter formatter = new System.Runtime.Serialization.Formatters.Binary.BinaryFormatter();
            using System.IO.MemoryStream stream = new System.IO.MemoryStream();
            formatter.Serialize(stream, raised);
            stream.Position = 0;
            IsolatedScriptException copy = (IsolatedScriptException)formatter.Deserialize(stream);
            Assert.AreEqual(raised.ExceptionTypeName, copy.ExceptionTypeName);
            Assert.AreEqual(raised.Message, copy.Message);
#endif
        }

        private sealed class NoLogger :Skrypton.RuntimeSupport.Implementations.IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        [TestMethod]
        public void DomainsAreSeparated()
        {
            using IsolatedScriptDomain first = CreateDomain();
            using IsolatedScriptDomain second = CreateDomain();
            using IEagerScriptEngine a = first.CreateEngine(CultureInfo.InvariantCulture, Options);
            using IEagerScriptEngine b = second.CreateEngine(CultureInfo.InvariantCulture, Options);
            foreach (IEagerScriptEngine engine in new[] { a, b })
            {
                engine.SetCode("Function F()\r\n    F = 1\r\nEnd Function\r\n");
                engine.CompileCode();
            }
            first.Unload();
            Assert.ThrowsExactly<ObjectDisposedException>(() => a.CallProcedure("F"));
            Assert.AreEqual(1, Convert.ToInt32(b.CallProcedure("F"), CultureInfo.InvariantCulture), "the other domain is not affected");
        }
#if !NETFRAMEWORK

        private static bool LoadContextExists(string name) => System.Runtime.Loader.AssemblyLoadContext.All.Any(context => context.Name == name);
#endif
    }
}
