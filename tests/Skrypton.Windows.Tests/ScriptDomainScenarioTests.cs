#nullable enable
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Threading;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// Issue #457 (and #419): one EagerScriptEngine for every ScriptDomainScenario - the configuration says where the versions are translated, compiled
    /// and run (PrimaryDomain: in the domain of the host; DomainPerVersion: a domain per version, the old one is unloaded when its engines and handles
    /// are gone; SharedDomain: a domain for MaximumVersionsPerDomain versions, then a new one), the code of the host is the same. The
    /// WindowsRuntimeHostSetup builds the runtime host of each engine in its domain (unregistered services, a configurator with simulated components).
    /// </summary>
    [TestClass]
    public sealed class ScriptDomainScenarioTests
    {
        /// <summary>
        /// A host object - a MarshalByRefObject, so that on the .NET Framework the script calls it in the domain of the host
        /// </summary>
        public sealed class Recorder : MarshalByRefObject
        {
            private readonly List<object?> _values = new List<object?>();

            public void Report(object? value) => _values.Add(value);

            public object?[] GetValues() => _values.ToArray();

            public string Text { get; set; } = "";

            public void Double(ref int value) => value *= 2;

            public void Fail(string message) => throw new InvalidOperationException(message);

            public Items Items { get; } = new Items();
        }

        /// <summary>
        /// A collection of the host for For Each - its enumerator is a MarshalByRefObject too
        /// </summary>
        public sealed class Items : MarshalByRefObject, IEnumerable
        {
            public IEnumerator GetEnumerator() => new ItemsEnumerator();
        }

        public sealed class ItemsEnumerator : MarshalByRefObject, IEnumerator
        {
            private int _index;

            public object Current => "item" + _index.ToString(CultureInfo.InvariantCulture);

            public bool MoveNext() => ++_index <= 3;

            public void Reset() => _index = 0;
        }

        /// <summary>
        /// The configurator of the hosts of the tests: a simulated component for CreateObject("Skrypton.Test.Component") (an IReflect object that
        /// tells the domain it runs in) and, with an Action&lt;string&gt; as the state, a MsgBox that records its prompts instead of showing them
        /// </summary>
        public sealed class TestConfigurator : IWindowsRuntimeHostConfigurator
        {
            public void Configure(WindowsRuntimeHost host, object? state)
            {
                host.Register<IHostObjectFactoryHostService>(new Components());
                if (state is Action<string> sink)
                    host.Register<IHostMessageBoxHostService>(new RecordingMessageBox(sink));
            }
        }

        private sealed class Components : IHostObjectFactoryHostService
        {
            public Func<IRuntimeHost, object>? TryGetObjectFactoryRegistration(string progId) =>
                progId.Equals("Skrypton.Test.Component", StringComparison.OrdinalIgnoreCase) ? (_ => new SimulatedComponent()) : null;
        }

        private sealed class RecordingMessageBox : IHostMessageBoxHostService
        {
            private readonly Action<string> _sink;

            public RecordingMessageBox(Action<string> sink)
            {
                _sink = sink;
            }

            public MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string v2)
            {
                _sink(prompt);
                return MessageBoxResult.vbOK;
            }

            public MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string title, int secondsToWait) => ShowMessageBox(prompt, buttons, title);
        }

        /// <summary>
        /// A managed component of a factory (CreateObject): IReflect over its own public members
        /// </summary>
        public sealed class SimulatedComponent : MarshalByRefObject, IReflect
        {
            public string Domain =>
#if NETFRAMEWORK
                AppDomain.CurrentDomain.FriendlyName;
#else
                System.Runtime.Loader.AssemblyLoadContext.GetLoadContext(typeof(SimulatedComponent).Assembly)?.Name ?? "";
#endif

            public string Echo(string text) => "echo " + text;

            public Type UnderlyingSystemType => typeof(SimulatedComponent);

            public FieldInfo? GetField(string name, BindingFlags bindingAttr) => typeof(SimulatedComponent).GetField(name, bindingAttr);

            public FieldInfo[] GetFields(BindingFlags bindingAttr) => typeof(SimulatedComponent).GetFields(bindingAttr);

            public MemberInfo[] GetMember(string name, BindingFlags bindingAttr) => typeof(SimulatedComponent).GetMember(name, bindingAttr);

            public MemberInfo[] GetMembers(BindingFlags bindingAttr) => typeof(SimulatedComponent).GetMembers(bindingAttr);

            public MethodInfo? GetMethod(string name, BindingFlags bindingAttr) => typeof(SimulatedComponent).GetMethod(name, bindingAttr);

            public MethodInfo? GetMethod(string name, BindingFlags bindingAttr, Binder? binder, Type[] types, ParameterModifier[]? modifiers) => typeof(SimulatedComponent).GetMethod(name, bindingAttr, binder, types, modifiers);

            public MethodInfo[] GetMethods(BindingFlags bindingAttr) => typeof(SimulatedComponent).GetMethods(bindingAttr);

            public PropertyInfo[] GetProperties(BindingFlags bindingAttr) => typeof(SimulatedComponent).GetProperties(bindingAttr);

            public PropertyInfo? GetProperty(string name, BindingFlags bindingAttr) => typeof(SimulatedComponent).GetProperty(name, bindingAttr);

            public PropertyInfo? GetProperty(string name, BindingFlags bindingAttr, Binder? binder, Type? returnType, Type[] types, ParameterModifier[]? modifiers) => typeof(SimulatedComponent).GetProperty(name, bindingAttr, binder, returnType, types, modifiers);

            public object? InvokeMember(string name, BindingFlags invokeAttr, Binder? binder, object? target, object?[]? args, ParameterModifier[]? modifiers, CultureInfo? culture, string[]? namedParameters) =>
                typeof(SimulatedComponent).InvokeMember(name, invokeAttr, binder, target, args, modifiers, culture, namedParameters);
        }

        /// <summary>
        /// Collects the prompts of the recording MsgBox in the domain of the host
        /// </summary>
        public sealed class MessageSink : MarshalByRefObject
        {
            private readonly List<string> _prompts = new List<string>();

            public void Add(string prompt) => _prompts.Add(prompt);

            public string[] GetPrompts() => _prompts.ToArray();
        }

        private sealed class NoLogger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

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
            "End Sub\r\n" +
            "Function Where()\r\n" +
            "    Where = CreateObject(\"Skrypton.Test.Component\").Domain\r\n" +
            "End Function\r\n" +
            "Function Component()\r\n" +
            "    Set Component = CreateObject(\"Skrypton.Test.Component\")\r\n" +
            "End Function\r\n";

        /// <summary>
        /// A host of the tests: each test its own domain name, so that it has its own script domains (the tests run in parallel)
        /// </summary>
        private static WindowsRuntimeHost Host(string domainName, object? state = null, params Type[] unregistered)
        {
            WindowsRuntimeHostSetup setup = WindowsRuntimeHostSetup.CreateDefault();
            setup.DomainName = domainName;
            setup.ConfiguratorType = typeof(TestConfigurator);
            setup.ConfiguratorState = state;
            foreach (Type service in unregistered)
                setup.UnregisteredHostServices.Add(service);
            return WindowsRuntimeHost.Create(setup);
        }

        private static string NewDomainName() => "Skrypton test " + Guid.NewGuid().ToString("N");

        private static IEagerScriptEngine Engine(ScriptDomainScenario scenario, WindowsRuntimeHost host, int maximumVersionsPerDomain = ScriptEngineConfiguration.DefaultMaximumVersionsPerDomain) =>
            new EagerScriptEngine(host, new NoLogger(), CultureInfo.InvariantCulture, new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript, domainScenario: scenario, maximumVersionsPerDomain: maximumVersionsPerDomain));

        private static string Where(IEagerScriptEngine engine) => (string)engine.CallProcedure("Where")!;

        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void TheSameCodeRunsInEveryScenario(ScriptDomainScenario scenario)
        {
            string domainName = NewDomainName();
            WindowsRuntimeHost host = Host(domainName);
            using IEagerScriptEngine engine = Engine(scenario, host);
            engine.DeclareObject("recorder", typeof(Recorder));
            engine.SetCode(Script);
            using CompiledCodeHandle handle = engine.CompileCode();
            Assert.IsTrue(engine.ContainsProcedure("inc"));
            CollectionAssert.AreEqual(new[] { "Inc", "Twice", "Where", "Component" }, engine.Procedures.Select(p => p.Name).ToArray());
            Assert.IsTrue(engine.Procedures["Inc"].HasReturnValue);
            Assert.AreEqual(1, engine.Procedures[2].NumArgs);
            Assert.AreEqual(64, handle.Key.Length);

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

            string where = Where(engine);
            if (scenario == ScriptDomainScenario.PrimaryDomain)
                Assert.IsFalse(where.StartsWith(domainName, StringComparison.Ordinal), where);
            else
                StringAssert.StartsWith(where, domainName + " ", "the engine runs in a script domain");

            // the handle creates further engines of the version - in its domain, each with the runtime host of the host that it gets
            using IEagerScriptEngine second = handle.CreateEngine(Host(domainName), new NoLogger());
            Assert.IsInstanceOfType<EagerScriptEngine>(second, "the same engine in every scenario");
            Recorder secondRecorder = new Recorder();
            second.BindObject("recorder", secondRecorder);
            Assert.AreEqual(101, Convert.ToInt32(second.CallProcedure("Inc"), CultureInfo.InvariantCulture), "the global code ran first");
            CollectionAssert.AreEqual(new[] { "global" }, secondRecorder.GetValues().Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)).ToArray());
            Assert.AreEqual(where, Where(second));
        }

        private const string HostObjectsScript =
            "Function Run()\r\n" +
            "    Dim n, item, c\r\n" +
            "    recorder.Text = \"abc\"\r\n" +
            "    recorder.Report recorder.Text\r\n" +
            "    n = 21\r\n" +
            "    recorder.Double n\r\n" +
            "    recorder.Report n\r\n" +
            "    For Each item In recorder.Items\r\n" +
            "        recorder.Report item\r\n" +
            "    Next\r\n" +
            "    Set c = CreateObject(\"Skrypton.Test.Component\")\r\n" +
            "    recorder.Report c.Echo(\"x\")\r\n" +
            "    On Error Resume Next\r\n" +
            "    recorder.Fail \"broken\"\r\n" +
            "    recorder.Report Err.Number & \" \" & Err.Description\r\n" +
            "    On Error GoTo 0\r\n" +
            "End Function\r\n";

        /// <summary>
        /// Host objects (MarshalByRefObject) behave in a script domain as in the primary domain: late-bound properties and methods, a ByRef argument of
        /// a host method, For Each over an IEnumerator of the host, an IReflect component of a factory, an exception of a host method in Err
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void HostObjectsBehaveAsInThePrimaryDomain(ScriptDomainScenario scenario)
        {
            string[] expected = RunHostObjects(ScriptDomainScenario.PrimaryDomain);
            CollectionAssert.AreEqual(new[] { "abc", "item1", "item2", "item3", "echo x" }, expected.Where(v => (v == "abc") || v.StartsWith("item", StringComparison.Ordinal) || v.StartsWith("echo", StringComparison.Ordinal)).ToArray(), string.Join(" | ", expected));
            StringAssert.Contains(expected.Last(), "broken", "the exception of the host method is in Err");
            CollectionAssert.AreEqual(expected, RunHostObjects(scenario), string.Join(" | ", expected));
        }

        private static string[] RunHostObjects(ScriptDomainScenario scenario)
        {
            using IEagerScriptEngine engine = Engine(scenario, Host(NewDomainName()));
            engine.DeclareObject("recorder", typeof(Recorder));
            engine.SetCode(HostObjectsScript);
            using CompiledCodeHandle handle = engine.CompileCode();
            Recorder recorder = new Recorder();
            engine.BindObject("recorder", recorder);
            engine.CallProcedure("Run");
            return recorder.GetValues().Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)!).ToArray();
        }

        /// <summary>
        /// The WindowsRuntimeHostSetup builds the host of the engine in its domain: a simulated MsgBox records the prompts (its state: a delegate of the
        /// host), an unregistered MsgBox raises the error of a missing host service - as in the primary domain
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void TheHostSetupBuildsTheHostOfTheEngineInItsDomain(ScriptDomainScenario scenario)
        {
            const string code = "Sub Hello()\r\n    MsgBox \"hello\"\r\n    MsgBox CreateObject(\"Skrypton.Test.Component\").Echo(\"simulated\")\r\nEnd Sub\r\n";
            MessageSink sink = new MessageSink();
            using (IEagerScriptEngine engine = Engine(scenario, Host(NewDomainName(), (Action<string>)sink.Add)))
            {
                engine.SetCode(code);
                engine.CompileCode().Dispose();
                engine.CallProcedure("Hello");
            }
            CollectionAssert.AreEqual(new[] { "hello", "echo simulated" }, sink.GetPrompts(), "the simulated MsgBox of the configurator recorded the prompts");

            using IEagerScriptEngine withoutMessageBox = Engine(scenario, Host(NewDomainName(), null, typeof(IHostMessageBoxHostService)));
            withoutMessageBox.SetCode(code);
            withoutMessageBox.CompileCode().Dispose();
            Exception error = Assert.Throws<Exception>(() => withoutMessageBox.CallProcedure("Hello"));
            StringAssert.Contains(error.Message, nameof(IHostMessageBoxHostService), "the host of the engine has no MsgBox");
            Assert.AreEqual(2, withoutMessageBox.Error.Line);
        }

        /// <summary>
        /// An exceeded time limit and a cancellation of the host are a ScriptAbortedException in the domain of the host too - TimedOut tells which
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void AnAbortedRunIsAScriptAbortedException(ScriptDomainScenario scenario)
        {
            using IEagerScriptEngine engine = Engine(scenario, Host(NewDomainName()));
            engine.SetCode("Sub Forever()\r\n    Do\r\n    Loop\r\nEnd Sub\r\nFunction Divide(a)\r\n    Divide = a / 0\r\nEnd Function\r\nFunction One()\r\n    One = 1\r\nEnd Function\r\n");
            engine.CompileCode().Dispose();
            Assert.Throws<Exception>(() => engine.CallProcedure("Divide", 1));
            Assert.AreEqual(11, engine.Error.Number);
            Assert.AreEqual(6, engine.Error.Line);

            engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(200);
            Assert.AreEqual(TimeSpan.FromMilliseconds(200), engine.ExecutionTimeLimit);
            Exception timedOut = Assert.Throws<Exception>(() => engine.CallProcedure("Forever"));
            Assert.IsTrue(ScriptAbortedException.Find(timedOut)!.TimedOut, timedOut.ToString());
            Assert.AreEqual(unchecked((int)0x80004005), engine.Error.Number, "aborted by the time limit");

            engine.ExecutionTimeLimit = Timeout.InfiniteTimeSpan;
            using (CancellationTokenSource cancellation = new CancellationTokenSource(TimeSpan.FromMilliseconds(200)))
            {
                Exception cancelled = Assert.Throws<Exception>(() => engine.CallProcedure("Forever", cancellation.Token));
                Assert.IsFalse(ScriptAbortedException.Find(cancelled)!.TimedOut, cancelled.ToString());
            }
            Assert.AreEqual("ScriptControl", engine.Error.Source, "aborted, not a VBScript error");
            Assert.AreEqual(1, Convert.ToInt32(engine.CallProcedure("One"), CultureInfo.InvariantCulture), "the engine is usable after an aborted call");
        }

        /// <summary>
        /// The errors of the script come from the domain with their positions, Severity, Code, Length, Stage and fixes
        /// </summary>
        [TestMethod]
        public void TheErrorsOfTheScriptComeFromTheDomain()
        {
            string domainName = NewDomainName();
            using IEagerScriptEngine engine = Engine(ScriptDomainScenario.SharedDomain, Host(domainName));
            engine.VerificationMode = ScriptVerificationMode.CollectAllIssues;
            engine.SetCode("Dim A\r\nDim A\r\nDim x\r\nx = 1 : 42\r\n");
            IsolatedScriptException exception = Assert.ThrowsExactly<IsolatedScriptException>(() => engine.CompileCode());
            StringAssert.StartsWith(exception.ExceptionTypeName, "Skrypton.");
            CollectionAssert.AreEqual(new[] { "2:1041", "4:1024" }, engine.Errors.Select(e => e.Line + ":" + e.Number).ToArray(), string.Join(" | ", engine.Errors.Select(e => e.Line + ":" + e.Number + " " + e.Description)));
            Assert.AreEqual(4, engine.Error.Line, "Error is the error found first (the parser meets the statement 42 before the translation)");
            Assert.AreEqual("Microsoft VBScript compilation error", engine.Error.Source);
            Error redefined = engine.Errors.First();
            Assert.AreEqual("1041", redefined.Code);
            Assert.AreEqual(ScriptDiagnosticSeverity.Error, redefined.Severity);
            Assert.AreEqual(1, redefined.Length);
            Assert.AreEqual(ScriptDiagnosticStage.Translate, redefined.Stage);
            Assert.ThrowsExactly<InvalidOperationException>(() => engine.RunGlobalCode(), "the phases of the engine");

            using IEagerScriptEngine split = Engine(ScriptDomainScenario.SharedDomain, Host(domainName));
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

        /// <summary>
        /// DomainPerVersion: a new version gets a new domain; the engines of the old version keep running in theirs, which is unloaded once they are
        /// disposed and the handle released; the same version again goes to its domain (reused there)
        /// </summary>
        [TestMethod]
        public void DomainPerVersionRenewsTheDomainForANewVersion()
        {
            string domainName = NewDomainName();
            string first = RunVersionsAndRelease(domainName, ScriptDomainScenario.DomainPerVersion, 1, out string second, out object? component);
            Assert.AreNotEqual(first, second, "a new version, a new domain");
            AssertUnloaded(first, component);
        }

        /// <summary>
        /// SharedDomain: the versions share a domain until it has MaximumVersionsPerDomain - the next version gets a new domain, the full one is unloaded
        /// once its engines and handles are gone
        /// </summary>
        [TestMethod]
        public void SharedDomainIsRenewedWhenItIsFull()
        {
            string domainName = NewDomainName();
            string first = RunVersionsAndRelease(domainName, ScriptDomainScenario.SharedDomain, 2, out string third, out object? component);
            Assert.AreNotEqual(first, third, "the third version, a new domain");
            AssertUnloaded(first, component);
        }

        /// <summary>
        /// Versions 1 and 2 (DomainPerVersion: 1 in its domain, 2 in the next one; SharedDomain with 2: both in the first domain) and 3, the engines and
        /// handles of 1 and 2 are released - the name of the domain of version 1 and of version 3; on the .NET Framework a component of the domain of
        /// version 1 (a proxy of the host), which can not be used once its domain is unloaded
        /// </summary>
        [MethodImpl(MethodImplOptions.NoInlining)] // so that nothing of the domains stays on the stack of the test
        private static string RunVersionsAndRelease(string domainName, ScriptDomainScenario scenario, int maximumVersionsPerDomain, out string last, out object? component)
        {
            string Version(int number, out IEagerScriptEngine engine, out CompiledCodeHandle handle)
            {
                engine = Engine(scenario, Host(domainName), maximumVersionsPerDomain);
                engine.SetCode(Script.Replace("recorder.Report \"global\"\r\n", "").Replace("Twice(ByRef x)\r\n    x = x * 2\r\n    recorder.Report x\r\n", "Twice(ByRef x)\r\n    x = x * " + number.ToString(CultureInfo.InvariantCulture) + "\r\n"));
                handle = engine.CompileCode();
                return Where(engine);
            }

            string first = Version(1, out IEagerScriptEngine engine1, out CompiledCodeHandle handle1);
            string again = Version(1, out IEagerScriptEngine engine1Again, out CompiledCodeHandle handle1Again);
            Assert.AreEqual(first, again, "the same version goes to its domain");
            Assert.IsTrue(handle1Again.Reused, "the version is reused in its domain");
            string second = Version(2, out IEagerScriptEngine engine2, out CompiledCodeHandle handle2);
            Assert.AreEqual(scenario == ScriptDomainScenario.SharedDomain, first == second, first + " / " + second);
            last = Version(3, out IEagerScriptEngine engine3, out CompiledCodeHandle handle3);
            Assert.AreEqual(101, Convert.ToInt32(engine1.CallProcedure("Inc"), CultureInfo.InvariantCulture), "the engines of the old version still run in its domain");
#if NETFRAMEWORK
            component = engine1.CallProcedure("Component");
            Assert.AreEqual(first, ((SimulatedComponent)component!).Domain);
#else
            component = null; // a reference would keep the load context
#endif
            foreach (IDisposable disposable in new IDisposable[] { engine1, handle1, engine1Again, handle1Again, engine2, handle2 })
                disposable.Dispose();
            engine3.Dispose();
            handle3.Dispose();
            return first;
        }

        private static void AssertUnloaded(string domain, object? component)
        {
#if NETFRAMEWORK
            Assert.ThrowsExactly<AppDomainUnloadedException>(() => ((SimulatedComponent)component!).Domain, "the AppDomain " + domain + " is unloaded");
#else
            Assert.IsNull(component);
            for (int i = 0; (i < 50) && System.Runtime.Loader.AssemblyLoadContext.All.Any(c => c.Name == domain); i++)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                Thread.Sleep(10);
            }
            Assert.IsFalse(System.Runtime.Loader.AssemblyLoadContext.All.Any(c => c.Name == domain), "the load context of the unloaded domain (with its copy of Skrypton) is collected");
#endif
        }

        /// <summary>
        /// DomainPerVersion: unloading the domain of a version frees its assembly - the assemblies of the host do not grow with the versions (in the
        /// primary domain of the .NET Framework every version stays loaded)
        /// </summary>
        [TestMethod]
#if NETFRAMEWORK
        [DoNotParallelize] // the assemblies of the AppDomain of the host: no other test loads any meanwhile
#endif
        public void TheAssembliesOfTheHostDoNotGrowPerVersion()
        {
            string domainName = NewDomainName();
            CompileRunAndRelease(domainName, 0); // the assemblies that the first domain loads into the host (remoting, the load context)
            int before = LoadedAssemblies(domainName, 0);
            const int versions = 3;
            for (int version = 1; version <= versions; version++)
                CompileRunAndRelease(domainName, version);
            int after = LoadedAssemblies(domainName, before);
            Assert.IsLessThan(versions, after - before, $"{before} assemblies before, {after} after {versions} versions");
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void CompileRunAndRelease(string domainName, int version)
        {
            using IEagerScriptEngine engine = Engine(ScriptDomainScenario.DomainPerVersion, Host(domainName));
            engine.SetCode("Function F()\r\n    F = " + version.ToString(CultureInfo.InvariantCulture) + "\r\nEnd Function\r\n");
            using CompiledCodeHandle handle = engine.CompileCode();
            Assert.AreEqual(version, Convert.ToInt32(engine.CallProcedure("F"), CultureInfo.InvariantCulture));
        }

        /// <summary>
        /// The assemblies of the host that the versions can add: on the .NET Framework the assemblies of the AppDomain of the host (those of a script
        /// domain are not among them), on .NET the assemblies of the load contexts of the script domains of the test (collected once unloaded - waited
        /// for up to the expected count)
        /// </summary>
        private static int LoadedAssemblies(string domainName, int expected)
        {
#if NETFRAMEWORK
            _ = domainName;
            _ = expected;
            return AppDomain.CurrentDomain.GetAssemblies().Length;
#else
            int count = 0;
            for (int i = 0; i < 100; i++)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                count = System.Runtime.Loader.AssemblyLoadContext.All.Where(c => c.Name?.StartsWith(domainName, StringComparison.Ordinal) == true).Sum(c => c.Assemblies.Count());
                if (count <= expected)
                    break;
                Thread.Sleep(10);
            }
            return count;
#endif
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
            using IEagerScriptEngine engine = Engine(ScriptDomainScenario.DomainPerVersion, Host(NewDomainName()));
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
    }
}
