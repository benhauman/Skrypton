#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/457 - the ScriptDomainScenario of a ScriptEngineConfiguration: an EagerScriptEngine of DomainPerVersion
    /// or SharedDomain compiles and runs through the IHostScriptDomainHostService of its runtime host (the domains of Skrypton.Windows are tested there)
    /// </summary>
    [TestClass]
    public sealed class Issue457ScriptDomainScenarioTests : TestBase
    {
        private static ScriptEngineConfiguration Configuration(ScriptDomainScenario scenario, int maximumVersionsPerDomain = ScriptEngineConfiguration.DefaultMaximumVersionsPerDomain) =>
            new ScriptEngineConfiguration(false, null, false, ["x"], ["CS0168"], treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript, domainScenario: scenario, maximumVersionsPerDomain: maximumVersionsPerDomain);

        [TestMethod]
        public void TheScenarioIsPartOfTheConfiguration()
        {
            ScriptEngineConfiguration primary = new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript);
            Assert.AreEqual(ScriptDomainScenario.PrimaryDomain, primary.DomainScenario, "the default");
            Assert.AreEqual(ScriptEngineConfiguration.DefaultMaximumVersionsPerDomain, primary.MaximumVersionsPerDomain);
            Assert.AreEqual(7, Configuration(ScriptDomainScenario.SharedDomain, 7).MaximumVersionsPerDomain);
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => Configuration(ScriptDomainScenario.Unknown));
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => Configuration((ScriptDomainScenario)99));
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => Configuration(ScriptDomainScenario.SharedDomain, 0));
            Assert.ThrowsExactly<ArgumentException>(() => new ScriptEngineConfiguration(false, null, false, [], [], domainScenario: ScriptDomainScenario.SharedDomain), "a ScriptControl runs in the primary domain");
        }

        [TestMethod]
        public void AScriptDomainNeedsAHostThatProvidesThem()
        {
            ArgumentException error = Assert.ThrowsExactly<ArgumentException>(() => new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, Configuration(ScriptDomainScenario.DomainPerVersion)));
            StringAssert.Contains(error.Message, nameof(IHostScriptDomainHostService));
        }

        /// <summary>
        /// A domain service of the test: the "domain" is the primary domain - it starts the engines with ScriptDomainEntry, as a service does in its
        /// domain, describes a runtime host by its number, writes a failure as the exception itself, counts the open channels (closed by "Close", the
        /// channels in the replies too)
        /// </summary>
        private sealed class InProcessDomains : IHostScriptDomainHostService
        {
            private readonly List<IRuntimeHost> _hosts = new List<IRuntimeHost>();

            public List<string> Keys { get; } = new List<string>();

            public int OpenChannels { get; private set; }

            public Func<string, object?[], object?[]> OpenChannel(string versionKey, ScriptEngineConfiguration configuration, object?[] engineStart, IRuntimeHost runtimeHost)
            {
                Assert.AreEqual(ScriptDomainScenario.SharedDomain, configuration.DomainScenario);
                Keys.Add(versionKey);
                return Track(ScriptDomainEntry.CreateEngineChannel(engineStart, DescribeRuntimeHost(runtimeHost), description => _hosts[(int)description[0]!], (_, exception) => exception));
            }

            public object?[] DescribeRuntimeHost(IRuntimeHost runtimeHost)
            {
                _hosts.Add(runtimeHost);
                return new object?[] { _hosts.Count - 1 };
            }

            public IDisposable EnterRun() => new NoRun(); // nothing to keep in the primary domain

            public Exception ReadFailure(object failure) => (Exception)failure;

            private sealed class NoRun : IDisposable
            {
                public void Dispose()
                {
                }
            }

            private Func<string, object?[], object?[]> Track(Func<string, object?[], object?[]> channel)
            {
                OpenChannels++;
                return (operation, arguments) =>
                {
                    object?[] reply = channel(operation, arguments);
                    if (operation == "Close")
                        OpenChannels--;
                    else if (reply[1] is Func<string, object?[], object?[]> result)
                        reply[1] = Track(result);
                    else if (reply[1] is object?[] values)
                    {
                        for (int index = 0; index < values.Length; index++)
                        {
                            if (values[index] is Func<string, object?[], object?[]> inResult)
                                values[index] = Track(inResult);
                        }
                    }
                    return reply;
                };
            }
        }

        public sealed class Counter
        {
            public int Count { get; set; }
        }

        /// <summary>
        /// The engine gives the engine of the domain its declarations, code, VerificationMode and ExecutionTimeLimit at CompileCode and passes every
        /// later call to it through the channel: the errors of a failed compilation, the procedures, the runs, Dispose (Close); the handle creates
        /// EagerScriptEngines with new engines of the version in the domain
        /// </summary>
        [TestMethod]
        public void TheEnginePassesItsWorkToTheEngineOfTheDomain()
        {
            InProcessDomains domains = new InProcessDomains();
            IRuntimeHost host = CreateRuntimeHost(CreateTestHostServices(s => s.RegisterHostService<IHostScriptDomainHostService>(() => domains)));
            ScriptEngineConfiguration configuration = Configuration(ScriptDomainScenario.SharedDomain);

            using (IEagerScriptEngine failing = new EagerScriptEngine(host, RuntimeLogger, TestCulture, configuration))
            {
                failing.VerificationMode = ScriptVerificationMode.CollectAllIssues;
                failing.SetCode("Sub S\r\n    Dim a\r\nEnd Sub\r\nx = 1 : 42\r\n' " + Guid.NewGuid().ToString("N"));
                ScriptEngineException error = Assert.ThrowsExactly<ScriptEngineException>(() => failing.CompileCode());
                StringAssert.StartsWith(error.OriginalTypeName, "Skrypton.");
                Assert.AreEqual(4, failing.Error.Line, "the error of the engine of the domain");
                CollectionAssert.AreEqual(new[] { "2:SKY201", "4:1024" }, failing.Errors.Select(e => e.Line + ":" + e.Code).ToArray(), "CollectAllIssues reached the engine of the domain");
                Assert.ThrowsExactly<InvalidOperationException>(() => failing.RunGlobalCode(), "still in phase 2");
            }
            Assert.AreEqual(0, domains.OpenChannels, "Dispose closed the channel");

            IEagerScriptEngine engine = new EagerScriptEngine(host, RuntimeLogger, TestCulture, configuration);
            engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(300);
            engine.DeclareObject("counter", typeof(Counter));
            engine.SetCode("counter.Count = counter.Count + 1\r\nFunction Twice(ByRef x)\r\n    x = x * 2\r\n    Twice = x\r\nEnd Function\r\nSub Forever()\r\n    Do\r\n    Loop\r\nEnd Sub\r\n' " + Guid.NewGuid().ToString("N"));
            CompiledCodeHandle handle = engine.CompileCode();
            Assert.HasCount(2, domains.Keys, "a key for each CompileCode");
            Assert.AreEqual(64, domains.Keys[1].Length);
            Assert.AreEqual(2, domains.OpenChannels, "the engine and its version");
            Assert.IsTrue(engine.ContainsProcedure("twice"));
            Assert.AreEqual(2, engine.Procedures.Count);
            Assert.AreEqual(2, handle.Procedures.Count);
            Counter counter = new Counter();
            engine.BindObject("counter", counter);
            object?[] args = { 4 };
            Assert.AreEqual(8, Convert.ToInt32(engine.CallProcedure("Twice", args), CultureInfo.InvariantCulture));
            Assert.AreEqual(8, Convert.ToInt32(args[0], CultureInfo.InvariantCulture), "ByRef");
            Assert.AreEqual(1, counter.Count, "the global code ran in the engine of the domain");
            Exception aborted = Assert.Throws<Exception>(() => engine.CallProcedure("Forever"));
            Assert.IsTrue(Skrypton.RuntimeSupport.ScriptAbortedException.Find(aborted)!.TimedOut, "the time limit was given before CompileCode");
            Assert.AreEqual(unchecked((int)0x80004005), engine.Error.Number);

            using (IEagerScriptEngine second = handle.CreateEngine(host, RuntimeLogger))
            {
                Assert.IsInstanceOfType<EagerScriptEngine>(second, "the same engine in every scenario");
                Assert.AreEqual(3, domains.OpenChannels);
                second.BindObject("counter", counter);
                Assert.AreEqual(6, Convert.ToInt32(second.CallProcedure("Twice", 3), CultureInfo.InvariantCulture));
                Assert.AreEqual(2, counter.Count, "the global code of the second engine ran in its engine of the domain");
                second.ExecutionTimeLimit = TimeSpan.FromMilliseconds(200);
                Exception secondAborted = Assert.Throws<Exception>(() => second.CallProcedure("Forever"));
                Assert.IsTrue(Skrypton.RuntimeSupport.ScriptAbortedException.Find(secondAborted)!.TimedOut, "the time limit was given after the engine was created");
            }
            Assert.AreEqual(2, domains.OpenChannels, "the second engine closed its channel");

            engine.Dispose();
            Assert.ThrowsExactly<ObjectDisposedException>(() => engine.CallProcedure("Twice", 1));
            handle.Dispose();
            Assert.AreEqual(0, domains.OpenChannels, "the engine and the version closed their channels");
            Assert.ThrowsExactly<ObjectDisposedException>(() => handle.CreateEngine(host, RuntimeLogger));
        }
    }
}
