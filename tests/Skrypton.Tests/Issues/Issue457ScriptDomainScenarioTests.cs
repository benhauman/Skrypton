#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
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
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => Configuration(ScriptDomainScenario.Unknown));
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => Configuration((ScriptDomainScenario)99));
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => Configuration(ScriptDomainScenario.SharedDomain, 0));
            Assert.ThrowsExactly<ArgumentException>(() => new ScriptEngineConfiguration(false, null, false, [], [], domainScenario: ScriptDomainScenario.SharedDomain), "a ScriptControl runs in the primary domain");

            // the values that reach a script domain
            ScriptEngineConfiguration shared = Configuration(ScriptDomainScenario.SharedDomain, 7);
            ScriptEngineConfiguration copy = ScriptEngineConfiguration.FromValues(shared.ToValues());
            Assert.AreEqual(ScriptDomainScenario.SharedDomain, copy.DomainScenario);
            Assert.AreEqual(7, copy.MaximumVersionsPerDomain);
            Assert.AreEqual(ScriptEngineMode.EagerScript, copy.Mode);
            Assert.IsFalse(copy.TreatWarningsAsErrors);
            Assert.IsFalse(copy.UndeclaredVariablesAreErrors);
            CollectionAssert.AreEqual(shared.ToValues().Take(8).Select(v => v is string[] a ? string.Join(",", a) : v).ToArray(), copy.ToValues().Take(8).Select(v => v is string[] a ? string.Join(",", a) : v).ToArray());
            Assert.AreEqual(ScriptDomainScenario.PrimaryDomain, ScriptEngineConfiguration.FromValues(shared.ToValues(), ScriptDomainScenario.PrimaryDomain).DomainScenario, "the engine inside a domain runs in its primary domain");
            Assert.ThrowsExactly<ArgumentException>(() => ScriptEngineConfiguration.FromValues([1, 2]));
        }

        [TestMethod]
        public void AScriptDomainNeedsAHostThatProvidesThem()
        {
            ArgumentException error = Assert.ThrowsExactly<ArgumentException>(() => new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, Configuration(ScriptDomainScenario.DomainPerVersion)));
            StringAssert.Contains(error.Message, nameof(IHostScriptDomainHostService));
        }

        /// <summary>
        /// A domain service of the test: the engines run in the primary domain - it records what it was given
        /// </summary>
        private sealed class InProcessDomains : IHostScriptDomainHostService
        {
            private readonly Issue457ScriptDomainScenarioTests _test;

            public InProcessDomains(Issue457ScriptDomainScenarioTests test)
            {
                _test = test;
            }

            public List<string> Keys { get; } = new List<string>();

            public List<IEagerScriptEngine> Engines { get; } = new List<IEagerScriptEngine>();

            public IEagerScriptEngine CreateEngine(string versionKey, CultureInfo culture, ScriptEngineConfiguration configuration, IRuntimeHost runtimeHost)
            {
                Assert.AreEqual(ScriptDomainScenario.SharedDomain, configuration.DomainScenario);
                Keys.Add(versionKey);
                IEagerScriptEngine engine = new EagerScriptEngine(runtimeHost, _test.RuntimeLogger, culture, ScriptEngineConfiguration.FromValues(configuration.ToValues(), ScriptDomainScenario.PrimaryDomain));
                Engines.Add(engine);
                return engine;
            }
        }

        public sealed class Counter
        {
            public int Count { get; set; }
        }

        /// <summary>
        /// The engine gives the engine of the domain its declarations, code, VerificationMode and ExecutionTimeLimit at CompileCode and passes every
        /// later call to it: the errors of a failed compilation, the procedures, the runs, Dispose
        /// </summary>
        [TestMethod]
        public void TheEnginePassesItsWorkToTheEngineOfTheDomain()
        {
            InProcessDomains domains = new InProcessDomains(this);
            IRuntimeHost host = CreateRuntimeHost(CreateTestHostServices(s => s.RegisterHostService<IHostScriptDomainHostService>(() => domains)));
            ScriptEngineConfiguration configuration = Configuration(ScriptDomainScenario.SharedDomain);

            using (IEagerScriptEngine failing = new EagerScriptEngine(host, RuntimeLogger, TestCulture, configuration))
            {
                failing.VerificationMode = ScriptVerificationMode.CollectAllIssues;
                failing.SetCode("Sub S\r\n    Dim a\r\nEnd Sub\r\nx = 1 : 42\r\n' " + Guid.NewGuid().ToString("N"));
                Assert.Throws<Exception>(() => failing.CompileCode());
                Assert.AreEqual(4, failing.Error.Line, "the error of the engine of the domain");
                CollectionAssert.AreEqual(new[] { "2:SKY201", "4:1024" }, failing.Errors.Select(e => e.Line + ":" + e.Code).ToArray(), "CollectAllIssues reached the engine of the domain");
                Assert.ThrowsExactly<InvalidOperationException>(() => failing.RunGlobalCode(), "still in phase 2");
            }

            using IEagerScriptEngine engine = new EagerScriptEngine(host, RuntimeLogger, TestCulture, configuration);
            engine.ExecutionTimeLimit = TimeSpan.FromMilliseconds(300);
            engine.DeclareObject("counter", typeof(Counter));
            engine.SetCode("counter.Count = counter.Count + 1\r\nFunction Twice(ByRef x)\r\n    x = x * 2\r\n    Twice = x\r\nEnd Function\r\nSub Forever()\r\n    Do\r\n    Loop\r\nEnd Sub\r\n' " + Guid.NewGuid().ToString("N"));
            using CompiledCodeHandle handle = engine.CompileCode();
            Assert.HasCount(2, domains.Keys, "a key for each CompileCode");
            Assert.AreEqual(64, domains.Keys[1].Length);
            IEagerScriptEngine inner = domains.Engines[1];
            Assert.AreEqual(TimeSpan.FromMilliseconds(300), inner.ExecutionTimeLimit);
            Assert.IsTrue(engine.ContainsProcedure("twice"));
            Assert.AreEqual(2, engine.Procedures.Count);
            Counter counter = new Counter();
            engine.BindObject("counter", counter);
            object?[] args = { 4 };
            Assert.AreEqual(8, Convert.ToInt32(engine.CallProcedure("Twice", args), CultureInfo.InvariantCulture));
            Assert.AreEqual(8, Convert.ToInt32(args[0], CultureInfo.InvariantCulture), "ByRef");
            Assert.AreEqual(1, counter.Count, "the global code ran in the engine of the domain");
            Exception aborted = Assert.Throws<Exception>(() => engine.CallProcedure("Forever"));
            Assert.IsTrue(Skrypton.RuntimeSupport.ScriptAbortedException.Find(aborted)!.TimedOut);
            Assert.AreEqual(unchecked((int)0x80004005), engine.Error.Number);
            engine.ExecutionTimeLimit = Timeout.InfiniteTimeSpan;
            Assert.AreEqual(Timeout.InfiniteTimeSpan, inner.ExecutionTimeLimit, "passed on after CompileCode too");
            engine.Dispose();
            Assert.ThrowsExactly<ObjectDisposedException>(() => inner.CallProcedure("Twice", 1), "Dispose disposes the engine of the domain");
            Assert.ThrowsExactly<ObjectDisposedException>(() => engine.CallProcedure("Twice", 1));
        }
    }
}
