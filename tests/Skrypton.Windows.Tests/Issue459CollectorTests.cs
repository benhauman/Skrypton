#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.Serialization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// Issue #459: the exception data collectors (deputies of exceptions that can not cross a script domain), nested runs, Error and Errors after
    /// Dispose and the serialization of the exceptions of Skrypton
    /// </summary>
    [TestClass]
    public sealed class Issue459CollectorTests
    {
        /// <summary>
        /// Exceptions that are not serializable - thrown inside the script domain by a host object that was copied into it
        /// </summary>
        private class NotSerializableBaseException : Exception
        {
            public NotSerializableBaseException()
            {
            }

            public NotSerializableBaseException(string message) : base(message)
            {
            }

            public NotSerializableBaseException(string message, Exception innerException) : base(message, innerException)
            {
            }

            public int BaseValue { get; set; }
        }

        private sealed class NotSerializableDerivedException : NotSerializableBaseException
        {
            public NotSerializableDerivedException()
            {
            }

            public NotSerializableDerivedException(string message) : base(message)
            {
            }

            public NotSerializableDerivedException(string message, Exception innerException) : base(message, innerException)
            {
            }

            public int DerivedValue { get; set; }
        }

        private sealed class NotSerializableFailingCollectorException : Exception
        {
            public NotSerializableFailingCollectorException()
            {
            }

            public NotSerializableFailingCollectorException(string message) : base(message)
            {
            }

            public NotSerializableFailingCollectorException(string message, Exception innerException) : base(message, innerException)
            {
            }
        }

        /// <summary>
        /// A host object that is copied into the script domain (not a MarshalByRefObject): what it throws is born in the domain
        /// </summary>
        [Serializable]
        public sealed class CopiedHost
        {
            public void ThrowDerived() => throw new NotSerializableDerivedException("derived") { BaseValue = 1, DerivedValue = 2 };

            public void ThrowFailingCollector() => throw new NotSerializableFailingCollectorException("failing collector");
        }

        /// <summary>
        /// Registers the collectors in every host (inside the script domain too)
        /// </summary>
        public sealed class CollectorConfigurator : IWindowsRuntimeHostConfigurator
        {
            public void Configure(WindowsRuntimeHost host, object? state) => host
                .RegisterExceptionDataCollector<NotSerializableBaseException>((exception, values) => values.Add("BaseValue", exception.BaseValue).Add("Shared", "base"))
                .RegisterExceptionDataCollector<NotSerializableDerivedException>((exception, values) => values.Add("DerivedValue", exception.DerivedValue).Add("Shared", "derived"))
                .RegisterExceptionDataCollector<NotSerializableFailingCollectorException>((exception, values) => throw new InvalidOperationException("the collector fails"));
        }

        /// <summary>
        /// A host object that runs another engine while it is called (a nested run on the same thread) and then throws itself
        /// </summary>
        public sealed class NestingHost : MarshalByRefObject
        {
            public Exception? InnerFailure { get; private set; }

            public Exception? InnerOriginal { get; private set; }

            public Exception? Thrown { get; private set; }

            public void Nest(int scenario)
            {
                using IEagerScriptEngine engine = Engine((ScriptDomainScenario)scenario, WindowsRuntimeHost.CreateDefault());
                engine.DeclareObject("host", typeof(Issue459HostExceptionTests.ThrowingHost));
                engine.SetCode("Sub Run\r\n    host.ThrowSerializable\r\nEnd Sub\r\n");
                using CompiledCodeHandle handle = engine.CompileCode();
                Issue459HostExceptionTests.ThrowingHost host = new Issue459HostExceptionTests.ThrowingHost();
                engine.BindObject("host", host);
                try
                {
                    _ = engine.CallProcedure("Run");
                }
                catch (Exception e)
                {
                    InnerFailure = e;
                }
                InnerOriginal = host.GetThrown().Single();
                Thrown = new Issue459HostExceptionTests.SerializableHostException("outer");
                throw Thrown;
            }
        }

        private sealed class NoLogger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        private static IEagerScriptEngine Engine(ScriptDomainScenario scenario, WindowsRuntimeHost host) =>
            new EagerScriptEngine(host, new NoLogger(), CultureInfo.InvariantCulture, new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript, domainScenario: scenario));

        private static WindowsRuntimeHost HostWithCollectors()
        {
            WindowsRuntimeHostSetup setup = WindowsRuntimeHostSetup.CreateDefault();
            setup.DomainName = "Skrypton test 459 collectors " + Guid.NewGuid().ToString("N");
            setup.ConfiguratorType = typeof(CollectorConfigurator);
            return WindowsRuntimeHost.Create(setup);
        }

        private static IEnumerable<Exception> Chain(Exception? exception)
        {
            for (Exception? link = exception; link != null; link = link.InnerException)
                yield return link;
        }

#if NETFRAMEWORK
        /// <summary>
        /// The failure of a call of the copied host object in a script domain
        /// </summary>
        private static Exception FailInTheDomain(ScriptDomainScenario scenario, string member)
        {
            using IEagerScriptEngine engine = Engine(scenario, HostWithCollectors());
            engine.DeclareObject("host", typeof(CopiedHost));
            engine.SetCode("Sub Run\r\n    host." + member + "\r\nEnd Sub\r\n");
            using CompiledCodeHandle handle = engine.CompileCode();
            engine.BindObject("host", new CopiedHost());
            return Assert.Throws<Exception>(() => engine.CallProcedure("Run"));
        }

        private static DeputyException DeputyOf<TException>(Exception failure) =>
            Chain(failure).OfType<DeputyException>().Single(deputy => deputy.OriginalTypeName == typeof(TException).FullName);

        /// <summary>
        /// The collectors of a type and its base type run base class first, a value of the derived type replaces the one of the same name
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void TheDeputyKeepsTheValuesOfTheCollectors(ScriptDomainScenario scenario)
        {
            DeputyException deputy = DeputyOf<NotSerializableDerivedException>(FailInTheDomain(scenario, "ThrowDerived"));
            Assert.AreEqual("derived", deputy.Message);
            Assert.AreEqual("1", deputy.Values["BaseValue"]);
            Assert.AreEqual("2", deputy.Values["DerivedValue"]);
            Assert.AreEqual("derived", deputy.Values["Shared"]);
        }

        /// <summary>
        /// A collector that fails does not change the failure: its error is the value Skrypton.CollectorError of the deputy
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void AFailingCollectorIsAValueOfTheDeputy(ScriptDomainScenario scenario)
        {
            DeputyException deputy = DeputyOf<NotSerializableFailingCollectorException>(FailInTheDomain(scenario, "ThrowFailingCollector"));
            Assert.AreEqual("failing collector", deputy.Message);
            StringAssert.Contains(deputy.Values["Skrypton.CollectorError"], "the collector fails");
        }

        [TestMethod]
        public void ACollectorOfASerializableTypeIsRefused() =>
            Assert.Throws<ArgumentException>(() => WindowsRuntimeHost.CreateDefault().RegisterExceptionDataCollector<Issue459HostExceptionTests.SerializableHostException>((exception, values) => values));

        [TestMethod]
        public void ASecondCollectorOfATypeIsRefused()
        {
            WindowsRuntimeHost host = WindowsRuntimeHost.CreateDefault().RegisterExceptionDataCollector<NotSerializableBaseException>((exception, values) => values);
            Assert.Throws<ArgumentException>(() => host.RegisterExceptionDataCollector<NotSerializableBaseException>((exception, values) => values));
        }

        /// <summary>
        /// In ScriptDomainScenario.PrimaryDomain nothing crosses a script domain, the collectors would never run: an engine refuses the host
        /// </summary>
        [TestMethod]
        public void AnEngineInThePrimaryDomainRefusesAHostWithCollectors() =>
            Assert.Throws<InvalidOperationException>(() => Engine(ScriptDomainScenario.PrimaryDomain, HostWithCollectors()));

        [TestMethod]
        public void AnEngineOfACompiledVersionInThePrimaryDomainRefusesAHostWithCollectors()
        {
            using IEagerScriptEngine engine = Engine(ScriptDomainScenario.PrimaryDomain, WindowsRuntimeHost.CreateDefault());
            engine.SetCode("Sub Run\r\nEnd Sub\r\n");
            using CompiledCodeHandle handle = engine.CompileCode();
            Assert.Throws<InvalidOperationException>(() => handle.CreateEngine(HostWithCollectors(), new NoLogger()));
        }

        /// <summary>
        /// Every exception of Skrypton crosses a script domain as itself: it is serializable, with a serialization constructor when it has state
        /// </summary>
        [TestMethod]
        public void TheExceptionsOfSkryptonAreSerializable()
        {
            Type[] exceptions = typeof(EagerScriptEngine).Assembly.GetTypes().Concat(typeof(WindowsRuntimeHost).Assembly.GetTypes()).Where(type => typeof(Exception).IsAssignableFrom(type)).ToArray();
            Assert.IsNotEmpty(exceptions);
            foreach (Type type in exceptions)
            {
                Assert.IsTrue(type.IsSerializable, type.FullName + " is serializable");
                bool hasState = type.GetFields(BindingFlags.Instance | BindingFlags.DeclaredOnly | BindingFlags.Public | BindingFlags.NonPublic).Length > 0;
                if (hasState)
                    Assert.IsNotNull(type.GetConstructor(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, new[] { typeof(SerializationInfo), typeof(StreamingContext) }, null), type.FullName + " has a serialization constructor");
            }
        }
#else
        /// <summary>
        /// On .NET an exception crosses a script domain as the instance itself: there are no deputies, a collector is refused
        /// </summary>
        [TestMethod]
        public void ACollectorIsRefusedOnDotNet() =>
            Assert.Throws<InvalidOperationException>(() => HostWithCollectors());
#endif

        /// <summary>
        /// F18: a host object that runs another engine on the same thread (a nested run): each run finds the original instances of its host objects
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void NestedRunsFindTheirOwnOriginals(ScriptDomainScenario scenario)
        {
            using IEagerScriptEngine engine = Engine(scenario, WindowsRuntimeHost.CreateDefault());
            engine.DeclareObject("host", typeof(NestingHost));
            engine.SetCode("Sub Run(scenario)\r\n    host.Nest scenario\r\nEnd Sub\r\n");
            using CompiledCodeHandle handle = engine.CompileCode();
            NestingHost host = new NestingHost();
            engine.BindObject("host", host);
            Exception failure = Assert.Throws<Exception>(() => engine.CallProcedure("Run", (int)scenario));
            Assert.IsTrue(Chain(host.InnerFailure).Any(link => ReferenceEquals(link, host.InnerOriginal)), "the inner run finds its original");
            Assert.IsTrue(Chain(failure).Any(link => ReferenceEquals(link, host.Thrown)), "the outer run finds its original");
        }

        /// <summary>
        /// S5: Error and Errors describe the last failure after Dispose too
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void ErrorStaysReadableAfterDispose(ScriptDomainScenario scenario)
        {
            IEagerScriptEngine engine = Engine(scenario, WindowsRuntimeHost.CreateDefault());
            engine.SetCode("Sub Run\r\n    Err.Raise 5\r\nEnd Sub\r\n");
            using (CompiledCodeHandle handle = engine.CompileCode())
            {
                _ = Assert.Throws<Exception>(() => engine.CallProcedure("Run"));
                Assert.AreEqual(5, engine.Error.Number);
                int errors = engine.Errors.Count;
                engine.Dispose();
                Assert.AreEqual(5, engine.Error.Number, "after Dispose");
                Assert.AreEqual(errors, engine.Errors.Count, "after Dispose");
            }
        }
    }
}
