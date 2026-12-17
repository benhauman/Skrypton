#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// Issue #459: an exception that a host object throws behaves in a script domain (DomainPerVersion, SharedDomain) as in the primary domain - the
    /// host finds the original instance in the chain of the failure, with its inner exceptions, Data and HResult. PrimaryDomain is the oracle.
    /// </summary>
    [TestClass]
    public sealed class Issue459HostExceptionTests
    {
        /// <summary>
        /// A serializable exception of the host
        /// </summary>
        [Serializable]
        public sealed class SerializableHostException : Exception
        {
            public SerializableHostException()
            {
            }

            public SerializableHostException(string message) : base(message)
            {
            }

            public SerializableHostException(string message, Exception innerException) : base(message, innerException)
            {
            }

#if NETFRAMEWORK
            private SerializableHostException(SerializationInfo info, StreamingContext context) : base(info, context)
            {
            }
#endif
        }

        /// <summary>
        /// An exception of the host that is not serializable (as Dibix.DatabaseAccessException) - it can not cross into a script domain on the .NET
        /// Framework
        /// </summary>
        private sealed class NotSerializableHostException : Exception
        {
            public NotSerializableHostException()
            {
            }

            public NotSerializableHostException(string message) : base(message)
            {
            }

            public NotSerializableHostException(string message, Exception? innerException) : base(message, innerException)
            {
            }

            public int SqlErrorNumber { get; set; }
        }

        /// <summary>
        /// A host object: it throws, and it keeps what it threw (in the domain of the host) for the assertions
        /// </summary>
        public sealed class ThrowingHost : MarshalByRefObject
        {
            private readonly List<Exception> _thrown = new List<Exception>();

            public Exception[] GetThrown() => _thrown.ToArray();

            private Exception Throw(Exception exception)
            {
                _thrown.Add(exception);
                return exception;
            }

            public void ThrowSerializable() => throw Throw(new SerializableHostException("serializable") { Data = { ["key"] = 42 } });

            public void ThrowNotSerializable() => throw Throw(new NotSerializableHostException("not serializable", new InvalidOperationException("inner")) { SqlErrorNumber = 1205 });

            public void ThrowCom() => throw Throw(new COMException("com", unchecked((int)0x80040201)));

            public ThrowingHost Child() => this; // a returned MarshalByRefObject (the same, so that it keeps what it threw)

            public string Failing
            {
                get => throw Throw(new SerializableHostException("get"));
                set => throw Throw(new SerializableHostException("set " + value));
            }

            /// <summary>
            /// Throws and catches inside the host, then throws the escaping exception (scenario: the original is the one that escaped)
            /// </summary>
            public void ThrowAfterACaughtOne()
            {
                try
                {
                    throw new InvalidOperationException("caught inside the host");
                }
                catch (InvalidOperationException)
                {
                    // handled by the host
                }
                throw Throw(new SerializableHostException("escaped"));
            }
        }

        private sealed class NoLogger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        private sealed class RecordingLogger : IRuntimeLogger
        {
            public List<Exception> Logged { get; } = new List<Exception>();

            public void LogException(Exception exception) => Logged.Add(exception);
        }

        private sealed class FailingLogger : IRuntimeLogger
        {
            public int Calls { get; private set; }

            public void LogException(Exception exception)
            {
                Calls++;
                throw new InvalidOperationException("the logger of the host fails");
            }
        }

        private const string Script =
            "Sub Run(kind)\r\n" +
            "    Select Case kind\r\n" +
            "        Case \"serializable\": host.ThrowSerializable\r\n" +
            "        Case \"notserializable\": host.ThrowNotSerializable\r\n" +
            "        Case \"com\": host.ThrowCom\r\n" +
            "        Case \"child\": host.Child().ThrowSerializable\r\n" +
            "        Case \"get\": Dim v : v = host.Failing\r\n" +
            "        Case \"set\": host.Failing = \"x\"\r\n" +
            "        Case \"caught\": host.ThrowAfterACaughtOne\r\n" +
            "        Case \"trapped\"\r\n" +
            "            On Error Resume Next\r\n" +
            "            host.ThrowSerializable\r\n" +
            "            host.ThrowNotSerializable\r\n" +
            "            On Error GoTo 0\r\n" +
            "        Case \"second\"\r\n" +
            "            On Error Resume Next\r\n" +
            "            host.ThrowCom\r\n" +
            "            On Error GoTo 0\r\n" +
            "            host.ThrowSerializable\r\n" +
            "    End Select\r\n" +
            "End Sub\r\n";

        private static IEagerScriptEngine Engine(ScriptDomainScenario scenario, IRuntimeLogger? logger = null)
        {
            WindowsRuntimeHostSetup setup = WindowsRuntimeHostSetup.CreateDefault();
            setup.DomainName = "Skrypton test 459 " + Guid.NewGuid().ToString("N");
            WindowsRuntimeHost host = WindowsRuntimeHost.Create(setup);
            return new EagerScriptEngine(host, logger ?? new NoLogger(), CultureInfo.InvariantCulture, new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript, domainScenario: scenario));
        }

        private static IEnumerable<Exception> Chain(Exception? exception)
        {
            for (Exception? link = exception; link != null; link = link.InnerException)
                yield return link;
        }

        /// <summary>
        /// The failure of Run(kind) and what the host object threw
        /// </summary>
        private static (Exception Failure, Exception[] Thrown) Fail(ScriptDomainScenario scenario, string kind)
        {
            using IEagerScriptEngine engine = Engine(scenario);
            engine.DeclareObject("host", typeof(ThrowingHost));
            engine.SetCode(Script);
            using CompiledCodeHandle handle = engine.CompileCode();
            ThrowingHost host = new ThrowingHost();
            engine.BindObject("host", host);
            Exception failure = Assert.Throws<Exception>(() => engine.CallProcedure("Run", kind));
            return (failure, host.GetThrown());
        }

        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain, "serializable")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "serializable")]
        [DataRow(ScriptDomainScenario.SharedDomain, "serializable")]
        [DataRow(ScriptDomainScenario.PrimaryDomain, "notserializable")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "notserializable")]
        [DataRow(ScriptDomainScenario.SharedDomain, "notserializable")]
        [DataRow(ScriptDomainScenario.PrimaryDomain, "com")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "com")]
        [DataRow(ScriptDomainScenario.SharedDomain, "com")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "child")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "get")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "set")]
        [DataRow(ScriptDomainScenario.DomainPerVersion, "caught")]
        [DataRow(ScriptDomainScenario.SharedDomain, "second")]
        public void TheHostFindsTheOriginalInstanceInTheChain(ScriptDomainScenario scenario, string kind)
        {
            (Exception failure, Exception[] thrown) = Fail(scenario, kind);
            Exception original = thrown.Last();
            Assert.IsTrue(Chain(failure).Any(link => ReferenceEquals(link, original)), "the original instance is in the chain");
            if (original.InnerException != null)
                Assert.AreSame(original.InnerException, Chain(failure).SkipWhile(link => !ReferenceEquals(link, original)).Skip(1).First(), "its inner exception follows it");
        }

        /// <summary>
        /// The top of the chain: in a script domain a ScriptEngineException with the type of the domain's exception
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void ADomainFailureIsAScriptEngineException(ScriptDomainScenario scenario)
        {
            (Exception failure, _) = Fail(scenario, "com");
            ScriptEngineException engineException = Assert.IsInstanceOfType<ScriptEngineException>(failure);
            Assert.AreNotEqual("", engineException.OriginalTypeName);
            Assert.IsNotNull(engineException.InnerException, "the chain of the domain");
            Assert.AreEqual(unchecked((int)0x80040201), Chain(failure).OfType<COMException>().Single().HResult);
        }

        /// <summary>
        /// The run of Run(kind) with logger: the exceptions that the host object threw
        /// </summary>
        private static Exception[] RunTrapped(ScriptDomainScenario scenario, IRuntimeLogger logger)
        {
            using IEagerScriptEngine engine = Engine(scenario, logger);
            engine.DeclareObject("host", typeof(ThrowingHost));
            engine.SetCode(Script);
            using CompiledCodeHandle handle = engine.CompileCode();
            ThrowingHost host = new ThrowingHost();
            engine.BindObject("host", host);
            _ = engine.CallProcedure("Run", "trapped");
            return host.GetThrown();
        }

        /// <summary>
        /// S1: what the engine logs (a trapped error) reaches the runtime logger of the host engine, synchronously, with the original instance of the
        /// exception of the host object in its chain
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void TheLoggerOfTheHostGetsTheTrappedErrors(ScriptDomainScenario scenario)
        {
            RecordingLogger logger = new RecordingLogger();
            Exception[] thrown = RunTrapped(scenario, logger);
            Assert.HasCount(2, thrown);
            Assert.HasCount(2, logger.Logged);
            for (int index = 0; index < thrown.Length; index++)
                Assert.IsTrue(Chain(logger.Logged[index]).Any(link => ReferenceEquals(link, thrown[index])), "the original instance is in the chain of log " + index);
        }

        /// <summary>
        /// S1: a logger of the host that fails does not change the run - in every scenario
        /// </summary>
        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void AFailingLoggerOfTheHostDoesNotChangeTheRun(ScriptDomainScenario scenario)
        {
            FailingLogger logger = new FailingLogger();
            Exception[] thrown = RunTrapped(scenario, logger);
            Assert.HasCount(2, thrown);
            Assert.AreEqual(2, logger.Calls);
        }
    }
}
