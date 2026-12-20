#nullable enable
using System;
using System.Globalization;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// Issue #464 D13-A: a verification session of an engine of a script domain scenario verifies in the script domain of the engine, with the
    /// objects that are declared before it starts, and gives the errors of a session in the process
    /// </summary>
    [TestClass]
    public sealed class Issue464VerificationSessionDomainTests
    {
        private sealed class NoLogger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        /// <summary>
        /// A host object of the script
        /// </summary>
        public sealed class HostObject : MarshalByRefObject
        {
            public int Value { get; set; }
        }

        private static readonly ScriptPart[] Parts =
        [
            new ScriptPart("INTERNAL", "OPTION EXPLICIT"),
            new ScriptPart("GLOBAL", "Dim g\r\ng = host.Value"),
            new ScriptPart("O1_OnSave", "SUB O1_OnSave()\r\n  g = x + 1\r\nEND SUB"),
            new ScriptPart("O2_OnSave", "SUB O2_OnSave()\r\n  If g = 1 Then\r\n    g = 3\r\nEND SUB"),
        ];

        private static string[] Verify(ScriptDomainScenario scenario)
        {
            WindowsRuntimeHostSetup setup = WindowsRuntimeHostSetup.CreateDefault();
            setup.DomainName = "Skrypton test 464 session " + Guid.NewGuid().ToString("N");
            using IEagerScriptEngine engine = new EagerScriptEngine(WindowsRuntimeHost.Create(setup), new NoLogger(), CultureInfo.InvariantCulture, new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript, domainScenario: scenario));
            engine.DeclareObject("host", typeof(HostObject));
            using IScriptVerificationSession session = engine.StartVerificationSession();
            ScriptVerification first = session.Verify(Parts);
            ScriptVerification second = session.Verify(Parts);
            Assert.AreEqual(first.Weight, second.ReusedWeight, "the session keeps its state in the domain");
            return first.Errors.Select(e => $"{e.Part} {e.Line}:{e.Column}:{e.Length} {e.Severity} {e.Code} {e.Description} [{string.Join(", ", e.Fixes.Select(f => f.Title))}]").ToArray();
        }

        [TestMethod]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        public void TheSessionOfADomainHasTheErrorsOfTheProcess(ScriptDomainScenario scenario)
        {
            string[] inProcess = Verify(ScriptDomainScenario.PrimaryDomain);
            Assert.IsTrue(inProcess.Any(e => e.StartsWith("O1_OnSave 2:6:1 Error 500 Variable is undefined: 'x'", StringComparison.Ordinal)), string.Join(Environment.NewLine, inProcess));
            Assert.IsTrue(inProcess.Any(e => e.StartsWith("O2_OnSave 2:", StringComparison.Ordinal)), string.Join(Environment.NewLine, inProcess));
            Assert.IsFalse(inProcess.Any(e => e.StartsWith("GLOBAL", StringComparison.Ordinal) || e.StartsWith("INTERNAL", StringComparison.Ordinal)), "host is declared: " + string.Join(Environment.NewLine, inProcess));
            CollectionAssert.AreEqual(inProcess, Verify(scenario));
        }
    }
}
