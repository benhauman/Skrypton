#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// A host object declared by a dispatch interface whose indexer is renamed by [IndexerName("Property")] and is the default member by [DispId(0)]
    /// (the pattern of a COM member Property(bstrName) as in IHLCncJob): the script calls it by name, session.Property("x"), and as the default member,
    /// session("x") - both read and write, in every ScriptDomainScenario
    /// </summary>
    [TestClass]
    public sealed class IndexerNameDefaultMemberTests
    {
        [Guid("6B1E4F0A-3C2D-4E5F-8A9B-0C1D2E3F4A5B")]
        [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
        public interface IDemoJob
        {
            /// <summary>
            /// The default member (job("x")); its metadata name is Property (get_Property / set_Property: job.Property("x"))
            /// </summary>
            [DispId(0)]
            [IndexerName("Property")]
            object? this[[MarshalAs(UnmanagedType.BStr), In] string name]
            {
                [return: MarshalAs(UnmanagedType.Struct)]
                get;
                [param: MarshalAs(UnmanagedType.Struct), In]
                set;
            }

            [DispId(1)]
            string Describe();
        }

        /// <summary>
        /// The class's own indexer is Item; the script sees only IDemoJob, so it binds to Property
        /// </summary>
        [ComVisible(true)]
        [ClassInterface(ClassInterfaceType.None)]
        public sealed class DemoJob : MarshalByRefObject, IDemoJob
        {
            private readonly Dictionary<string, object?> _values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

            public object? this[string name]
            {
                get => _values.TryGetValue(name, out object? value) ? value : null;
                set => _values[name] = value;
            }

            public string Describe() => string.Join(";", _values);
        }

        private sealed class NoLogger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        private const string Script =
            "Function Run()\r\n" +
            "    session.Property(\"processtext\") = \"by name\"\r\n" +
            "    session(\"subject\") = \"by default member\"\r\n" +
            "    Run = session.Property(\"processtext\") & \"|\" & session(\"subject\") & \"|\" & session.Describe()\r\n" +
            "End Function\r\n";

        [TestMethod]
        [DataRow(ScriptDomainScenario.PrimaryDomain)]
        [DataRow(ScriptDomainScenario.DomainPerVersion)]
        [DataRow(ScriptDomainScenario.SharedDomain)]
        public void TheRenamedIndexerIsCalledByNameAndAsTheDefaultMember(ScriptDomainScenario scenario)
        {
            WindowsRuntimeHostSetup setup = WindowsRuntimeHostSetup.CreateDefault();
            setup.DomainName = "Skrypton test IndexerName " + Guid.NewGuid().ToString("N");
            using IEagerScriptEngine engine = new EagerScriptEngine(WindowsRuntimeHost.Create(setup), new NoLogger(), CultureInfo.InvariantCulture, new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript, domainScenario: scenario));
            engine.DeclareObject("session", typeof(IDemoJob));
            engine.SetCode(Script);
            using CompiledCodeHandle handle = engine.CompileCode();
            DemoJob job = new DemoJob();
            engine.BindObject("session", job);
            Assert.AreEqual("by name|by default member|[processtext, by name];[subject, by default member]", engine.CallProcedure("Run"));
            Assert.AreEqual("by name", job["processtext"]);
            Assert.AreEqual("by default member", job["subject"]);
        }
    }
}
