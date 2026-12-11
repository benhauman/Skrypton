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
    /// Issue #415: IEagerScriptEngine.VerifyCode compiles as CompileCode, but the program is checked in a context of its own that is unloaded - a
    /// verification AppDomain on the .NET Framework, a collectible AssemblyLoadContext on .NET - never in the AppDomain of the host
    /// </summary>
    [TestClass]
    public sealed class EagerScriptEngineVerifyCodeTests
    {
        public sealed class Reporter
        {
            public void Report(object? value)
            {
            }
        }

        private sealed class Logger : IRuntimeLogger
        {
            public void LogException(Exception exception)
            {
            }
        }

        private static readonly ScriptEngineConfiguration Configuration = new ScriptEngineConfiguration(false, null, false, Array.Empty<string>(), Array.Empty<string>(), mode: ScriptEngineMode.EagerScript);

        private static IEagerScriptEngine CreateEngine(string body)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(WindowsRuntimeHost.CreateDefault(), new Logger(), CultureInfo.InvariantCulture, Configuration);
            engine.DeclareObject("reporter", typeof(Reporter));
            engine.SetCode("' " + Guid.NewGuid().ToString("N") + "\r\n" + body); // a new version every time
            return engine;
        }

        [TestMethod]
        public void TheDefaultHostHasAVerification()
        {
            Assert.IsInstanceOfType<WindowsHostCodeVerificationHostService>(WindowsRuntimeHost.CreateDefault().TryGetRuntimeHostService<IHostCodeVerificationHostService>());
        }

        [TestMethod]
        public void VerifiedVersionsAreNotLoadedIntoTheAppDomainOfTheHost()
        {
            for (int i = 0; i < 5; i++)
            {
                using IEagerScriptEngine engine = CreateEngine("Dim x\r\nClass Thing\r\nEnd Class\r\nSub OnSave()\r\n    reporter.Report New Thing\r\nEnd Sub\r\nx = " + i + "\r\n");
                Assert.IsEmpty(engine.VerifyCode());
                Assert.AreEqual(0, engine.Error.Number);
            }
#if !NETFRAMEWORK
            // the unloaded collectible load contexts are gone once their assemblies are collected
            for (int i = 0; (i < 20) && (VerifiedPrograms().Length > 0); i++)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
#endif
            Assert.IsEmpty(VerifiedPrograms(), "the verified programs (InMemDynAsmVerify<n>) are not loaded into the AppDomain of the host");
        }

        /// <summary>
        /// The verified programs in the AppDomain of the test (by name: other tests compile and load programs in parallel)
        /// </summary>
        private static string[] VerifiedPrograms() => AppDomain.CurrentDomain.GetAssemblies().Select(a => a.GetName().Name ?? "").Where(n => n.StartsWith("InMemDynAsmVerify", StringComparison.Ordinal)).ToArray();

        [TestMethod]
        public void VerifyCodeReportsTheErrorsOfCompileCode()
        {
            using IEagerScriptEngine verified = CreateEngine("Dim x\r\n123\r\nx = 1\r\n\"abc\"\r\n");
            using IEagerScriptEngine compiled = CreateEngine("Dim x\r\n123\r\nx = 1\r\n\"abc\"\r\n");
            string[] errors = verified.VerifyCode().Select(e => e.Line + ":" + e.Column + ":" + e.Number + ":" + e.Description).ToArray();
            Assert.Throws<Exception>(() => compiled.CompileCode());
            CollectionAssert.AreEqual(compiled.Errors.Select(e => e.Line + ":" + e.Column + ":" + e.Number + ":" + e.Description).ToArray(), errors);
            Assert.HasCount(2, errors);
        }
    }
}
