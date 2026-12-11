#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/415 - IEagerScriptEngine.VerifyCode: the translation and the Roslyn compilation of CompileCode,
    /// the program only emitted to memory (not loaded, not cached); the errors are returned and described by Error / Errors
    /// </summary>
    [TestClass]
    public sealed class Issue415VerifyCodeTests : TestBase
    {
        public sealed class Reporter
        {
            public void Report(object? value)
            {
            }
        }

        private IEagerScriptEngine CreateEngine(string body)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript));
            engine.DeclareObject("reporter", typeof(Reporter));
            engine.SetCode("' " + Guid.NewGuid().ToString("N") + "\r\n" + body); // a new version every time
            return engine;
        }

        [TestMethod]
        public void AScriptThatCompilesHasNoErrorsAndIsNotLoadedNorCached()
        {
            using IEagerScriptEngine engine = CreateEngine("Sub OnSave()\r\n    reporter.Report 1\r\nEnd Sub\r\n");
            Assert.IsEmpty(engine.VerifyCode());
            Assert.IsEmpty(engine.VerifyCode(), "the engine stays in phase 3");
            Assert.AreEqual(0, engine.Error.Number);
            Assert.IsFalse(AppDomain.CurrentDomain.GetAssemblies().Any(a => (a.GetName().Name ?? "").StartsWith("InMemDynAsmVerify", StringComparison.Ordinal)), "the verified program is not loaded");

            using CompiledCodeHandle handle = engine.CompileCode();
            Assert.IsFalse(handle.Reused, "VerifyCode does not cache the version");
            Assert.IsTrue(engine.ContainsProcedure("OnSave"));
        }

        [TestMethod]
        public void TheErrorsAreReturnedAsCompileCodeRaisesThem()
        {
            const string body = "Dim x, A\r\nSub A()\r\nEnd Sub\r\nx = 1 : 42\r\n";
            using IEagerScriptEngine verified = CreateEngine(body);
            using IEagerScriptEngine compiled = CreateEngine(body);
            string[] errors = verified.VerifyCode().Select(e => e.Line + ":" + e.Column + ":" + e.Number + ":" + e.Description).ToArray();
            Assert.Throws<Exception>(() => compiled.CompileCode());
            Assert.IsNotEmpty(errors);
            CollectionAssert.AreEqual(compiled.Errors.Select(e => e.Line + ":" + e.Column + ":" + e.Number + ":" + e.Description).ToArray(), errors);
            Assert.AreEqual(compiled.Error.Line, verified.Error.Line);
            Assert.AreEqual("Microsoft VBScript compilation error", verified.Error.Source);
        }

        [TestMethod]
        public void VerifyCodeNeedsTheCodeAndNotACompiledEngine()
        {
            using IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript));
            Assert.ThrowsExactly<InvalidOperationException>(() => engine.VerifyCode());
            engine.SetCode("' " + Guid.NewGuid().ToString("N") + "\r\nDim x\r\nx = 1\r\n");
            engine.CompileCode().Dispose();
            Assert.ThrowsExactly<InvalidOperationException>(() => engine.VerifyCode());
        }
    }
}
