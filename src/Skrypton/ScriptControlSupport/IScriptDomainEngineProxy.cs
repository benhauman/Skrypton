using System;
using System.Collections.Generic;
using System.Threading;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The proxy of an EagerScriptEngine inside a script domain (issue #457) - an IHostScriptDomainHostService gives it to the EagerScriptEngine of the
    /// host, which passes its work to it in ScriptDomainScenario.DomainPerVersion and SharedDomain. Not an engine: each call goes into the domain, the
    /// engine there does the work. The members are those of IEagerScriptEngine that the engine of the host passes on.
    /// </summary>
    public interface IScriptDomainEngineProxy : IDisposable
    {
        void DeclareObject(string name, Type type, bool addMembers);

        void SetCode(string code);

        ScriptVerificationMode VerificationMode { get; set; }

        TimeSpan ExecutionTimeLimit { get; set; }

        /// <summary>
        /// Phase 3 in the domain - the proxy of the compiled version there
        /// </summary>
        IScriptDomainVersionProxy CompileCode();

        void BindObject(string name, object instance);

        Procedures Procedures { get; }

        bool ContainsProcedure(string name);

        void RunGlobalCode(CancellationToken cancellationToken);

        object? CallProcedure(string name, object?[] args, CancellationToken cancellationToken);

        /// <summary>
        /// The error of the most recent call (copied to the host, so it can be read after the domain is unloaded)
        /// </summary>
#pragma warning disable CA1716 // Identifiers should not match keywords (as IEagerScriptEngine.Error)
        Error Error { get; }
#pragma warning restore CA1716

        IReadOnlyList<Error> Errors { get; }
    }

    /// <summary>
    /// The proxy of a compiled version inside a script domain (issue #457) - behind the CompiledCodeHandle of an EagerScriptEngine in
    /// ScriptDomainScenario.DomainPerVersion and SharedDomain: it creates the proxies of further engines of the version in the domain and releases the
    /// version (once, when the handle is disposed)
    /// </summary>
    public interface IScriptDomainVersionProxy
    {
        string Key { get; }

        bool Reused { get; }

        Procedures Procedures { get; }

        /// <summary>
        /// The proxy of a new engine of the version in the domain (phase 4) - it runs there with a runtime host that the domain builds from runtimeHost
        /// </summary>
        IScriptDomainEngineProxy CreateEngineProxy(IRuntimeHost runtimeHost);

        void Release();
    }
}
