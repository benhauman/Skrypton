using System;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The host service that provides the script domains of EagerScriptEngine (issue #457): for ScriptDomainScenario.DomainPerVersion and SharedDomain
    /// an EagerScriptEngine translates, compiles and runs its version in a domain of the service. Skrypton.Windows registers one: on the .NET Framework
    /// an AppDomain, on .NET a collectible AssemblyLoadContext with its own copy of Skrypton. The service chooses the domain of a version, renews the
    /// domains as the scenario says and unloads a domain once all its channels are closed. It knows nothing of the engine: it starts the engine in the
    /// domain with ScriptDomainEntry.CreateEngineChannel of the copy of Skrypton there and hands its channel to the EagerScriptEngine of the host.
    /// The channels: a channel is closed by the operation "Close"; a channel in a reply (the result, or an element of the result) belongs to the same
    /// domain and is closed the same way.
    /// </summary>
    public interface IHostScriptDomainHostService
    {
        /// <summary>
        /// The channel of a new engine in the domain of the version (versionKey: the key of the code, the declared objects and the configuration) - the
        /// domain that has the version, else the current domain of the configuration's scenario (renewed when it is full). In the domain:
        /// ScriptDomainEntry.CreateEngineChannel(engineStart, DescribeRuntimeHost(runtimeHost), a function that builds a runtime host there from such a
        /// description, a function that writes a failure there for ReadFailure).
        /// </summary>
        Func<string, object?[], object?[]> OpenChannel(string versionKey, ScriptEngineConfiguration configuration, object?[] engineStart, IRuntimeHost runtimeHost);

        /// <summary>
        /// The runtime host as values that cross into a domain (BCL types, on the .NET Framework serializable or MarshalByRefObject), from which the
        /// domain builds the runtime host of an engine there
        /// </summary>
        object?[] DescribeRuntimeHost(IRuntimeHost runtimeHost);

        /// <summary>
        /// A run of an engine on this thread, until the result is disposed (issue #459): the exceptions that the host objects throw during it are kept,
        /// so that ReadFailure puts the original instance into the chain of a failure. Runs nest (a host object that starts another run).
        /// </summary>
        IDisposable EnterRun();

        /// <summary>
        /// The exception chain of a failure that the domain wrote (the function given to ScriptDomainEntry.CreateEngineChannel there): copies of the
        /// links that cross, the deputies (DeputyException) of those that can not, and the original instances of the host objects' exceptions of a run
        /// (EnterRun) - the exception at the top of the chain
        /// </summary>
        Exception ReadFailure(object failure);
    }
}
