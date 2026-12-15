using System.Globalization;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The host service that provides the script domains of EagerScriptEngine (issue #457): for ScriptDomainScenario.DomainPerVersion and SharedDomain
    /// an EagerScriptEngine translates, compiles and runs its version in a domain of the service (Skrypton.Windows registers one: on the .NET Framework
    /// an AppDomain, on .NET a collectible AssemblyLoadContext with its own copy of Skrypton). The service chooses the domain of a version, renews the
    /// domains as the scenario says and unloads a domain once nothing uses it.
    /// </summary>
    public interface IHostScriptDomainHostService
    {
        /// <summary>
        /// The proxy of an engine in phase 1 inside the domain of the version (versionKey: the key of the code, the declared objects and the
        /// configuration) - in the domain that has the version, else in the current domain of the scenario (renewed when it is full). The engine runs
        /// there with the runtime host that the service builds from runtimeHost (the host services of the domain).
        /// </summary>
        IScriptDomainEngineProxy CreateEngineProxy(string versionKey, CultureInfo culture, ScriptEngineConfiguration configuration, IRuntimeHost runtimeHost);
    }
}
