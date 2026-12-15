using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.Windows
{
    /// <summary>
    /// How a WindowsRuntimeHost is set up (issue #457): the host services that it does not have (a server has no desktop: MsgBox, InputBox, the
    /// clipboard, Outlook) and a configurator that registers further services - the object factories of CreateObject for managed replacements of
    /// components, or simulated components to run a script against (a recording MsgBox, a database of test data). WindowsRuntimeHost.Create sets up a
    /// host in the domain of the host; for a script domain (ScriptDomainScenario.DomainPerVersion and SharedDomain) the same setup builds the
    /// runtime host of each engine inside the domain - so the code of the host is the same in every scenario.
    /// </summary>
    public sealed class WindowsRuntimeHostSetup
    {
        private WindowsRuntimeHostSetup()
        {
        }

        /// <summary>
        /// A setup of the default Windows host (all host services, no configurator) - set its properties, then WindowsRuntimeHost.Create
        /// </summary>
        public static WindowsRuntimeHostSetup CreateDefault() => new WindowsRuntimeHostSetup();

        /// <summary>
        /// The host services (their interface types, eg. typeof(IHostMessageBoxHostService)) that the host does not have - the components that use them
        /// raise their errors
        /// </summary>
        public IList<Type> UnregisteredHostServices { get; } = new List<Type>();

        /// <summary>
        /// A type that implements IWindowsRuntimeHostConfigurator, with a public constructor without parameters - created for each host (inside the
        /// script domain of the engine), it registers further host services. On the .NET Framework the ApplicationBase of the domain must resolve
        /// its assembly; on .NET its assembly gets its own copy in the script domain (with the copy of Skrypton there).
        /// </summary>
        public Type? ConfiguratorType { get; set; }

        /// <summary>
        /// The state that the configurator gets (eg. the context of the request) - inside a script domain on the .NET Framework a MarshalByRefObject
        /// (called back in the domain of the host) or a serializable value; on .NET the object itself, so it should be of a type of the BCL (a
        /// delegate, a string) or of an assembly that does not use Skrypton
        /// </summary>
        public object? ConfiguratorState { get; set; }

        /// <summary>
        /// The name of the script domains (the AppDomain / AssemblyLoadContext name, with a number)
        /// </summary>
        public string DomainName { get; set; } = "Skrypton script domain";

        /// <summary>
        /// The directory that Skrypton, Skrypton.Windows and Roslyn are loaded from into a script domain (default: the directory of Skrypton.Windows).
        /// On the .NET Framework it is the ApplicationBase of the AppDomain, so the types of the host objects and the configurator must be resolvable
        /// from there too; on .NET the other assemblies come from the load context of the host.
        /// </summary>
        public string? ApplicationBase { get; set; }

        /// <summary>
        /// .NET Framework: the configuration file of a script domain - its binding redirects (default: the configuration file of the host's AppDomain).
        /// .NET: not used.
        /// </summary>
        public string? ConfigurationFile { get; set; }

        /// <summary>
        /// The setup as plain values for a script domain: the assembly-qualified names of the unregistered services and of the configurator, and the state
        /// </summary>
        internal static object?[] Describe(WindowsRuntimeHostSetup? setup) => new object?[]
        {
            (setup?.UnregisteredHostServices ?? Array.Empty<Type>()).Select(type => type.AssemblyQualifiedName!).ToArray(),
            setup?.ConfiguratorType?.AssemblyQualifiedName,
            setup?.ConfiguratorState,
        };
    }

    /// <summary>
    /// Registers host services of a WindowsRuntimeHost (issue #457) - see WindowsRuntimeHostSetup.ConfiguratorType
    /// </summary>
    public interface IWindowsRuntimeHostConfigurator
    {
        /// <summary>
        /// Register (or unregister) the services of the host - state is WindowsRuntimeHostSetup.ConfiguratorState
        /// </summary>
        void Configure(WindowsRuntimeHost host, object? state);
    }
}
