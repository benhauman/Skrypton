using System;
using System.IO;

namespace Skrypton.Windows
{
    /// <summary>
    /// How the host sets up an IsolatedScriptDomain (issue #419). The same settings on the .NET Framework (an AppDomain) and on .NET (a collectible
    /// AssemblyLoadContext).
    /// </summary>
    public sealed class IsolatedScriptDomainSetup
    {
        /// <summary>
        /// The name of the domain (the AppDomain / AssemblyLoadContext name)
        /// </summary>
        public string Name { get; set; } = "Skrypton isolated domain";

        /// <summary>
        /// The directory that Skrypton, Skrypton.Windows and Roslyn are loaded from into the domain (default: the directory of Skrypton.Windows of the
        /// creating domain). On the .NET Framework it is the ApplicationBase of the AppDomain, so the types of the host objects (DeclareObject) must be
        /// resolvable from there too; on .NET the other assemblies, the host types included, come from the load context of the creating domain.
        /// </summary>
        public string? ApplicationBase { get; set; }

        /// <summary>
        /// .NET Framework: the configuration file of the AppDomain - its binding redirects (default: the configuration file of the creating AppDomain).
        /// .NET: not used.
        /// </summary>
        public string? ConfigurationFile { get; set; }

        internal string GetApplicationBase() => string.IsNullOrEmpty(ApplicationBase) ? Path.GetDirectoryName(typeof(IsolatedScriptDomainSetup).Assembly.Location)! : ApplicationBase!;

        internal string GetName() => string.IsNullOrEmpty(Name) ? throw new ArgumentException("The name of an isolated script domain must not be empty", nameof(Name)) : Name;
    }
}
