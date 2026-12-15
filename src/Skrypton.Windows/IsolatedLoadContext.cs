#if !NETFRAMEWORK
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.Loader;

namespace Skrypton.Windows
{
    /// <summary>
    /// The collectible AssemblyLoadContext of a ScriptDomain (issues #419, #457): its own copy of Skrypton, Skrypton.Windows and Roslyn (from the
    /// application base of the setup), so that their statics and caches go with the context, and of every assembly that uses Skrypton (a configurator
    /// of WindowsRuntimeHostSetup, simulated components: they implement the host services of the copy); every other assembly (the runtime, the types of
    /// the host objects) comes from the load context of the creating domain, so the host types keep their identity.
    /// </summary>
    internal sealed class IsolatedLoadContext : AssemblyLoadContext
    {
        private static readonly string[] IsolatedAssemblyNames =
        {
            typeof(IsolatedLoadContext).Assembly.GetName().Name!,
            typeof(Skrypton.ScriptControlSupport.IEagerScriptEngine).Assembly.GetName().Name!,
            "Microsoft.CodeAnalysis",
            "Microsoft.CodeAnalysis.CSharp",
        };

        private readonly string _applicationBase;
        private readonly AssemblyLoadContext _creatingContext;

        public IsolatedLoadContext(string name, string applicationBase)
            : base(name, isCollectible: true)
        {
            _applicationBase = applicationBase;
            _creatingContext = GetLoadContext(typeof(IsolatedLoadContext).Assembly) ?? Default;
        }

        protected override Assembly? Load(AssemblyName assemblyName)
        {
            string path = Path.Combine(_applicationBase, assemblyName.Name + ".dll");
            if (IsolatedAssemblyNames.Contains(assemblyName.Name, StringComparer.OrdinalIgnoreCase) && File.Exists(path))
                return LoadFromAssemblyPath(path);
            Assembly assembly;
            try
            {
                assembly = _creatingContext.LoadFromAssemblyName(assemblyName);
            }
            catch (FileNotFoundException)
            {
                return null; // the default resolution (eg. the satellite assemblies of a culture that has none)
            }
            return UsesSkrypton(assembly) ? LoadFromAssemblyPath(assembly.Location) : assembly;
        }

        /// <summary>
        /// Whether the assembly (of a file) references Skrypton or Skrypton.Windows - it gets its own copy here, bound to the copy of Skrypton
        /// </summary>
        private static bool UsesSkrypton(Assembly assembly) =>
            !assembly.IsDynamic && !string.IsNullOrEmpty(assembly.Location)
            && assembly.GetReferencedAssemblies().Any(reference => IsolatedAssemblyNames.Take(2).Contains(reference.Name, StringComparer.OrdinalIgnoreCase));
    }
}
#endif
