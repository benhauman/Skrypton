#if !NETFRAMEWORK
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.Loader;

namespace Skrypton.Windows
{
    /// <summary>
    /// The collectible AssemblyLoadContext of an IsolatedScriptDomain (issue #419): its own copy of Skrypton, Skrypton.Windows and Roslyn (from the
    /// application base of the setup), so that their statics and caches go with the context; every other assembly (the runtime, the types of the
    /// host objects) comes from the load context of the creating domain, so the host types keep their identity.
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
            try
            {
                return _creatingContext.LoadFromAssemblyName(assemblyName);
            }
            catch (FileNotFoundException)
            {
                return null; // the default resolution (eg. the satellite assemblies of a culture that has none)
            }
        }
    }
}
#endif
