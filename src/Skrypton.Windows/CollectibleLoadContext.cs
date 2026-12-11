#if !NETFRAMEWORK
using System.Reflection;
using System.Runtime.Loader;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows
{
    /// <summary>
    /// A collectible AssemblyLoadContext of one compiled program (issues #190, #415): unloaded when the version is released or the verification is done
    /// </summary>
    internal sealed class CollectibleLoadContext : AssemblyLoadContext
    {
        // the dependencies of the program (Skrypton, the runtime) come from the load context that loaded Skrypton
        private static readonly AssemblyLoadContext SkryptonLoadContext = GetLoadContext(typeof(IHostCodeLoadContext).Assembly) ?? Default;

        public CollectibleLoadContext(string name)
            : base(name, isCollectible: true)
        {
        }

        protected override Assembly? Load(AssemblyName assemblyName) => SkryptonLoadContext.LoadFromAssemblyName(assemblyName);
    }
}
#endif
