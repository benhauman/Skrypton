using System.Collections.Generic;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The host service that checks the compiled program of IEagerScriptEngine.VerifyCode in a code load context of its own, which it unloads after
    /// the check (issue #415) - the program is never loaded into the context of the host. Skrypton.Windows registers one: on the .NET Framework a
    /// verification AppDomain, on .NET a collectible AssemblyLoadContext. Without a registration VerifyCode compiles and emits the program but does
    /// not load it.
    /// </summary>
    public interface IHostCodeVerificationHostService
    {
        /// <summary>
        /// Load the compiled program (its image and its portable PDB) into a context of its own, check that its types load and its methods compile
        /// to native code, then unload that context. Returns the problems found (empty if there are none); no code of the program runs.
        /// </summary>
        IReadOnlyList<string> Verify(string name, byte[] assemblyImage, byte[] symbols);
    }
}
