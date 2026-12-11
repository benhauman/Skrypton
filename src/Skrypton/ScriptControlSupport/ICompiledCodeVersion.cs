using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The compiled version behind a CompiledCodeHandle (issue #419): the version of the process-wide cache of EagerScriptEngine, or a version that
    /// lives elsewhere - eg. in the isolated domain of Skrypton.Windows' IsolatedScriptEngine. CompiledCodeHandle makes it thread-safe and releases it
    /// once.
    /// </summary>
    public interface ICompiledCodeVersion
    {
        /// <summary>
        /// The cache key of the version (see CompiledCodeHandle.Key)
        /// </summary>
        string Key { get; }

        /// <summary>
        /// Whether CompileCode reused the version (see CompiledCodeHandle.Reused)
        /// </summary>
        bool Reused { get; }

        /// <summary>
        /// The Subs and Functions of the compiled script
        /// </summary>
        Procedures Procedures { get; }

        /// <summary>
        /// A new engine of this version in phase 4 (CompiledCodeHandle.CreateEngine)
        /// </summary>
        IEagerScriptEngine CreateEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger);

        /// <summary>
        /// Called once, when the handle is disposed: the version is released once the last engine created from it is disposed too
        /// </summary>
        void Release();
    }
}
