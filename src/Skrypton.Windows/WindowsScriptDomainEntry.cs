using System;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows
{
    /// <summary>
    /// The entry of the copy of Skrypton.Windows inside a script domain (issue #457) - not for consumers: the script domain service of
    /// WindowsRuntimeHost starts an engine in its domain through it, by name (on .NET through the copy in the load context, on the .NET Framework
    /// through AppDomain.DoCallBack). It builds the runtime host there (WindowsRuntimeHostSetup) and passes the start to the copy of Skrypton.
    /// </summary>
    public static class WindowsScriptDomainEntry
    {
        /// <summary>
        /// The channel of a new engine in this domain: engineStart from the EagerScriptEngine of the host, runtimeHostDescription of
        /// WindowsRuntimeHostSetup.Describe
        /// </summary>
        public static Func<string, object?[], object?[]> CreateEngineChannel(object?[] engineStart, object?[] runtimeHostDescription) =>
            ScriptDomainEntry.CreateEngineChannel(engineStart, runtimeHostDescription, WindowsRuntimeHost.FromDescription, ScriptDomainExceptions.Write);
#if NETFRAMEWORK

        internal const string StartKey = "Skrypton.ScriptDomain.Start";
        internal const string HostKey = "Skrypton.ScriptDomain.Host";
        internal const string ChannelKey = "Skrypton.ScriptDomain.Channel";

        /// <summary>
        /// AppDomain.DoCallBack of ScriptDomain.OpenChannel: the arguments and the channel go through the data of the AppDomain
        /// </summary>
        internal static void CreateEngineChannelInCurrentDomain()
        {
            AppDomain domain = AppDomain.CurrentDomain;
            domain.SetData(ChannelKey, CreateEngineChannel((object?[])domain.GetData(StartKey), (object?[])domain.GetData(HostKey)));
        }
#endif
    }
}
