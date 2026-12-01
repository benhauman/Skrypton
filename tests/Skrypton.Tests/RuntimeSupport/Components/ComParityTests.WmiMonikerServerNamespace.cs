#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_WmiMonikerServerNamespace.vbs - the server and the namespace of GetObject("winmgmts:...") and SWbemLocator.ConnectServer: the
        /// local computer and root\cimv2 are connected, an unknown server and an unknown namespace raise the errors of Windows (captured with cscript).
        /// WMI moniker: https://learn.microsoft.com/en-us/windows/win32/wmisdk/constructing-a-moniker-string
        /// </summary>
        [TestMethod] public void ComParity_WmiMonikerServerNamespace() => RunParityScript();
    }
}
