#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_InternetExplorerMembers.vbs (issue: coverage of InternetExplorer.Application)
        /// </summary>
        [TestMethod] public void ComParity_InternetExplorerMembers() => RunParityScript();
    }
}
