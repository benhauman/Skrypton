#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_MePrivateMembers.vbs (issue #244)
        /// </summary>
        [TestMethod] public void ComParity_MePrivateMembers() => RunParityScript();
    }
}
