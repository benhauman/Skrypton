#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_SelectCase.vbs (issue #246)
        /// </summary>
        [TestMethod] public void ComParity_SelectCase() => RunParityScript();
    }
}
