#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_WithInLoops.vbs (issue #249)
        /// </summary>
        [TestMethod] public void ComParity_WithInLoops() => RunParityScript();
    }
}
