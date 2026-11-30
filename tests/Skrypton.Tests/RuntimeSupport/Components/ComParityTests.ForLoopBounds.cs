#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ForLoopBounds.vbs (issue #247)
        /// </summary>
        [TestMethod] public void ComParity_ForLoopBounds() => RunParityScript();
    }
}
