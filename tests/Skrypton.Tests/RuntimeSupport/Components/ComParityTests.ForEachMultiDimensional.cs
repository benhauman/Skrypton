#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ForEachMultiDimensional.vbs (issue #230)
        /// </summary>
        [TestMethod] public void ComParity_ForEachMultiDimensional() => RunParityScript();
    }
}
