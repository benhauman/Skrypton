#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_FixedDynamicArrays.vbs (issue #232)
        /// </summary>
        [TestMethod] public void ComParity_FixedDynamicArrays() => RunParityScript();
    }
}
