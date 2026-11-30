#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ArrayCopy.vbs (issue #203)
        /// </summary>
        [TestMethod] public void ComParity_ArrayCopy() => RunParityScript();
    }
}
