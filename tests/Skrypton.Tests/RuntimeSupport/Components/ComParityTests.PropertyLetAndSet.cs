#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_PropertyLetAndSet.vbs (issue #386)
        /// </summary>
        [TestMethod] public void ComParity_PropertyLetAndSet() => RunParityScript();
    }
}
