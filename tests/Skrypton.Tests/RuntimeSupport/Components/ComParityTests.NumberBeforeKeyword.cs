#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_NumberBeforeKeyword.vbs (issue #404)
        /// </summary>
        [TestMethod] public void ComParity_NumberBeforeKeyword() => RunParityScript();
    }
}
