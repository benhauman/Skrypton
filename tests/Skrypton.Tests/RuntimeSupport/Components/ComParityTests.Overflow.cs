#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Overflow.vbs (issue #236)
        /// </summary>
        [TestMethod] public void ComParity_Overflow() => RunParityScript();
    }
}
