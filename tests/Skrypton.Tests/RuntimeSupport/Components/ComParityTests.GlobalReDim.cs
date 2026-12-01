#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_GlobalReDim.vbs (issue #231)
        /// </summary>
        [TestMethod] public void ComParity_GlobalReDim() => RunParityScript();
    }
}
