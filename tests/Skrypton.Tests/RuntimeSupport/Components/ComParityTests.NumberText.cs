#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_NumberText.vbs (issue #234)
        /// </summary>
        [TestMethod] public void ComParity_NumberText() => RunParityScript();
    }
}
