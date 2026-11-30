#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_LogicAndComparison.vbs (issue #228)
        /// </summary>
        [TestMethod] public void ComParity_LogicAndComparison() => RunParityScript();
    }
}
