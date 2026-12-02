#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ComparisonNumberString.vbs (issue #371)
        /// </summary>
        [TestMethod] public void ComParity_ComparisonNumberString() => RunParityScript();
    }
}
