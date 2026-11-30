#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_NestedSingleLineIf.vbs (issue #224)
        /// </summary>
        [TestMethod] public void ComParity_NestedSingleLineIf() => RunParityScript();
    }
}
