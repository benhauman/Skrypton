#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_RegExpPatterns.vbs (issue #245)
        /// </summary>
        [TestMethod] public void ComParity_RegExpPatterns() => RunParityScript();
    }
}
