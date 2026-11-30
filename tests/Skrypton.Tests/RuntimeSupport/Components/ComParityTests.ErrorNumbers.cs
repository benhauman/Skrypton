#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ErrorNumbers.vbs (issue #257)
        /// </summary>
        [TestMethod] public void ComParity_ErrorNumbers() => RunParityScript();
    }
}
