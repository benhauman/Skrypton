#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_TextStreamWriteValues.vbs (issue #374)
        /// </summary>
        [TestMethod] public void ComParity_TextStreamWriteValues() => RunParityScript();
    }
}
