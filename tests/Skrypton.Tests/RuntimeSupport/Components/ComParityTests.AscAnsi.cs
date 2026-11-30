#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_AscAnsi.vbs (issue #237)
        /// </summary>
        [TestMethod] public void ComParity_AscAnsi() => RunParityScript();
    }
}
