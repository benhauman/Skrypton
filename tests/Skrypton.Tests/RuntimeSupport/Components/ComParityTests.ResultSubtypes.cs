#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ResultSubtypes.vbs (issue #241)
        /// </summary>
        [TestMethod] public void ComParity_ResultSubtypes() => RunParityScript();
    }
}
