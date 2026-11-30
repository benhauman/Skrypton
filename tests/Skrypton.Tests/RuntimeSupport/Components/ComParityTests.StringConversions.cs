#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_StringConversions.vbs (issue #240)
        /// </summary>
        [TestMethod] public void ComParity_StringConversions() => RunParityScript();
    }
}
