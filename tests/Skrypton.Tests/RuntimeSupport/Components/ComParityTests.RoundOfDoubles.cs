#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_RoundOfDoubles.vbs (issue #397)
        /// </summary>
        [TestMethod] public void ComParity_RoundOfDoubles() => RunParityScript();
    }
}
