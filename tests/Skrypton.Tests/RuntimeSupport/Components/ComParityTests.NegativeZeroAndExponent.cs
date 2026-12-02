#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_NegativeZeroAndExponent.vbs (issue #375)
        /// </summary>
        [TestMethod] public void ComParity_NegativeZeroAndExponent() => RunParityScript();
    }
}
