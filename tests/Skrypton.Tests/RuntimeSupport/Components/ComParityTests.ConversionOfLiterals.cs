#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ConversionOfLiterals.vbs (issue #199)
        /// </summary>
        [TestMethod] public void ComParity_ConversionOfLiterals() => RunParityScript();
    }
}
