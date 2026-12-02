#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_IsDateOfNumbers.vbs (issue #376)
        /// </summary>
        [TestMethod] public void ComParity_IsDateOfNumbers() => RunParityScript();
    }
}
