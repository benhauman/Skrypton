#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Currency.vbs (issue #235)
        /// </summary>
        [TestMethod] public void ComParity_Currency() => RunParityScript();
    }
}
