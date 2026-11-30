#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Constants.vbs (issue #243)
        /// </summary>
        [TestMethod] public void ComParity_Constants() => RunParityScript();
    }
}
