#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ConstStringEscapes.vbs (issue #378)
        /// </summary>
        [TestMethod] public void ComParity_ConstStringEscapes() => RunParityScript();
    }
}
