#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ErrSourceDescription.vbs (issue #258)
        /// </summary>
        [TestMethod] public void ComParity_ErrSourceDescription() => RunParityScript();
    }
}
