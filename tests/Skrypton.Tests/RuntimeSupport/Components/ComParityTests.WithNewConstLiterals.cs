#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_WithNewConstLiterals.vbs (issue #254)
        /// </summary>
        [TestMethod] public void ComParity_WithNewConstLiterals() => RunParityScript();
    }
}
