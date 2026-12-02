#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ConstNamedLikeBuiltIn.vbs (issue #380)
        /// </summary>
        [TestMethod] public void ComParity_ConstNamedLikeBuiltIn() => RunParityScript();
    }
}
