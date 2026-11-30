#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Arithmetic.vbs (issue #219)
        /// </summary>
        [TestMethod] public void ComParity_Arithmetic() => RunParityScript();
    }
}
