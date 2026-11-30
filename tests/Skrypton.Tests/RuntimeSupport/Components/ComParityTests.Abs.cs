#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Abs.vbs (issue #216)
        /// </summary>
        [TestMethod] public void ComParity_Abs() => RunParityScript();
    }
}
