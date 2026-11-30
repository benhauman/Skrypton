#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ErrAssignment.vbs (issue #252)
        /// </summary>
        [TestMethod] public void ComParity_ErrAssignment() => RunParityScript();
    }
}
