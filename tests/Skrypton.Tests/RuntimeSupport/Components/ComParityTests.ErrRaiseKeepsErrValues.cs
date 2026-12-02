#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ErrRaiseKeepsErrValues.vbs (issue #373)
        /// </summary>
        [TestMethod] public void ComParity_ErrRaiseKeepsErrValues() => RunParityScript();
    }
}
