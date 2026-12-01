#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_DateDiffIntervals.vbs (issue #255)
        /// </summary>
        [TestMethod] public void ComParity_DateDiffIntervals() => RunParityScript();
    }
}
