#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_DateFractionOfASecond.vbs (issue #401)
        /// </summary>
        [TestMethod] public void ComParity_DateFractionOfASecond() => RunParityScript();
    }
}
