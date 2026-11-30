#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_DateSerial.vbs (issue #238)
        /// </summary>
        [TestMethod] public void ComParity_DateSerial() => RunParityScript();
    }
}
