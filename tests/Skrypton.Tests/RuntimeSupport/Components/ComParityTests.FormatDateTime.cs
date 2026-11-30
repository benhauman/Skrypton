#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_FormatDateTime.vbs (issue #239)
        /// </summary>
        [TestMethod] public void ComParity_FormatDateTime() => RunParityScript();
    }
}
