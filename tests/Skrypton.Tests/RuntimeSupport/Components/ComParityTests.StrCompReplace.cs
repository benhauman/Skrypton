#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_StrCompReplace.vbs (issue #222)
        /// </summary>
        [TestMethod] public void ComParity_StrCompReplace() => RunParityScript();
    }
}
