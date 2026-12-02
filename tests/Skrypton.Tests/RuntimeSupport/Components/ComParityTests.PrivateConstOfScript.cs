#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_PrivateConstOfScript.vbs (issue #379)
        /// </summary>
        [TestMethod] public void ComParity_PrivateConstOfScript() => RunParityScript();
    }
}
