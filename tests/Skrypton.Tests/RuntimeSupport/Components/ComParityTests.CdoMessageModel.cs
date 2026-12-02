#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_CdoMessageModel.vbs (as Windows, verified with cscript)
        /// </summary>
        [TestMethod] public void ComParity_CdoMessageModel() => RunParityScript();
    }
}
