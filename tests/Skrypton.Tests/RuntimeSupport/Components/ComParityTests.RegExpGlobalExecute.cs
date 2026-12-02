#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_RegExpGlobalExecute.vbs (issue #372)
        /// </summary>
        [TestMethod] public void ComParity_RegExpGlobalExecute() => RunParityScript();
    }
}
