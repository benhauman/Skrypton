#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_GetUILanguage.vbs (issue #381)
        /// </summary>
        [TestMethod] public void ComParity_GetUILanguage() => RunParityScript();
    }
}
