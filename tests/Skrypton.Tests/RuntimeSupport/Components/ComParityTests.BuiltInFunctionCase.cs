#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_BuiltInFunctionCase.vbs (issue #251)
        /// </summary>
        [TestMethod] public void ComParity_BuiltInFunctionCase() => RunParityScript();
    }
}
