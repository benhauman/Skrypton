#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ByRefVariableNamedLikeBuiltIn.vbs (issue #197)
        /// </summary>
        [TestMethod] public void ComParity_ByRefVariableNamedLikeBuiltIn() => RunParityScript();
    }
}
