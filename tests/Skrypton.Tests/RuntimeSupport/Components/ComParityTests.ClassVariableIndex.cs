#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ClassVariableIndex.vbs (issue #210)
        /// </summary>
        [TestMethod] public void ComParity_ClassVariableIndex() => RunParityScript();
    }
}
