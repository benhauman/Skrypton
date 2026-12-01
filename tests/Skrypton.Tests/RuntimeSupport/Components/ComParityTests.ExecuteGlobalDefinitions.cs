#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ExecuteGlobalDefinitions.vbs (issue #256)
        /// </summary>
        [TestMethod] public void ComParity_ExecuteGlobalDefinitions() => RunParityScript();
    }
}
