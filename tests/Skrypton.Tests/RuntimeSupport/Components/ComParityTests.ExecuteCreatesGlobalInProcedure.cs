#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ExecuteCreatesGlobalInProcedure.vbs (issue #256)
        /// </summary>
        [TestMethod] public void ComParity_ExecuteCreatesGlobalInProcedure() => RunParityScript();
    }
}
