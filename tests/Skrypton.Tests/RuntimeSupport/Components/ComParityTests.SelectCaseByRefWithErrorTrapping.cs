#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_SelectCaseByRefWithErrorTrapping.vbs (issue #382)
        /// </summary>
        [TestMethod] public void ComParity_SelectCaseByRefWithErrorTrapping() => RunParityScript();
    }
}
