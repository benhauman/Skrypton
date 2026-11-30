#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ForEachByRefParameter.vbs (issue #198)
        /// </summary>
        [TestMethod] public void ComParity_ForEachByRefParameter() => RunParityScript();
    }
}
