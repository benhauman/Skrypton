#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_PropertyParameters.vbs (issue #248)
        /// </summary>
        [TestMethod] public void ComParity_PropertyParameters() => RunParityScript();
    }
}
