#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_OmittedArguments.vbs (issue #284)
        /// </summary>
        [TestMethod] public void ComParity_OmittedArguments() => RunParityScript();
    }
}
