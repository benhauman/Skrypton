#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_StringFunctionsNull.vbs (issue #242)
        /// </summary>
        [TestMethod] public void ComParity_StringFunctionsNull() => RunParityScript();
    }
}
