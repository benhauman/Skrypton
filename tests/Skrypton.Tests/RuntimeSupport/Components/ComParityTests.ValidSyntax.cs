#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ValidSyntax.vbs (expected output captured with cscript) - valid VBScript that Skrypton rejected (issue #422 T1)
        /// </summary>
        [TestMethod] public void ComParity_ValidSyntax() => RunParityScript();
    }
}
