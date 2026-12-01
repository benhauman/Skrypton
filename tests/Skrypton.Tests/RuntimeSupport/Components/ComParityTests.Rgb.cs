#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Rgb.vbs - RGB (MSDN, VBScript in a Nutshell)
        /// </summary>
        [TestMethod] public void ComParity_Rgb() => RunParityScript();
    }
}
