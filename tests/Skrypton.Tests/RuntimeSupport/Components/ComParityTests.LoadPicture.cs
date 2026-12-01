#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_LoadPicture.vbs - VBScript in a Nutshell (O'Reilly), LoadPicture Function: https://www.oreilly.com/library/view/vbscript-in-a/1565927206/re128.html
        /// </summary>
        [TestMethod] public void ComParity_LoadPicture() => RunParityScript();
    }
}
