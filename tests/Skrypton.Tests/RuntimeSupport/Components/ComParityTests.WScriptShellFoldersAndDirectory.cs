#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_WScriptShellFoldersAndDirectory.vbs - WshShell.CurrentDirectory and SpecialFolders; VBScript in a Nutshell 2nd ed. (O'Reilly), 7.4 The WSH
        /// Object Model: https://www.oreilly.com/library/view/vbscript-in-a/0596004885/ch07s04.html
        /// </summary>
        [TestMethod] public void ComParity_WScriptShellFoldersAndDirectory() => RunParityScript();
    }
}
