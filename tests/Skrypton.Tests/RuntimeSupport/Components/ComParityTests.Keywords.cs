#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Keywords.vbs: While..Wend, Randomize, Rem did not compile ("Unknown keyword")
        /// </summary>
        [TestMethod] public void ComParity_Keywords() => RunParityScript();
    }
}
