#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_FileSystemObjectDeleteForce.vbs - FileSystemObject Force and Attributes
        /// </summary>
        [TestMethod] public void ComParity_FileSystemObjectDeleteForce() => RunParityScript();
    }
}
