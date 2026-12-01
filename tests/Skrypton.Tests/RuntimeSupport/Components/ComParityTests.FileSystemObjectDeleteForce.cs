#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_FileSystemObjectDeleteForce.vbs - FileSystemObject Force and Attributes. Windows only: on Linux and macOS .NET reads the
        /// ReadOnly attribute from the write permission, and a user that may write anyway (root, as on the CI agent) never sees a read-only file
        /// </summary>
        [TestMethod]
        [OSCondition(OperatingSystems.Windows)]
        public void ComParity_FileSystemObjectDeleteForce() => RunParityScript();
    }
}
