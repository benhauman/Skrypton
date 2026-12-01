#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ADODBStreamCommandConnection.vbs (expected output captured with cscript)
        /// </summary>
        [TestMethod] public void ComParity_ADODBStreamCommandConnection() => RunParityScript();
    }
}
