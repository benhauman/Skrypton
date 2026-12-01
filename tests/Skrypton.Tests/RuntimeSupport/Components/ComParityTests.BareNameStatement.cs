#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_BareNameStatement.vbs (issue #328)
        /// </summary>
        [TestMethod] public void ComParity_BareNameStatement() => RunParityScript();
    }
}
