#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_OperatorsAndExponents.vbs (issue #218)
        /// </summary>
        [TestMethod] public void ComParity_OperatorsAndExponents() => RunParityScript();
    }
}
