#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_BuiltInNamesAsVariables.vbs (issue #197)
        /// </summary>
        [TestMethod] public void ComParity_BuiltInNamesAsVariables() => RunParityScript();
    }
}
