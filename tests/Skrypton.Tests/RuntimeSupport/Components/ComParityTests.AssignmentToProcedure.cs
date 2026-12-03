#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_AssignmentToProcedure.vbs (issue #405)
        /// </summary>
        [TestMethod] public void ComParity_AssignmentToProcedure() => RunParityScript();
    }
}
