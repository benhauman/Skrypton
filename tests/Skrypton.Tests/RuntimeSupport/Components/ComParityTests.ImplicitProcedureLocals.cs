#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ImplicitProcedureLocals.vbs (issue #226)
        /// </summary>
        [TestMethod] public void ComParity_ImplicitProcedureLocals() => RunParityScript();
    }
}
