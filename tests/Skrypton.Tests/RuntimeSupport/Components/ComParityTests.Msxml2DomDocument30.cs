#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Msxml2DomDocument30.vbs
        /// </summary>
        [TestMethod] public void ComParity_Msxml2DomDocument30() => RunParityScript();
    }
}
