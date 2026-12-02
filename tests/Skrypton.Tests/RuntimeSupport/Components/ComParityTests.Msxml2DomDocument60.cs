#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Msxml2DomDocument60.vbs
        /// </summary>
        [TestMethod] public void ComParity_Msxml2DomDocument60() => RunParityScript();
    }
}
