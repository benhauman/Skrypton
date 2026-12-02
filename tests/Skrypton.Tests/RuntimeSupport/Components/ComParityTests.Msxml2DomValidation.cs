#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_Msxml2DomValidation.vbs (issue: coverage of Msxml2.DOMDocument)
        /// </summary>
        [TestMethod] public void ComParity_Msxml2DomValidation() => RunParityScript();
    }
}
