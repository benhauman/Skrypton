#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_HtmlFileColors.vbs (issue: coverage of htmlfile)
        /// </summary>
        [TestMethod] public void ComParity_HtmlFileColors() => RunParityScript();
    }
}
