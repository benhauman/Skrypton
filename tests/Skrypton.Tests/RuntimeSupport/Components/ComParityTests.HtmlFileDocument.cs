#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_HtmlFileDocument.vbs (issue: coverage of htmlfile)
        /// </summary>
        [TestMethod] public void ComParity_HtmlFileDocument() => RunParityScript();
    }
}
