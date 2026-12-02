#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_KeywordNamedMembersOfIndexedClass.vbs (issue #385)
        /// </summary>
        [TestMethod] public void ComParity_KeywordNamedMembersOfIndexedClass() => RunParityScript();
    }
}
