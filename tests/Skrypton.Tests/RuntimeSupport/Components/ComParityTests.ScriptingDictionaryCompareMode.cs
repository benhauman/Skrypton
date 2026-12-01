#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_ScriptingDictionaryCompareMode.vbs - Scripting.Dictionary.CompareMode: 0, 1, 2, 3 and locale IDs (CompareMode Property:
        /// https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/comparemode-property)
        /// </summary>
        [TestMethod] public void ComParity_ScriptingDictionaryCompareMode() => RunParityScript();
    }
}
