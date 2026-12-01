#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// ComParity_SetLocale.vbs - SetLocale / GetLocale
        /// </summary>
        [TestMethod] public void ComParity_SetLocale() => RunParityScript();
    }
}
