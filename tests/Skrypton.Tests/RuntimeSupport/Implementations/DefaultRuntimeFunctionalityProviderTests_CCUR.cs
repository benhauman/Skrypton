
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Exceptions;
//#using Xunit#;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    [TestClass] // public static partial class DefaultRuntimeFunctionalityProviderTests
                //{
    public class CCUR : TestBase
    {
        [TestMethod]
        public void JustBeforePositiveOverflow()
        {
            myAssert.AreEqual(
                VBScriptConstants.MaxCurrencyValue,
                DefaultRuntimeSupportClassFactoryInstance.Get().CCUR(VBScriptConstants.MaxCurrencyValue)
            );
        }

        [TestMethod]
        public void PositiveOverflow()
        {
            myAssert.Throws<VBScriptOverflowException>(() =>
            {
                DefaultRuntimeSupportClassFactoryInstance.Get().CCUR(VBScriptConstants.MaxCurrencyValue + 0.0001m); // + 0.000001 rounds to the largest Currency, as with cscript (issue #235)
            });
        }

        [TestMethod]
        public void JustBeforeNegativeOverflow()
        {
            myAssert.AreEqual(
                VBScriptConstants.MinCurrencyValue,
                DefaultRuntimeSupportClassFactoryInstance.Get().CCUR(VBScriptConstants.MinCurrencyValue)
            );
        }

        [TestMethod]
        public void NegativeOverflow()
        {
            myAssert.Throws<VBScriptOverflowException>(() =>
                {
                    DefaultRuntimeSupportClassFactoryInstance.Get().CCUR(VBScriptConstants.MinCurrencyValue - 0.0001m);
                });
        }
    }
    //}
}
