using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.Tests.LegacyParser
{
    [TestClass]
    public class KeyWordTokenTests : TestBase
    {
        /// <summary>
        /// Every keyword of KnownTextResolver (must-handle, context-dependent, misc) is a KeyWordToken (it has an id) - WEND, RANDOMIZE, REM, PROPERTY,
        /// DEFAULT, ERROR and EXPLICIT were missing ("Unknown keyword": While..Wend and Randomize did not compile)
        /// </summary>
        [TestMethod]
        [DataRow("OPTION")]
        [DataRow("DIM")]
        [DataRow("REDIM")]
        [DataRow("PRESERVE")]
        [DataRow("PUBLIC")]
        [DataRow("PRIVATE")]
        [DataRow("IF")]
        [DataRow("THEN")]
        [DataRow("ELSE")]
        [DataRow("ELSEIF")]
        [DataRow("END")]
        [DataRow("WITH")]
        [DataRow("SUB")]
        [DataRow("FUNCTION")]
        [DataRow("CLASS")]
        [DataRow("EXIT")]
        [DataRow("SELECT")]
        [DataRow("CASE")]
        [DataRow("FOR")]
        [DataRow("EACH")]
        [DataRow("NEXT")]
        [DataRow("TO")]
        [DataRow("DO")]
        [DataRow("WHILE")]
        [DataRow("UNTIL")]
        [DataRow("LOOP")]
        [DataRow("WEND")]
        [DataRow("RANDOMIZE")]
        [DataRow("REM")]
        [DataRow("GET")]
        [DataRow("ERASE")]
        [DataRow("EXPLICIT")]
        [DataRow("PROPERTY")]
        [DataRow("DEFAULT")]
        [DataRow("STEP")]
        [DataRow("ERROR")]
        [DataRow("CALL")]
        [DataRow("LET")]
        [DataRow("SET")]
        [DataRow("NEW")]
        [DataRow("ON")]
        [DataRow("RESUME")]
        public void EveryKeywordHasAnId(string keyword)
        {
            Assert.AreEqual(keyword, new KeyWordToken(keyword, lineIndex1).Content); // an unknown keyword throws
        }
    }
}
