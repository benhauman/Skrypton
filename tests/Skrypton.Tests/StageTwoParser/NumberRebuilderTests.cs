using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.StageTwoParser.TokenCombining.NumberRebuilding;
using Skrypton.StageTwoParser.Tokens;
using Skrypton.Tests.Shared;
using Skrypton.Tests.Shared.Comparers;
//#using Xunit#;

namespace Skrypton.Tests.StageTwoParser
{
    [TestClass]
    public class NumberRebuilderTests : TestBase
    {
        [TestMethod]
        public void NegativeOne()
        {
            myAssert.AreEqual(
                [
                    new NumericValueToken("-1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void BracketedNegativeOne()
        {
            myAssert.AreEqual(
                [
                    new OpenBrace(lineIndex1),
                    new NumericValueToken("-1", lineIndex1),
                    new CloseBrace(lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new OpenBrace(lineIndex1),
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("1", lineIndex1),
                        new CloseBrace(lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void PointOne()
        {
            myAssert.AreEqual(
                [
                    new NumericValueToken(".1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void OnePointOne()
        {
            myAssert.AreEqual(
                [
                    new NumericValueToken("1.1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new NumericValueToken("1", lineIndex1),
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void NegativeOnePointOne()
        {
            myAssert.AreEqual(
                [
                    new NumericValueToken("-1.1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("1", lineIndex1),
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void NegativePointOne()
        {
            myAssert.AreEqual(
                [
                    new NumericValueToken("-.1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new OperatorToken("-", lineIndex1),
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void OnePlusNegativeOne()
        {
            myAssert.AreEqual(
                [
                    new NumericValueToken("1", lineIndex1),
                    new OperatorToken("+", lineIndex1),
                    new NumericValueToken("-1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new NumericValueToken("1", lineIndex1),
                        new OperatorToken("+", lineIndex1),
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void NegativeOneAsNonBracketedArgument()
        {
            myAssert.AreEqual(
                [
                    new NameToken("fnc", lineIndex1),
                    new NumericValueToken("1.1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new NameToken("fnc", lineIndex1),
                        new NumericValueToken("1", lineIndex1),
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void PointOneAsNonBracketedArgument()
        {
            myAssert.AreEqual(
                [
                    new NameToken("fnc", lineIndex1),
                    new NumericValueToken(".1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new NameToken("fnc", lineIndex1),
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        [TestMethod]
        public void ForLoopWithNegativeConstraints()
        {
            myAssert.AreEqual(
                [
                    new KeyWordToken("FOR", lineIndex1),
                    new NameToken("i", lineIndex1),
                    new ComparisonOperatorToken(OperatorKind.Equal, "=", lineIndex1),
                    new NumericValueToken("-1", lineIndex1),
                    new KeyWordToken("TO", lineIndex1),
                    new NumericValueToken("-4", lineIndex1),
                    new KeyWordToken("STEP", lineIndex1),
                    new NumericValueToken("-1", lineIndex1)
                ],
                NumberRebuilder.Rebuild(
                    [
                        new KeyWordToken("FOR", lineIndex1),
                        new NameToken("i", lineIndex1),
                        new ComparisonOperatorToken(OperatorKind.Equal, "=", lineIndex1),
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("1", lineIndex1),
                        new KeyWordToken("TO", lineIndex1),
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("4", lineIndex1),
                        new KeyWordToken("STEP", lineIndex1),
                        new OperatorToken("-", lineIndex1),
                        new NumericValueToken("1", lineIndex1)
                    ]
                ),
                new TokenSetComparer()
            );
        }

        /// <summary>
        /// When NameTokens are prefixed with a MemberAccessorOrDecimalPointToken, this is presumably because the content is wrapped in a "WITH" statement
        /// that will resolve the property / method access. As such, it shouldn't be assumed that a trailing dot is always a decimal point.
        /// </summary>
        [TestMethod]
        public void DoNotTryToTreatMemberSeparatorRelyUponWithKeywordAsDecimalPoint()
        {
            myAssert.AreEqual(
                [
                    new MemberAccessorToken(hasLeadingWhiteSpace: false, lineIndex1),
                    new NameToken("Name", lineIndex1),
                ],
                NumberRebuilder.Rebuild(
                    [
                        new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1),
                        new NameToken("Name", lineIndex1),
                    ]
                ),
                new TokenSetComparer()
            );
        }

        /// <summary>
        /// Issue #464: the time of a rebuild is linear in the tokens - it copied the rest of the tokens for each token, which took 1.7 s for a script
        /// of 30 k tokens (and about a minute for these 200 k); now it takes some milliseconds
        /// </summary>
        [TestMethod]
        public void ManyTokensAreRebuiltInLinearTime()
        {
            List<IToken> tokens = new List<IToken>();
            for (int i = 0; i < 25000; i++)
            {
                // a.b = -1 + .5
                tokens.Add(new NameToken("a", lineIndex1));
                tokens.Add(new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: false, lineIndex1));
                tokens.Add(new NameToken("b", lineIndex1));
                tokens.Add(new ComparisonOperatorToken(OperatorKind.Equal, "=", lineIndex1));
                tokens.Add(new OperatorToken("-", lineIndex1));
                tokens.Add(new NumericValueToken("1", lineIndex1));
                tokens.Add(new OperatorToken("+", lineIndex1));
                tokens.Add(new MemberAccessorOrDecimalPointToken(".", hasLeadingWhiteSpace: true, lineIndex1));
            }
            System.Diagnostics.Stopwatch stopwatch = System.Diagnostics.Stopwatch.StartNew();
            IReadOnlyCollection<IToken> rebuilt = NumberRebuilder.Rebuild(tokens);
            stopwatch.Stop();
            Assert.HasCount(tokens.Count - 25000, rebuilt, "-1 is one token");
            Assert.IsLessThan(5000, stopwatch.ElapsedMilliseconds, "linear time");
        }
    }
}
