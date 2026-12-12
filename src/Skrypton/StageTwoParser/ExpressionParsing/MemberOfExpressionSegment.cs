using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.StageTwoParser.Tokens;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.StageTwoParser.ExpressionParsing
{
    /// <summary>
    /// A member of the value of an expression that is not a name: "(New C).P", "(o.F(1)).P", "(New C).F(2).G" - the members are called on the value
    /// of the target, as the members of a CallSetExpressionSegment after its first one (issue #422 F50: it was "Expressions with multiple segments")
    /// </summary>
    public sealed class MemberOfExpressionSegment : IExpressionSegment
    {
        public MemberOfExpressionSegment(IExpressionSegment target, IEnumerable<CallSetItemExpressionSegment> members)
        {
            Target = target ?? throw new ArgumentNullException(nameof(target));
            if (members == null)
                throw new ArgumentNullException(nameof(members));
            Members = members.ToList().AsReadOnly();
            if (Members.Count == 0)
                throw new ArgumentException("There must be at least one member", nameof(members));
            if (Members.Any(m => m == null))
                throw new ArgumentException("Null reference encountered in members set", nameof(members));
        }

        /// <summary>
        /// The expression whose value has the members (a bracketed expression, New)
        /// </summary>
        public IExpressionSegment Target { get; }

        /// <summary>
        /// The members that are called on the value of the target, one after another - never empty
        /// </summary>
        public IReadOnlyList<CallSetItemExpressionSegment> Members { get; }

        public int LineIndex => Target.LineIndex;

        public IEnumerable<IToken> AllTokens
        {
            get
            {
                var tokens = new List<IToken> { new OpenBrace(Target.LineIndex) };
                tokens.AddRange(Target.AllTokens);
                tokens.Add(new CloseBrace(Target.LineIndex));
                foreach (CallSetItemExpressionSegment member in Members)
                {
                    tokens.Add(new MemberAccessorToken(false, member.LineIndex));
                    tokens.AddRange(((IExpressionSegment)member).AllTokens);
                }
                return tokens;
            }
        }

        public string RenderedContent => string.Join("", AllTokens.Select(t => (t is StringToken) ? ("\"" + t.Content.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"") : t.Content));

        public override string ToString() => base.ToString() + ":" + RenderedContent;
    }
}
