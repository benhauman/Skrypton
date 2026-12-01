using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using System;

namespace Skrypton.CSharpWriter.CodeTranslation
{
    public sealed class ScopedNameToken : NameToken
    {
        public ScopedNameToken(StringUpper contentUpper, int lineIndex, ScopeLocationOptions scopeLocation) : base(contentUpper, lineIndex)
        {
            if (!Enum.IsDefined(typeof(ScopeLocationOptions), scopeLocation))
                throw new ArgumentOutOfRangeException(nameof(scopeLocation));

            ScopeLocation = scopeLocation;
        }
        public ScopedNameToken(string content, int lineIndex, ScopeLocationOptions scopeLocation) : this(content.ToUpperX(), lineIndex, scopeLocation) { } // test

        /// <summary>
        /// A procedure of the script that is a Sub (not a Function): it has no value (used as one it is error 13, as VBScript)
        /// </summary>
        public ScopedNameToken(StringUpper contentUpper, int lineIndex, ScopeLocationOptions scopeLocation, bool isSub) : this(contentUpper, lineIndex, scopeLocation)
        {
            IsSub = isSub;
        }

        public bool IsSub { get; }

        public ScopeLocationOptions ScopeLocation { get; private set; }
    }
}
