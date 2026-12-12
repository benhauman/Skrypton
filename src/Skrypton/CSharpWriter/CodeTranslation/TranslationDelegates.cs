using System;
using System.Collections.Generic;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.CSharpWriter.CodeTranslation
{
    /// <summary>
    /// This must be responsible for translating any NameToken into a string that is legal for use as a C# identifier. It should not expect a null name
    /// reference and must never return a null value. It is responsible for returning consistent names regardless of the case of the input value, to deal
    /// with the fact that C# is case-sensitive and VBScript is not.
    /// </summary>
    public abstract class VBScriptNameRewriter
    {
        private readonly Dictionary<string, string> _classTypeNames = new Dictionary<string, string>(StringComparer.Ordinal);

        public abstract CSharpName RewriteVBScriptName(NameToken name);
        public abstract CSharpName RewriteVBScriptFunctionName(BuiltInFunctionToken name);

        /// <summary>
        /// The C# type of a class of the script has another name than the class (issue #422 F28, F29) - the class has the name of a type of the
        /// translated program or a member with its name; VBScript names it as the script does (SourceClassName)
        /// </summary>
        internal void RenameClassType(string rewrittenName, string typeName) => _classTypeNames[rewrittenName] = typeName;

        /// <summary>
        /// The name of the C# type of a class of the script, from the rewritten name of the class
        /// </summary>
        internal string ClassTypeName(string rewrittenName) => _classTypeNames.TryGetValue(rewrittenName, out string? typeName) ? typeName : rewrittenName;
    }
    /// <summary>
    /// During translation, temporary variables may be required. This delegate is responsible for returning names that are guaranteed to be unique. The
    /// mechanism for implementing this must work with the VBScriptNameRewriter mechanism since there must be no overlap in the returned values. If an
    /// optionalPrefix value is specified then the returned name must begin with this (if null is specified then it must be ignored). It is not expected
    /// that variables returned by this will be added to the ScopeAccessInformation, so they must be unique internally - meaning that no two calls to
    /// the method may return the same value - but can also ensure that the returned value do not clash with any variables that ARE in the data in
    /// the ScopeAccessInformation reference).
    /// </summary>
    public delegate CSharpName TempValueNameGenerator(CSharpName optionalPrefix, ScopeAccessInformation scopeAccessInformation);
}
