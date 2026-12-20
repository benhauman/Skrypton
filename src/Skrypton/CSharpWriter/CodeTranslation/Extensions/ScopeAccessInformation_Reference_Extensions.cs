using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.CSharpWriter.Lists;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.CompilerServices;

namespace Skrypton.CSharpWriter.CodeTranslation.Extensions
{
    internal static class ScopeAccessInformationReferenceExtensions
    {
        private static readonly ScopeLocationOptions[] PossibleScopes =
        [
            ScopeLocationOptions.WithinFunctionOrPropertyOrWith,
            ScopeLocationOptions.WithinClass,
            ScopeLocationOptions.OutermostScope
        ];

        /// <summary>
        /// The classes, functions, properties, constants and variables of a scope by their C# name: the first of each name in this order, for each scope
        /// location - the lookup of each reference went through all of them (quadratic in the size of a script, issue #464). The names are taken in the
        /// order of before and only as far as a lookup needs them: the name rewriter keeps the casing of the first name of a kind that it is asked for.
        /// The lists of a scope do not change (a new scope has new lists), so the index is kept with the list of the variables and built again when another
        /// list or rewriter comes.
        /// </summary>
        private sealed class ScopedNames
        {
            private static readonly ConditionalWeakTable<NonNullImmutableList<ScopedNameToken>, Holder> Indexes = new ConditionalWeakTable<NonNullImmutableList<ScopedNameToken>, Holder>();

            private readonly ScopeAccessInformation _scope;
            private readonly VBScriptNameRewriter _nameRewriter;
            private readonly Dictionary<ScopeLocationOptions, Location> _locations = new Dictionary<ScopeLocationOptions, Location>();

            private ScopedNames(ScopeAccessInformation scope, VBScriptNameRewriter nameRewriter)
            {
                _scope = scope;
                _nameRewriter = nameRewriter;
                Add(scope.Classes, ReferenceTypeOptions.Class);
                Add(scope.Functions, ReferenceTypeOptions.Function);
                Add(scope.Properties, ReferenceTypeOptions.Property);
                Add(scope.Constants, ReferenceTypeOptions.Constant);
                Add(scope.Variables, ReferenceTypeOptions.Variable);
            }

            internal static ScopedNames Of(ScopeAccessInformation scope, VBScriptNameRewriter nameRewriter)
            {
                Holder holder = Indexes.GetValue(scope.Variables, _ => new Holder());
                lock (holder)
                {
                    ScopedNames? names = holder.Names;
                    if ((names == null) || !names.IsFor(scope, nameRewriter))
                        holder.Names = names = new ScopedNames(scope, nameRewriter);
                    return names;
                }
            }

            internal bool TryGet(ScopeLocationOptions location, string name, out ReferenceTypeOptions referenceType)
            {
                referenceType = default;
                if (!_locations.TryGetValue(location, out Location? names))
                    return false;
                lock (names)
                {
                    if (names.Seen.TryGetValue(name, out referenceType))
                        return true;
                    while (names.Next < names.Tokens.Count)
                    {
                        (ScopedNameToken token, ReferenceTypeOptions type) = names.Tokens[names.Next++];
                        string key = _nameRewriter.GetMemberAccessTokenName(token);
                        if (!names.Seen.ContainsKey(key))
                            names.Seen.Add(key, type); // the first one, as before
                        if (key == name)
                        {
                            referenceType = names.Seen[key];
                            return true;
                        }
                    }
                    return false;
                }
            }

            private bool IsFor(ScopeAccessInformation scope, VBScriptNameRewriter nameRewriter) =>
                (nameRewriter == _nameRewriter) && (scope.Classes == _scope.Classes) && (scope.Functions == _scope.Functions) && (scope.Properties == _scope.Properties)
                && (scope.Constants == _scope.Constants) && (scope.Variables == _scope.Variables);

            private void Add(NonNullImmutableList<ScopedNameToken> tokens, ReferenceTypeOptions referenceType)
            {
                foreach (ScopedNameToken token in tokens)
                {
                    if (!_locations.TryGetValue(token.ScopeLocation, out Location? names))
                        _locations.Add(token.ScopeLocation, names = new Location());
                    names.Tokens.Add((token, referenceType));
                }
            }

            private sealed class Location
            {
                internal List<(ScopedNameToken Token, ReferenceTypeOptions Type)> Tokens { get; } = new List<(ScopedNameToken Token, ReferenceTypeOptions Type)>();

                internal Dictionary<string, ReferenceTypeOptions> Seen { get; } = new Dictionary<string, ReferenceTypeOptions>(StringComparer.Ordinal);

                internal int Next { get; set; }
            }

            private sealed class Holder
            {
                internal ScopedNames? Names { get; set; }
            }
        }

        public static bool IsDeclaredReference(this ScopeAccessInformation scopeInformation, NameToken target, VBScriptNameRewriter nameRewriter)
        {
            if (scopeInformation == null)
                throw new ArgumentNullException(nameof(scopeInformation));
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));

            // TargetCurrentClassToken indicates a "Me" reference, which is always valid - TODO: Move this into TryToGetDeclaredReferenceDetails?
            if (target is TargetCurrentClassToken)
                return true;

            return TryToGetDeclaredReferenceDetails(scopeInformation, target, nameRewriter) != null;
        }

        /// <summary>
        /// Get the name of the containing reference where applicable. For outermost scope variable references, the target container will be the reference to the
        /// outer most scope (aka. Global References) instance. For undeclared variables, it will be the Environment References instance when in the outermost scope
        /// but undeclared variables within functions or properties are implicitly declared within that function or property, and so need no target container to be
        /// specified. This will return null if no container is required to locate the specified target.
        /// </summary>
        public static CSharpName? GetNameOfTargetContainerIfAnyRequired(
            this ScopeAccessInformation scopeAccessInformation,
            AtomToken target,
            CSharpName envRefName,
            CSharpName outerRefName,
            VBScriptNameRewriter nameRewriter)
        {
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (envRefName == null)
                throw new ArgumentNullException(nameof(envRefName));
            if (outerRefName == null)
                throw new ArgumentNullException(nameof(outerRefName));
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));

            // TargetCurrentClassToken indicates a "Me" reference, which never requires a target container - it is always valid where it is (even in the
            // outermost scope, VBScript doesn't require that "Me" be used only within a VBScript class)
            if (target is TargetCurrentClassToken)
                return null;

            // Similarly, if the target is a NameToken that comes from content that was partially processed and then rewritten then we can assume that
            // it does not need any target-container logic re-applying
            if (target is ProcessedNameToken)
                return null;
            if (target is BuiltInValueToken)
                return null; // Nothing in Nothing.Foo (issue #254)

            var rewrittenTargetName = target is NameToken targetNameToken ? nameRewriter.RewriteVBScriptName(targetNameToken).Name : nameRewriter.RewriteVBScriptFunctionName((BuiltInFunctionToken)target).Name;
            var targetReferenceDetailsIfAvailable = scopeAccessInformation.TryToGetDeclaredReferenceDetails(target, nameRewriter);
            if (targetReferenceDetailsIfAvailable == null)
            {
                if (scopeAccessInformation.ScopeDefiningParent.Scope == ScopeLocationOptions.WithinFunctionOrPropertyOrWith)
                {
                    // If an undeclared variable is accessed within a function (or property) then it is treated as if it was declared to be restricted
                    // to the current scope, so the nameOfTargetContainerIfRequired should be null in this case (this means that the UndeclaredVariables
                    // data returned from this process should be translated into locally-scoped DIM statements at the top of the function / property).
                    return null;
                }
                return envRefName;
            }
            else if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.ExternalDependency)
                return envRefName;
            else if (targetReferenceDetailsIfAvailable.ScopeLocation == ScopeLocationOptions.OutermostScope)
            {
                // 2014-01-06 DWR: Used to only apply this logic if the target reference was in the OutermostScope and we were currently inside a
                // class but I'm restructuring the outer scope so that declared variables and functions are inside a class that the outermost scope
                // references in an identical manner to the class functions (and properties) so the outerRefName should used every time that an
                // OutermostScope reference is accessed
                return outerRefName;
            }
            return null;
        }

        /// <summary>
        /// Try to retrieve information about a name token. If there is nothing matching it in the current scope then null will be returned.
        /// </summary>
        public static DeclaredReferenceDetails? TryToGetDeclaredReferenceDetails(
            this ScopeAccessInformation scopeInformation,
            AtomToken target, // NameToken or BuiltInFunctionToken
            VBScriptNameRewriter nameRewriter)
        {
            if (scopeInformation == null)
                throw new ArgumentNullException(nameof(scopeInformation));
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));
            NameToken? targetNameToken = target as NameToken;
            if ((targetNameToken == null) && !(target is BuiltInFunctionToken))
                return null; // a value such as Nothing in Nothing.Foo is not a declared reference (issue #254)

            // If the target corresponds to the containing "WITH" reference (if any) then use that ("WITH a: .Go: END WITH" is translated
            // approximately into "var w123 = a; w123.Go();" where the "w123" is the DirectedWithReferenceIfAny and so we don't need to
            // check for other variables or functions that may apply, it's the local variable WITH construct target.
            var rewrittenTargetName = target is DoNotRenameNameToken doNotRename && doNotRename.ContentUpperX().UpperText == "_.ERR"
                ? "_ERR"
                : targetNameToken != null ? nameRewriter.RewriteVBScriptName(targetNameToken).Name : nameRewriter.RewriteVBScriptFunctionName((BuiltInFunctionToken)target).Name;
            if (scopeInformation.DirectedWithReferenceIfAny != null)
            {
                // Note that WithinFunctionOrPropertyOrWith is always specified here for the scope location since the WITH target should
                // not be part of the "outer most scope" variable set like variables declared in that scope in the source script - this
                // target reference is not something that can be altered, it is set in the current scope and accessed directly.
                if (nameRewriter.GetMemberAccessTokenName(scopeInformation.DirectedWithReferenceIfAny.AsToken()) == rewrittenTargetName)
                    return new DeclaredReferenceDetails(ReferenceTypeOptions.Variable, ScopeLocationOptions.WithinFunctionOrPropertyOrWith);
            }

            if (scopeInformation.ScopeDefiningParent != null)
            {
                if (scopeInformation.ScopeDefiningParent.ExplicitScopeAdditions.Any(t => nameRewriter.GetMemberAccessTokenName(t) == rewrittenTargetName))
                {
                    // ExplicitScopeAdditions should be things such as function arguments, so they will share the same ScopeLocation as the
                    // current scopeInformation reference
                    return new DeclaredReferenceDetails(ReferenceTypeOptions.Variable, scopeInformation.ScopeDefiningParent.Scope);
                }
            }

            // There could be references matching the requested name in multiple scopes, start from the closest and work outwards
            ScopedNames names = ScopedNames.Of(scopeInformation, nameRewriter);
            foreach (var scope in PossibleScopes)
            {
                if (names.TryGet(scope, rewrittenTargetName, out ReferenceTypeOptions referenceType))
                    return new DeclaredReferenceDetails(referenceType, scope);
            }

            // last: external references. local variables have precedence over external. Test:XDimLocalName1
            var firstExternalDependencyMatch = scopeInformation.ExternalDependencies
                .FirstOrDefault(t => nameRewriter.GetMemberAccessTokenName(t) == rewrittenTargetName);
            if (firstExternalDependencyMatch != null)
                return new DeclaredReferenceDetails(ReferenceTypeOptions.ExternalDependency, ScopeLocationOptions.OutermostScope);

            if (scopeInformation.ScopeDefiningParent != null)// && scopeInformation.ScopeDefiningParent.Scope == ScopeLocationOptions.OutermostScope)
            {
                foreach (var memberMethod in scopeInformation.ExternalMemberMethods)
                {
                    if (string.Equals(memberMethod.MethodName, rewrittenTargetName.TrimStart('@'), StringComparison.OrdinalIgnoreCase)) // the method of reflection has no "@" of a C# keyword (issue #422 F49)
                    {
                        return new DeclaredReferenceDetails(ReferenceTypeOptions.ExternalDependency, ScopeLocationOptions.ExternalObjectScope, ownerName: memberMethod.OwnerName);
                    }
                }
            }
            return null;
        }
    }
}
