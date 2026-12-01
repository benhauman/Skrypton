using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Linq;

namespace Skrypton.CSharpWriter.CodeTranslation.Extensions
{
    /// <summary>
    /// The arrays which a Dim (Private, Public) declares: "Dim a(2)" is a fixed array, "Dim c()" a dynamic one - VBScript treats them other than a
    /// variable that holds an array (issue #232): a fixed array can not be resized with ReDim (error 10) and Erase keeps its size
    /// </summary>
    internal static class ScopeAccessInformationArrayExtensions
    {
        /// <summary>
        /// True if the name is a fixed-size array of a Dim / Private / Public of the scope or of an enclosing scope (not hidden by a parameter of a
        /// procedure in between)
        /// </summary>
        public static bool IsFixedSizeArray(this ScopeAccessInformation scopeInformation, NameToken name)
        {
            DimVariable? declaration = TryToGetDimDeclaration(scopeInformation, name);
            return (declaration?.Dimensions != null) && (declaration.Dimensions.Length > 0);
        }

        /// <summary>
        /// True if the name is declared as an array (Dim a(2) or Dim c()) by a Dim / Private / Public of the scope or of an enclosing scope
        /// </summary>
        public static bool IsArrayVariable(this ScopeAccessInformation scopeInformation, NameToken name) => TryToGetDimDeclaration(scopeInformation, name)?.Dimensions != null;

        private static DimVariable? TryToGetDimDeclaration(ScopeAccessInformation scopeInformation, NameToken name)
        {
            if (scopeInformation == null)
                throw new ArgumentNullException(nameof(scopeInformation));
            if (name == null)
                throw new ArgumentNullException(nameof(name));

            for (ScopeAccessInformation? scope = scopeInformation; scope != null; scope = scope.ParentScope)
            {
                DimVariable? declaration = scope.ScopeDefiningParent.GetAllNestedBlocksInScope()
                    .OfType<DimStatement>()
                    .SelectMany(dim => dim.Variables)
                    .FirstOrDefault(v => IsSameName(v.Name, name));
                if (declaration != null)
                    return declaration;
                if ((scope.ScopeDefiningParent is AbstractFunctionBlock procedure) && procedure.Parameters.Any(p => IsSameName(p.Name, name)))
                    return null; // a parameter of the procedure hides a variable of the script or the class
            }
            return null;
        }

        private static bool IsSameName(NameToken x, NameToken y) => string.Equals(x.Content, y.Content, StringComparison.OrdinalIgnoreCase);
    }
}
