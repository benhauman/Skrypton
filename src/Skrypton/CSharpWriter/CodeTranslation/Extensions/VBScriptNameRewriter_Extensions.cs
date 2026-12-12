using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using System;
using System.Collections.Generic;
using System.Linq;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;

namespace Skrypton.CSharpWriter.CodeTranslation.Extensions
{
    internal static class VBScriptNameRewriterExtensions
    {
        /// <summary>
        /// When trying to access variables, functions, classes, etc.. we need to pass the member's name through the VBScriptNameRewriter. In
        /// most cases this token will be a NameToken which we can pass straight in, but in some cases it may be another type (perhaps a key
        /// word type) and so will have to be wrapped in a NameToken instance before passing through the name rewriter. This extension
		/// method should be used in all places where the VBScriptNameRewriter is used by the CSharpWriter since it allows us to override
		/// its behaviour where required - eg. by using a DoNotRenameNameToken
        /// </summary>
        public static string GetMemberAccessTokenName(this VBScriptNameRewriter nameRewriter, IToken token)
        {
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));
            if (token == null)
                throw new ArgumentNullException(nameof(token));

            // A TargetCurrentClassToken indicates a "Me" (eg. "Me.Name") which can always be translated directly into "this". In VBScript,
            // "Me" is valid even when not explicitly within a VBScript class (it refers to the outermost scope, so "Me.F1()" will try to
            // call a function "F1" in the outermost scope). When the code IS explicitly within a VBScript class, the "Me" reference is
            // the instance of that class. In the translated code, both cases are fine to translate straight into whatever "this" is
            // at runtime.
            if (token is TargetCurrentClassToken)
                return "this";

            var nameToken = (token as NameToken) ?? new ForRenamingNameToken(token.ContentUpperX(), token.LineIndex);
            if (nameToken is DoNotRenameNameToken)
                return nameToken.Content;
            if (token is BuiltInFunctionToken bfun)
            {
                if (DefaultRuntimeSupportClassFactory._caseInsensitiveCSharpKeywordMatcher.Contains(nameToken.Content))
                {
                    //if (string.Equals("int", nameToken.Content, StringComparison.OrdinalIgnoreCase))
                    //    return $"int__on_line_{token.LineIndex}"; // dirty fix for : Int ii = 0
                    // Int is the C# name @Int (a verbatim identifier - issue #422 F49)
                    // VBScript names are case-insensitive: int(x), INT(x), string(3, "a"), join(a) inside a procedure (issue #251)
                    if (string.Equals("Int", nameToken.Content, StringComparison.OrdinalIgnoreCase))
                    {
                        // test with 'UnitSelection_Renderer_NoSelects'
                        // Int(...) in VBScript is a numeric function that takes a number and returns the largest whole number less than or equal to it — in other words, it truncates toward negative infinity.
                    }
                    else if (string.Equals("Join", nameToken.Content, StringComparison.OrdinalIgnoreCase) || string.Equals("String", nameToken.Content, StringComparison.OrdinalIgnoreCase))
                    {
                        // test with 'UnitSelection_Renderer_NoSelects'
                        // Join(aryFormattedData, "") is a VBScript string‑building function.
                        // It takes an array of strings and concatenates them into one big string, using the second argument as the separator.
                        // example: Join(Array("a","b","c"), ",") => a,b,c
                    }
                    else
                    {
                        // VBScript built‑in functions that appear in your list:
                        // 'Join' → VBScript string function
                        // 'Int' → VBScript numeric function(C# has int keyword)
                        // 'String' → VBScript function String(n, char)(C# keyword string)
                        // 'TypeOf' → VBScript operator TypeOf x Is Something(C# keyword typeof)
                        // 'Is' → VBScript comparison operator (C# pattern matching operator)

                        throw new InvalidOperationException($"Invalid name or keyword: '{nameToken.Content}'. Line:{token.LineIndex}");
                    }
                }
            }
            return nameRewriter.RewriteVBScriptName(nameToken).Name;
        }

        /// <summary>
        /// The name of the C# type of a class of the script (New, the declaration): the rewritten name, or another one if it collides (issue #422 F28, F29)
        /// </summary>
        public static string GetClassTypeName(this VBScriptNameRewriter nameRewriter, IToken className)
        {
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));
            return nameRewriter.ClassTypeName(nameRewriter.GetMemberAccessTokenName(className));
        }

        /// <summary>
        /// A class of the script with the name of a type of the translated program (Runner, GlobalReferences, a namespace as System) or with a member of
        /// its name (Sub C in Class C) is valid VBScript - in C# it is an error (CS0101, CS0542): its C# type gets another name (issue #422 F28, F29)
        /// </summary>
        internal static void RenameClassTypesThatCollide(this VBScriptNameRewriter nameRewriter, IReadOnlyCollection<ClassBlock> classes, IReadOnlyCollection<string> namesOfTheProgram)
        {
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));
            if (classes == null)
                throw new ArgumentNullException(nameof(classes));
            if (namesOfTheProgram == null)
                throw new ArgumentNullException(nameof(namesOfTheProgram));

            HashSet<string> usedNames = new HashSet<string>(namesOfTheProgram.Concat(classes.Select(c => nameRewriter.GetMemberAccessTokenName(c.Name))), StringComparer.Ordinal);
            foreach (ClassBlock classBlock in classes)
            {
                string name = nameRewriter.GetMemberAccessTokenName(classBlock.Name);
                bool collides = namesOfTheProgram.Contains(name, StringComparer.Ordinal)
                    || MemberNames(classBlock).Any(member => string.Equals(nameRewriter.GetMemberAccessTokenName(member), name, StringComparison.Ordinal));
                if (!collides)
                    continue;
                string typeName = name + "_class";
                while (usedNames.Contains(typeName))
                    typeName += "_";
                usedNames.Add(typeName);
                nameRewriter.RenameClassType(name, typeName);
            }
        }

        private static IEnumerable<NameToken> MemberNames(ClassBlock classBlock)
        {
            foreach (ICodeBlock block in classBlock.Statements)
            {
                if (block is AbstractFunctionBlock procedure)
                    yield return procedure.Name;
                else if (block is BaseDimStatement declaration)
                {
                    foreach (DimVariable variable in declaration.Variables)
                        yield return variable.Name;
                }
                else if (block is ConstStatement constants)
                {
                    foreach (ConstStatement.ConstValueInitialisation value in constants.Values)
                        yield return value.Name;
                }
            }
        }
        public static bool AreNamesEquivalent(this VBScriptNameRewriter nameRewriter, NameToken x, NameToken y)
        {
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));
            if (x == null)
                throw new ArgumentNullException(nameof(x));
            if (y == null)
                throw new ArgumentNullException(nameof(y));

            return nameRewriter.GetMemberAccessTokenName(x) == nameRewriter.GetMemberAccessTokenName(y);
        }

        /// <summary>
        /// This is used by the GetMemberAccessTokenName for tokens that are not already NameToken instances. This derived type is used
        /// since it will bypass some of the the validation in the NameToken base constructor.
        /// </summary>
        private sealed class ForRenamingNameToken : NameToken
        {
            public ForRenamingNameToken(StringUpper contentUpper, int lineIndex) : base(contentUpper, WhiteSpaceBehaviourOptions.Disallow, lineIndex) { }
        }
    }
}
