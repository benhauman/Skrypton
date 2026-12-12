using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Compat;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    internal sealed class ClassBlockTranslator : CodeBlockTranslator
    {
        public ClassBlockTranslator(
            CSharpName supportRefName,
            CSharpName envClassName,
            CSharpName envRefName,
            CSharpName outerClassName,
            CSharpName outerRefName,
            VBScriptNameRewriter nameRewriter,
            TempValueNameGenerator tempNameGenerator,
            ITranslateIndividualStatements statementTranslator,
            ITranslateValueSettingsStatements valueSettingStatementTranslator,
            ITranslatorOptions translatorOptions,
            ILogInformation logger)
            : base(supportRefName, envClassName, envRefName, outerClassName, outerRefName, nameRewriter, tempNameGenerator, statementTranslator, valueSettingStatementTranslator, translatorOptions, logger) { }

        public TranslationResult Translate(ClassBlock classBlock, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (classBlock == null)
                throw new ArgumentNullException(nameof(classBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // Outside of classes, functions may be declared multiple times - in which case the last one will take precedence and it will be as if the
            // others never existed. Within classes, however, duplicated names are not allowed and would result in a "Name redefined" compile-time error.
            /* TODO: Fix this to allow properties and functions - no name may be present for both and none may have multiple get, let, set accessors
			var classFunctionsWithDuplicatedNames = classBlock.Statements
				.Where(statement => statement is AbstractFunctionBlock)
				.Cast<AbstractFunctionBlock>()
				.GroupBy(function => function.Name.Content, StringComparer.OrdinalIgnoreCase)
				.Where(group => group.Count() > 1)
				.Select(group => group.Key);
			if (classFunctionsWithDuplicatedNames.Any())
				throw new ArgumentException("The following function name are repeated with class " + classBlock.Name.Content + " (which is invalid): " + string.Join(", ", classFunctionsWithDuplicatedNames));
			 */

            // Apply Class_Initialize / Class_Terminate validation - if they appear then they must be SUBs (not FUNCTIONs) and they may not have arguments
            AbstractFunctionBlock? classInitializeMethodIfAny = classBlock.Statements
                .Where(statement => statement is AbstractFunctionBlock)
                .Cast<AbstractFunctionBlock>()
                .FirstOrDefault(function => function.Name.Content.Equals("Class_Initialize", StringComparison.OrdinalIgnoreCase));
            if (classInitializeMethodIfAny != null)
            {
                if (!(classInitializeMethodIfAny is SubBlock) || classInitializeMethodIfAny.Parameters.Any())
                {
                    throw new ArgumentException("A class' Class_Initialize may only be a Sub (not a Function) with zero arguments - this is not the case in class " + classBlock.Name.Content);
                }

                if (!classInitializeMethodIfAny.Statements.Any(s => !(s is INonExecutableCodeBlock)))
                {
                    // If Class_Initialize doesn't do anything then there's no point adding the complexity of calling it (same for Class_Terminate,
                    // except that there's even more complexity that can be avoided in that case - see below)
                    classInitializeMethodIfAny = null;
                }
            }
            var classTerminateMethodIfAny = classBlock.Statements
                .Where(statement => statement is AbstractFunctionBlock)
                .Cast<AbstractFunctionBlock>()
                .FirstOrDefault(function => function.Name.Content.Equals("Class_Terminate", StringComparison.OrdinalIgnoreCase));
            if (classTerminateMethodIfAny != null)
            {
                if (!(classTerminateMethodIfAny is SubBlock) || classTerminateMethodIfAny.Parameters.Any())
                {
                    throw new ArgumentException("A class' Class_Terminate may only be a Sub (not a Function) with zero arguments - this is not the case in class " + classBlock.Name.Content);
                }

                if (!classTerminateMethodIfAny.Statements.Any(s => !(s is INonExecutableCodeBlock)))
                {
                    // If Class_Terminate doesn't do anything then there's no point adding the complexity involved in supporting it
                    classTerminateMethodIfAny = null;
                }
            }

            // Any error-trapping in the parent scope will not apply within the class and will have to be set explicitly within the methods and
            // properties if required
            scopeAccessInformation = scopeAccessInformation.SetErrorRegistrationToken(null);

            TranslationResult classContentTranslationResult = TranslateForClass(
                classBlock.Statements.ToNonNullImmutableList(),
                scopeAccessInformation.Extend(classBlock, classBlock.Statements.ToNonNullImmutableList()),
                indentationDepth + 1
            );
            if (classContentTranslationResult.UndeclaredVariablesAccessed.Any())
            {
                // Valid VBScript would not allow an undeclared variables to be present at this point. Any undeclared variables would be become
                // implicitly declared within functions or properties and may not exist at all outside of them (the only things allows within a
                // class are explicit variable declarations - Dim / Private / Public - and functions / properties).
                throw new ArgumentException("Invalid content - it should not be possible for there to be any undeclared variables within a class that aren't within one of its functions or properties");
            }
            var explicitVariableDeclarationsFromWithClass = classContentTranslationResult.ExplicitVariableDeclarations;
            classContentTranslationResult = new TranslationResult(
                classContentTranslationResult.TranslatedStatements,
                new NonNullImmutableList<VariableDeclaration>(), // The ExplicitVariableDeclarations will be translated separately below
                new NonNullImmutableList<NameToken>() // We've just confirmed that there will be no UndeclaredVariablesAccessed references
            );
            var translatedClassHeaderContent = TranslateClassHeader(
                classBlock,
                scopeAccessInformation,
                explicitVariableDeclarationsFromWithClass,
                classInitializeMethodIfAny?.Name,
                classTerminateMethodIfAny?.Name,
                indentationDepth
            );
            if (classContentTranslationResult.TranslatedStatements.Any())
            {
                //translatedClassHeaderContent = translatedClassHeaderContent.Concat(new[] { new TranslatedStatement(classBlock.Name.LineIndex) }).ToArray();
            }

            var lineIndexOfLastStatement = classContentTranslationResult.TranslatedStatements.Any()
                ? classContentTranslationResult.TranslatedStatements.Max(s => s.LineIndexOfStatementStartInSource)
                : classBlock.Name.LineIndex;
            return TranslationResult.Empty
                .Add(translatedClassHeaderContent)
                .Add(classContentTranslationResult)
                .Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, lineIndexOfLastStatement));
        }

        private TranslationResult TranslateForClass(NonNullImmutableList<ICodeBlock> blocks, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // Note: DIM statements are allowed between in the space inside a CLASS but outside of any FUNCTION or PROPERTY within that CLASS, but CONST is not
            return base.TranslateCommon(
                new BlockTranslationAttempter[]
                {
                    TryToTranslateBlankLine,
                    TryToTranslateComment,
                    TryToTranslateDim,
                    TryToTranslateFunctionPropertyOrSub
                }.ToNonNullImmutableList(),
                blocks,
                scopeAccessInformation,
                indentationDepth
            );
        }

        private TranslatedStatement[] TranslateClassHeader(
            ClassBlock classBlock,
            ScopeAccessInformation scopeAccessInformation,
            NonNullImmutableList<VariableDeclaration> explicitVariableDeclarationsFromWithinClass,
            NameToken? classInitializeMethodNameIfAny,
            NameToken? classTerminateMethodNameIfAny,
            int indentationDepth)
        {
            if (classBlock == null)
                throw new ArgumentNullException(nameof(classBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (explicitVariableDeclarationsFromWithinClass == null)
                throw new ArgumentNullException(nameof(explicitVariableDeclarationsFromWithinClass));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            // C# doesn't support nameed indexed properties, so if there are any Get properties with a parameter or any Let/Set properties
            // with multiple parameters (they need at least; the value to set) then we'll have to get creative - see notes in the
            // TranslatedPropertyIReflectImplementation class
            string inheritanceChainIfAny;
            if (classBlock.Statements.Where(s => s is PropertyBlock).Cast<PropertyBlock>().Any(p => p.IsPublic && p.IsIndexedProperty()))
            {
                inheritanceChainIfAny = " : " + typeof(TranslatedPropertyIReflectImplementation).FullName; // fully qualified: the program has no using for the namespace (issue #248)
            }
            else if (FunctionBlockTranslator.HasClassCodeOfTheRunTime(classBlock))
            {
                // code of the run time (Execute / Eval - issue #256) in a method: the class gives the scope of the call (its members by name)
                inheritanceChainIfAny = " : " + typeof(ScriptClassBase).FullName;
            }
            else
            {
                inheritanceChainIfAny = "";
            }

            var className = _nameRewriter.GetClassTypeName(classBlock.Name);
            IEnumerable<TranslatedStatement> classInitializeCallStatements;
            if (classInitializeMethodNameIfAny == null)
            {
                classInitializeCallStatements = [];
            }
            else
            {
                // When Class_Initialize is called, it is treated as if ON ERROR RESUME NEXT is applied around the call - the first error will
                // result in the method exiting, but the error won't be propagated up (so the caller will continue as if it hadn't happened).
                // Wrapping the call in a try..catch simulates this behaviour (there is similar required for Class_Terminate).
                classInitializeCallStatements = new[] {
                    new TranslatedStatement(TranslatedStatementKind.TryBegin,
                        "try { " + _nameRewriter.GetMemberAccessTokenName(classInitializeMethodNameIfAny) + "(); }",
                        indentationDepth + 2,
                        classBlock.Name.LineIndex
                    ),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "catch(Exception e)", indentationDepth + 2, classBlock.Name.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth + 2, classBlock.Name.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, _supportRefName.Name + ".SETERROR(e);", indentationDepth + 3, classBlock.Name.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth + 2, classBlock.Name.LineIndex)
                };
            }
            TranslatedStatement[] disposeImplementationStatements;
            CSharpName? disposedFlagNameIfAny;
            if (classTerminateMethodNameIfAny == null)
            {
                disposeImplementationStatements = [];
                disposedFlagNameIfAny = null;
            }
            else
            {
                // If this class has a Clas_Terminate method, then the closest facsimile is a finalizer. However, in C# the garbage collector means
                // that the execution of the finalizer is non-deterministic, while the VBScript interpreter's garbage collector resulted in these
                // being executed predictably. In case a translated class requires this behaviour be maintained somehow, the best thing to do is
                // to make the class implement IDisposable. Translated calling code will not know when to call Dispose on the classes written
                // here, but if they are called from any other C# code written directly against the translated output, having the option of
                // taking advantage of the IDisposable interface may be useful.
                // - Note that when the finalizer is executed, the call to Dispose (which then calls the Class_Terminate method) is wrapped in
                //   a try..catch for the same reason as the Class_Initialize call, as explained above. The only difference is that here, when
                //   we call _.SETERROR(e) there is - technically - a chance that the "_" reference will have been finalised. Managed references
                //   should not be accessed in the finaliser if we're following the rules to the letter, but this entire structure around trying
                //   to emulate Class_Terminate with a finaliser is a series of compromises, so this is the best we can do. The SETERROR call is
                //   ALSO wrapped in a try..catch, just in case that reference really is no longer available.
                // - Also note that IDisposable's public Dispose() method is explicitly implemented and that the method that this and the
                //   finaliser call is named by "_tempNameGenerator" reference and that it is "private" instead of the more common (for
                //   correct implementations of the disposable pattern) "protected virtual". This is explained below, where the class
                //   header is generated.
                disposedFlagNameIfAny = _tempNameGenerator(new CSharpName("_disposed"), scopeAccessInformation);
                var disposeMethodName = _tempNameGenerator(new CSharpName("Dispose"), scopeAccessInformation);
                disposeImplementationStatements = new[]
                {
                    new TranslatedStatement(TranslatedStatementKind.RawText, "~" + className + "()", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "try { " + disposeMethodName.Name + "(false); }", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "catch(Exception e)", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "try { " + _supportRefName.Name + ".SETERROR(e); } catch { }", indentationDepth + 3, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "}", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "}", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),

                    new TranslatedStatement(TranslatedStatementKind.RawText, "void IDisposable.Dispose()", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, disposeMethodName.Name + "(true);", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "GC.SuppressFinalize(this);", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "}", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),

                    new TranslatedStatement(TranslatedStatementKind.RawText, "private void " + disposeMethodName.Name + "(bool disposing)", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "if (" + disposedFlagNameIfAny.Name + ")", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "return;", indentationDepth + 3, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "if (disposing)", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, _nameRewriter.GetMemberAccessTokenName(classTerminateMethodNameIfAny) + "();", indentationDepth + 3, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, disposedFlagNameIfAny.Name + " = true;", indentationDepth + 2, classTerminateMethodNameIfAny.LineIndex),
                    new TranslatedStatement(TranslatedStatementKind.RawText, "}", indentationDepth + 1, classTerminateMethodNameIfAny.LineIndex)
                };
#pragma warning disable CA1820 // Test for empty strings using string length
                if (inheritanceChainIfAny == "")
                {
                    inheritanceChainIfAny = " : ";
                }
                else
                {
                    inheritanceChainIfAny += ", ";
                }
#pragma warning restore CA1820 // Test for empty strings using string length
                inheritanceChainIfAny += "IDisposable";
            }

            string sourceClassName = classBlock.Name.Content;
            if ((sourceClassName.Length >= 2) && sourceClassName.StartsWith("[", StringComparison.Ordinal) && sourceClassName.EndsWith("]", StringComparison.Ordinal))
                sourceClassName = sourceClassName.Substring(1, sourceClassName.Length - 2); // Class [x y]: TypeName is "x y", as VBScript (issue #422 F40)
            string sourceClassNameArg = sourceClassName == className
                ? $"nameof({className})"
                : sourceClassName.ToLiteral();

            // The class is sealed to make the IDisposable implementation easier (where appropriate) - the recommended way to implement IDisposable
            // is for there to be a "protected virtual void Dispose(bool disposing)" method, for use by the IDisposable's public Dispose() method,
            // by the finalizer and by any derived types. However, there may be a "Dispose" method that comes from the VBScript source. We can work
            // around this by explicitly implementing "IDisposable.Dispose" and by using the "_tempNameGenerator" reference to get a safe-to-use
            // method name, for the boolean argument "Dispose" method - but then it won't follow the recommended pattern and be a method name
            // "Dispose" that derived types can use. The easiest way around that is to make the classes sealed and then there are no derived
            // types to worry about (this could be seen to be a limitation on the translated code, but since it's all being translated from
            // VBScript where all types are dynamic, one class could just be swapped out for another entirely different one as long as it
            // has the same methods and properties on it).
            var classHeaderStatements = new List<TranslatedStatement>
            {
                new TranslatedStatement(TranslatedStatementKind.RawText, "[System.Runtime.InteropServices.ComVisible(true)]", indentationDepth, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "[System.Runtime.InteropServices.ClassInterface(System.Runtime.InteropServices.ClassInterfaceType.AutoDispatch)]", indentationDepth, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "[Skrypton.RuntimeSupport.Attributes.SourceClassName(" + sourceClassNameArg + ")]", indentationDepth, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "public sealed class " + className + inheritanceChainIfAny, indentationDepth, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "private readonly " + typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests).Name + " " + _supportRefName.Name + ";", indentationDepth + 1, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "private readonly " + _envClassName.Name + " " + _envRefName.Name + ";", indentationDepth + 1, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, "private readonly " + _outerClassName.Name + " " + _outerRefName.Name + ";", indentationDepth + 1, classBlock.Name.LineIndex)
            };
            if (disposedFlagNameIfAny != null)
            {
                classHeaderStatements.Add(
                    new TranslatedStatement(TranslatedStatementKind.RawText, "private bool " + disposedFlagNameIfAny.Name + ";", indentationDepth + 1, classBlock.Name.LineIndex)
                );
            }
            classHeaderStatements.AddRange(new[] {
                new TranslatedStatement(TranslatedStatementKind.RawText,
                    string.Format(CultureInfo.InvariantCulture,
                        "public {0}({1} compatLayer, {2} env, {3} outer)",
                        className,
                        typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests).Name,
                        _envClassName.Name,
                        _outerClassName.Name
                    ),
                    indentationDepth + 1,
                    classBlock.Name.LineIndex
                ),
                new TranslatedStatement(TranslatedStatementKind.RawText, "{", indentationDepth + 1, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, _supportRefName.Name + " = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));", indentationDepth + 2, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, _envRefName.Name + " = env ?? throw new ArgumentNullException(nameof(env));", indentationDepth + 2, classBlock.Name.LineIndex),
                new TranslatedStatement(TranslatedStatementKind.RawText, _outerRefName.Name + " = outer ?? throw new ArgumentNullException(nameof(outer));", indentationDepth + 2, classBlock.Name.LineIndex)
            });
            if (disposedFlagNameIfAny != null)
            {
                classHeaderStatements.Add(
                    new TranslatedStatement(TranslatedStatementKind.RawText, disposedFlagNameIfAny.Name + " = false;", indentationDepth + 2, classBlock.Name.LineIndex)
                );
            }
            classHeaderStatements.AddRange(
                explicitVariableDeclarationsFromWithinClass.Select(
                    v => new TranslatedStatement(TranslatedStatementKind.RawText,
                        base.TranslateVariableInitialization(v, ScopeLocationOptions.WithinClass, asUnreferencedVar: false, indentationDepth + 2),
                        indentationDepth + 2,
                        v.Name.LineIndex
                    )
                )
            );
            if (FunctionBlockTranslator.HasClassCodeOfTheRunTime(classBlock))
            {
                // the members of the class by name for code of the run time in its methods (nameof: the compiler checks the name)
                classHeaderStatements.AddRange(
                    explicitVariableDeclarationsFromWithinClass
                        .Select(v => _nameRewriter.GetMemberAccessTokenName(v.Name))
                        .Distinct(StringComparer.Ordinal)
                        .Select(name => new TranslatedStatement(TranslatedStatementKind.RawText,
                            string.Format(CultureInfo.InvariantCulture, "RegisterClassMember(nameof({0}), () => {0}, __value => {0} = __value);", name),
                            indentationDepth + 2,
                            classBlock.Name.LineIndex)));
            }
            classHeaderStatements.AddRange(classInitializeCallStatements);
            classHeaderStatements.Add(
                new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth + 1, classBlock.Name.LineIndex)
            );
            if (disposeImplementationStatements.Length != 0)
            {
                //classHeaderStatements.Add(new TranslatedStatement(classTerminateMethodNameIfAny!.LineIndex));
                classHeaderStatements.AddRange(disposeImplementationStatements);
            }
            if (explicitVariableDeclarationsFromWithinClass.Any())
            {
                //classHeaderStatements.Add(new TranslatedStatement(explicitVariableDeclarationsFromWithinClass.Min(v => v.Name.LineIndex)));
                classHeaderStatements.AddRange(
                    explicitVariableDeclarationsFromWithinClass.Select(declaredVariableToInitialise =>
                        new TranslatedStatement(TranslatedStatementKind.PropertyDeclarationStatement,
                            string.Format(CultureInfo.InvariantCulture,
                                "{0} object {1} {{ get; set; }}",
                                (declaredVariableToInitialise.Scope == VariableDeclarationScopeOptions.Private) ? "private" : "public",
                                _nameRewriter.GetMemberAccessTokenName(declaredVariableToInitialise.Name)
                            ),
                            indentationDepth + 1,
                            declaredVariableToInitialise.Name.LineIndex
                        )
                    )
                );
            }
            return classHeaderStatements.ToArray();
        }
    }
}
