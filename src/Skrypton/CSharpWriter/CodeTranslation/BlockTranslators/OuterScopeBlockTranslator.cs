using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Compat;
using Skrypton.RuntimeSupport.Exceptions;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    /// <summary>
    /// The outer scope code blocks need significant rearranging to work with C# compared to how they may be structured in VBScript. In VBScript, any variable declared
    /// in the outer scope (ie. not within a function or a class) may be accessed by any child scope. If there are classes defined and multiple instances of classes,
    /// they can all access references in that outer scope, almost as if those references were static. If there are undeclared variables accessed anywhere then they
    /// act as though they were specifically defined in the outer scope (unless Option Explicit was specified). To avoid having to generate a static class, the approach
    /// taken here is to define an "Outer References" class which has properties for all of the VBScript outer scope variables and contains all of the functions from the
    /// outer scope (since outer scope functions may also be accessed by any VBScript class instances). An instance of this class is created when the generated Start
    /// Method is called and is passed around to any class instances. There is an "Environment References" class which is similar, but for the non-declared variables.
    /// This will not contain any functions. The Start Method will take an argument for this reference so that external objects (eg. Response or WScript) may be
    /// provided, or the parameter-less constructor may be used, in which case a default Environment References instance will be used which leaves all of the values
    /// set to null. This process may require considerable rearranging of the source code since it will pull all of the outer scope's non-function-or-class content
    /// into the Start Method, then declare the Outer and Environment References classes (moving the outer scope functions into the Outer References class) and then
    /// any translated classes. The final Translated Program class will require an IProvideVBScriptCompatFunctionality reference which it will also pass to any
    /// instantiated translated child classes (along with the Outer and Environment references).
    /// </summary>
    internal sealed class OuterScopeBlockTranslator : CodeBlockTranslator
    {
        private readonly CSharpName _startNamespace, _startClassName, _startMethodName, _runtimeDateLiteralValidatorClassName;
        private readonly NonNullImmutableList<NameToken> _externalDependencies;
        private readonly IReadOnlyCollection<ExternalMemberMethodInfo> _externalMemberMethods;
        private readonly OutputTypeOptions _outputType;
        private readonly ILogInformation _logger;
        internal OuterScopeBlockTranslator(
            CSharpName startNamespace,
            CSharpName startClassName,
            CSharpName startMethodName,
            CSharpName runtimeDateLiteralValidatorClassName,
            CSharpName supportRefName,
            CSharpName envClassName,
            CSharpName envRefName,
            CSharpName outerClassName,
            CSharpName outerRefName,
            VBScriptNameRewriter nameRewriter,
            TempValueNameGenerator tempNameGenerator,
            ITranslateIndividualStatements statementTranslator,
            ITranslateValueSettingsStatements valueSettingStatementTranslator,
            NonNullImmutableList<NameToken> externalDependencies,
            IReadOnlyCollection<ExternalMemberMethodInfo> externalMemberMethods,
            OutputTypeOptions outputType,
            ITranslatorOptions translatorOptions,
            ILogInformation logger)
            : base(supportRefName, envClassName, envRefName, outerClassName, outerRefName, nameRewriter, tempNameGenerator, statementTranslator, valueSettingStatementTranslator, translatorOptions, logger)
        {
            if (!Enum.IsDefined(typeof(OutputTypeOptions), outputType))
                throw new ArgumentOutOfRangeException(nameof(outputType));
            _startNamespace = startNamespace ?? throw new ArgumentNullException(nameof(startNamespace));
            _startClassName = startClassName ?? throw new ArgumentNullException(nameof(startClassName));
            _startMethodName = startMethodName ?? throw new ArgumentNullException(nameof(startMethodName));
            _runtimeDateLiteralValidatorClassName = runtimeDateLiteralValidatorClassName ?? throw new ArgumentNullException(nameof(runtimeDateLiteralValidatorClassName));
            _externalDependencies = externalDependencies ?? throw new ArgumentNullException(nameof(externalDependencies));
            _externalMemberMethods = externalMemberMethods ?? throw new ArgumentNullException(nameof(externalMemberMethods));
            _outputType = outputType;
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        internal enum OutputTypeOptions
        {
            /// <summary>
            /// This is the default option, a fully-executable class definition will be returned
            /// </summary>
            Executable,

            /// <summary>
            /// This option may be used for testing output since the scaffolding which wraps the translated statement into an executable class is excluded
            /// </summary>
            WithoutScaffolding
        }

        public CSharpOutermostCodeBuilder Translate(IReadOnlyCollection<ICodeBlock> codeBlocks)
        {
            if (codeBlocks == null)
                throw new ArgumentNullException(nameof(codeBlocks));

            // There are some date literal values that need to be validated at runtime (they may vary by culture - if they include a month name, basically, which will
            // depend upon the current language). If any of these literals are invalid for the runtime culture then no further processing may take place (this is the
            // same as the VBScript interpreter refusing to process a script when it reads it, in whatever culture is active when it executes). We need to build this
            // list before we remove any duplicate functions since, although VBScript will "overwrite" functions with the same name in the outermost scope, if the
            // functions it overwrites / ignores contained any invalid date literals, the interpreter will still not execute. We'll use this data further down..
            var dateLiteralsToValidateAtRuntime = EnumerateAllDateLiteralTokens(codeBlocks)
                .Where(d => d.RequiresRuntimeValidation)
                .GroupBy(d => d.Content)
                .Select(g => Tuple.Create(g.Key, g.Min(d => d.LineIndex)))
                .ToArray();

            // Note: There is no need to check for identically-named classes since that would cause a "Name Redefined" error even if Option Explicit was not enabled
            NonNullImmutableList<ICodeBlock> blocks = RemoveDuplicateFunctions(codeBlocks);

            // Group the code blocks that need to be executed (the functions from the outermost scope need to go into a "global references" class
            // which will appear after any other classes, which will appear after everything else)
            NonNullImmutableList<CommentStatement> commentBuffer = new NonNullImmutableList<CommentStatement>();
            NonNullImmutableList<Annotated<AbstractFunctionBlock>> annotatedFunctions = new NonNullImmutableList<Annotated<AbstractFunctionBlock>>();
            NonNullImmutableList<Annotated<ClassBlock>> annotatedClasses = new NonNullImmutableList<Annotated<ClassBlock>>();
            NonNullImmutableList<ICodeBlock> otherBlocks = new NonNullImmutableList<ICodeBlock>();
            foreach (ICodeBlock block in blocks)
            {
                if (block is CommentStatement comment)
                {
                    commentBuffer = commentBuffer.Add(comment);
                }
                else if (block is AbstractFunctionBlock functionBlock)
                {
                    annotatedFunctions = annotatedFunctions.Add(new Annotated<AbstractFunctionBlock>(commentBuffer, functionBlock));
                    commentBuffer = new NonNullImmutableList<CommentStatement>();
                }
                else if (block is ClassBlock classBlock)
                {
                    annotatedClasses = annotatedClasses.Add(new Annotated<ClassBlock>(commentBuffer, classBlock));
                    commentBuffer = new NonNullImmutableList<CommentStatement>();
                }
                else
                {
                    otherBlocks = otherBlocks.AddRange(commentBuffer).Add(block);
                    commentBuffer = new NonNullImmutableList<CommentStatement>();
                }
            }
            // a class with the name of a type of the program (or of a namespace that it uses) or of one of its members: another name for its C# type
            _nameRewriter.RenameClassTypesThatCollide(
                annotatedClasses.Select(c => c.CodeBlock).ToArray(),
                new[] { _startClassName.Name, _runtimeDateLiteralValidatorClassName.Name, _envClassName.Name, _outerClassName.Name, "System", "Skrypton", "Microsoft" });
            if (commentBuffer.Any())
            {
                otherBlocks = otherBlocks.AddRange(commentBuffer);
            }

            // Ensure that functions are in valid configurations - properties are not valid outside of classes and any non-public functions will
            // be translated INTO public functions (since this there are no private external functions in VBScript)
            annotatedFunctions = annotatedFunctions.Select(f =>
                {
                    if (f.CodeBlock is PropertyBlock)
                    {
                        throw new ArgumentException("Property encountered in OuterMostScope - these may only appear within classes: " + f.CodeBlock.Name.Content);
                    }
                    if (!f.CodeBlock.IsPublic)
                    {
                        _logger.Warning("OuterScope function \"" + f.CodeBlock.Name.Content + "\" is private, this is invalid and will be changed to public");
                        if (f.CodeBlock is FunctionBlock)
                        {
                            return new Annotated<AbstractFunctionBlock>(
                                f.LeadingComments,
                                new FunctionBlock(true, f.CodeBlock.IsDefault, f.CodeBlock.Name, f.CodeBlock.Parameters, f.CodeBlock.Statements)
                            );
                        }
                        else if (f.CodeBlock is SubBlock)
                        {
                            return new Annotated<AbstractFunctionBlock>(
                                f.LeadingComments,
                                new SubBlock(true, f.CodeBlock.IsDefault, f.CodeBlock.Name, f.CodeBlock.Parameters, f.CodeBlock.Statements)
                            );
                        }
                        else
                        {
                            throw new ArgumentException("Unsupported AbstractFunctionBlock type: " + f.GetType());
                        }
                    }
                    return f;
                })
                .ToNonNullImmutableList();

            ScopeAccessInformation scopeAccessInformation = ScopeAccessInformation.FromOutermostScope(
                _startClassName, // A placeholder name is required for an OutermostScope instance and so is required by this method
                blocks,
                _externalDependencies,
                _externalMemberMethods
            );
            if (blocks.DoesScopeContainOnErrorResumeNext())
            {
                scopeAccessInformation = scopeAccessInformation.SetErrorRegistrationToken(
                    _tempNameGenerator(new CSharpName("errOn"), scopeAccessInformation)
                );
            }

            TranslationResult outerExecutableBlocksTranslationResult = Translate(otherBlocks.ToNonNullImmutableList(),
                scopeAccessInformation,
                3 // indentationDepth
            );
            NonNullImmutableList<VariableDeclaration> explicitVariableDeclarationsFromWithOuterScope = outerExecutableBlocksTranslationResult.ExplicitVariableDeclarations;
            outerExecutableBlocksTranslationResult = new TranslationResult(
                outerExecutableBlocksTranslationResult.TranslatedStatements,
                new NonNullImmutableList<VariableDeclaration>(),
                outerExecutableBlocksTranslationResult.UndeclaredVariablesAccessed
                    .AddRange(GetGlobalsCreatedByExecute(annotatedFunctions.Select(f => f.CodeBlock), scopeAccessInformation, outerExecutableBlocksTranslationResult.UndeclaredVariablesAccessed).ToArray())
            );

            if (_outputType == OutputTypeOptions.Executable)
            {
                CSharpProgramCodeBuilder programBuilder = new CSharpProgramCodeBuilder();
                TranslateCode1Program(programBuilder, dateLiteralsToValidateAtRuntime, annotatedClasses.Any(c => RedefinesAName(c.CodeBlock.Name)));
                TranslateCode2Outermost(programBuilder, scopeAccessInformation, outerExecutableBlocksTranslationResult);
                TranslateCode3Program(programBuilder, explicitVariableDeclarationsFromWithOuterScope, HasCodeOfTheRunTime(blocks) || _translatorOptions.RegistersGlobalVariables);
                TranslateCode4Outermost(programBuilder, annotatedFunctions, scopeAccessInformation, outerExecutableBlocksTranslationResult);

                TranslationResult classBlocksTranslationResult = Translate(TrimTrailingBlankLines(annotatedClasses.SelectMany(c => c.LeadingComments.Cast<ICodeBlock>().Concat([c.CodeBlock])).ToNonNullImmutableList()),
                    scopeAccessInformation.ExtendExternalDependencies(outerExecutableBlocksTranslationResult.UndeclaredVariablesAccessed.Select(name => (NameToken)new ImplicitGlobalNameToken(name)).ToArray()), // See comment above relating to ExternalDependencies for function blocks
                    1 // indentationDepth
                );
                TranslateCode5Program(programBuilder, scopeAccessInformation, outerExecutableBlocksTranslationResult, classBlocksTranslationResult); // Close 'GlobalReferences' class
                TranslateCode6Outermost(programBuilder, classBlocksTranslationResult);
                TranslateCode7Program(programBuilder);

                // Moving the functions and classes around can sometimes leaving extraneous blank lines in their wake. This tidies them up. (This would also result in
                // runs of blank lines in the source being reduced to a single line, not just runs that were introduced by the rearranging, but I can't see how that
                // could be a big problem).
                return programBuilder;
            }
            else
            {
                // Scaffolding
                CSharpOutermostCodeBuilder outerBuilder = new CSharpScaffoldingCodeBuilder();
                TranslateCode2Outermost(outerBuilder, scopeAccessInformation, outerExecutableBlocksTranslationResult);
                TranslateCode4Outermost(outerBuilder, annotatedFunctions, scopeAccessInformation, outerExecutableBlocksTranslationResult);

                TranslationResult classBlocksTranslationResult = Translate(TrimTrailingBlankLines(annotatedClasses.SelectMany(c => c.LeadingComments.Cast<ICodeBlock>().Concat([c.CodeBlock])).ToNonNullImmutableList()),
                    scopeAccessInformation.ExtendExternalDependencies(outerExecutableBlocksTranslationResult.UndeclaredVariablesAccessed.Select(name => (NameToken)new ImplicitGlobalNameToken(name)).ToArray()), // See comment above relating to ExternalDependencies for function blocks
                    1 // indentationDepth
                );
                TranslateCode6Outermost(outerBuilder, classBlocksTranslationResult);

                // Moving the functions and classes around can sometimes leaving extraneous blank lines in their wake. This tidies them up. (This would also result in
                // runs of blank lines in the source being reduced to a single line, not just runs that were introduced by the rearranging, but I can't see how that
                // could be a big problem).
                return outerBuilder;
            }
        }

        private static void TranslateCode7Program(CSharpProgramCodeBuilder programBuilder)
        {
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", 0, 0)); // Close namespace
        }

        private static void TranslateCode6Outermost(CSharpOutermostCodeBuilder outerBuilder, TranslationResult classBlocksTranslationResult)
        {
            if (classBlocksTranslationResult.TranslatedStatements.Any())
            {
                outerBuilder.AddRange(classBlocksTranslationResult.TranslatedStatements);
            }
        }

        /// <summary>
        /// The names that the code of Execute in a procedure creates are global variables of the script (issue #256), also when no statement of the
        /// script uses them: another procedure sees them (not a local variable of the procedure - its parameter or Dim - and not a name that the
        /// script declares)
        /// </summary>
        private IEnumerable<NameToken> GetGlobalsCreatedByExecute(IEnumerable<AbstractFunctionBlock> procedures, ScopeAccessInformation scopeAccessInformation, IEnumerable<NameToken> globalsUsed)
        {
            var known = new HashSet<string>(globalsUsed.Select(name => name.Content), StringComparer.OrdinalIgnoreCase);
            foreach (AbstractFunctionBlock procedure in procedures)
            {
                var locals = new HashSet<string>(
                    procedure.Parameters.Select(p => p.Name.Content)
                        .Concat(procedure.Statements.OfType<DimStatement>().SelectMany(dim => dim.Variables).Select(v => v.Name.Content))
                        .Concat(new[] { procedure.Name.Content }),
                    StringComparer.OrdinalIgnoreCase);
                foreach (ExecuteCodeNameToken name in new ICodeBlock[] { procedure }.EnumerateAllTokens().OfType<ExecuteCodeNameToken>())
                {
                    if (!locals.Contains(name.Content) && !scopeAccessInformation.IsDeclaredReference(name, _nameRewriter) && known.Add(name.Content))
                        yield return new ImplicitGlobalNameToken(name);
                }
            }
        }

        private void TranslateCode5Program(CSharpProgramCodeBuilder programBuilder, ScopeAccessInformation scopeAccessInformation, TranslationResult outerExecutableBlocksTranslationResult, TranslationResult classBlocksTranslationResult)
        {
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", 1, 0)); // Close 'GlobalReferences' class

            // This has to be generated after all of the Translate calls to ensure that the UndeclaredVariablesAccessed data for all of the TranslationResults is available
            NonNullImmutableList<NameToken> allEnvironmentVariablesAccessed =
                scopeAccessInformation.ExternalDependencies
                    .AddRange(
                        outerExecutableBlocksTranslationResult
                            .Add(classBlocksTranslationResult)
                            .UndeclaredVariablesAccessed
                    );
            RenderClassEnvironmentReferences(programBuilder, allEnvironmentVariablesAccessed);
        }

        private void TranslateCode4Outermost(CSharpOutermostCodeBuilder outerBuilder, NonNullImmutableList<Annotated<AbstractFunctionBlock>> annotatedFunctions, ScopeAccessInformation scopeAccessInformation, TranslationResult outerExecutableBlocksTranslationResult)
        {
            foreach (Annotated<AbstractFunctionBlock> annotatedFunctionBlock in annotatedFunctions)
            {
                // Note that any variables that were accessed by code in the outermost scope, but that were not explicitly declared, are considered to be IMPLICITLY declared.
                // So, if they are referenced within any of the functions, they must share the same reference unless explicit declared within those functions (so if "a" is
                // set in the outermost scope and then a function has a statement "ReDim a(2)", that "a" reference should be that one in the outermost scope). To achieve
                // this, the "implicitly declared" outermost scope variables are added to the ExternalDependencies set in the ScopeAccessInformation instance provided
                // to the function block translator. The same must be done for class block translation (see below).
                //translatedStatements = translatedStatements.Add(new TranslatedStatement(0));
                outerBuilder.AddRange(Translate(annotatedFunctionBlock.LeadingComments.Cast<ICodeBlock>().Concat([annotatedFunctionBlock.CodeBlock]).ToNonNullImmutableList(),
                        scopeAccessInformation.ExtendExternalDependencies(outerExecutableBlocksTranslationResult.UndeclaredVariablesAccessed.Select(name => (NameToken)new ImplicitGlobalNameToken(name)).ToArray()),
                        2 // indentationDepth
                    ).TranslatedStatements
                );
            }
        }

        private void TranslateCode2Outermost(CSharpOutermostCodeBuilder outerBuilder, ScopeAccessInformation scopeAccessInformation, TranslationResult outerExecutableBlocksTranslationResult)
        {
            if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
            {
                outerBuilder.AddVariableDeclaration(3, 0, stmt => stmt.VariableType<int>().VariableName(scopeAccessInformation.ErrorRegistrationTokenIfAny.Name).VariableInitialization($"{_supportRefName.Name}.GETERRORTRAPPINGTOKEN();"));
            }
            outerBuilder.AddRange(outerExecutableBlocksTranslationResult.TranslatedStatements);
            if (scopeAccessInformation.ErrorRegistrationTokenIfAny != null)
            {
                outerBuilder.AddMethodInvocationStatement(3, 0, x => x.TargetName(_supportRefName.Name).MethodName(nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.RELEASEERRORTRAPPINGTOKEN)).AddParameterVariableReference(scopeAccessInformation.ErrorRegistrationTokenIfAny.Name));
            }
        }

        /// <summary>
        /// Whether the script has Execute / ExecuteGlobal / Eval with code of the run time (the code that is known when the script is translated is
        /// translated with it - issue #256)
        /// </summary>
        private static bool HasCodeOfTheRunTime(NonNullImmutableList<ICodeBlock> blocks)
        {
            return blocks.EnumerateAllTokens().OfType<BuiltInFunctionToken>().Any(token =>
                string.Equals(token.Content, "EXECUTE", StringComparison.OrdinalIgnoreCase)
                || string.Equals(token.Content, "EXECUTEGLOBAL", StringComparison.OrdinalIgnoreCase)
                || string.Equals(token.Content, "EVAL", StringComparison.OrdinalIgnoreCase));
        }

        private void TranslateCode3Program(CSharpProgramCodeBuilder programBuilder, NonNullImmutableList<VariableDeclaration> explicitVariableDeclarationsFromWithOuterScope, bool hasCodeOfTheRunTime)
        {
            // Close the main "TranslatedProgram" function and then write out the runtime-date-literal-validation logic and the global references class (when a complete executable
            // is not required, none of this is of much benefit and detracts from the core of what's being translated - most tests will specify WithoutScaffolding rather than
            // Executable so that just the real meat of the source code is generated)
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", 2, 0)); // end of 'GO'

            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", 1, 0)); // Close outer class 'Runner'

            programBuilder.AddRange(
            [
                new TranslatedStatement(TranslatedStatementKind.RawText, $"public sealed class {_outerClassName.Name} : GlobalReferencesBaseT<{_envClassName.Name}>", 1, 0), // 'public sealed class GlobalReferences'
                new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", 1, 0),
                new TranslatedStatement(TranslatedStatementKind.FieldDeclarationStatement, "private readonly " + typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests).Name + " " + _supportRefName.Name + ";", 2, 0),
                new TranslatedStatement(TranslatedStatementKind.FieldDeclarationStatement, "private readonly " + _outerClassName.Name + " " + _outerRefName.Name + ";", 2, 0),
                new TranslatedStatement(TranslatedStatementKind.FieldDeclarationStatement, "private readonly " + _envClassName.Name + " " + _envRefName.Name + ";", 2, 0)
                ]);
            // ctor
            CSharpStatementBuilderConstructor ctorBuilder = CSharpClassBuilder.CreateConstructor(2, 0, x => x.ClassName(_outerClassName.Name))
                .Parameter(typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests).Name, "compatLayer", true)
                .Parameter(_envClassName.Name, "env", true);

            //ctorBuilder.Body.AddAssignmentStatement()
            ctorBuilder.AddStatementRawText(_supportRefName.Name + " = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));", 0);
            ctorBuilder.AddStatementRawText(_envRefName.Name + " = env ?? throw new ArgumentNullException(nameof(env));", 0);
            ctorBuilder.AddStatementRawText(_outerRefName.Name + " = this;", 0);

            // Note: Any repeated "explicitVariableDeclarationsFromWithOuterScope" entries are ignored - this makes the ReDim translation process easier (where ReDim statements
            // may target already-declared variables or they may be considered to implicitly declare them) but it means that the Dim translation has to do some extra work to
            // pick up on "Name redefined" scenarios.
            Dictionary<string, TranslatedVariableDeclarationStatement> variableInitializationStatements = [];
            foreach (VariableDeclaration explicitVariableDeclaration in explicitVariableDeclarationsFromWithOuterScope)
            {
                string variableAccessTokenName = _nameRewriter.GetMemberAccessTokenName(explicitVariableDeclaration.Name);
                if (!variableInitializationStatements.ContainsKey(variableAccessTokenName))
                {
                    TranslatedVariableDeclarationStatement variableInitializationStatement = new TranslatedVariableDeclarationStatement(variableAccessTokenName, TranslateVariableInitialization(explicitVariableDeclaration, variableAccessTokenName, ScopeLocationOptions.OutermostScope, asUnreferencedVar: true, 3),
                        3,
                        explicitVariableDeclaration.Name.LineIndex
                    );
                    variableInitializationStatements.Add(variableAccessTokenName, variableInitializationStatement);
                    ctorBuilder.AddStatementX(variableInitializationStatement);
                    if (hasCodeOfTheRunTime)
                    {
                        // code of the run time (Execute / ExecuteGlobal / Eval - issue #256) reaches the variable by its name (nameof: the name of the
                        // property - the compiler checks it)
                        ctorBuilder.AddStatementRawText(string.Format(CultureInfo.InvariantCulture, "RegisterGlobalVariable(nameof({0}), () => {0}, __value => {0} = __value);", variableAccessTokenName), 0);
                    }
                }
                else
                {
                    //already registered. see 'RepeatedReDimInOutermostScope1, RepeatedReDimInOutermostScope2'
                }
            }
            programBuilder.AddBuilder(ctorBuilder);

            if (explicitVariableDeclarationsFromWithOuterScope.Any())
            {
                Dictionary<string, TranslatedVariableDeclarationStatement> variableDeclarationStatements = [];
                foreach (VariableDeclaration explicitVariableDeclaration in explicitVariableDeclarationsFromWithOuterScope)
                {
                    string variableAccessToken = _nameRewriter.GetMemberAccessTokenName(explicitVariableDeclaration.Name);
                    if (!variableDeclarationStatements.ContainsKey(variableAccessToken))
                    {
                        TranslatedVariableDeclarationStatement variableDeclarationStatement = new TranslatedVariableDeclarationStatement(variableAccessToken, "internal object " + variableAccessToken + " { get; set; }",
                            2,
                            explicitVariableDeclaration.Name.LineIndex
                        );

                        variableDeclarationStatements.Add(variableAccessToken, variableDeclarationStatement);
                        programBuilder.Add(variableDeclarationStatement);
                    }
                    else
                    {
                        // already registered. see 'RepeatedReDimInOutermostScope1'
                    }
                }
            }
        }

        private void TranslateCode1Program(CSharpProgramCodeBuilder programBuilder, Tuple<string, int>[] dateLiteralsToValidateAtRuntime, bool aClassRedefinesAName)
        {
            programBuilder.AddUsing<System.String>()
                .AddUsing<System.Collections.IList>()
                ;
            if (dateLiteralsToValidateAtRuntime.Length != 0)
            {
                // System.Collections.ObjectModel is only required for the ReadOnlyCollection, which is only used when there are date literals that need validating at runtime
                programBuilder.AddUsing<System.Collections.ObjectModel.ReadOnlyCollection<int>>();
            }
            programBuilder.AddUsing<IProvideVBScriptCompatFunctionalityToIndividualRequests>(); // using Skrypton.RuntimeSupport;
            programBuilder.AddRange([new TranslatedStatement(TranslatedStatementKind.NamespaceBegin, "namespace " + _startNamespace.Name, 0, 0),
                new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", 0, 0),
            ]);
            // Runner
            programBuilder.AddRange([new TranslatedStatement(TranslatedStatementKind.RawText, $"public sealed class {_startClassName.Name} : RunnerBaseT<{_envClassName.Name}, {_outerClassName.Name}>", 1, 0), // 'public sealed class Runner : '
                new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", 1, 0),
                new TranslatedStatement(TranslatedStatementKind.FieldDeclarationStatement, "private readonly " + typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests).Name + " " + _supportRefName.Name + ";", 2, 0),

                CSharpClassBuilder.CreateConstructor(2, 0, x => x.ClassName(_startClassName.Name)
                    .Parameter(typeof(IProvideVBScriptCompatFunctionalityToIndividualRequests).Name, "compatLayer", true)
                    .AddStatementRawText(_supportRefName.Name + " = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));", 0)
                    ).BuildTranslatedStatement()
            ]);
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.RawText, $"protected override {_outerClassName.Name} CreateGlobalReferences(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, {_envClassName.Name} env) => new {_outerClassName.Name}(compatLayer, env);", 2, 0));
            // "GO"
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.RawText, $"protected override void {_startMethodName.Name}(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, {_envClassName.Name} env, {_outerClassName.Name} globalReferences)", 2, 0));
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", 2, 0));
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.RawText, $"var {_envRefName.Name} = env ?? throw new ArgumentNullException(nameof(env));", 3, 0));
            programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.RawText, $"var {_outerRefName.Name} = globalReferences ?? throw new ArgumentNullException(nameof(globalReferences));", 3, 0));

            if (dateLiteralsToValidateAtRuntime.Length != 0)
            {
                // When rendering in full Executable format (not just in WithoutScaffolding), if there were any date literals in the source content that could not
                // be confirmed as valid at translation time (meaning they include a month name, which will vary in validity depending upon the culture of the
                // environment at runtime) then these literals need to be validated each run before any other work is attempted. (This is the equivalent of
                // the VBScript interpreter reading the script for every execution and validating date literals against the current culture - if it finds
                // any of them to be invalid then it will raise a syntax error and not attempt to execute any of the script).
                programBuilder.AddMethodInvocationStatement(3, 0, x => x.TargetName(_supportRefName.Name).MethodName(nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.ValidateDateTimeLiteralAgainstCurrentCulture))
                    .AddParameters(dateLiteralsToValidateAtRuntime, (lit) => $@"Tuple.Create(""{lit.Item1}"", {lit.Item2})"));
            }
            if (aClassRedefinesAName)
            {
                // a class with the name of a built-in function or value or of an object of the host is an error before the first statement runs, at the
                // first line - as VBScript (issue #422 F48)
                programBuilder.Add(new TranslatedStatement(TranslatedStatementKind.RawText, $"{_supportRefName.Name}.RAISEERROR(new {typeof(Skrypton.RuntimeSupport.Exceptions.CustomException).FullName}(1041, \"\", \"Name redefined\"));", 3, 1));
            }
        }

        /// <summary>
        /// The name of a class is the name of a built-in function (Len), of a built-in value (vbCrLf, Err) or of an object of the host (WScript)
        /// </summary>
        private bool RedefinesAName(NameToken className)
        {
            string name = className.Content.TrimStart('[').TrimEnd(']'); // [Len] is Len
            IToken? recognisedType = ((name.Length == 0) || name.Any(char.IsWhiteSpace)) ? null : AtomToken.TryToGetAsRecognisedType(name.ToUpperX(), hasLeadingWhiteSpace: false, className.LineIndex); // "[x y]" is no built-in (issue #422 F40)
            return (recognisedType is BuiltInFunctionToken)
                || (recognisedType is BuiltInValueToken)
                || _externalDependencies.Any(dependency => string.Equals(dependency.Content, name, StringComparison.OrdinalIgnoreCase));
        }

        private void RenderClassEnvironmentReferences(CSharpProgramCodeBuilder programBuilder, NonNullImmutableList<NameToken> allEnvironmentVariablesAccessed)
        {
            CSharpClassBuilder classBuilder = programBuilder.CreateClass(1, 0).ClassName(_envClassName.Name).BaseClassName(nameof(EnvironmentReferencesBase)).AsPublic().AsSealed(); // // 'public sealed class EnvironmentReferences : EnvironmentReferencesBase'
            var allEnvironmentVariableNames = allEnvironmentVariablesAccessed.Select(v => new { RewrittenName = _nameRewriter.GetMemberAccessTokenName(v), LineIndex = v.LineIndex }).ToArray();
            HashSet<string> environmentVariableNamesThatHaveBeenAccountedFor = new HashSet<string>();
            foreach (var v in allEnvironmentVariableNames.OrderBy(x => x.RewrittenName))
            {
                if (environmentVariableNamesThatHaveBeenAccountedFor.Contains(v.RewrittenName))
                {

                }
                else
                {
                    classBuilder.AddProperty(v.LineIndex, pb => pb.AsPublic().PropertyTypeName("object").PropertyName(v.RewrittenName).PublicGetter("GetExternalReferenceAsObject()").InternalSetter("RestoreExternalReferenceAsObject(value)"));
                    environmentVariableNamesThatHaveBeenAccountedFor.Add(v.RewrittenName);
                }
            }
            programBuilder.AddBuilder(classBuilder);

        }

        private static NonNullImmutableList<ICodeBlock> TrimTrailingBlankLines(NonNullImmutableList<ICodeBlock> blocks)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));

            NonNullImmutableList<ICodeBlock> result = new NonNullImmutableList<ICodeBlock>();
            foreach (ICodeBlock block in blocks.Reverse())
            {
                bool isBlankLine = block is BlankLine;
                if (!isBlankLine || result.Any())
                    result = result.Insert(block, 0);
            }
            return result;
        }

        private TranslationResult Translate(NonNullImmutableList<ICodeBlock> blocks, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            return base.TranslateCommon(
                base.GetWithinFunctionBlockTranslators()
                    .Add(base.TryToTranslateClass)
                    .Add(base.TryToTranslateFunctionPropertyOrSub)
                    .Add(base.TryToTranslateOptionExplicit),
                blocks,
                scopeAccessInformation,
                indentationDepth
            );
        }

        /// <summary>
        /// VBScript allows functions with the same name to appear multiple times, where all but the last implementation will be ignored (this is not
        /// allowed within classes, however properties may exist with the same name as functions and take precedence so long as they come after the
        /// functions - a "Name Redefined" error will be raised if the property comes first or if there are multiple properties with the same name)
        /// </summary>
        private NonNullImmutableList<ICodeBlock> RemoveDuplicateFunctions(IReadOnlyCollection<ICodeBlock> codeBlocks)
        {
            if (codeBlocks == null)
                throw new ArgumentNullException(nameof(codeBlocks));

            List<int> removeAtLocations = new List<int>();
            foreach (ICodeBlock block in codeBlocks)
            {
                AbstractFunctionBlock? functionBlock = block as AbstractFunctionBlock;
                if (functionBlock == null)
                    continue;

                string functionName = _nameRewriter.GetMemberAccessTokenName(functionBlock.Name);
                removeAtLocations.AddRange(
                    codeBlocks
                        .Select((b, blockIndex) => new { Index = blockIndex, Block = b })
                        .Where(indexedBlock => indexedBlock.Block is AbstractFunctionBlock)
                        .Where(indexedBlock => _nameRewriter.GetMemberAccessTokenName(((AbstractFunctionBlock)indexedBlock.Block).Name) == functionName)
                        .Select(indexedBlock => indexedBlock.Index)
                        .OrderByDescending(blockIndex => blockIndex).Skip(1) // Leave the last one intact
                );
            }

            NonNullImmutableList<ICodeBlock> blocks = codeBlocks.ToNonNullImmutableList();
            foreach (int removeIndex in removeAtLocations.Distinct().OrderByDescending(i => i))
            {
                blocks = blocks.RemoveAt(removeIndex);
            }

            return blocks;
        }

        /// <summary>
        /// This will retrieve all DateLiteralToken instances containined in the specified blocks. This may be necessary since there may be some validation
        /// that must be performed before the translated program does any work. There may be date literals, for example, with an English month name in that
        /// will fail when parsed if the program is being executed in a non-English-language environment - in VBScript, this would be a Syntax error at the
        /// point at which the script was parsed, but for programs translated here, we don't want to have to force them to run in the same language as was
        /// used during translation, so date literals are stored in a VBScript-format and checked for validity just before the real execution takes place
        /// (that way, an error may be raised immediately if any of them are no longer valid - emulating the VBScript interpreter's stop-before-executing
        /// behaviour).
        /// </summary>
        private static IEnumerable<DateLiteralToken> EnumerateAllDateLiteralTokens(IEnumerable<ICodeBlock> blocks)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));

            IToken[] allBlocks = blocks.EnumerateAllTokens().ToArray();
            return blocks.EnumerateAllTokens().OfType<DateLiteralToken>();


        }

        private sealed class Annotated<T> where T : ICodeBlock
        {
            public Annotated(NonNullImmutableList<CommentStatement> leadingComments, T codeBlock)
            {
                if (codeBlock == null)
                    throw new ArgumentNullException(nameof(codeBlock));

                LeadingComments = leadingComments ?? throw new ArgumentNullException(nameof(leadingComments));
                CodeBlock = codeBlock;
            }

            /// <summary>
            /// This will never be null (though it may be empty)
            /// </summary>
            public NonNullImmutableList<CommentStatement> LeadingComments { get; private set; }

            /// <summary>
            /// This will never be null
            /// </summary>
            public T CodeBlock { get; private set; }
        }
    }

    [DebuggerDisplay("{OwnerName}::{MethodName}")]
    public sealed class ExternalMemberMethodInfo
    {
        public string MethodName { get; }
        public string OwnerName { get; }

        public ExternalMemberMethodInfo(string ownerName, string methodName)
        {
            OwnerName = ownerName;
            MethodName = methodName;
        }
    }
}