using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.CodeTranslation.StatementTranslation;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport.Attributes;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    internal sealed class FunctionBlockTranslator : CodeBlockTranslator
    {
        private readonly ITranslateIndividualStatements _statementTranslator;
        private readonly ILogInformation _logger;
        public FunctionBlockTranslator(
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
            : base(supportRefName, envClassName, envRefName, outerClassName, outerRefName, nameRewriter, tempNameGenerator, statementTranslator, valueSettingStatementTranslator, translatorOptions, logger)
        {
            _statementTranslator = statementTranslator ?? throw new ArgumentNullException(nameof(statementTranslator));
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        public TranslationResult Translate(AbstractFunctionBlock functionBlock, ScopeAccessInformation scopeAccessInformation, int indentationDepth)
        {
            if (functionBlock == null)
                throw new ArgumentNullException(nameof(functionBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            bool isSingleReturnValueStatementFunction = IsSingleReturnValueStatementFunctionWithoutAnyByRefMappings(functionBlock, scopeAccessInformation);
            CSharpName? returnValueName = functionBlock.HasReturnValue
                ? _tempNameGenerator(new CSharpName($"{functionBlock.Name.Content}_retVal"), scopeAccessInformation.Extend(functionBlock, functionBlock.Statements.ToNonNullImmutableList())) // Ensure call Extend so that ScopeDefiningParent is the current function
                : null;
            // code of the run time (Execute / Eval - issue #256) in a procedure of the script: its scope (see AddProcedureScope) - a ByRef parameter
            // gets another C# name, the local variable of its name is copied in and out
            bool hasCodeOfTheRunTime = HasCodeOfTheRunTime(functionBlock);
            // a procedure of the script, or a method of a class that gives the scope of its calls (see HasClassCodeOfTheRunTime)
            bool hasScopeOfTheCall = (scopeAccessInformation.ScopeDefiningParent.Scope == ScopeLocationOptions.OutermostScope)
                || ((scopeAccessInformation.ScopeDefiningParent is ClassBlock classBlock) && HasClassCodeOfTheRunTime(classBlock));
            bool isMethodOfClass = scopeAccessInformation.ScopeDefiningParent is ClassBlock;
            var byRefParameterNames = new Dictionary<string, string>(StringComparer.Ordinal);
            if (hasCodeOfTheRunTime && hasScopeOfTheCall)
            {
                foreach (AbstractFunctionBlock.Parameter parameter in functionBlock.Parameters.Where(p => p.ByRef))
                {
                    string localName = _nameRewriter.GetMemberAccessTokenName(parameter.Name);
                    byRefParameterNames[localName] = _tempNameGenerator(new CSharpName(localName + "_byref"), scopeAccessInformation).Name;
                }
            }
            TranslationResult translationResult = TranslationResult.Empty.Add(
                TranslateFunctionHeader(
                    functionBlock,
                    scopeAccessInformation,
                    returnValueName,
                    byRefParameterNames,
                    indentationDepth
                )
            );
            CSharpName? errorRegistrationTokenIfAny;
            TranslatedStatement? errorRegistrationStatementIfAny;
            if (functionBlock.Statements.ToNonNullImmutableList().DoesScopeContainOnErrorResumeNext())
            {
                errorRegistrationTokenIfAny = _tempNameGenerator(new CSharpName("errOn"), scopeAccessInformation);
                errorRegistrationStatementIfAny = new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    string.Format(CultureInfo.InvariantCulture,
                        "int {0} = {1}.GETERRORTRAPPINGTOKEN();",
                        errorRegistrationTokenIfAny.Name,
                        _supportRefName.Name
                    ),
                    indentationDepth + 1,
                    functionBlock.Name.LineIndex
                );
            }
            else
            {
                errorRegistrationTokenIfAny = null;
                errorRegistrationStatementIfAny = null;
            }

            TranslationResult bodyTranslationResult = Translate(
                functionBlock.Statements.ToNonNullImmutableList(),
                scopeAccessInformation.Extend(
                    functionBlock,
                    returnValueName,
                    errorRegistrationTokenIfAny,
                    functionBlock.Statements.ToNonNullImmutableList()
                ),
                isSingleReturnValueStatementFunction,
                indentationDepth + 1
            );

            // An undeclared name in a procedure is the global variable if it exists when the procedure is called, otherwise a local variable of this
            // call (issue #226) - the environment decides it for each call; the using declaration ends the call (also with an error or a return)
            // - the names only this procedure uses (undeclared) and the implicit global variables of the script that it uses (not a parameter or a
            //   variable that the procedure declares - those are its local variables anyway)
            HashSet<string> implicitGlobals = new HashSet<string>(
                scopeAccessInformation.ExternalDependencies.OfType<ImplicitGlobalNameToken>().Select(name => name.Content),
                StringComparer.OrdinalIgnoreCase);
            HashSet<string> declaredInProcedure = new HashSet<string>(
                functionBlock.Parameters.Select(p => p.Name.Content)
                    .Concat(functionBlock.Statements.OfType<DimStatement>().SelectMany(dim => dim.Variables).Select(v => v.Name.Content))
                    .Concat(new[] { functionBlock.Name.Content }),
                StringComparer.OrdinalIgnoreCase);
            IEnumerable<NameToken> implicitGlobalsUsed = new ICodeBlock[] { functionBlock }.EnumerateAllTokens()
                .OfType<NameToken>()
                .Concat(functionBlock.GetAllNestedBlocksInScope().OfType<ReDimStatement>().SelectMany(reDim => reDim.Variables).Select(v => v.Name))
                .Where(name => implicitGlobals.Contains(name.Content) && !declaredInProcedure.Contains(name.Content));
            // a name that the procedure uses first in the code of Execute is created there as a global variable (issue #256)
            HashSet<string> createdByExecute = new HashSet<string>(
                new ICodeBlock[] { functionBlock }.EnumerateAllTokens()
                    .OfType<NameToken>()
                    .GroupBy(name => name.Content, StringComparer.OrdinalIgnoreCase)
                    .Where(names => names.First() is ExecuteCodeNameToken)
                    .Select(names => names.Key)
                    .Where(name => !declaredInProcedure.Contains(name)),
                StringComparer.OrdinalIgnoreCase);
            string[] undeclaredNames = bodyTranslationResult.UndeclaredVariablesAccessed
                .Concat(implicitGlobalsUsed)
                .Where(name => !createdByExecute.Contains(name.Content))
                .Select(name => _nameRewriter.GetMemberAccessTokenName(name))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (functionBlock.Name.Content.StartsWith(Skrypton.LegacyParser.DynamicCodeLiteralInliner.GlobalCodeProcedurePrefix, StringComparison.OrdinalIgnoreCase))
            {
                // the statements of ExecuteGlobal in a procedure: they run in the global scope (issue #256)
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    string.Format(CultureInfo.InvariantCulture,
                        "using var {0} = {1}.EnterGlobalCode();",
                        _tempNameGenerator(new CSharpName("globalCode"), scopeAccessInformation).Name,
                        _envRefName.Name
                    ),
                    indentationDepth + 1,
                    functionBlock.Name.LineIndex
                ));
            }
            else if ((undeclaredNames.Length > 0) || (hasCodeOfTheRunTime && hasScopeOfTheCall))
            {
                // (a procedure with code of the run time always has its frame: its scope reads the local variables of this call from it)
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    string.Format(CultureInfo.InvariantCulture,
                        "using var {0} = {1}.EnterProcedure({2});",
                        _tempNameGenerator(new CSharpName("procedureFrame"), scopeAccessInformation).Name,
                        _envRefName.Name,
                        string.Join(", ", undeclaredNames.Select(name => name.ToLiteral()))
                    ),
                    indentationDepth + 1,
                    functionBlock.Name.LineIndex
                ));
            }
            if (errorRegistrationStatementIfAny != null)
                translationResult = translationResult.Add(errorRegistrationStatementIfAny);
            if (hasCodeOfTheRunTime && hasScopeOfTheCall)
            {
                // code of the run time (Execute / Eval - issue #256): the scope of this call - created after the local variables, disposed when the
                // call ends (using); a ByRef parameter is copied into a local variable of its name (a lambda of the scope cannot capture a ref
                // parameter) and copied back when the call ends - also with an error
                foreach (KeyValuePair<string, string> byRefParameter in byRefParameterNames)
                {
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                        string.Format(CultureInfo.InvariantCulture, "object {0} = {1};", byRefParameter.Key, byRefParameter.Value),
                        indentationDepth + 1,
                        functionBlock.Name.LineIndex));
                }
                if (byRefParameterNames.Count > 0)
                {
                    translationResult = translationResult
                        .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "try", indentationDepth + 1, functionBlock.Name.LineIndex))
                        .Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth + 1, functionBlock.Name.LineIndex));
                }
                bodyTranslationResult = AddProcedureScope(bodyTranslationResult, functionBlock, returnValueName, isSingleReturnValueStatementFunction, isMethodOfClass, indentationDepth + 1);
            }
            else if (hasCodeOfTheRunTime)
            {
                // a method of a class: code of the run time there is not implemented yet (issue #256) - the runtime reports it
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                    "Skrypton.RuntimeSupport.Scopes.IScriptScope " + ProcedureScopeName + " = null;",
                    indentationDepth + 1,
                    functionBlock.Name.LineIndex));
            }
            translationResult = translationResult.Add(bodyTranslationResult);
            int lineIndexForClosingScaffolding = translationResult.TranslatedStatements.Last().LineIndexOfStatementStartInSource;
            if (byRefParameterNames.Count > 0)
            {
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth + 1, lineIndexForClosingScaffolding))
                    .Add(new TranslatedStatement(TranslatedStatementKind.RawText, "finally", indentationDepth + 1, lineIndexForClosingScaffolding))
                    .Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth + 1, lineIndexForClosingScaffolding));
                foreach (KeyValuePair<string, string> byRefParameter in byRefParameterNames)
                {
                    translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                        string.Format(CultureInfo.InvariantCulture, "{0} = {1};", byRefParameter.Value, byRefParameter.Key),
                        indentationDepth + 2,
                        lineIndexForClosingScaffolding));
                }
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth + 1, lineIndexForClosingScaffolding));
            }
            if (errorRegistrationTokenIfAny != null)
            {
                translationResult = translationResult.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    string.Format(CultureInfo.InvariantCulture,
                        "{0}.RELEASEERRORTRAPPINGTOKEN({1});",
                        _supportRefName.Name,
                        errorRegistrationTokenIfAny.Name
                    ),
                    indentationDepth + 1,
                    lineIndexForClosingScaffolding
                ));
            }
            if (functionBlock.HasReturnValue && !isSingleReturnValueStatementFunction)
            {
                // If this is an empty function then just render "return null" (TranslateFunctionHeader won't declare the return value reference)
                translationResult = translationResult
                    .Add(new TranslatedStatement(TranslatedStatementKind.ReturnText,
                        string.Format(CultureInfo.InvariantCulture,
                            "return {0};",
                            functionBlock.Statements.Any() ? returnValueName!.Name : "null"
                        ),
                        indentationDepth + 1,
                        lineIndexForClosingScaffolding
                    ));
            }
            return translationResult.Add(
                new TranslatedStatement(TranslatedStatementKind.CurlyBraceClose, "}", indentationDepth, lineIndexForClosingScaffolding)
            );
        }

        private TranslationResult Translate(
            NonNullImmutableList<ICodeBlock> blocks,
            ScopeAccessInformation scopeAccessInformation,
            bool isSingleReturnValueStatementFunction,
            int indentationDepth)
        {
            if (blocks == null)
                throw new ArgumentNullException(nameof(blocks));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            NonNullImmutableList<BlockTranslationAttempter> blockTranslators;
            if (isSingleReturnValueStatementFunction)
            {
                blockTranslators = new NonNullImmutableList<BlockTranslationAttempter>()
                    .Add(TryToTranslateValueSettingStatementAsSimpleFunctionValueReturner)
                    .Add(TryToTranslateBlankLine)
                    .Add(TryToTranslateComment);
            }
            else
                blockTranslators = base.GetWithinFunctionBlockTranslators();

            return base.TranslateCommon(
                blockTranslators,
                blocks,
                scopeAccessInformation,
                indentationDepth
            );
        }

        private TranslationResult? TryToTranslateValueSettingStatementAsSimpleFunctionValueReturner(
            TranslationResult translationResult,
            ICodeBlock block,
            ScopeAccessInformation scopeAccessInformation,
            int indentationDepth)
        {
            if (translationResult == null)
                throw new ArgumentNullException(nameof(translationResult));
            if (block == null)
                throw new ArgumentNullException(nameof(block));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            ValueSettingStatement? valueSettingStatement = block as ValueSettingStatement;
            if (valueSettingStatement == null)
                return null;

            TranslatedStatementContentDetails translatedStatementContentDetails = _statementTranslator.Translate(
                valueSettingStatement.Expression,
                scopeAccessInformation,
                (valueSettingStatement.ValueSetType == ValueSetTypeOptions.Set)
                    ? ExpressionReturnTypeOptions.Reference
                    : ExpressionReturnTypeOptions.Value,
                _logger.Warning
            );
            NameToken[] undeclaredVariables = translatedStatementContentDetails.VariablesAccessed.Where(v => !scopeAccessInformation.IsDeclaredReference(v, _nameRewriter)).ToArray();
            LogUndeclaredVariables(undeclaredVariables, block, scopeAccessInformation);

            return translationResult
                .Add(new TranslatedStatement(TranslatedStatementKind.ReturnText,
                    "return " + translatedStatementContentDetails.TranslatedContent + ";",
                    indentationDepth,
                    valueSettingStatement.Expression.Tokens.First().LineIndex
                ))
                .AddUndeclaredVariables(undeclaredVariables);
        }

        /// <summary>
        /// The C# name of the scope of a call of a procedure that has code of the run time (issue #256) - a VBScript name cannot start with "_"
        /// </summary>
        internal const string ProcedureScopeName = "_scope";

        /// <summary>
        /// Whether the procedure has Execute / Eval with code of the run time (the code that is known when the script is translated is translated
        /// with it - issue #256)
        /// </summary>
        internal static bool HasCodeOfTheRunTime(AbstractFunctionBlock functionBlock)
        {
            return new ICodeBlock[] { functionBlock }.EnumerateAllTokens().OfType<BuiltInFunctionToken>().Any(token =>
                string.Equals(token.Content, "EXECUTE", StringComparison.OrdinalIgnoreCase)
                || string.Equals(token.Content, "EVAL", StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Whether a class gives the scope of the calls of its methods for code of the run time (issue #256): a method has Execute / Eval with code
        /// of the run time - the class derives from ScriptClassBase (a class with an indexed property: TranslatedPropertyIReflectImplementation, which
        /// derives from it too).
        /// </summary>
        internal static bool HasClassCodeOfTheRunTime(ClassBlock classBlock)
        {
            if (classBlock == null)
                throw new ArgumentNullException(nameof(classBlock));
            IReadOnlyCollection<ICodeBlock> members = classBlock.Statements.ToArray();
            return members.OfType<AbstractFunctionBlock>().Any(HasCodeOfTheRunTime);
        }

        /// <summary>
        /// The scope of the call (issue #256): "using var _scope = CreateProcedureScope(Local(nameof(x), () => x, __value => x = __value), ...);"
        /// after the declarations of the local variables of the body - with the parameters, the local variables and the return value
        /// </summary>
        private TranslationResult AddProcedureScope(TranslationResult body, AbstractFunctionBlock functionBlock, CSharpName? returnValueName, bool isSingleReturnValueStatementFunction, bool isMethodOfClass, int indentationDepth)
        {
            // the declarations of the local variables come first ("object x = null;" - also the undeclared ones)
            int declarationCount = body.TranslatedStatements.TakeWhile(statement =>
                statement.Content.StartsWith("object ", StringComparison.Ordinal)).Count();
            IEnumerable<string> localNames = body.TranslatedStatements.Take(declarationCount)
                .Select(statement => statement.Content.Substring("object ".Length).Split(' ', ';')[0]);
            var locals = new List<string>();
            foreach (string name in functionBlock.Parameters.Select(p => _nameRewriter.GetMemberAccessTokenName(p.Name)).Concat(localNames).Distinct(StringComparer.Ordinal))
                locals.Add(string.Format(CultureInfo.InvariantCulture, "Local(nameof({0}), () => {0}, __value => {0} = __value)", name));
            if ((returnValueName != null) && functionBlock.Statements.Any() && !isSingleReturnValueStatementFunction)
            {
                // the return value: the name of the function (F = 1)
                locals.Add(string.Format(CultureInfo.InvariantCulture, "Local({0}, () => {1}, __value => {1} = __value)",
                    _nameRewriter.GetMemberAccessTokenName(functionBlock.Name).ToLiteral(), returnValueName.Name));
            }
            var scopeStatement = new TranslatedStatement(TranslatedStatementKind.VariableDeclarationStatement,
                isMethodOfClass
                    ? string.Format(CultureInfo.InvariantCulture, "using var {0} = CreateClassMethodScope({1}{2});", ProcedureScopeName, _outerRefName.Name, string.Concat(locals.Select(local => ", " + local)))
                    : string.Format(CultureInfo.InvariantCulture, "using var {0} = CreateProcedureScope({1});", ProcedureScopeName, string.Join(", ", locals)),
                indentationDepth,
                functionBlock.Name.LineIndex);
            return new TranslationResult(
                body.TranslatedStatements.Take(declarationCount).ToNonNullImmutableList().Add(scopeStatement).AddRange(body.TranslatedStatements.Skip(declarationCount).ToArray()),
                body.ExplicitVariableDeclarations,
                body.UndeclaredVariablesAccessed);
        }

        /// <summary>
        /// A Property Set of a class whose property of the same name also has a Property Let (Set o.P = obj and o.P = value - issue #386)
        /// </summary>
        private static bool IsPropertySetBesideLet(AbstractFunctionBlock functionBlock, ScopeAccessInformation scopeAccessInformation)
        {
            if (!(functionBlock is PropertyBlock property) || (property.PropType != PropertyBlock.PropertyType.Set) || !(scopeAccessInformation.ScopeDefiningParent is ClassBlock classBlock))
                return false;
            return classBlock.Statements.OfType<PropertyBlock>().Any(p => (p.PropType == PropertyBlock.PropertyType.Let) && p.Name.Content.Equals(property.Name.Content, StringComparison.OrdinalIgnoreCase));
        }

        private TranslatedStatement[] TranslateFunctionHeader(AbstractFunctionBlock functionBlock, ScopeAccessInformation scopeAccessInformation, CSharpName? returnValueNameIfAny, Dictionary<string, string> byRefParameterNames, int indentationDepth)
        {
            if (functionBlock == null)
                throw new ArgumentNullException(nameof(functionBlock));
            if (functionBlock.HasReturnValue && (returnValueNameIfAny == null))
                throw new ArgumentException("returnValueNameIfAny must not be null if functionBlock.HasReturnValue is true");
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            if (indentationDepth < 0)
                throw new ArgumentOutOfRangeException(nameof(indentationDepth), "must be zero or greater");

            StringBuilder content = new StringBuilder();
            content.Append(functionBlock.IsPublic ? "public" : "private");
            content.Append(' ');
            content.Append(functionBlock.HasReturnValue ? "object" : "void");  // #pragma warning disable CS0219
            content.Append(' ');
            content.Append(_nameRewriter.GetMemberAccessTokenName(functionBlock.Name));
            bool isPropertySetBesideLet = IsPropertySetBesideLet(functionBlock, scopeAccessInformation);
            if (isPropertySetBesideLet)
                content.Append(Skrypton.RuntimeSupport.Attributes.TranslatedPropertyAttribute.PropertySetSuffix); // C# has one method of a name and signature (issue #386)
            content.Append('(');
            int numberOfParameters = functionBlock.Parameters.Count();
            for (int index = 0; index < numberOfParameters; index++)
            {
                AbstractFunctionBlock.Parameter parameter = functionBlock.Parameters.ElementAt(index);
                if (parameter.ByRef)
                    content.Append("ref ");
                content.Append("object ");
                string parameterName = _nameRewriter.GetMemberAccessTokenName(parameter.Name);
                content.Append(byRefParameterNames.TryGetValue(parameterName, out string? renamed) ? renamed : parameterName);
                if (index < (numberOfParameters - 1))
                    content.Append(", ");
            }
            content.Append(')');

            List<TranslatedStatement> translatedStatements = new List<TranslatedStatement>();
            if (functionBlock.IsDefault)
                translatedStatements.Add(new TranslatedStatement(TranslatedStatementKind.ReturnText, "[" + typeof(IsDefaultAttribute).FullName + "]", indentationDepth, functionBlock.Name.LineIndex));
            PropertyBlock? property = functionBlock as PropertyBlock;
            if (property != null)
            {
                // All property blocks that are translated into C# methods needs to be decorated with the [TranslatedProperty] attribute. The [TranslatedProperty] attribute
                // was originally intended only for indexed properties (which C# can only support one of per class but VBScript classes can have as many as they like) but
                // a class with an indexed property will be emitted to inherit from TranslatedPropertyIReflectImplementation, which will try to identify properties based
                // upon the presence of [TranslatedProperty] attributes - if some (ie. indexed properties) have these and others (non-indexed properties) don't then it
                // will result in runtime failures. So we could apply the attribute to indexed properties and all properties within classes that have at least one
                // indexed property but that feels like complications for little benefit so I think it's easier to just put it on ALL from-property methods.
                translatedStatements.Add(
                    new TranslatedStatement(TranslatedStatementKind.RawText,
                        string.Format(CultureInfo.InvariantCulture,
                            "[Skrypton.RuntimeSupport.Attributes.TranslatedProperty({0}{1})]", // fully qualified: the program has no using for the namespace
                            property.Name.Content.ToLiteral(),
                            isPropertySetBesideLet ? ", IsPropertySet = true" : ""
                        ),
                        indentationDepth,
                        functionBlock.Name.LineIndex
                    )
                );
            }
            translatedStatements.Add(new TranslatedStatement(TranslatedStatementKind.RawText, content.ToString(), indentationDepth, functionBlock.Name.LineIndex));
            translatedStatements.Add(new TranslatedStatement(TranslatedStatementKind.CurlyBraceOpen, "{", indentationDepth, functionBlock.Name.LineIndex));
            if (_translatorOptions.EmitsExecutionChecks)
                translatedStatements.Add(new TranslatedStatement(TranslatedStatementKind.RawText, ExecutionCheck, indentationDepth + 1, functionBlock.Name.LineIndex));
            if (functionBlock.HasReturnValue && functionBlock.Statements.Any() && !IsSingleReturnValueStatementFunctionWithoutAnyByRefMappings(functionBlock, scopeAccessInformation))
            {
                translatedStatements.Add(new TranslatedStatement(TranslatedStatementKind.RawText,
                    base.TranslateVariableInitialization(
                        new VariableDeclaration(
                            new DoNotRenameNameToken(
                                returnValueNameIfAny!.Name.ToUpperX(),
                                functionBlock.Name.LineIndex
                            ),
                            VariableDeclarationScopeOptions.Private,
                            null, // Not declared as an array
                            isConst: null,
                            initializationValue: null, // return
                            inlineCommentIfAny: null
                        ),
                        ScopeLocationOptions.WithinFunctionOrPropertyOrWith,
                        asUnreferencedVar: false,
                        indentationDepth + 1
                    ),
                    indentationDepth + 1,
                    functionBlock.Name.LineIndex
                ));
            }
            return translatedStatements.ToArray();
        }

        /// <summary>
        /// If a function or property only contains a single executable block, which is a return statement, then this can be translated into a simple return
        /// statement in the C# output (as opposed to having to maintain a temporary variable for the return value in case there are various manipulations
        /// of it or error-handling or any other VBScript oddnes required)
        /// </summary>
        private bool IsSingleReturnValueStatementFunctionWithoutAnyByRefMappings(AbstractFunctionBlock functionBlock, ScopeAccessInformation scopeAccessInformation)
        {
            if (functionBlock == null)
                throw new ArgumentNullException(nameof(functionBlock));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));

            ICodeBlock[] executableStatements = functionBlock.Statements.Where(s => !(s is INonExecutableCodeBlock)).ToArray();
            if (executableStatements.Length != 1)
                return false;

            ValueSettingStatement? valueSettingStatement = executableStatements.Single() as ValueSettingStatement;
            if (valueSettingStatement == null)
                return false;

            if (valueSettingStatement.ValueToSet.Tokens.Count() != 1)
                return false;

            NameToken? valueToSetTokenAsNameToken = valueSettingStatement.ValueToSet.Tokens.Single() as NameToken;
            if (valueToSetTokenAsNameToken == null)
                return false;

            if (_nameRewriter.GetMemberAccessTokenName(valueToSetTokenAsNameToken) != _nameRewriter.GetMemberAccessTokenName(functionBlock.Name))
                return false;

            // If there is no return value (ie. it's a SUB or a LET/SET PROPERTY accessor) then this can't apply (not only can this simple single-line
            // return format not be used but a runtime error is required if the value-setting statement targets the name of a SUB)
            if (!functionBlock.HasReturnValue)
                return false;

            // If any values need aliasing in order to perform this "one liner" then it won't be possible to represent it a simple one-line return, it will
            // need a try..finally setting up to create the alias(es), use where required and then map the values back over the original(s).
            scopeAccessInformation = scopeAccessInformation.Extend(functionBlock, functionBlock.Statements.ToNonNullImmutableList());
            FuncByRefArgumentMapper byRefArgumentMapper = new FuncByRefArgumentMapper(_nameRewriter, _tempNameGenerator, _logger);
            NonNullImmutableList<FuncByRefMapping> byRefArgumentsToMap = byRefArgumentMapper.GetByRefArgumentsThatNeedRewriting(
                valueSettingStatement.Expression.ToStageTwoParserExpression(scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified, _logger.Warning),
                scopeAccessInformation,
                new NonNullImmutableList<FuncByRefMapping>()
            );
            if (byRefArgumentsToMap.Any())
                return false;

            return !valueSettingStatement.Expression.Tokens.Any(
                t => (t is NameToken) && (_nameRewriter.GetMemberAccessTokenName(t) == _nameRewriter.GetMemberAccessTokenName(functionBlock.Name))
            );
        }
    }
}
