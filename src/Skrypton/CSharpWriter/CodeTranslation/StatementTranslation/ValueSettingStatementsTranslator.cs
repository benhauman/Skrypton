using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.CSharpWriter.Lists;
using Skrypton.CSharpWriter.Logging;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using Skrypton.RuntimeSupport;
using Skrypton.StageTwoParser.ExpressionParsing;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.CSharpWriter.CodeTranslation.StatementTranslation
{
    public class ValueSettingStatementsTranslator : StatementTranslatorBase, ITranslateValueSettingsStatements
    {
        private readonly VBScriptNameRewriter _nameRewriter;
        private readonly ITranslateIndividualStatements _statementTranslator;
        private readonly ILogInformation _logger;
        public ValueSettingStatementsTranslator(
            CSharpName supportRefName,
            CSharpName envRefName,
            CSharpName outerRefName,
            VBScriptNameRewriter nameRewriter,
            ITranslateIndividualStatements statementTranslator,
            ILogInformation logger) : base(supportRefName, envRefName, outerRefName)
        {
            _nameRewriter = nameRewriter ?? throw new ArgumentNullException(nameof(nameRewriter));
            _statementTranslator = statementTranslator ?? throw new ArgumentNullException(nameof(statementTranslator));
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        /// <summary>
        /// This will never return null, it will raise an exception if unable to satisfy the request (this includes the case of a null statement reference)
        /// </summary>
        public TranslatedStatementContentDetails Translate(ValueSettingStatement statement, ScopeAccessInformation scopeAccessInformation)
        {
            if (statement == null)
                throw new ArgumentNullException(nameof(statement));
            if (scopeAccessInformation == null)
                throw new ArgumentNullException(nameof(scopeAccessInformation));

            try
            {
                return TranslateAssignment(statement, scopeAccessInformation);
            }
            catch (Exception e) when (Skrypton.LegacyParser.CompilationErrorLine.Record(e, statement.ValueToSet.Tokens.First().LineIndex))
            {
                // the filter records the line of the statement and never catches (issue #200)
                throw;
            }
        }

        private TranslatedStatementContentDetails TranslateAssignment(ValueSettingStatement statement, ScopeAccessInformation scopeAccessInformation)
        {
            TranslatedStatementContentDetails translatedExpressionContentDetails = _statementTranslator.Translate(
                statement.Expression,
                scopeAccessInformation,
                (statement.ValueSetType == ValueSetTypeOptions.Set)
                    ? ExpressionReturnTypeOptions.Reference
                    : ExpressionReturnTypeOptions.Value,
                _logger.Warning
            );
            // "obj.Member = GetRef(..)" (Let): LETREF keeps the procedure for a property that takes an IDispatch (MSXML's onreadystatechange); SET
            // decides at run time, as VBScript with the type information of the target
            string getRefValue = _supportRefName.Name + ".VAL(" + _supportRefName.Name + ".GETREF(";
            if ((statement.ValueSetType == ValueSetTypeOptions.Let) && (statement.ValueToSet.Tokens.Count() > 1)
                && translatedExpressionContentDetails.TranslatedContent.StartsWith(getRefValue, StringComparison.Ordinal))
            {
                translatedExpressionContentDetails = new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.CallText,
                    _supportRefName.Name + ".LETREF(" + translatedExpressionContentDetails.TranslatedContent.Substring((_supportRefName.Name + ".VAL(").Length),
                    translatedExpressionContentDetails.VariablesAccessed);
            }

            // A variable declared as an array (Dim a(2), Dim c()) can not be assigned: the value is evaluated, then it is a Type mismatch (issue #232)
            if ((statement.ValueToSet.Tokens.Count() == 1) && (statement.ValueToSet.Tokens.Single() is NameToken targetName) && scopeAccessInformation.IsArrayVariable(targetName))
            {
                return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.SetText,
                    $"{_supportRefName.Name}.ASSIGNARRAYVARIABLE({translatedExpressionContentDetails.TranslatedContent}, {targetName.Content.ToLiteral()})",
                    translatedExpressionContentDetails.VariablesAccessed
                );
            }

            ValueSettingStatementAssignmentFormatDetails assignmentFormatDetails = GetAssignmentFormatDetails(statement, scopeAccessInformation, translatedExpressionContentDetails);

            string formattedAssignmentCsCode = assignmentFormatDetails.AssignmentFormat(); // _.VAL(_outer.CharCode);

            return new TranslatedStatementContentDetails(TranslatedStatementContentDetailsKind.SetText, formattedAssignmentCsCode,
                assignmentFormatDetails.VariablesAccessed.Concat(translatedExpressionContentDetails.VariablesAccessed).ToArray()
            );
        }

        private ValueSettingStatementAssignmentFormatDetails GetAssignmentFormatDetails(ValueSettingStatement valueSettingStatement, ScopeAccessInformation scopeAccessInformation, TranslatedStatementContentDetails translatedExpressionContentDetails)
        {
            if (valueSettingStatement == null)
            {
                throw new ArgumentNullException(nameof(valueSettingStatement));
            }

            if (scopeAccessInformation == null)
            {
                throw new ArgumentNullException(nameof(scopeAccessInformation));
            }

            // The ValueToSet content should be reducable to a single codeExpression segment; a CallExpression or a CallSetExpression
            // 2014-04-03 DWR: Used to pass valueSettingStatement.ValueToSet.BracketStandardisedTokens here but there is no opportunity for "optional"
            // brackets in VBScript for the target of an assignment statement so the BracketStandardisedTokens added nothing here but complexity and
            // so has been removed.
            //NameToken? directedWithReferenceTokenIfAny = (scopeAccessInformation.DirectedWithReferenceIfAny == null) ? null :  scopeAccessInformation.DirectedWithReferenceIfAny.AsToken();
            WithStatementInformation? directedWithReferenceTokenIfAny = WithStatementInformation.TryGet(scopeAccessInformation);
            ParsingExpression[] targetExpression = ExpressionGenerator.GenerateExpressions(1, 1, valueSettingStatement.ValueToSet.Tokens.ToArray(), directedWithReferenceTokenIfAny, _logger.Warning).ToArray();
            if (targetExpression.Length != 1)
            {
                throw new ArgumentException("The ValueToSet should always be described by a single codeExpression");
            }

            IExpressionSegment[] targetExpressionSegments = targetExpression[0].Segments.ToArray();
            if (targetExpressionSegments.Length != 1)
            {
                throw new ArgumentException("The ValueToSet should always be described by a single codeExpression containing a single segment");
            }

            // If there is only a single CallExpressionSegment with a single token then that token must be a NameToken otherwise the statement would be
            // trying to assign a value to a constant or keyword or something inappropriate. If it IS a NameToken, then this is the easiest case - it's
            // a simple assignment, no SET method call required.
            IExpressionSegment expressionSegment = targetExpressionSegments[0];
            CallExpressionSegment? callExpressionSegment = expressionSegment as CallExpressionSegment;
            if ((callExpressionSegment != null) && (callExpressionSegment.MemberAccessTokens.Take(2).Count() < 2) && callExpressionSegment.Arguments.Count == 0)
            {
                IToken memberAccessToken0 = callExpressionSegment.MemberAccessTokens.Single();
                NameToken? singleTokenAsName = memberAccessToken0 as NameToken;
                if (singleTokenAsName == null)
                {
                    if (memberAccessToken0 is BuiltInFunctionToken binFun)
                    {
                        singleTokenAsName = new NameToken(false, binFun.ContentUpperX(), binFun.LineIndex);
                    }
                    else
                    {
                        throw new ArgumentException($"Where a ValueSettingStatement's ValueToSet codeExpression is a single codeExpression with a single CallExpressionSegment with one token, that token must be a NameToken. Line:{memberAccessToken0.LineIndex}. ({memberAccessToken0.GetType().Name}):{memberAccessToken0.Content}");
                    }
                }

                // If this single token is the function name (if we're in a function or property) then we need to make the ParentReturnValueNameIfAny
                // replacement so that the return value reference is updated.
                string rewrittenFirstMemberAccessor = _nameRewriter.GetMemberAccessTokenName(memberAccessToken0);
                bool isSingleTokenSettingParentScopeReturnValue = (
                    (scopeAccessInformation.ParentReturnValueNameIfAny != null) &&
                    rewrittenFirstMemberAccessor == _nameRewriter.GetMemberAccessTokenName(scopeAccessInformation.ScopeDefiningParent.Name)
                );

                // Now we need to confirm that the target token is a variable (either an explicitly-declared variable or an implicitly-declared variable
                // or an external dependency or the return value for the containing function, where applicable). If it's not a variable of one of these
                // types then a runtime exception will need to be thrown, and so this "short cut" simple assignment route may not be followed.
                DeclaredReferenceDetails? targetReferenceDetailsIfAvailable = scopeAccessInformation.TryToGetDeclaredReferenceDetails(singleTokenAsName, _nameRewriter);
                bool targetIsVariable =
                    (targetReferenceDetailsIfAvailable == null) ||
                    (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.ExternalDependency) ||
                    (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Variable) ||
                    ((targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Function) && isSingleTokenSettingParentScopeReturnValue) ||
                    ((targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property) && isSingleTokenSettingParentScopeReturnValue);
                if (targetIsVariable)
                {
                    // If callExpressionSegment.ZeroArgumentBracketsPresence == Present then, in most cases, we'll need to throw a runtime "Type mismatch"
                    // exception rather than make the replacement (in order to be consistent with VBScript's runtime behaviour) - this applies to functions
                    // (can't see those), variables (whether declared or not; it's not valid to try to access them with brackets when there are no arguments),
                    // constants (can never set those). Properties ARE allowed to be set in this manner.
                    bool invalidZeroArgumentBracketsArePresent;
                    if (callExpressionSegment.ZeroArgumentBracketsPresence != CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
                    {
                        invalidZeroArgumentBracketsArePresent = false;
                    }
                    else if ((targetReferenceDetailsIfAvailable != null) && (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property))
                    {
                        invalidZeroArgumentBracketsArePresent = false;
                    }
                    else
                    {
                        invalidZeroArgumentBracketsArePresent = true;
                    }

                    if (!invalidZeroArgumentBracketsArePresent)
                    {
                        // If the "targetAccessor" is an undeclared variable then it must be accessed through the envRefName (this is a reference that should
                        // be passed into the containing class' constructor since C# doesn't support the concept of abritrary unintialised references)
                        CSharpName? targetContainerIfRequired = scopeAccessInformation.GetNameOfTargetContainerIfAnyRequired(singleTokenAsName, _envRefName, _outerRefName, _nameRewriter);
                        if (targetContainerIfRequired != null)
                        {
                            rewrittenFirstMemberAccessor = targetContainerIfRequired.Name + "." + rewrittenFirstMemberAccessor;
                        }

                        string leftExpressionText = isSingleTokenSettingParentScopeReturnValue
                            ? scopeAccessInformation.ParentReturnValueNameIfAny!.Name
                            : rewrittenFirstMemberAccessor;

                        return new ValueSettingStatementAssignmentFormatDetails(() => $"{leftExpressionText} = {translatedExpressionContentDetails.TranslatedContent}", new NonNullImmutableList<NameToken>(new[] { singleTokenAsName }));
                    }
                }

                // This is a particularly fun special case to check for - if within a LET or SET property and there is a value-setting statement where the left-hand
                // side is solely the name of the property then.. ignore it. Ignore the set-target, at least, the right-hand side of the statement should be evaluated
                // and an error raised if it does not meet the LET / SET semantics (if it is not evaluated as an object reference when the statement specified SET, for
                // example). But the left-hand side can not be used as a return value as LET / SET property functions do not return anything and VBScript decides not
                // to interpret it as a recursive call to the property LET / SET itself. Note that this is unlike if the left-hand side is the property name with
                // brackets, that WILL be interpreted as a recursive call - eg.
                //
                //   PROPERTY LET Name(ByVal value)
                //     Name = value    ' Does basically nothing, throws an error if value is not a value type, but that's it
                //     Name() = value  ' This creates an infinite loop
                //   END PROPERTY
                //
                // We only need to check for the no-bracket special case, the with-brackets special case will be handled by not early-exiting here and lettting the
                // normal processing continue.
                if ((targetReferenceDetailsIfAvailable != null)
                && (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property)
                && (rewrittenFirstMemberAccessor == _nameRewriter.GetMemberAccessTokenName(scopeAccessInformation.ScopeDefiningParent.Name))
                && (scopeAccessInformation.ParentReturnValueNameIfAny == null) // ParentReturnValueNameIfAny being null means this is a LET / SET property (not a GET)
                && (callExpressionSegment.ZeroArgumentBracketsPresence != CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present))
                {
                    // We need to wrap in either VAL or OBJ depending upon whether the value-setting statement specified SET or not. The "translatedExpression" content
                    // should already have an OBJ wrapper if the value-setting statement specifies SET but we need to be sure. We don't want redundant OBJ wrapping,
                    // though, so a simple StartsWith check is performed.
                    string wrapperFunction;
                    if (valueSettingStatement.ValueSetType == ValueSetTypeOptions.Let)
                    {
                        wrapperFunction = _supportRefName.Name + ".VAL";
                    }
                    else
                    {
                        wrapperFunction = _supportRefName.Name + ".OBJ";
                    }

                    return new ValueSettingStatementAssignmentFormatDetails(() => translatedExpressionContentDetails.TranslatedContent.StartsWith(wrapperFunction + "(", StringComparison.Ordinal)
                        ? translatedExpressionContentDetails.TranslatedContent
                        : wrapperFunction + "(" + translatedExpressionContentDetails.TranslatedContent + ")",
                        new NonNullImmutableList<NameToken>()
                    );
                }
            }

            // If this is a more complicated case then the single assignment case covered above then we need to break it down into a target reference,
            // an optional single member accessor and zero or more arguments. For example -
            //
            //  "a(0)"                 ->  "a", null, [0]
            //  "a.Role(0)"            ->  "a", "Role", [0]
            //  "a.b.Role(0)"          ->  "a.b", "Role", [0]
            //  "a(0).Name"            ->  "a(0)", "Name", []
            //  "c.r.Fields(0).Value"  ->  "c.r.Fields(0)", "Value", []
            //
            // This allows the StatementTranslator to handle reference access until the last moment, providing the logic to access the "target". Then
            // there is much less to do when determining how to set the value on the target. The case where there are arguments is the only time that
            // defaults need to be considered (eg. "a(0)" could be an array access if "a" is an array or it could be a default property access if "a"
            // has a default indexed property).
            //
            // 2014-07-03 DWR: The above examples all assume that "a" is an arrays or an objects with settable properties (with a default settable
            // property in the first case) but VBScript will also allow "a(0) = 1" to compile if "a" is a function. It will fail at run time but, in
            // the interests of compability, these statements need to be translated into C# statements that compile but fail at run time. If the above
            // logic was applied to a function then "a(0) = 1" would become "_.SET(1, a, null, _.ARGS.Val(0))" which will not compile as the "a"
            // reference is a function. It needs to be translated into "_.SET(1, _outer, "a", _.ARGS.Val(0))" instead. This is handled with a special
            // case below (it is only in the "callExpressionSegments.Count == 1" condition).

            // Get a set of CallExpressionSegments..
            List<CallSetItemExpressionSegment> callExpressionSegments;
            if (callExpressionSegment != null)
            {
                callExpressionSegments = new List<CallSetItemExpressionSegment> { callExpressionSegment };
            }
            else
            {
                CallSetExpressionSegment? callSetExpressionSegment = expressionSegment as CallSetExpressionSegment;
                if (callSetExpressionSegment == null)
                {
                    throw new ArgumentException("The ValueToSet should always be described by a single codeExpression containing a single segment, of type CallExpressionSegment or CallSetExpressionSegment");
                }

                callExpressionSegments = callSetExpressionSegment.CallExpressionSegments.ToList();
            }

            // If the last CallExpressionSegment has more than two member accessor then it needs breaking up since we need a target, at most a single
            // member accessor against that target and arguments. So if there are more than two member accessors in the last segments then we want to
            // split it so that all but one are in one segment (with no arguments) and then the last one (to go WITH the arguments) in the last entry.
            int numberOfMemberAccessTokensInLastCallExpressionSegment = callExpressionSegments.Last().MemberAccessTokens.Count;
            if (numberOfMemberAccessTokensInLastCallExpressionSegment > 2)
            {
                CallSetItemExpressionSegment lastCallExpressionSegments = callExpressionSegments.Last();
                callExpressionSegments.RemoveAt(callExpressionSegments.Count - 1);
                callExpressionSegments.Add(
                    new CallExpressionSegment(lastCallExpressionSegments.LineIndex,
                        lastCallExpressionSegments.MemberAccessTokens.Take(numberOfMemberAccessTokensInLastCallExpressionSegment - 1).ToArray(),
                        [],
                        CallExpressionSegment.ArgumentBracketPresenceOptions.Absent // Can't be any brackets as we're splitting a CallExpressionSegment in two
                    )
                );
                callExpressionSegments.Add(
                    new CallExpressionSegment(callExpressionSegments.Last().LineIndex,
                        new[] { lastCallExpressionSegments.MemberAccessTokens.Last() },
                        lastCallExpressionSegments.Arguments,
                        lastCallExpressionSegments.ZeroArgumentBracketsPresence
                    )
                );
            }

            // Now we either have a single segment in the set that has no more than two member accessors (lending itself to easy extraction of a
            // target and optional member accessor) or we have multiple segments where all but the last one define the target and the last entry
            // has the optional member accessor and any arguments.
            string targetAccessorName;
            string[]? optionalMemberAccessor;
            ParsingExpression[] arguments;
            if (callExpressionSegments.Count == 1)
            {
                // The single CallExpressionSegment may have one or two member accessors
                IToken targetAccessor = callExpressionSegments[0].MemberAccessTokens.First();
                targetAccessorName = _nameRewriter.GetMemberAccessTokenName(targetAccessor);
                if (callExpressionSegments[0].MemberAccessTokens.Count == 1)
                {
                    optionalMemberAccessor = null;
                }
                else
                {
                    optionalMemberAccessor = [callExpressionSegments[0].MemberAccessTokens.Skip(1).Single().Content];
                }

                arguments = callExpressionSegments[0].Arguments.ToArray();

                NameToken? targetAccessorNameToken = targetAccessor as NameToken;
                DeclaredReferenceDetails? targetReferenceDetailsIfAvailable = (targetAccessorNameToken == null) ? null : scopeAccessInformation.TryToGetDeclaredReferenceDetails(targetAccessorNameToken, _nameRewriter);
                if (targetReferenceDetailsIfAvailable == null)
                {
                    if (callExpressionSegment!.ZeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
                    {
                        // If an undeclared variable is accessed like a function - eg. "a() = 1" - then it's a type mismatch
                        targetAccessorName = TranslateIntoErrorRaise(typeof(TypeMismatchException), TranslateIntoErrorTextMessage(targetAccessor, null));
                    }
                    else if (scopeAccessInformation.ScopeDefiningParent.Scope != ScopeLocationOptions.WithinFunctionOrPropertyOrWith)
                    {
                        // If an undeclared variable is accessed within a function (or property) then it is treated as if it was declared to be restricted
                        // to the current scope, so the targetAccessor does not require a prefix in this case (this means that the UndeclaredVariables data
                        // returned from this process should be translated into locally-scoped DIM statements at the top of the function / property).
                        targetAccessorName = _envRefName.Name + "." + targetAccessorName;
                    }
                }
                else
                {
                    // If anything other than a property is accessed like a function - eg. "a() = 1" then it's a type mismatch. This includes functions since
                    // what we're considering is the target of a value-setting statement and it's not valid to try to set a function to something! (Settable)
                    // properties are an exception, they are a weird hybrid of a function and a settable reference and VBScript allows them - "p() = 1" is
                    // acceptable within a class where "p" is a settable property.
                    bool invalidZeroArgumentBracketsArePresent;
                    if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Class)
                    {
                        // the name of a class as the target ("N = 1", "Set N = New N") is error 501 (Illegal assignment) when the line runs, a member of it
                        // ("N.V = 1") 500 (Variable is undefined), with arguments ("N(1) = 2") 13, as VBScript - it was a translation error (issue #422 F24)
                        invalidZeroArgumentBracketsArePresent = false;
                        targetAccessorName = TranslateIntoClassNameErrorRaise(scopeAccessInformation, targetAccessor, (optionalMemberAccessor != null)
                            ? typeof(VariableIsUndefinedException)
                            : ((arguments.Length > 0) || (callExpressionSegment!.ZeroArgumentBracketsPresence == CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)) ? typeof(TypeMismatchException) : typeof(IllegalAssignmentException));
                    }
                    else if (callExpressionSegment!.ZeroArgumentBracketsPresence != CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Present)
                    {
                        invalidZeroArgumentBracketsArePresent = false;
                    }
                    else if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property)
                    {
                        invalidZeroArgumentBracketsArePresent = false;
                    }
                    else
                    {
                        invalidZeroArgumentBracketsArePresent = true;
                    }

                    bool isSingleTokenSettingParentScopeReturnValue = (
                        (scopeAccessInformation.ParentReturnValueNameIfAny != null) &&
                        targetAccessorName == _nameRewriter.GetMemberAccessTokenName(scopeAccessInformation.ScopeDefiningParent.Name)
                    );
                    if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Class)
                    {
                        // (the error of the name of a class - see above)
                    }
                    else if (invalidZeroArgumentBracketsArePresent)
                    {
                        targetAccessorName = TranslateIntoErrorRaise(typeof(TypeMismatchException), TranslateIntoErrorTextMessage(targetAccessor, null));
                    }
                    else if ((targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Constant)
                             || ((targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Function) && !isSingleTokenSettingParentScopeReturnValue))
                    {
                        // If the target is a constant or function then it's an illegal assignment error (note that the "type mismatch" zero-argument bracket
                        // error checked for above takes precedence, so "a() = 1" will result in a "Type mismatch" if "a" is a constant, while "a = 1" will
                        // result in an "Illegal assignment"). Note that in the case in which it is a function, this applies whether or not the current
                        // statement is within that function - obviously when outside it, trying to set a value to that function would be invalid but
                        // when INSIDE it, it's invalid too. If within a property getter, it is NOT invalid to use argument-less brackets (which is
                        // not very consistent).
                        string errorInfoText = (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Constant)
                            ? "The left-hand side of an assignment cannot be a constant."
                            : "The left-hand side of an assignment cannot be a function.";
                        targetAccessorName = TranslateIntoErrorRaise(typeof(IllegalAssignmentException), TranslateIntoErrorTextMessage(targetAccessor, errorInfoText));
                    }
                    else
                    {
                        if (isSingleTokenSettingParentScopeReturnValue)
                        {
                            targetAccessorName = scopeAccessInformation.ParentReturnValueNameIfAny!.Name;
                        }
                        else if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.ExternalDependency)
                        {
                            targetAccessorName = _envRefName.Name + "." + targetAccessorName;
                        }
                        else if (targetReferenceDetailsIfAvailable.ScopeLocation == ScopeLocationOptions.OutermostScope)
                        {
                            targetAccessorName = _outerRefName.Name + "." + targetAccessorName;
                        }
                        else if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Function)
                        {
                            // 2014-07-03 DWR: This is the special case talked about above - eg. "a(0) = 1" where "a" is a function. It can not be
                            // translated into "_.SET(1, a, null, _.ARGS.Val(0))" since the first argument of "SET" requires an obect and "a" is a
                            // function. Instead it must be translated into "_.SET(1, _outer, "a", _.ARGS.Val(0))". This is only a problem where
                            // there is a single "callExpressionSegments" entry since this is the only case where the first named target is extracted
                            // from its arguments - eg. "a(0).Name = 1" is represented by two callExpressionSegments ("a(0)" and ".Name") which will
                            // be translated into "_.SET(1, _.CALL(this, _outer, "a"), "Name", _.ARGS.Val(0))" and not require any special messing around.
                            IExpressionSegment[] targetAccessCallExpressionSegments = new IExpressionSegment[]
                            {
                                new CallExpressionSegment(callExpressionSegments.Single().LineIndex,
                                    callExpressionSegments.Single().MemberAccessTokens.Take(1).ToArray(),
                                    [],
                                    CallSetItemExpressionSegment.ArgumentBracketPresenceOptions.Absent
                                )
                            };
                            targetAccessorName =
                                _statementTranslator.TranslateParsingExpression(
                                    new ParsingExpression(targetAccessCallExpressionSegments),
                                    scopeAccessInformation,
                                    ExpressionReturnTypeOptions.NotSpecified
                                ).TranslatedContent;
                        }
                        else if (targetReferenceDetailsIfAvailable.ReferenceType == ReferenceTypeOptions.Property)
                        {
                            // If the target is a property then it must be on the current "this" reference (otherwise the "target" would have to be
                            // that other instance and the property name would be a member accessor against that target)
                            // - Note: Moving the target name down into being a member accessor means that we can revert to using the non-rewritten
                            //   NameToken Content value (the targetAccessorName will have been through the nameRewriter, which is not necessary
                            //   now that it will appear as a string in a SET call - and less name-rewriting in the output is better)
                            optionalMemberAccessor = [targetAccessor.Content];
                            targetAccessorName = "this";
                        }
                    }
                }

                // Err.Number = 5, Err.Description = "x", Err.Source = ..: the Err object of the runtime, as when Err is read (it was "_env.Err" - issue #252)
                if ((targetAccessor is BuiltInValueToken) && targetAccessor.Content.Equals("Err", StringComparison.OrdinalIgnoreCase) && (optionalMemberAccessor != null))
                    targetAccessorName = _supportRefName.Name + ".ERR";
            }
            else
            {
                CallSetItemExpressionSegment[] targetAccessCallExpressionSegments = callExpressionSegments.Take(callExpressionSegments.Count - 1).ToArray();
                IExpressionSegment[] targetAccessExpressionSegments = (targetAccessCallExpressionSegments.Length > 1)
                    ? new IExpressionSegment[] { new CallSetExpressionSegment(targetAccessCallExpressionSegments) }
                    : new IExpressionSegment[] { targetAccessCallExpressionSegments.Single() };

                // The last CallExpressionSegment may only have one member accessor
                // - Note: it may have zero member accessors if the assignment target was of the form "a(0, 1)(2)"
                CallSetItemExpressionSegment lastCallExpressionSegment = callExpressionSegments.Last();
                IReadOnlyCollection<IToken> optionalMemberAccessTokensForLastCallExpressionSegment = lastCallExpressionSegment.MemberAccessTokens;

                targetAccessorName =
                    _statementTranslator.TranslateParsingExpression(
                        new ParsingExpression(targetAccessExpressionSegments),
                        scopeAccessInformation,
                        ExpressionReturnTypeOptions.NotSpecified
                    ).TranslatedContent;

                if (optionalMemberAccessTokensForLastCallExpressionSegment.Count == 0)
                {
                    optionalMemberAccessor = null;
                }
                else
                {
                    if (optionalMemberAccessTokensForLastCallExpressionSegment.Count > 1)
                    {
                        // test:XSetM1opt0opt0
                        optionalMemberAccessor = optionalMemberAccessTokensForLastCallExpressionSegment.Select(x => x.Content).ToArray();
                    }
                    else
                    {
                        optionalMemberAccessor = [optionalMemberAccessTokensForLastCallExpressionSegment.Single().Content];
                    }
                }
                arguments = lastCallExpressionSegment.Arguments.ToArray();

                // Note: In this case, we don't have to apply any special logic to make "return value replacements" for assignment targets
                // (when "F2 = 1" is setting the return value for the function "F2" that we're inside of, for example) since this will be
                // handled by the statement translator. The cases above where there was only a single token or only a single call
                // codeExpression segment needed additional logic since they don't use the statement translator for the left hand
                // side of the assignment codeExpression.
            }

            // Regardless of how we've gone about trying to access the data in the callExpressionSegments data above, we now need to get a
            // set of all variables that are accessed so that later on we can identify any undeclared variable access attempts
            // - TODO: If manipulated segments to include function return value, it shouldn't affect the variablesAccessed retrieval but
            //   need to make a note explaining how/why
            IReadOnlyCollection<NameToken> variablesAccessed;
            if (callExpressionSegments.Count == 0)
            {
                variablesAccessed = [];
            }
            else
            {
                // We will have one or more CallSetItemExpressionSegment instances, the first of which will always have at least one
                // Member Access Token since the segments were initially extracted from a CallExpressionSegment (which always has at
                // least one) or from a CallSetExpressionSegment (whose first segment always has at least one). This means that we
                // can always reform the segment(s) back into either CallExpressionSegment or CallSetExpressionSegment, which
                // can then be passed to the statementTranslator to analyse for accessed variables.
                IExpressionSegment expressionToAnalyseForVariablesAccessed;
                if (callExpressionSegments.Count == 1)
                {
                    expressionToAnalyseForVariablesAccessed = new CallExpressionSegment(callExpressionSegments[0].LineIndex,
                        callExpressionSegments.First().MemberAccessTokens,
                        callExpressionSegments.First().Arguments,
                        callExpressionSegments.First().ZeroArgumentBracketsPresence
                    );
                }
                else
                {
                    expressionToAnalyseForVariablesAccessed = new CallSetExpressionSegment(callExpressionSegments);
                }

                variablesAccessed = _statementTranslator.TranslateParsingExpression(
                        new ParsingExpression(new[] { expressionToAnalyseForVariablesAccessed }),
                        scopeAccessInformation,
                        ExpressionReturnTypeOptions.NotSpecified
                    )
                    .VariablesAccessed;
            }

            // Note: The translatedExpression will already account for whether the statement is of type LET or SET. The valueToSetTo comes
            // first in this method signature since it needs to be evaluated before the target or any arguments in case any errors occur -
            // eg. in "a(b()) = c()", if "c()" raise an error then no effort to evaluate "b()" should be made.
            // Recall that
            string argumentsInitialization;
            bool allArgsConfirmedToBeByVal;
            bool usesArgProvider = true;
            if (arguments.Length != 0)
            {
                allArgsConfirmedToBeByVal = StatementTranslator.ArgumentsWouldBePassedByValBasedUponItsContent(arguments, scopeAccessInformation, _nameRewriter);
                usesArgProvider = false;
#pragma warning disable CA1508 // Avoid dead conditional code
                if (allArgsConfirmedToBeByVal || usesArgProvider == false)
                {
                    // SETm0a1..SETm0a3 / SETm1a1..SETm1a3 (eg. "ws.Cells(1, 2) = v", test: ComParity_ExcelApplication)
                    if (arguments.Length > 3)
                    {
                        throw new NotImplementedException($"a:{arguments.Length}");
                    }
                    argumentsInitialization = "";
                    for (int ixArg = 0; ixArg < arguments.Length; ixArg++)
                    {
                        ParsingExpression argumentExpr = arguments[ixArg];
                        TranslatedStatementContentDetails argumentContent = _statementTranslator.TranslateParsingExpression(argumentExpr, scopeAccessInformation, ExpressionReturnTypeOptions.NotSpecified);
                        variablesAccessed = variablesAccessed.ConcatCollection(argumentContent.VariablesAccessed);
                        if (ixArg > 0)
                        {
                            argumentsInitialization += ", ";
                        }
                        argumentsInitialization += argumentContent.TranslatedContent;
                    }
                }
                else
                {
                    // VBScript: aryFormattedData(i) =
                    // test: UnitSelection_Renderer_NoSelects Line:413
                    if (arguments.Length > 1)
                    {
                        throw new NotImplementedException($"a:{arguments.Length}");
                    }
                    TranslatedStatementContentDetails argumentsContent = _statementTranslator.TranslateAsArgumentProvider(arguments, scopeAccessInformation, forceAllArgumentsToBeByVal: false);
                    variablesAccessed = variablesAccessed.ConcatCollection(argumentsContent.VariablesAccessed);
                    argumentsInitialization = argumentsContent.TranslatedContent ?? "";
                }
#pragma warning restore CA1508 // Avoid dead conditional code
            }
            else
            {
                allArgsConfirmedToBeByVal = true;
                argumentsInitialization = "";
            }
            string methodNameSet;
            if ((argumentsInitialization.Length == 0) && (optionalMemberAccessor == null))
            {
                // No member accessors and no arguments on the target: the assignment is invalid (a Sub / Function of the script - "LogText = x"), the
                // target is the raise of the error (Illegal assignment, 501). As VBScript: the value first (its own error comes first: LogText = 1 / 0 is
                // 11), then the error - the arguments of the call are evaluated from left to right, the error is raised before SET runs. It compiles,
                // the error comes when the line runs (issue #405 - the call had the arguments of an older SET signature: CS7036)
                methodNameSet = nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1a0);
                return new ValueSettingStatementAssignmentFormatDetails(() => $"{_supportRefName.Name}.{methodNameSet}(this, {translatedExpressionContentDetails.TranslatedContent}, \"\", {targetAccessorName})", // Pass "this" as the "context" argument
                    variablesAccessed
                );
            }

            if (optionalMemberAccessor == null)
            {
                if (argumentsInitialization.Length == 0)
                {
                    methodNameSet = nameof(IAccessValuesUsingVBScriptRulesExtensions.SETnm);
                }
                else
                {
                    if (arguments.Length != 0)
                    {
                        if (allArgsConfirmedToBeByVal)
                        {
                            methodNameSet = arguments.Length switch
                            {
                                1 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm0a1),
                                2 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm0a2),
                                3 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm0a3),
                                _ => throw new NotImplementedException($"a:{arguments.Length}"),
                            };
                        }
                        else
                        {
                            if (usesArgProvider)
                            {
                                methodNameSet = nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1argp);
                            }
                            else
                            {
                                methodNameSet = arguments.Length switch
                                {
                                    1 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm0a1),
                                    2 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm0a2),
                                    3 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm0a3),
                                    _ => throw new NotImplementedException($"a:{arguments.Length}"),
                                };
                            }
                        }
                    }
                    else
                    {
                        methodNameSet = nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.SET);
                    }
                }
            }
            else
            {
                if (arguments.Length != 0)
                {
                    if (usesArgProvider)
                    {
                        methodNameSet = nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1argp);
                    }
                    else
                    {
                        methodNameSet = arguments.Length switch
                        {
                            1 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1a1),
                            2 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1a2),
                            3 => nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1a3),
                            _ => throw new NotImplementedException($"a:{arguments.Length}"),
                        };
                    }
                }
                else
                {
                    methodNameSet = nameof(IAccessValuesUsingVBScriptRulesExtensions.SETm1a0);
                }
            }

            if (optionalMemberAccessor == null)
            {
                if (argumentsInitialization.Length == 0)
                {
                    return new ValueSettingStatementAssignmentFormatDetails(() => $"{_supportRefName.Name}.{methodNameSet}(this, {RenderNnO(targetAccessorName)}, {translatedExpressionContentDetails.TranslatedContent})", // Pass "this" as the "context" argument
                        variablesAccessed
                    );
                }
                else
                {
                    return new ValueSettingStatementAssignmentFormatDetails(() => $"{_supportRefName.Name}.{methodNameSet}(this, {RenderNnO(targetAccessorName)}, {argumentsInitialization}, {translatedExpressionContentDetails.TranslatedContent})", // Pass "this" as the "context" argument
                        variablesAccessed
                    );

                }
            }
            else
            {
                if (optionalMemberAccessor.Length > 1)
                {
                    // test:XSetM1opt0opt0 - "a.B(1).C.D = v": the members before the last one are read ("a.B(1).C"), the last one is set ("D" -
                    // with the arguments of the target, if any)
                    string targetOfLastMember = targetAccessorName;
                    for (int ix = 0; ix < optionalMemberAccessor.Length - 1; ix++)
                    {
                        string callName = nameof(IAccessValuesUsingVBScriptRulesExtensions.CALLm1v0);
                        targetOfLastMember = $@"{_supportRefName.Name}.{callName}(this, _.NnO({targetOfLastMember}, ""(call result)""), {optionalMemberAccessor[ix].ToLiteral()})";
                    }
                    string lastMemberText = optionalMemberAccessor[optionalMemberAccessor.Length - 1].ToLiteral();
                    string assignment = (argumentsInitialization.Length == 0)
                        ? $@"{_supportRefName.Name}.{methodNameSet}(this, _.NnO({targetOfLastMember}, ""(call result)""), {lastMemberText}, {translatedExpressionContentDetails.TranslatedContent})" // Pass "this" as the "context" argument
                        : $@"{_supportRefName.Name}.{methodNameSet}(this, _.NnO({targetOfLastMember}, ""(call result)""), {lastMemberText}, {argumentsInitialization}, {translatedExpressionContentDetails.TranslatedContent})";
                    return new ValueSettingStatementAssignmentFormatDetails(() => assignment, variablesAccessed);
                }
                else
                {
                    string memberAccessorText = optionalMemberAccessor[0].ToLiteral();
                    if (argumentsInitialization.Length == 0)
                    {
                        return new ValueSettingStatementAssignmentFormatDetails(() => $"{_supportRefName.Name}.{methodNameSet}(this, {RenderNnO(targetAccessorName)}, {memberAccessorText}, {translatedExpressionContentDetails.TranslatedContent})", // Pass "this" as the "context" argument
                            variablesAccessed
                        );
                    }
                    else
                    {
                        return new ValueSettingStatementAssignmentFormatDetails(() => $"{_supportRefName.Name}.{methodNameSet}(this, {RenderNnO(targetAccessorName)}, {memberAccessorText}, {argumentsInitialization}, {translatedExpressionContentDetails.TranslatedContent})", // Pass "this" as the "context" argument
                            variablesAccessed
                        );
                    }
                }
            }
        }

        private static string TranslateIntoErrorTextMessage(IToken target, string? additionalInfo)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (target.Content == null)
                throw new ArgumentException("Null target.Content value");
            return additionalInfo != null ? ("'" + target.Content + $"' (line {target.LineIndex}) : " + additionalInfo).ToLiteral() : ("'" + target.Content).ToLiteral();
        }
        /// <summary>
        /// The raise of an error of the name of a class used as a variable (issue #422 F24) - with the name as the class declares it ("Illegal
        /// assignment: 'Nx'" for "nX = 1", as VBScript)
        /// </summary>
        private string TranslateIntoClassNameErrorRaise(ScopeAccessInformation scopeAccessInformation, IToken target, Type exceptionClass)
        {
            string name = scopeAccessInformation.Classes.FirstOrDefault(c => string.Equals(c.Content, target.Content, StringComparison.OrdinalIgnoreCase))?.Content ?? target.Content;
            if (exceptionClass == typeof(VariableIsUndefinedException))
                return $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.RAISEERROR)}(new {exceptionClass.FullName}({name.ToLiteral()}, {target.LineIndex}))";
            return TranslateIntoErrorRaise(exceptionClass, ("'" + name + "'").ToLiteral());
        }

        private string TranslateIntoErrorRaise(Type exceptionClass, string contentLiteral)
        {
            if (exceptionClass == null)
                throw new ArgumentException("Null/blank exceptionClassName specified");
            return $"{_supportRefName.Name}.{nameof(IProvideVBScriptCompatFunctionalityToIndividualRequests.RAISEERROR)}(new {exceptionClass.FullName}({contentLiteral}))";
        }

        private sealed class ValueSettingStatementAssignmentFormatDetails
        {
            public ValueSettingStatementAssignmentFormatDetails(Func<string> assignmentFormat, IReadOnlyCollection<NameToken> variablesAccessed)
            {
                AssignmentFormat = assignmentFormat ?? throw new ArgumentNullException(nameof(assignmentFormat));
                VariablesAccessed = variablesAccessed ?? throw new ArgumentNullException(nameof(variablesAccessed));
            }

            /// <summary>
            /// This will never be null
            /// </summary>
            public Func<string> AssignmentFormat { get; private set; }

            /// <summary>
            /// This will never be null
            /// </summary>
            public IReadOnlyCollection<NameToken> VariablesAccessed { get; private set; }
        }
    }
}