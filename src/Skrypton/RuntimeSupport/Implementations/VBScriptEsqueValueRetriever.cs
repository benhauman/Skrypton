using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace Skrypton.RuntimeSupport.Implementations
{
    /// <summary>
    /// When this has to use reflection to inspect a target class to determine how to access a member function or property, it caches that lookup and so
    /// subsequent requests for the same type and member will be faster. The intention is that an instance of this be used across all requests that may
    /// be executing and so is written to be thread safe.
    /// </summary>
    public sealed class VBScriptEsqueValueRetriever : IAccessValuesUsingVBScriptRules
    {
        // It's feasible that access to the invoker cacher will need to support multi-threaded access depending upon the application in question, so the
        // ConcurrentDictionary seems like a good choice. The most common cases I'm envisaging are for the cache to be built up as various execution paths
        // are followed and then for it to essentially become full. The ConcurrentDictionary allows lock-free reading and so doesn't introduce any costs
        // once this situation is reached.
        private readonly Func<string, int, string> _nameRewriter;
        private readonly AbsentDefaultMemberOnComObjectCacheOptions _absentDefaultMemberOnComObjectCacheOptions;
        private readonly CultureInfo _culture;
        private readonly ConcurrentDictionary<InvokerCacheKey, GetterInfo> _getInvokerCache;
        private readonly ConcurrentDictionary<InvokerCacheKey, SetInvoker> _setInvokerCache;
        private readonly ConcurrentDictionary<string, bool> _absentDefaultMemberCache;
        private readonly ConcurrentDictionary<Type, Func<object, IEnumerator>> _duckTypeEnumeratorBuilderCache;
        public VBScriptEsqueValueRetriever(Func<string, int, string> nameRewriter, AbsentDefaultMemberOnComObjectCacheOptions absentDefaultMemberOnComObjectCacheOptions, CultureInfo culture)
        {
            if ((absentDefaultMemberOnComObjectCacheOptions != AbsentDefaultMemberOnComObjectCacheOptions.CacheByTypeDescriptorClassName)
            && (absentDefaultMemberOnComObjectCacheOptions != AbsentDefaultMemberOnComObjectCacheOptions.DoNotCache))
                throw new ArgumentOutOfRangeException(nameof(absentDefaultMemberOnComObjectCacheOptions));

            _nameRewriter = nameRewriter ?? throw new ArgumentNullException(nameof(nameRewriter));
            _absentDefaultMemberOnComObjectCacheOptions = absentDefaultMemberOnComObjectCacheOptions;
            _culture = culture ?? throw new ArgumentNullException(nameof(culture));
            _getInvokerCache = new ConcurrentDictionary<InvokerCacheKey, GetterInfo>();
            _setInvokerCache = new ConcurrentDictionary<InvokerCacheKey, SetInvoker>();
            _absentDefaultMemberCache = new ConcurrentDictionary<string, bool>();
            _duckTypeEnumeratorBuilderCache = new ConcurrentDictionary<Type, Func<object, IEnumerator>>();
        }

        /// <summary>
        /// The same rules for another culture (SetLocale - the run of a script gets its own)
        /// </summary>
        internal VBScriptEsqueValueRetriever WithCulture(CultureInfo culture) => new VBScriptEsqueValueRetriever(_nameRewriter, _absentDefaultMemberOnComObjectCacheOptions, culture);

        public enum AbsentDefaultMemberOnComObjectCacheOptions
        {
            CacheByTypeDescriptorClassName,
            DoNotCache
        }

        /// <summary>
        /// Try to reduce a reference down to a value type, applying VBScript defaults logic - returns true if this is possible, returns false if it
        /// is not possible and throws an exception if one was raised while a default member was being evaluated (where applicable). Ift rue is
        /// returned then the out asValueType argument will be the manipulated value. If false is returned but the target reference had a default
        /// parameterless member, then the out asValueType argument will be given the value of this member (even though it was determined that
        /// this reference was not a value type. If false is returned and the target reference did not have a parameterless default member,
        /// then the out asValueType argument will be a reference to the target (set to the same reference that the "o" argument has).
        /// </summary>
        public bool TryVAL(object? o, out bool parameterLessDefaultMemberWasAvailable, out object? asValueType)
        {
            // a GetRef reference without parameters: its value is the result of the call (x = GetRef("Hello") without Set - issue #256)
            if ((o is Delegate procedure) && (procedure.GetType().GetMethod("Invoke")!.GetParameters().Length == 0))
            {
                asValueType = procedure.DynamicInvoke();
                parameterLessDefaultMemberWasAvailable = true;
                return IsVBScriptValueType(asValueType);
            }

            if (IsVBScriptValueType(o))
            {
                asValueType = o!;
                parameterLessDefaultMemberWasAvailable = false;
                return true;
            }

            if (IsVBScriptNothing(o))
            {
                asValueType = o!;
                parameterLessDefaultMemberWasAvailable = false;
                return false;
            }

            DefaultMemberDetails defaultMemberPresenceSummary = GetDefaultMemberPresenceSummary(o);
            if (defaultMemberPresenceSummary.IsDefaultMemberPresent)
            {
                // If the default value had to be evaluated in order to determine that a default member was present, and an exception occurred
                // during this evaluation, then the exception must be re-thrown (but the fact that it occurred DURING evaluation of the default
                // member meant that the default member was identified)
                if (defaultMemberPresenceSummary.ExceptionEncounteredWhileEvaluatingDefaultMemberIfAny != null)
                    throw defaultMemberPresenceSummary.ExceptionEncounteredWhileEvaluatingDefaultMemberIfAny;

                // Note: We don't recursively try defaults, so if this default is still not a value type then we're out of luck
                object? defaultValueFromObject = defaultMemberPresenceSummary.WasDefaultMemberRetrieved
                    ? defaultMemberPresenceSummary.DefaultMemberValueIfRetrieved!
                    : GetDefaultValueFromObject(o!);
                asValueType = defaultValueFromObject;
                parameterLessDefaultMemberWasAvailable = true;
                return IsVBScriptValueType(defaultValueFromObject);
            }

            asValueType = o;
            parameterLessDefaultMemberWasAvailable = false;
            return false;
        }

        /// <summary>
        /// The C# name of a name of the script ("Add" is "rewritten_Add") - GetRef finds the procedure by it (issue #256)
        /// </summary>
        internal string RewriteName(string name) => _nameRewriter(name, 0);

        /// <summary>
        /// The name of a member of a class of the script as its C# class has it ("Add" is "rewritten_Add"), other names as they are
        /// </summary>
        private string? MemberNameOf(object target, string? name) => ((target is Compat.BasicIReflectImplementation) && !string.IsNullOrEmpty(name)) ? RewriteName(name!) : name;

        /// <summary>
        /// Reduce a reference down to a value type, applying VBScript defaults logic - thrown an exception if this is not possible (null is
        /// acceptable as an input and corresponding return value)
        /// </summary>
        public object VAL(object? o, string? exceptionMessageForInvalidContent = null)
        {
            return VALCore(o, exceptionMessageForInvalidContent, throwOnNothing: true);
        }
        internal object VALCore(object? o, string? exceptionMessageForInvalidContent, bool throwOnNothing)
        {
            if (o is Missing)
                throw new TypeMismatchException(exceptionMessageForInvalidContent ?? "''"); // an omitted argument (VT_ERROR) as a value: InStr(, "abc", "b") is a Type mismatch (issue #284)
            bool parameterLessDefaultMemberWasAvailable;
            if (TryVAL(o, out parameterLessDefaultMemberWasAvailable, out o))
                return o!;

            if (IsVBScriptNothing(o))
                return !throwOnNothing ? DBNull.Value : throw new ObjectVariableNotSetException(exceptionMessageForInvalidContent ?? ""); // lubo
            // an object whose default member needs arguments (y = dict, without Set: Item(key)) is error 450, as with VBScript (issue #257)
            if ((o != null) && Enumerable.Range(1, MaximumArgumentCountForArityCheck - 1).Any(count => GetDefaultGetMethods(o.GetType(), count, allowPrivateAccess: false).Length > 0))
                throw WrongNumberOfArguments();
            throw new ObjectDoesNotSupportPropertyOrMemberException(exceptionMessageForInvalidContent ?? "Invalid argument.");
        }

        /// <summary>
        /// This will try to return information about the absence or presence of a parameter-less default member on the type of the specified reference.
        /// It might be necessary to try to retrieve the value of the default member to do so - and if so, an exception may be raised in the attempt.
        /// All of this information will be included in the returned DefaultMemberDetails instance (which will never be null). This will only allow
        /// an exception to be raised from the function itself for a null argument, which is invalid. The information will be cached, associated
        /// with the target type - for types where it was necessary to try to call the default member, this will prevent subsequent queries from
        /// having to do so, which can make them much quicker (particularly if the access throws an exception).
        /// </summary>
        private DefaultMemberDetails GetDefaultMemberPresenceSummary(object? o)
        {
            if (o == null)
                throw new ArgumentNullException(nameof(o));

            string? cacheKeyIfApplicable;
            Type oType = o.GetType();
            if (oType.IsCOMObject)
            {
                if (_absentDefaultMemberOnComObjectCacheOptions == AbsentDefaultMemberOnComObjectCacheOptions.DoNotCache)
                {
                    cacheKeyIfApplicable = null;
                }
                else
                {
                    cacheKeyIfApplicable = TypeDescriptor.GetClassName(o);
                    cacheKeyIfApplicable = string.IsNullOrWhiteSpace(cacheKeyIfApplicable) ? null : "COM:" + cacheKeyIfApplicable;
                }
            }
            else
            {
                cacheKeyIfApplicable = o.GetType().FullName;
            }

            // Check the cache first..
            bool cachedValueForHasTargetTypeGotDefaultMember;
            if ((cacheKeyIfApplicable != null) && _absentDefaultMemberCache.TryGetValue(cacheKeyIfApplicable, out cachedValueForHasTargetTypeGotDefaultMember))
                return cachedValueForHasTargetTypeGotDefaultMember ? DefaultMemberDetails.KnownToHaveDefault() : DefaultMemberDetails.KnownToNotHaveDefault();

#pragma warning disable CA1031 // Do not catch general exception types
            try
            {
                // .. then try to retrieve the default value for the target - if this succeeds, then we know we have a default member (add that information to the cache and
                // return the retrieved value in the "yes, this object has a default member" response)
                object? defaultValue = GetDefaultValueFromObject(o);
                if (cacheKeyIfApplicable != null)
                    _absentDefaultMemberCache.TryAdd(cacheKeyIfApplicable, true);
                return DefaultMemberDetails.RetrievedResult(defaultValue);
            }
            catch (IDispatchAccess.IDispatchAccessException e)
            {
                // An IDispatch error for DispId zero for the target we're operating on implies that the target type has no default member
                if ((e.DispIdIfKnown == 0) && (e.Target == o))
                {
                    if (cacheKeyIfApplicable != null)
                        _absentDefaultMemberCache.TryAdd(cacheKeyIfApplicable, false);
                    return DefaultMemberDetails.KnownToNotHaveDefault();
                }

                // An IDispatch error for anything else presumably occured while the default member was being executed - so we know we have one. We need to include this
                // exception in the response data, since the caller may want to re-throw it.
                if (cacheKeyIfApplicable != null)
                    _absentDefaultMemberCache.TryAdd(cacheKeyIfApplicable, true);
                return DefaultMemberDetails.ExceptionWhileEvaluatingDefault(e);
            }
            catch (MissingMemberException e)
            {
                // A missing member exception that matches the target type for a default member access implies that the target type has no default member
                if (e.RelatesTo(oType, memberNameIfAny: null))
                {
                    if (cacheKeyIfApplicable != null)
                        _absentDefaultMemberCache.TryAdd(cacheKeyIfApplicable, false);
                    return DefaultMemberDetails.KnownToNotHaveDefault();
                }

                // A missing member exception for anything else presumably occured while the default member was being executed - so we know we have one
                if (cacheKeyIfApplicable != null)
                    _absentDefaultMemberCache.TryAdd(cacheKeyIfApplicable, true);
                return DefaultMemberDetails.ExceptionWhileEvaluatingDefault(e);
            }
            catch (Exception e)
            {
                // Any other exception should indicate that a failure occured while the default member access was being executed - implying that one is present
                if (cacheKeyIfApplicable != null)
                    _absentDefaultMemberCache.TryAdd(cacheKeyIfApplicable, true);
                return DefaultMemberDetails.ExceptionWhileEvaluatingDefault(e);
            }
#pragma warning restore CA1031 // Do not catch general exception types
        }

        private object? GetDefaultValueFromObject(object o)
        {
            if (o == null)
                throw new ArgumentNullException(nameof(o));

            return InvokeGetter(o, null, [], allowPrivateAccess: false, onlyConsiderMethods: false);
        }

        /// <summary>
        /// This will never throw an exception, a value is either considered by VBScript to be a value type (including values such as Empty,
        /// Null, numbers, dates, strings, arrays) or not
        /// </summary>
        public bool IsVBScriptValueType(object? o)
        {
            return ((o == null) || (o == DBNull.Value) || (o is ValueType) || (o is ScriptCurrencyWrapper) || (o is string) || (o.GetType().IsArray));
        }

        /// <summary>
        /// Determines whether the given CLR type is capable of holding only VBScript value type instances.
        /// </summary>
        private static bool IsCLRTypeVBScriptValueType(Type t)
        {
            if (t == null)
                throw new ArgumentNullException(nameof(t));

            return t.IsValueType || typeof(DBNull).IsAssignableFrom(t) || typeof(string).IsAssignableFrom(t) || t.IsArray;
        }

        /// <summary>
        /// The comparison (o == VBScriptConstants.Nothing) will return false even if o is VBScriptConstants.Nothing due to the implementation details of
        /// DispatchWrapper. This method delivers a reliable way to test for it.
        /// </summary>
        /// <summary>
        /// What VBScript names in the description of error 424 for a member access on the target (see ObjectRequiredException.HostDescription):
        /// the local variable or parameter that a Nothing was read from (NnO), otherwise the value of the target - '' for Empty, the text of a
        /// number or string, nothing for Nothing, Null and arrays
        /// </summary>
        internal string? ScriptTargetForObjectRequired(object? target)
        {
            switch (target)
            {
                case null:
                    return "";
                case ScriptDispatchWrapper wrapper:
                    return wrapper.SourceName;
                case DBNull _:
                    return null;
                case Array _:
                    return null;
                default:
                    return STR(target);
            }
        }

        private static bool IsVBScriptNothing(object? o)
        {
            return o != null && o is ScriptDispatchWrapper dw && dw.WrappedObject == null;
        }

        /// <summary>
        /// This will only return a non-VBScript-value-type, if unable to then an exception will be raised (this is used to wrap the right-hand
        /// side of a SET assignment)
        /// </summary>
        public object OBJ(object? o, string? optionalExceptionMessageForInvalidContent = null)
        {
            if (o == null)
            {
                // Empty is not an object: "Set x = Empty", "Set x = e" of an Empty e, "Set x = F()" of a Function without a value are error 424, as
                // VBScript ("Object required: '[undefined]'") - an object of the host that returns null returns Nothing (issue #422 T7, decision D1-B)
                throw new ObjectRequiredException(optionalExceptionMessageForInvalidContent ?? "") { HostTarget = "[undefined]" };
            }
            if (IsVBScriptValueType(o))
            {
                // "Object required: '[number: 5]'" (Set x = 5), as VBScript names the value (issue #258)
                throw new ObjectRequiredException(optionalExceptionMessageForInvalidContent ?? "") { HostTarget = ValueText(o) };
            }

            return o;
        }

        /// <summary>
        /// Reduce a reference down to a boolean value type, in the same ways that VBScript would attempt.
        /// Behavior summary:
        /// - Converts numeric 0 to False.
        /// - Converts any non‑zero numeric value to True.
        /// - Converts the string "True" to True (case-insensitive).
        /// - Converts the string "False" to False (case-insensitive).
        /// - Converts Empty to False.
        /// - Throws 'Type mismatch' on:
        ///   • Null
        ///   • Nothing (objects that are not set)
        ///   • Any Object reference
        ///   • DBNull.Value (ADO)
        /// Notes:
        /// - In VBScript, Nothing is only valid for objects and cannot be cast.
        /// - Null(vbNull) and DBNull.Value are different: both cause CBool() to fail.
        /// </summary>
        public bool BOOL(object? o, string? optionalExceptionMessageForInvalidContent = null)
        {
            var ov = VAL(o, optionalExceptionMessageForInvalidContent);
            if (ov == null)
                return false;
            if (ov == DBNull.Value)
                throw new InvalidUseOfNullException(optionalExceptionMessageForInvalidContent ?? "");
            if (ov is bool)
                return (bool)ov;
            if (ov is DateTime)
                return ((DateTime)ov) != VBScriptConstants.ZeroDate;
            string? valueString = ov.ToString();
            if (valueString.Length == 0)
                throw new TypeMismatchException(optionalExceptionMessageForInvalidContent ?? "''"); // CBool(""), If "" Then: a Type mismatch (issue #240)
            if (valueString.Equals("true", StringComparison.OrdinalIgnoreCase))
                return true;
            if (valueString.Equals("false", StringComparison.OrdinalIgnoreCase))
                return false;
            double valueNumber;
            if (!TryParseNumberString(valueString, _culture, out valueNumber)) // also CBool("$1"), CBool("&H10") (issue #240)
                throw new TypeMismatchException((optionalExceptionMessageForInvalidContent ?? "") + $" ({ov})"); // "Type mismatch: 'CBool'" (issue #422 F41)
            return valueNumber != 0;
        }

        /// <summary>
        /// This wraps a call to NUM and allows an exception to be made for DBNull.Value (VBScript Null) in that the same value will be returned
        /// (it is not a valid input for NUM).
        /// </summary>
        public object NullableNUM(object o)
        {
            var ov = VAL(o);
            return (ov == DBNull.Value) ? DBNull.Value : NUM(ov);
        }

        /// <summary>
        /// Reduce a reference down to a numeric value type, applying VBScript defaults logic and then trying to parse as a number - throwing
        /// an exception if this is not possible. Null (aka VBScript Empty) is acceptable and will result in zero being returned. DBNull.Value
        /// (aka VBScript Null) is not acceptable and will result in an exception being raised, as any other invalid value (eg. a string or
        /// an object without an appropriate default property member) will. This is used by translated code and is similar in many ways to the
        /// IProvideVBScriptCompatFunctionalityToIndividualRequests.CDBL method, but it will not always return a double - it may return Int16,
        /// Int32, DateTime or other types. If there are numericValuesTheTypeMustBeAbleToContain values specified, then each of these will be
        /// passed through NUM as well and then the returned value's type will be such that it can contain all of those values (eg. if o is
        /// 1 and there are no numericValuesTheTypeMustBeAbleToContain then an Int16 will be returned, but if the return value must also be
        /// able to contain 32,768 then an Int32 representation will be returned. This means that this function may throw an overflow
        /// exception - if, for example, o is a date and it is asked to contain a numeric value that is would result in a date outside of
        /// the VBScript supported range then an overflow exception would be raised).
        /// </summary>
        public object NUM(object? o, params object[] numericValuesTheTypeMustBeAbleToContain)
        {
            // Before we try anything, we need to call VAL to ensure we don't have something VBScript wouldn't consider a "value type"
            object? oval = VAL(o);

            // Now, check whether it's a DateTime. If so, then don't try any harder to extract a value from it - VBScript considers DateTime
            // to be a numeric type.
            object valueToConvert;
            if (oval is DateTime)
            {
                valueToConvert = oval;
            }
            else
            {
                // Next, try to force it into one of the VBScript-acceptable number types - if it fails then it's a type mismatch
                try
                {
                    valueToConvert = GetAsVBScriptNumber(oval);
                }
                catch (SpecificVBScriptException)
                {
                    throw;
                }
                catch (Exception e)
                {
                    throw new TypeMismatchException($"o:{oval}", e);
                }
            }

            // Now we have a numeric value, we need to check numericValuesTheTypeMustBeAbleToContain. They all must be parseable as numbers.
            // If there are no related values or if all of the related value have the same type as the primary value then nothing has to
            // change. Otherwise we need to ensure that the type we return can contain them all..
            object[] relatedNumericValues = (numericValuesTheTypeMustBeAbleToContain ?? [])
                .Select(v => NUM(v))
                .ToArray();
            if (relatedNumericValues.Length == 0 || relatedNumericValues.All(v => v.GetType() == valueToConvert.GetType()))
            {
                return valueToConvert;
            }

            // DateTime is a special case here - if any of the values (whether the target "o" or any of the related values) is a DateTime
            // then the returned value must be a DateTime. If any of the other values exceed VBScript's expressible date range then an
            // Overflow error occurs. (Most other types can be expanded - if the was an Int16 but there are related values that exceed
            // Int16's range then a different type will be returned).
            //   eg. For i = Date() To 1000000
            //   eg. For i = 1 To Date()
            if ((valueToConvert is DateTime) || relatedNumericValues.Any(v => v is DateTime))
            {
                double[] relatedNonDateNumericValuesAsDouble = relatedNumericValues
                    .Where(v => !(v is DateTime)) // Ignore Dates since they obviously can't cause a Date overflow!
                    .Select(v => Convert.ToDouble(v, _culture))
                    .ToArray();
                if (relatedNonDateNumericValuesAsDouble.Length != 0)
                {
                    if (relatedNonDateNumericValuesAsDouble.Min() < DateToDouble(VBScriptConstants.EarliestPossibleDate))
                        throw new VBScriptOverflowException(relatedNonDateNumericValuesAsDouble.Min());
                    if (relatedNonDateNumericValuesAsDouble.Max() > DateToDouble(VBScriptConstants.LatestPossibleDate))
                        throw new VBScriptOverflowException(relatedNonDateNumericValuesAsDouble.Max());
                }
                return (valueToConvert is DateTime) ? valueToConvert : DoubleToDate(Convert.ToDouble(valueToConvert, _culture));
            }

            // If turns out that Decimal is a special case as well.. even when there is a loop constraint that is sufficiently large that
            // it requires a Double and will not fit into the VBScript Currency, the loop variable type remains type Currency and will
            // overflow (note that the relatedNumericValuesAsDouble set defined below will never have to consider dates since if any
            // of the values are dates then we will have exited above, so we don't have to worry about doing a TotalDays calculation
            // rather than calling Convert.ToDouble for everything).
            double[] relatedNumericValuesAsDouble = relatedNumericValues
                .Select(v => Convert.ToDouble(v, CultureInfo.InvariantCulture))
                .ToArray();
            if ((valueToConvert is decimal) || relatedNumericValues.Any(v => v is decimal))
            {
                if (relatedNumericValues.Length != 0)
                {
                    if (relatedNumericValuesAsDouble.Min() < (double)VBScriptConstants.MinCurrencyValue)
                        throw new VBScriptOverflowException(relatedNumericValuesAsDouble.Min());
                    if (relatedNumericValuesAsDouble.Max() > (double)VBScriptConstants.MaxCurrencyValue)
                        throw new VBScriptOverflowException(relatedNumericValuesAsDouble.Max());
                    return (valueToConvert is decimal) ? valueToConvert : Convert.ToDecimal(valueToConvert, CultureInfo.InvariantCulture);
                }
                return (decimal)valueToConvert;
            }

            // So now we know that the valueToConvert and numericValuesTheTypeMustBeAbleToContain are not all of the same type and that
            // none of them are dates. What we need to do now is take the "biggest" of all of these types and use that.
            return new[] { valueToConvert }.Concat(relatedNumericValues.Select(v => GetAsVBScriptNumber(v)))
                .Select(v =>
                {
                    // Note: Even though double can hold larger numbers then decimal, VBScript prefers decimal - eg. in the loop
                    // "For i = CDbl(0) To CDbl(1) Step CCur(0.2)" the loop variable will be a decimal
                    if (v == null)
                        throw new ArgumentNullException(nameof(v));
                    if (v is byte)
                        return Tuple.Create<int, Func<object, object>>(1, value => Convert.ToByte(value, CultureInfo.InvariantCulture));
                    if (v is short)
                        return Tuple.Create<int, Func<object, object>>(2, value => Convert.ToInt16(value, CultureInfo.InvariantCulture));
                    if (v is int)
                        return Tuple.Create<int, Func<object, object>>(3, value => Convert.ToInt32(value, CultureInfo.InvariantCulture));
                    if (v is float)
                        return Tuple.Create<int, Func<object, object>>(4, value => Convert.ToSingle(value, CultureInfo.InvariantCulture));
                    if (v is double)
                        return Tuple.Create<int, Func<object, object>>(5, value => Convert.ToDouble(value, CultureInfo.InvariantCulture));
                    if (v is decimal)
                        return Tuple.Create<int, Func<object, object>>(6, value => Convert.ToDecimal(value, CultureInfo.InvariantCulture));
                    throw new ArgumentException("Unsupported numeric type: " + v.GetType());
                })
                .OrderBy(v => v.Item1)
                .Last()
                .Item2(valueToConvert);
        }

        /// <summary>
        /// This is similar to NullableNUM in that it is used for comparisons involving date literals, where the other side has to be interpreted as
        /// a date but must also support null. It wraps DATE (and so supports all VBScript date parsing methods).
        /// </summary>
        public object NullableDATE(object o)
        {
            var ov = VAL(o);
            return (ov == DBNull.Value) ? DBNull.Value : (object)DATE(ov);
        }

        /// <summary>
        /// Reduce a reference down to a date value type, applying VBScript defaults logic and then taking a date representation. Numeric values are
        /// acceptable (taken as the number of days since the zero date, with support for fractional values). String values are acceptable, they will be
        /// parsed using VBScript's rules (and taking into account culture, where applicable). Null is acceptable and will return in the zero date being
        /// returned, DBNull.Value (aka VBScript Null) is not acceptable and will return in an exception being raised.
        /// </summary>
        public DateTime DATE(object? o, string? optionalExceptionMessageForInvalidContent = null)
        {
            var ov = VAL(o);
            if (ov == null)
                return VBScriptConstants.ZeroDate;
            if (ov == DBNull.Value)
                throw new InvalidUseOfNullException(optionalExceptionMessageForInvalidContent ?? "");
            if (ov is DateTime valDateTime)
                return valDateTime;

            // a string is a date or time first ("1.5" is 1:05 AM), a number otherwise ("45000", "1.60", "$5") - issue #240
            if (ov is string valString)
                return StringToDate(valString, optionalExceptionMessageForInvalidContent);

            double? numericValue;
            try
            {
                if (ov is bool boolValue)
                {
                    numericValue = boolValue ? -1 : 0; // CDate(True) is 12/29/1899 (issue #240)
                }
                else
                {
                    //numericValue = null; // not a number, we'll try to parse as a date string below
                    numericValue = Convert.ToDouble(ov, _culture); //throws a FormatException => TryParse
                }
            }
            catch (FormatException)
            {
                numericValue = null;
            }
            try
            {
                if (numericValue != null)
                    return DateParser.ForCulture(_culture).Parse(numericValue.Value);
                return DateParser.ForCulture(_culture).Parse(ov.ToString(), _culture);
            }
            catch (OverflowException e)
            {
                throw new VBScriptOverflowException(optionalExceptionMessageForInvalidContent, e);
            }
            catch (Exception e)
            {
                throw new TypeMismatchException(optionalExceptionMessageForInvalidContent, e);
            }
        }

        private DateTime StringToDate(string value, string? optionalExceptionMessageForInvalidContent)
        {
            DateParser parser = DateParser.ForCulture(_culture);
            double numericValue = 0;
            try
            {
                try
                {
                    return parser.Parse(value, _culture);
                }
                catch (Exception e) when (!(e is OverflowException) && TryParseNumberString(value, _culture, out numericValue))
                {
                    return parser.Parse(numericValue);
                }
            }
            catch (OverflowException e)
            {
                throw new VBScriptOverflowException(optionalExceptionMessageForInvalidContent, e);
            }
            catch (Exception e)
            {
                throw new TypeMismatchException(optionalExceptionMessageForInvalidContent, e);
            }
        }

        /// <summary>
        /// VBScript only supports a limited set of number types, when NUM is called to determine what type that loop variable should be, it should only be
        /// one of those set. This will ensure that a value is returned as a number that is one of those types (or an exception will be raised, it will
        /// never return null).
        /// </summary>
        private object GetAsVBScriptNumber(object? value)
        {
            // Handle the cases of null, DBNull.Value, empty string, booleans, Dates, etc.. (some of these will error, the function will return null if it
            // can't help)
            object? specialCaseResult = TryToGetNumberConsideringSpecialCases(value);
            if (specialCaseResult != null)
                return specialCaseResult;

            // Get a value-type reference (we shouldn't get null here, it should be dealt with by TryToGetNumberConsideringSpecialCases - we're going to
            // need to inspect the type of the value here and we can't do that if we get null)
            value = VAL(value);
            if (value == null)
                throw new InvalidOperationException("Expected TryToGetNumberConsideringSpecialCases to deal with the case of a null value");

            // If the value is a string then that will always become a Double (it doesn't matter if it's "1", which could easily be an "Integer", it will
            // always become a Double)
            if (value is string)
            {
                // Convert.ToDouble seems to match VBScript's string-to-number behaviour pretty well (see the test cases for more details) with one exception;
                // VBScript will tolerate whitespace between a negative sign and the start of the content, so we need to do consider replacements (any "-"
                // followed by whitespace should become just "-")
                // "&H10" and "&O17" (also "&17") are hex / octal numbers, as Double (issue #241)
                if (TryParseHexOrOctalString(value.ToString(), out double hexOrOctalValue))
                    return hexOrOctalValue;
                string sValX = SpaceFollowingMinusSignRemover.Replace(value.ToString(), "-");
                if (TryParseToSmallestNumericType(sValX, _culture, out object ? numResult) && numResult != null) // the separators of the locale (de: "1,5" is 1.5)
                {
                    return numResult;
                }
                // also "$1,000.50", "(5)", "5-", "1d2" (issue #240); "" and "1e400" are not a number
                if (TryParseNumberString(value.ToString(), _culture, out double numberValue))
                    return numberValue;
                if (TryParseNumberString(value.ToString(), _culture, out double _, allowInfinity: true))
                    throw new VBScriptOverflowException("'" + value + "'");
                throw new TypeMismatchException("'" + value + "'") { HostTarget = ValueText(value) }; // "Type mismatch: '[string: "a"]'", as VBScript names it ("a" + 1 - issue #422 F44)
            }

            // These are the types that map directly onto VBScript types, we can return these unaltered
            if ((value is byte)
            || (value is short)    // aka Int16 aka VBScript "Integer"
            || (value is int)      // aka VBScript "Long"
            || (value is float)    // aka Single aka VBScript "Single"
            || (value is double)   // aka VBScript "Double"
            || (value is decimal)) // aka VBScript "Currency"
                return value;

            // The following are types that we need to manipulate into VBScript-understood types (sbyte, for example, needs bumping into a short / Int16
            // since that is the smallest number that can contain its range of -128 to 127). Note: VBScript has no "long" (Int64) integer type so that goes
            // up to a double. It also has no concept of unsigned types so they need to go into the next bracket.
            if ((value is sbyte) || (value is char))
                return Convert.ToInt16(value, CultureInfo.InvariantCulture);
            else if (value is ushort)
                return Convert.ToInt32(value, CultureInfo.InvariantCulture);
            else if ((value is long) || (value is uint) || (value is ulong))
                return Convert.ToDouble(value, CultureInfo.InvariantCulture);
            else
                throw new ArgumentException("Unsupported type, do not know how to fit it to a VBScript numeric type: " + value.GetType());
        }
        private static Regex SpaceFollowingMinusSignRemover = new Regex(@"-\s+", RegexOptions.Compiled);

        private const string HexDigits = "0123456789ABCDEF";

        private static readonly Regex DoubleExponentD = new Regex(@"(?<=[0-9.])[dD](?=[+-]?[0-9])", RegexOptions.Compiled);

        /// <summary>
        /// Parses a string as VBScript does (the regional settings): surrounding whitespace, a leading or trailing sign (also with spaces after a leading
        /// minus), parentheses for a negative number, the currency symbol, thousands separators, an exponent with E or D ("1d2" is 100), hex / octal
        /// ("&amp;H1F"). "", "NaN" and "Infinity" are not a number, a value beyond the range of a Double neither - unless allowInfinity (issue #240).
        /// </summary>
        internal static bool TryParseNumberString(string? value, CultureInfo culture, out double result, bool allowInfinity = false)
        {
            if (culture == null)
                throw new ArgumentNullException(nameof(culture));

            if (TryParseHexOrOctalString(value, out result))
                return true;
            string content = SpaceFollowingMinusSignRemover.Replace((value ?? string.Empty).Trim(), "-");
            content = DoubleExponentD.Replace(content, "E");
            if ((content.Length == 0) || !content.Any(char.IsDigit))
                return false;
            try
            {
                result = double.Parse(content, NumberStyles.Any, culture);
            }
            catch (FormatException)
            {
                return false;
            }
            catch (OverflowException)
            {
                result = double.PositiveInfinity; // .NET Framework: "1e400" overflows (.NET gives infinity)
            }
            if (double.IsNaN(result))
                return false;
            return allowInfinity || !double.IsInfinity(result);
        }

        /// <summary>
        /// Parses a string with VBScript hex ("&amp;H1F") or octal ("&amp;O17" or "&amp;17") content, case-insensitive and with surrounding whitespace. A
        /// value of up to 32 bits is a Long in two's complement ("&amp;HFFFFFFFF" is -1, "&amp;HFFFF" is 65535), a longer value is taken as it is (issue #241).
        /// </summary>
        internal static bool TryParseHexOrOctalString(string? value, out double result)
        {
            result = 0;
            string content = (value ?? string.Empty).Trim();
            if ((content.Length < 2) || (content[0] != '&'))
                return false;

            int numberBase = 8;
            int start = 1;
            if ((content[1] == 'H') || (content[1] == 'h'))
            {
                numberBase = 16;
                start = 2;
            }
            else if ((content[1] == 'O') || (content[1] == 'o'))
            {
                start = 2;
            }

            if (content.Length == start)
                return false;

            ulong number = 0;
            for (int index = start; index < content.Length; index++)
            {
                int digit = HexDigits.IndexOf(char.ToUpperInvariant(content[index]));
                if ((digit < 0) || (digit >= numberBase))
                    return false;
                if (number > (ulong.MaxValue - (ulong)digit) / (ulong)numberBase)
                    return false;
                number = (number * (ulong)numberBase) + (ulong)digit;
            }

            result = (number <= uint.MaxValue) ? unchecked((int)(uint)number) : number;
            return true;
        }

        private  static bool TryParseToSmallestNumericType(string input, CultureInfo culture, out object? result)
        {
            result = null;

            // 1. Check integer types safely
            if (short.TryParse(input, NumberStyles.Integer, culture, out short s))
            {
                result = s;
                return true;
            }

            if (int.TryParse(input, NumberStyles.Integer, culture, out int i))
            {
                result = i;
                return true;
            }

            if (long.TryParse(input, NumberStyles.Integer, culture, out long l))
            {
                result = l;
                return true;
            }

            // 2. Decimal → exact, preferred for precise numeric strings
            if (decimal.TryParse(input, NumberStyles.Number, culture, out decimal dec))
            {
                result = dec;
                return true;
            }

            // 3. Double (least precise, last fallback)
            if (double.TryParse(input, out double dbl) && !double.IsNaN(dbl) && !double.IsInfinity(dbl)) // "NaN" is not a number (issue #240)
            {
                // Ensure double parsed the value with no information loss
                // Convert back and compare
                if (input == dbl.ToString("R", culture))
                {
                    result = dbl;
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// There are some values which can be treated as numbers (such as Empty, booleans and dates), some of which result in error if this is attempted
        /// (such as blank strings and Null - aka DBNull.Value). This will return a number if a number could be extracted via one of these special cases
        /// and throw an exception if it would not be allowed. If the value is not one of these special cases then null is returned. Note that this will
        /// push the value through the VAL method, so if value is not a value-type reference then it must be reducable to one (otherwise an exception
        /// will be thrown).
        /// </summary>
        private object? TryToGetNumberConsideringSpecialCases(object? value)
        {
            value = VAL(value);
            if (value == null)
                return (Int16)0; // Return an "Integer" for VBScript Empty
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("value is null.");
            if (IsVBScriptNothing(value))
                throw new ObjectVariableNotSetException("value is nothing");

            // “Empty: Variant is uninitialized. Value is 0 for numeric variables or a zero-length string ("") for string variables.”
            if ((value is string valueString) && valueString.Length == 0)
            {
                throw new TypeMismatchException("''") { HostTarget = ValueText(value) }; // "" is not a number: "" + 1, CLng("") are a Type mismatch (issue #240)
            }
            //            if ((value is string valueString) && string.IsNullOrEmpty(valueString))
            //                throw new TypeMismatchException($"null/empty string");
            //
            //#pragma warning disable CA1820 // Test for empty strings using string length
            //            if ((value as string) == "")
            //                throw new TypeMismatchException($"null/empty string");
            //#pragma warning restore CA1820 // Test for empty strings using string length

            if (value is bool)
                return (bool)value ? (Int16)(-1) : (Int16)0; // Return an "Integer" for True / False
            if (value is DateTime)
                return DateToDouble((DateTime)value);
            if (value is ScriptCurrencyWrapper)
                return ((ScriptCurrencyWrapper)value).WrappedObject;
            return null;
        }

        private static double DateToDouble(DateTime value)
        {
            return ((DateTime)value).Subtract(VBScriptConstants.ZeroDate).TotalDays;
        }

        private static DateTime DoubleToDate(double value)
        {
            return VBScriptConstants.ZeroDate.AddDays(value);
        }

        /// <summary>
        /// Apply the same logic as STR but allow DBNull.Value (returning it back). This conversion should only used for comparisons with string literals,
        /// where special rules apply (which makes the method slightly less useful than NUM, which is used in comparisons with numeric literals but also
        /// in some other cases, such as FOR loops).
        /// </summary>
        public object NullableSTR(object? o) // see 'TryRetrieveStringOrEmpty'
        {
            o = VAL(o);
            return (o == DBNull.Value) ? DBNull.Value : (object)STR(o);
        }
        public string TryRetrieveStringOrEmpty(object? o) // see 'NullableSTR'
        {
            // o = VAL(o);
            // return (o == DBNull.Value) ? "" : STR(o);

            if (o != null && o is ScriptDispatchWrapper dw)
            //if (IsVBScriptNothing(o))
            {
                if (dw.WrappedObject == null)
                    return "";
                return STR(dw.WrappedObject);
            }
            else if (TryVAL(o, out bool _, out object? ov) && ov != null && ov != DBNull.Value)
            {
                return STR(ov);
            }
            return "";
        }

        /// <summary>
        /// Reduce a reference down to a string value type, applying VBScript defaults logic and then taking a string representation. Null is acceptable
        /// and will return in a blank string being returned, DBNull.Value (aka VBScript Null) is not acceptable and will return in an exception being
        /// raised.
        /// </summary>
        public string STR(object? o, string? optionalExceptionMessageForInvalidContent = null)
        {
            o = VAL(o, optionalExceptionMessageForInvalidContent);
            if (o == null)
                return "";
            if (o == DBNull.Value)
                throw new InvalidUseOfNullException(optionalExceptionMessageForInvalidContent ?? "");
            if (o.GetType().IsArray)
                throw new TypeMismatchException(optionalExceptionMessageForInvalidContent ?? "");

            // Dates should be the only data type we have to special-case - booleans, for example, are fine (the casing is consistent between C# and
            // VBScript)
            if (o is DateTime)
                return DateToString((DateTime)o, _culture);
            // VBScript shows 15 significant digits of a Double and 7 of a Single (Exp(1) is "2.71828182845905", not .NET's round-trip
            // "2.718281828459045"), with the decimal separator of the locale
            string? numberText = VBScriptNumberText.TryFormat(o, _culture);
            if (numberText != null)
                return numberText;
            return o.ToString();
        }


        internal static string DateToString(DateTime value, CultureInfo culture)
        {
            value = DateParser.ToClosestSecond(value); // to the closest second, as VBScript shows a date (issue #401)
            string dateComponent = (value.Date == VBScriptConstants.ZeroDate) ? "" : DateParser.DateTimeToShortDateString(value, culture, false);
#pragma warning disable CA1820 // Test for empty strings using string length
            string timeComponent = ((value.TimeOfDay == TimeSpan.Zero) && (dateComponent != "")) ? "" : DateParser.DateTimeToLongTimeString(value, culture);
            if ((dateComponent != "") && (timeComponent != ""))
                return dateComponent + " " + timeComponent;
#pragma warning restore CA1820 // Test for empty strings using string length
            return dateComponent + timeComponent;
        }

        /// <summary>
        /// The conversion of an argument to the type of a parameter: a string for a numeric parameter is converted with the rules of VBScript ("&H10",
        /// "1e3"), as COM converts it - the string literal "&H00000" stays a string in the script (issue #241)
        /// </summary>
        private object ChangeTypeForParameter(object value, Type type)
        {
            if ((value is string) && (type.IsPrimitive || (type == typeof(decimal))) && (type != typeof(bool)) && (type != typeof(char)))
                value = NUM(value);
            return Convert.ChangeType(value, type, CultureInfo.InvariantCulture)!;
        }

        private static List<object?> EnumerateFirstIndexFastest(Array array)
        {
            List<object?> values = new List<object?>(array.Length);
            if (array.Length == 0)
                return values;
            int[] indices = new int[array.Rank];
            for (int dimension = 0; dimension < array.Rank; dimension++)
                indices[dimension] = array.GetLowerBound(dimension);
            while (true)
            {
                values.Add(array.GetValue(indices));
                int next = 0;
                while ((next < array.Rank) && (indices[next] == array.GetUpperBound(next)))
                {
                    indices[next] = array.GetLowerBound(next);
                    next++;
                }
                if (next == array.Rank)
                    return values;
                indices[next]++;
            }
        }

        /// <summary>
        /// Layer an enumerable wrapper over a reference, if possible (an exception will be thrown if not)
        /// </summary>
        public IEnumerable ENUMERABLE(object o)
        {
            if (o == null)
                throw new ObjectNotCollectionException("o");

            // VBScript will only consider object references to be enumerable (unlike C#, which will consider a string to be an enumerable set
            // characters, for example)
            Type type = o.GetType();
            if (IsVBScriptValueType(o) && !type.IsArray)
                throw new ObjectNotCollectionException("Object not a collection");

            // A multi-dimensional array is enumerated in the order of a SAFEARRAY, the first index varying fastest (a(0,0), a(1,0), a(0,1), a(1,1)) - the
            // CLR enumerates it with the last index varying fastest (issue #230)
            if ((o is Array multiDimensionalArray) && (multiDimensionalArray.Rank > 1))
                return EnumerateFirstIndexFastest(multiDimensionalArray);

            // Try to access through IDispatch - try calling the method with DispId -4 (if there is one) and casting the return value to IEnumVariant
            // and then wrapping up into a managed IEnumerable. Prefer this approach to IEnumerable if we have the choice of both because there are
            // some weird cases (eg. http://stackoverflow.com/questions/42626484/msxmll-6-0-xmldomnodelist-fails-when-is-invoked-getenumerator,
            // where the DOM Node List from MSXML 6.0 implements IEnumerable but throws "The object's type must not be a Windows Runtime type"
            // if you try to actually call GetEnumerator.
            if (IDispatchAccess.ImplementsIDispatch(o, out IDispatchAccess.IDispatch? oDispatch))
            {
                object enumerator;
                try
                {
                    enumerator = IDispatchAccess.Invoke<object>(o, IDispatchAccess.InvokeFlags.DISPATCH_METHOD, null, -4);
                }
                catch (IDispatchAccess.IDispatchAccessException e)
                {
                    if (e.ErrorType == IDispatchAccess.CommonErrors.DISP_E_MEMBERNOTFOUND)
                    {
                        // The VBScript.RegExp Execute method returns a match collection that is enumerable and implements IDispatch but doesn't
                        // have a DispId -4 enumerator property. In this case, we need to allow IEnumerable access (but we prefer IDispatch access
                        // as explained above in relation to MSXML).
                        IEnumerable? enumerableIDispatchFallback = o as IEnumerable;
                        if (enumerableIDispatchFallback != null)
                            return enumerableIDispatchFallback;
                        throw new ObjectNotCollectionException("IDispatch reference does not have a method with DispId -4");
                    }
                    throw;
                }
                IEnumVariant? enumeratorAsEnumVariant = enumerator as IEnumVariant;
                if (enumeratorAsEnumVariant == null)
                    throw new ObjectNotCollectionException("IDispatch reference has a DispId -4 return value that does not implement IEnumVariant");
                return new ManagedEnumeratorWrapper(new IDispatchEnumeratorWrapper(enumeratorAsEnumVariant));
            }

            // Now try casting to IEnumerable - it's the easiest approach and will work with (many) managed references and some COM objects
            IEnumerable? enumerable = o as IEnumerable;
            if (enumerable != null)
                return enumerable;

            // VBScript seems to also support accessing GetEnumerator on .NET types that do not implement IDispatch or IEnumerable. I presume that
            // it does something similar to .NET's duck typed support for enumerable collections (look for a "GetEnumerator" method that returns a
            // type that has appropriate "Current", "MoveNext" and "Reset" members - so try to do the same sort of thing here.
            Func<object, IEnumerator>? duckTypedEnumeratorBuilder;
            if (!_duckTypeEnumeratorBuilderCache.TryGetValue(type, out duckTypedEnumeratorBuilder))
            {
                duckTypedEnumeratorBuilder = TryToGetEnumeratorBuilder(type);
                if (duckTypedEnumeratorBuilder != null)
                    _duckTypeEnumeratorBuilderCache.TryAdd(type, duckTypedEnumeratorBuilder);
            }
            if (duckTypedEnumeratorBuilder != null)
                return new ManagedEnumeratorWrapper(duckTypedEnumeratorBuilder(o));

            // Give up and throw the VBScript error message
            throw new ObjectNotCollectionException($"Object not a collection. Type:{o.GetType().FullName}");
        }

        private static Func<object, IEnumerator>? TryToGetEnumeratorBuilder(Type type)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            MethodInfo? getEnumeratorMethod = GetAllImplementedTypes(type)
                .Select(t => t.GetMethod("GetEnumerator", Type.EmptyTypes))
                .FirstOrDefault(m => (m != null) && !m.IsStatic && (m.ReturnType != typeof(void)));
            if (getEnumeratorMethod == null)
                return null;

            Type enumeratorType = getEnumeratorMethod.ReturnType;
            Type[] implementedTypes = GetAllImplementedTypes(enumeratorType).ToArray();
            MethodInfo? moveNextMethod = implementedTypes
                .Select(t => t.GetMethod("MoveNext", Type.EmptyTypes))
                .FirstOrDefault(m => (m != null) && !m.IsStatic && (m.ReturnType == typeof(bool)));
            MethodInfo? resetMethod = implementedTypes
                .Select(t => t.GetMethod("Reset", Type.EmptyTypes))
                .FirstOrDefault(m => (m != null) && !m.IsStatic);
            MethodInfo? currentGetterMethod = implementedTypes
                .Select(t => t.GetProperty("Current", Type.EmptyTypes))
                .Select(p => ((p == null) || !p.CanRead || (p.GetIndexParameters() ?? []).Length != 0) ? null : p.GetGetMethod())
                .FirstOrDefault(m => (m != null) && !m.IsStatic);
            if ((moveNextMethod == null) || (resetMethod == null) || (currentGetterMethod == null))
                return null;

            ParameterExpression targetParameter = Expression.Parameter(typeof(object), "target");
            Func<object, object> getEnumerator = Expression.Lambda<Func<object, object>>(
                Expression.Convert(
                    Expression.Call(
                        Expression.Convert(targetParameter, getEnumeratorMethod.DeclaringType),
                        getEnumeratorMethod
                    ),
                    typeof(object) // TODO: Do something better about boxing values?
                ),
                targetParameter
            ).Compile();
            Func<object, bool> moveNext = Expression.Lambda<Func<object, bool>>(
                Expression.Convert(
                    Expression.Call(
                        Expression.Convert(targetParameter, moveNextMethod.DeclaringType),
                        moveNextMethod
                    ),
                    typeof(bool)
                ),
                targetParameter
            ).Compile();
            Action<object> reset = Expression.Lambda<Action<object>>(
                Expression.Call(
                    Expression.Convert(targetParameter, resetMethod.DeclaringType),
                    resetMethod
                ),
                targetParameter
            ).Compile();
            Func<object, object> getCurrent = Expression.Lambda<Func<object, object>>(
                Expression.Convert(
                    Expression.Call(
                        Expression.Convert(targetParameter, currentGetterMethod.DeclaringType),
                        currentGetterMethod
                    ),
                    typeof(object)
                ),
                targetParameter
            ).Compile();

            return target =>
            {
                object? enumerator = getEnumerator(target);
                if (enumerator == null)
                    throw new InvalidOperationException("GetEnumerator returned null");
                return new DuckTypingEnumeratorWrapper(enumerator, moveNext, getCurrent, reset);
            };
        }

        private static IEnumerable<Type> GetAllImplementedTypes(Type type)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            yield return type;
            if (type.BaseType != null)
            {
                foreach (Type? nestedType in GetAllImplementedTypes(type.BaseType))
                    yield return nestedType;
            }
            foreach (Type i in type.GetInterfaces())
            {
                foreach (Type? nestedType in GetAllImplementedTypes(i))
                    yield return nestedType;
            }
        }

        /// <summary>
        /// Reduce a reference down to a boolean, throwing an exception if this is not possible. This will apply the same logic as VAL but then
        /// require a numeric value or null, otherwise an exception will be raised. Zero and null equate to false, non-zero numbers to true.
        /// </summary>
        public bool IF(object o)
        {
            if (o == null)
                return false;

            // The BOOL function will not accept VBScript Null since it can't strictly be translated into a boolean, in the context of an IF
            // condition it can be taken to mean false, though
            object? value = VAL(o);
            if (value == null || value == DBNull.Value)
                return false;
            return BOOL(value);
        }

        /// <summary>
        /// This is used to wrap arguments such that those that must be passed ByVal can have changes reflected after a method call completes
        /// </summary>
        public IBuildCallArgumentProviders ARGS
        {
            get { return new DefaultCallArgumentProvider(this); }
        }

        /// <summary>
        /// This requires a target with optional member accessors and arguments - eg. "Test" is a target only, "a.Test" has target "a" with one
        /// named member "Test", "a.Test(0)" has target "a", named member "Test" and a single argument "0". The codeExpression "a(Test(0))" would
        /// require nested CALL executions, one with target "Test" and a single argument "0" and a second with target "a" and a single
        /// argument which was the result of the first call.
        /// </summary>
        public object? CALL(object? context, object target, IReadOnlyCollection<string> members, IProvideCallArguments argumentProvider, [CallerLineNumber] int line = 0)
        {
            if (members == null)
                throw new ArgumentNullException(nameof(members));
            if (argumentProvider == null)
                throw new ArgumentNullException(nameof(argumentProvider));

            // Note: The arguments are evaluated here before the CALL is attempted - so if the target or members are invalid then this is only
            // determined AFTER processing the arguments. This is correct behaviour (consistent with VBScript).
            object[] arguments = argumentProvider.GetInitialValues();
            bool isStatement = context is StatementCallContext; // a call statement (issue #422 T5)
            if (context is StatementCallContext statement)
                context = statement.Context;
            try
            {
                return CALLCore(context, target, members, arguments, argumentProvider, line, isStatement);
            }
            finally
            {
                // Even if an exception if thrown somewhere in the target call, any ByRef argument values that were changed must be persisted
                for (int index = 0; index < arguments.Length; index++)
                    argumentProvider.OverwriteValueIfByRef(index, arguments[index]);
            }
        }

        /// <summary>
        /// Note: The arguments array elements may be mutated if the call target has "ref" method arguments.
        /// </summary>
        private object? CALLCore(object? context, object? target, IEnumerable<string> members, object[] arguments, IProvideCallArguments argumentProvider, int callerLineNum, bool isStatement = false)
        {
            if (members == null)
                throw new ArgumentNullException(nameof(members));
            if (arguments == null)
                throw new ArgumentNullException(nameof(arguments));

            string[] memberAccessorsArray = members.Select(WithoutBrackets).ToArray();
            if (memberAccessorsArray.Any(m => string.IsNullOrWhiteSpace(m)))
                throw new ArgumentException("Null/blank value in members set");

            // If the target is a value type then neither member accessors nor arguments are valid (eg. "#1 1#()" or "Null.ToString()"), so check
            // for those immediately. If we don't check then then might actually be allowed since C# treats everything as an object and everything
            // has a ToString method. Note that some value types are compile errors (eg. "123.ToString()") and so those should have been caught by
            // the translation process. VBScript considers arrays to be value types (ie. when returning an array from a function, you don't have
            // to call SET), so we need to exclude that case since clearly arguments CAN be used with arrays.
            bool isArray = (target != null) && target.GetType().IsArray;
            if (!isArray && (IsVBScriptValueType(target)) || (IsVBScriptNothing(target)))
            {
                string targetDescription;
                if (target == null)
                    targetDescription = "[undefined]"; // This is what VBScript shows for "Empty.ToString()"
                else if (target == DBNull.Value)
                    targetDescription = "Null";
                else if (target is ScriptDispatchWrapper)
                    targetDescription = "[nothing]";
                else
                    targetDescription = STR(target);
                if (memberAccessorsArray.Length != 0)
                    throw ObjectRequiredException.ForScriptTarget(ScriptTargetForObjectRequired(target), $"'{targetDescription}' for target of '{memberAccessorsArray[0]}'. CallerLineNo:{callerLineNum}");
                if (arguments.Length != 0)// lubo || argumentProvider.UseBracketsWhereZeroArguments)
                {
                    string argumentsText = string.Join(", ", arguments.Select(x => x.ToString()).ToArray());
                    throw new TypeMismatchException($"'{targetDescription}'. Procedure or object not registered? arg:{argumentsText} CallerLineNo:{callerLineNum}");
                }
            }

            // Deal with special case of a delegate first (as of May 2015, there should't be any way for one of these to sneak in here, but if
            // GetRef gets implemented in the future then that may change). It's not valid for there to be any member accessors, the delegate
            // must either be a direct reference, meaning its being passed around as a function pointer or sorts, or it must be an execution
            // of the delegate (indicated by the presence of arguments or by there being brackets following the reference, even when there
            // are zero arguments).
            if (target is Delegate delegateTarget)
            {
                if (memberAccessorsArray.Length != 0)
                    throw new ArgumentException("May not specify any member accessors when target is a delegate");
                // the parameters of the delegate (GetRef - issue #256): another number of arguments is error 450, as with VBScript
                int parameterCount = delegateTarget.GetType().GetMethod("Invoke")!.GetParameters().Length;
                if ((arguments.Length != 0) && (arguments.Length != parameterCount))
                    throw new Exceptions.CustomException(450, Exceptions.VBScriptErrorInfo.RuntimeErrorSource, Exceptions.VBScriptErrorInfo.StandardDescription(450) ?? "");
                if (arguments.Length != 0)
                    return delegateTarget.DynamicInvoke(arguments);

                if (parameterCount == 0)
                    //lubo if (argumentProvider.UseBracketsWhereZeroArguments)
                    return delegateTarget.DynamicInvoke(arguments);
                return delegateTarget;
            }
            if (target == null)
                throw new TypeMismatchException("The target reference may only be null if there are no member accessors or arguments specified (and no brackets in the zero-argument case)");
            // If there are no member accessor, no arguments and no zero-argument brackets then just return the object directly (if the caller
            // wants this to be a value type then they'll have to use VAL to try to apply that requirement). This is the only case in which
            // it's acceptable for target to be null.
            // - Frankly, I'm not sure why target can EVER be null, even if there ARE no member accessor or aguments... unfortunately, there
            //   are currently no tests illustrating why at this time and the code here explicitly allows for a null target (in this case),
            //   so I'm going to leave this be for now (May 2015).
            bool noMemberAccessorsOrArguments = memberAccessorsArray.Length == 0 && arguments.Length == 0;
            if (noMemberAccessorsOrArguments)//lubo && !argumentProvider.argumentProvider.UseBracketsWhereZeroArguments)
            {
                return target;
            }
            else if (noMemberAccessorsOrArguments)// lubo && argumentProvider.UseBracketsWhereZeroArguments && (target != null))
            {
                // If "a" is an array then "a()" will always throw a "Subscript out of range" exception
                if (isArray)
                    throw new SubscriptOutOfRangeException("isArray");
                throw new TypeMismatchException("not an array and not a function."); // It's not an array and it's not a function, must be a type mismatch
            }
            //lubo else if (target == null)
            //lubo     throw new TypeMismatchException("The target reference may only be null if there are no member accessors or arguments specified (and no brackets in the zero-argument case)");

            // If there are no member accessors but there are arguments then
            // 1. Attempt array access (this is the only time that array access is acceptable (o.Names(0) is not allowed by VBScript if the
            //    "Names" property is an array, it will only work if Names if a Function or indexed Property)
            // 2. If target implements IDispatch then try accessing the DispId zero method or property, passing the arguments
            // 3. If it's not an IDispatch reference, then the arguments will be passed to a method or indexed property that will accept them,
            //    taking into account the IsDefault attribute
            bool allowPrivateAccess = AllowPrivateMemberAccess(context, target);
            if (isStatement)
            {
                // a call statement calls the member as a method, as VBScript (issue #422 T5): the members before the last one are read
                IEnumerable<string> before = memberAccessorsArray.Take(Math.Max(0, memberAccessorsArray.Length - 1));
                object? statementTarget = (memberAccessorsArray.Length > 1) ? WalkMemberAccessors(target, before, allowPrivateAccess, onlyConsiderMethods: false) : target;
                string? last = (memberAccessorsArray.Length == 0) ? null : memberAccessorsArray[memberAccessorsArray.Length - 1];
                if (memberAccessorsArray.Length > 1)
                    ThrowIfNotAnObjectForAMember(statementTarget, memberAccessorsArray[memberAccessorsArray.Length - 2], last!); // "o.V.W" of an Empty V: 'V'
                if (statementTarget == null)
                    throw ObjectRequiredException.ForScriptTarget(ScriptTargetForObjectRequired(statementTarget), $"target of '{last}'");
                if ((statementTarget != target) && (IsVBScriptNothing(statementTarget) || (!statementTarget.GetType().IsArray && IsVBScriptValueType(statementTarget))))
                    throw ObjectRequiredException.ForScriptTarget(ScriptTargetForObjectRequired(statementTarget), $"target of '{last}'");
                ThrowIfNotCalledByAStatement(statementTarget, last);
                return InvokeGetter(statementTarget, last, arguments, allowPrivateAccess, onlyConsiderMethods: true);
            }
            if (memberAccessorsArray.Length == 0 && arguments.Length != 0)
                return InvokeGetter(target, null, arguments, allowPrivateAccess, onlyConsiderMethods: false);

            // If there are member accessors but no arguments then we walk down each member accessor, no defaults are considered
            // - If useBracketsWhereZeroArguments is true then only consider methods in this lookup (eg. "a.Name()" in VBScript requires that "Name"
            //   be a method.. when calling external code, such as COM components, at least; internally, VBScript considers property getters to be
            //   functions so "a.Name" and "a.Name()" will both retrieve the value of a public get-able VBScript class property, but if "a" is an
            //   IDispatch reference, then only IDispatch methods will be acceptable for use). This is the only time where we need to enforce the
            //   "onlyConsiderMethods" option since it is only when there are zero arguments and the absence or presence of brackets that different
            //   logic is required (so other calls to WalkMemberAccessors / InvokeGetter leave that option as false).
            if (arguments.Length == 0)
                return WalkMemberAccessors(target, memberAccessorsArray, allowPrivateAccess, onlyConsiderMethods: false);// lubo argumentProvider.UseBracketsWhereZeroArguments);

            // If there member accessors AND arguments then all-but-the-last member accessors should be walked through as argument-less lookups
            // and the final member accessor should be a method or property call whose name matches the member accessor. Note that the arguments
            // can never be for an array look up at this point because there are member accessors, therefor it must be a function or property.
            target = WalkMemberAccessors(target, memberAccessorsArray.Take(memberAccessorsArray.Length - 1), allowPrivateAccess, onlyConsiderMethods: false);
            string finalMemberAccessor = memberAccessorsArray[memberAccessorsArray.Length - 1];
            if (memberAccessorsArray.Length > 1)
                ThrowIfNotAnObjectForAMember(target, memberAccessorsArray[memberAccessorsArray.Length - 2], finalMemberAccessor);
            if (target == null)
                throw new ArgumentException("Unable to access member \"" + finalMemberAccessor + "\" on null reference");
            return InvokeGetter(target, finalMemberAccessor, arguments, allowPrivateAccess, onlyConsiderMethods: false);
        }

        /// <summary>
        /// The value of a member that is the target of the next member is not an object (Empty, Nothing, a value that is not an array): error 424
        /// that names the member, as VBScript (issue #422 D5-B)
        /// </summary>
        private void ThrowIfNotAnObjectForAMember(object? value, string member, string nextMember)
        {
            if ((value == null) || IsVBScriptNothing(value) || (!value.GetType().IsArray && IsVBScriptValueType(value)))
                throw ObjectRequiredException.ForScriptTarget(member, $"'{member}' is not an object for '{nextMember}'");
        }

        /// <summary>
        /// The name of a member without its square brackets: o.[v] is o.v, [s] is s, as VBScript (issue #422 F53)
        /// </summary>
        private static string WithoutBrackets(string member) =>
            ((member.Length > 2) && (member[0] == '[') && (member[member.Length - 1] == ']')) ? member.Substring(1, member.Length - 2) : member;

        /// <summary>
        /// A call statement ("d.Count", "d("a")", "o.V") calls the member as a method, as VBScript (COM: DISPATCH_METHOD only - issue #422 T5): a
        /// property of an object that is not of the script (a component, an object of the host, Err) is error 438, a variable of a class of the script
        /// error 5; a method, a Function, a Sub and a Property Get (a method of the translated class) run. A member that the target does not have is
        /// left to the call (438)
        /// </summary>
        private static void ThrowIfNotCalledByAStatement(object target, string? name)
        {
            if ((target is Delegate) || (target is Array) || IDispatchAccess.ImplementsIDispatch(target, out _))
                return; // COM: the call with DISPATCH_METHOD
            Type type = target.GetType();
            bool ofTheScript = IsCodeOfTheScript(type); // not a component: it has a SourceClassName for TypeName too
            const BindingFlags flags = BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase;
            if (name == null)
            {
                // the default member ("d("a")"): a class of the script has a Property Get / Function as its default (a method); an object its
                // DefaultMember or the member with DISPID 0
                if (ofTheScript)
                    return;
                name = type.GetCustomAttribute<DefaultMemberAttribute>(inherit: true)?.MemberName
                    ?? type.GetMembers(flags).FirstOrDefault(member => member.GetCustomAttribute<DispIdAttribute>()?.Value == 0)?.Name;
                if (name == null)
                    return;
            }
            MemberInfo[] members = type.GetMember(name, flags); // the members of the type (IReflect of a component lists only those with a DISPID)
            if (ofTheScript && (members.Length == 0))
                members = type.GetMember("rewritten_" + name, flags); // a name of a C# keyword (issue #385)
            if ((members.Length == 0) || members.Any(member => member is MethodInfo))
                return;
            if (ofTheScript)
                throw new InvalidProcedureCallOrArgumentException($"a call statement of the variable '{name}' of a class of the script");
            PropertyCallStatementErrorAttribute? error = type.GetCustomAttribute<PropertyCallStatementErrorAttribute>(inherit: true);
            if (error != null)
            {
                // the error of the COM object of the component (ADODB 450, htmlfile 445, ..) - 0: it reads the property (Outlook, WinHttp)
                if (error.Number == 0)
                    return;
                string description = (error.Description.Length > 0)
                    ? string.Format(CultureInfo.InvariantCulture, error.Description, members[0].Name)
                    : (Exceptions.VBScriptErrorInfo.StandardDescription(error.Number) ?? "");
                throw new Exceptions.CustomException(error.Number, (error.Source.Length > 0) ? error.Source : Exceptions.VBScriptErrorInfo.RuntimeErrorSource, description);
            }
            ObjectDoesNotSupportPropertyOrMemberException property = new ObjectDoesNotSupportPropertyOrMemberException($"a call statement of the property '{name}'");
            property.Data[Exceptions.VBScriptErrorInfo.MemberNameDataKey] = name; // "Object doesn't support this property or method: 'Count'"
            throw property;
        }

        /// <summary>
        /// This will throw an exception for null target or arguments references or if the setting fails (eg. invalid number of arguments,
        /// invalid member accessor - if specified - argument thrown by the target setter). This must not be called with a target reference
        /// only (null optionalMemberAccessor and zero arguments) as it would need to change the caller's reference to target, which is not
        /// possible (in that case, a straight assignment should be generated - no call to SET required). Note that the valueToSetTo argument
        /// comes before any others since VBScript will evaulate the right-hand side of the assignment before the left, which may be important
        /// if an error is raised at some point in the operation.
        /// </summary>
        public void SET(object? context, object target, string? optionalMemberAccessor, IProvideCallArguments argumentProvider, object? valueToSetTo)
        {
            if (target == null) throw new ArgumentNullException(nameof(target));
            if (argumentProvider == null) throw new ArgumentNullException(nameof(argumentProvider));
            optionalMemberAccessor = (optionalMemberAccessor == null) ? null : WithoutBrackets(optionalMemberAccessor);

            object[] arguments = argumentProvider.GetInitialValues();
            if ((optionalMemberAccessor == null) && arguments.Length == 0)
                throw new ArgumentException("This must be called with a non-null optionalMemberAccessor and/or one or more arguments, null optionalMemberAccessor and zero arguments is not supported");

            // Setting a member of Nothing (or of a value) is error 424, as with VBScript - not "member not found" on the wrapper
            if ((optionalMemberAccessor != null) && (IsVBScriptNothing(target) || (!target.GetType().IsArray && IsVBScriptValueType(target))))
                throw ObjectRequiredException.ForScriptTarget(ScriptTargetForObjectRequired(target), $"target of setting '{optionalMemberAccessor}'");

            // "obj.Member = GetRef(..)": a property that takes an IDispatch gets the procedure, another target its value (as VBScript)
            if (valueToSetTo is ScriptProcedureReference reference)
            {
                valueToSetTo = ((optionalMemberAccessor != null) && (arguments.Length == 0) && ScriptProcedureReference.TakesDispatch(target.GetType(), optionalMemberAccessor))
                    ? reference.Procedure
                    : VAL(reference.Procedure);
            }

            bool allowPrivateAccess = AllowPrivateMemberAccess(context, target);
            InvokerCacheKey cacheKey = new InvokerCacheKey(target.GetType(), optionalMemberAccessor, arguments.Length, allowPrivateAccess, onlyConsiderMethods: false);
            SetInvoker invoker;
            if (!_setInvokerCache.TryGetValue(cacheKey, out invoker))
            {
                invoker = GenerateSetInvoker(target, optionalMemberAccessor, arguments, allowPrivateAccess);
                _setInvokerCache.TryAdd(cacheKey, invoker);
            }
            invoker(target, arguments, valueToSetTo!);
            for (int index = 0; index < arguments.Length; index++)
                argumentProvider.OverwriteValueIfByRef(index, arguments[index]);
        }

        /// <summary>
        /// Sets the element / default member of the target with the arguments (an array element, an indexed default property)
        /// </summary>
        private void InvokeSetter(object target, object[] arguments, object value)
        {
            InvokerCacheKey cacheKey = new InvokerCacheKey(target.GetType(), null, arguments.Length, allowPrivateAccess: false, onlyConsiderMethods: false);
            if (!_setInvokerCache.TryGetValue(cacheKey, out SetInvoker invoker))
            {
                invoker = GenerateSetInvoker(target, null, arguments, allowPrivateAccess: false);
                _setInvokerCache.TryAdd(cacheKey, invoker);
            }
            invoker(target, arguments, value);
        }

        private static bool AllowPrivateMemberAccess(object? contextIfAny, object target)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));

            // When one translated-from-VBScript class needs to call a translated-from-VBScript class, we need to know whether it's acceptable for it
            // to access private members - this essentially boils down to "are they the same type?" (we don't need to worry about inheritance and we
            // don't need to worry about protected vs private because this is ONLY for one from-VBScript instance talking to another or itself, and
            // from-VBScript classes aren't generated that use inheritance)
            // Only the instance itself, with an unqualified name: other.PrivateMember of another instance of the same class is error 438, as in
            // VBScript (issue #244)
            return (contextIfAny != null) && ReferenceEquals(contextIfAny, target);
        }

        /// <summary>
        /// The arguments set must be an array since its contents may be mutated if the call target has "ref" parameters
        /// </summary>
        private object? InvokeGetter(object target, string? optionalName, object?[] arguments, bool allowPrivateAccess, bool onlyConsiderMethods)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (arguments == null)
                throw new ArgumentNullException(nameof(arguments));

            InvokerCacheKey cacheKey = new InvokerCacheKey(target.GetType(), optionalName, arguments.Length, allowPrivateAccess, onlyConsiderMethods);
            GetterInfo invoker;
            if (!_getInvokerCache.TryGetValue(cacheKey, out invoker))
            {
                invoker = GenerateGetInvoker(target, optionalName, arguments, allowPrivateAccess, onlyConsiderMethods);
                _getInvokerCache.TryAdd(cacheKey, invoker);
            }
            // Nothing is represented by a ScriptDispatchWrapper around null and it must stay that way inside the script (so that VarType returns 9 and
            // IsObject returns True for a Nothing that has been passed into a script Function or Property) - it is only unwrapped at the boundary into a
            // host call (see issue #42)
            if (!IsTranslatedScriptTarget(target) && !(target is Array) && arguments.Any(x => x is ScriptDispatchWrapper) && (target.GetType().GetCustomAttribute<ReceivesNothingAttribute>(inherit: false) == null)) // a host class that receives Nothing as it is (WScript.Echo - issue #288) // not an index of an array: a(Nothing) is a Type mismatch (issue #422 T7a)
            {
                arguments = arguments.Select(x => x is ScriptDispatchWrapper dw ? dw.WrappedObject : x).ToArray();
            }
            object resultValue = invoker.DelegateFunc(target, arguments);
            if (invoker.UsesIReflect)
            {
                if (resultValue != null && resultValue is ScriptDispatchWrapper dw)
                {
                    return dw.WrappedObject;
                }
            }
            if ((resultValue == null) && invoker.ReturnsObjectReference)
            {
                // A host member declared to return an object reference (an interface type, or MarshalAs IDispatch / IUnknown / Interface) that
                // returns null is returning Nothing, not Empty (see issue #42)
                return VBScriptConstants.Nothing;
            }
            return resultValue;
        }

        /// <summary>
        /// Is the target code that was translated from the VBScript source (the global references class or a translated VBScript class), rather than a host object?
        /// </summary>
        /// <summary>
        /// The global scope or a class of the translated script (compiled from it - the built-ins carry SourceClassName too, but they are in Skrypton)
        /// </summary>
        /// <summary>
        /// A Property Let / Set of a class of the script (a void method with the TranslatedProperty attribute): reading it ("x = o.M" of a write-only
        /// property) is error 438, as VBScript - not 450 (issue #422 F27)
        /// </summary>
        private static bool IsPropertyLetOrSet(MethodInfo method) =>
            (method.ReturnType == typeof(void)) && (method.GetCustomAttribute<Skrypton.RuntimeSupport.Attributes.TranslatedPropertyAttribute>() != null);

        /// <summary>
        /// A member of a class of the script that can be called or read: not a Property Let / Set only (a property without a getter)
        /// </summary>
        private static bool CanBeCalled(MemberInfo member) => member switch
        {
            MethodInfo method => !IsPropertyLetOrSet(method),
            PropertyInfo property => property.CanRead,
            _ => true,
        };

        private static bool IsCodeOfTheScript(Type type)
        {
            return typeof(GlobalReferencesBase).IsAssignableFrom(type)
                || ((type.GetCustomAttribute<SourceClassNameAttribute>(inherit: false) != null) && (type.Assembly != typeof(VBScriptEsqueValueRetriever).Assembly));
        }

        /// <summary>
        /// In VBScript an array is a value: an assignment and a ByVal argument copy it, the array elements included that are arrays themselves
        /// (objects stay references) - issue #203
        /// </summary>
        internal static object? CopyIfArray(object? value)
        {
            if (!(value is Array array))
                return value;
            Array copy = (Array)array.Clone();
            if (copy.GetType().GetElementType() != typeof(object) || (copy.Length == 0))
                return copy;
            int[] indices = new int[copy.Rank];
            for (int dimension = 0; dimension < copy.Rank; dimension++)
                indices[dimension] = copy.GetLowerBound(dimension);
            while (true)
            {
                if (copy.GetValue(indices) is Array element)
                    copy.SetValue(CopyIfArray(element), indices);
                int next = copy.Rank - 1;
                while ((next >= 0) && (indices[next] == copy.GetUpperBound(next)))
                {
                    indices[next] = copy.GetLowerBound(next);
                    next--;
                }
                if (next < 0)
                    return copy;
                indices[next]++;
            }
        }

        private static bool IsTranslatedScriptTarget(object target)
        {
            return (target is GlobalReferencesBase) || (target.GetType().GetCustomAttribute<SourceClassNameAttribute>(inherit: false) != null);
        }

        [DebuggerDisplay("{_debugInfo}")]
        private sealed class GetterInfo
        {
            internal readonly bool UsesIReflect;
            internal readonly Func<object, object?[], object> DelegateFunc;
            private readonly string _debugInfo;
            internal readonly MemberInfo? _member;
            internal readonly bool ReturnsObjectReference;

            public GetterInfo(Func<object, object?[], object> delegateFunc, string debugInfo, MemberInfo? method, bool usesIReflect)
            {
                UsesIReflect = usesIReflect;
                DelegateFunc = delegateFunc ?? throw new ArgumentNullException(nameof(delegateFunc));
                _debugInfo = debugInfo;
                _member = method;
                ReturnsObjectReference = IsDeclaredToReturnObjectReference(method) || IsAMemberOfTheHostThatReturnsAReference(method);
            }

            /// <summary>
            /// A member of an object of the host (not of Skrypton, not of the script) declared to return a class (not object, String or an array): its
            /// null is Nothing, as COM marshals it (VT_DISPATCH without an object) - "Set x = host.Find(..)" then "x Is Nothing" (issue #422 T7, decision
            /// D1-B: Set of Empty is error 424 as in VBScript). A member declared to return object stays Empty for null, as COM marshals it (VT_EMPTY):
            /// scripts use it as a value ("s = host.Text & x")
            /// </summary>
            private static bool IsAMemberOfTheHostThatReturnsAReference(MemberInfo? member)
            {
                Type? returnType = (member as MethodInfo)?.ReturnType ?? (member as PropertyInfo)?.PropertyType;
                Type? declaringType = member?.DeclaringType;
                if ((returnType == null) || (declaringType == null) || !returnType.IsClass || (returnType == typeof(object)) || (returnType == typeof(string)) || returnType.IsArray || typeof(Delegate).IsAssignableFrom(returnType))
                    return false;
                if ((declaringType.Assembly == typeof(VBScriptEsqueValueRetriever).Assembly) || IsCodeOfTheScript(declaringType))
                    return false;
                return declaringType.Assembly != typeof(object).Assembly; // not a type of .NET (eg. object.ToString)
            }

            private static bool IsDeclaredToReturnObjectReference(MemberInfo? member)
            {
                ParameterInfo? returnParameter;
                Type? returnType;
                if (member is MethodInfo method)
                {
                    returnParameter = method.ReturnParameter;
                    returnType = method.ReturnType;
                }
                else if (member is PropertyInfo property)
                {
                    returnParameter = property.GetMethod?.ReturnParameter;
                    returnType = property.PropertyType;
                }
                else
                {
                    return false;
                }

                MarshalAsAttribute? marshalAs = returnParameter?.GetCustomAttribute<MarshalAsAttribute>(inherit: false); // not inherit: .NET Framework throws IndexOutOfRangeException for the return of an override (issue #388)
                if ((marshalAs == null) && (member is MethodInfo classMethod))
                {
                    // A class method that implements an interface method (implicitly) is marshalled as the interface declares it (see issue #49)
                    marshalAs = GetImplementedInterfaceMethods(classMethod)
                        .Select(m => m.ReturnParameter.GetCustomAttribute<MarshalAsAttribute>(inherit: false))
                        .FirstOrDefault(a => a != null);
                }
                else if ((marshalAs == null) && (member is PropertyInfo classProperty) && (classProperty.GetMethod != null))
                {
                    marshalAs = GetImplementedInterfaceMethods(classProperty.GetMethod)
                        .Select(m => m.ReturnParameter.GetCustomAttribute<MarshalAsAttribute>(inherit: false))
                        .FirstOrDefault(a => a != null);
                }
                if (marshalAs != null)
                {
                    return (marshalAs.Value == UnmanagedType.IDispatch) || (marshalAs.Value == UnmanagedType.IUnknown) || (marshalAs.Value == UnmanagedType.Interface);
                }
                return (returnType != null) && returnType.IsInterface;
            }

            private static IEnumerable<MethodInfo> GetImplementedInterfaceMethods(MethodInfo classMethod)
            {
                Type? declaringType = classMethod.DeclaringType;
                if ((declaringType == null) || declaringType.IsInterface)
                    yield break;
                foreach (Type interfaceType in declaringType.GetInterfaces())
                {
                    InterfaceMapping map;
                    try
                    {
                        map = declaringType.GetInterfaceMap(interfaceType);
                    }
                    catch (ArgumentException)
                    {
                        continue;
                    }
                    for (int i = 0; i < map.TargetMethods.Length; i++)
                    {
                        if (map.TargetMethods[i] == classMethod)
                            yield return map.InterfaceMethods[i];
                    }
                }
            }
        }

        private static IDispatchAccess.IDispatch GetIDispatchForInvokeTarget(object invokeTarget)
        {
            if (!IDispatchAccess.ImplementsIDispatch(invokeTarget, out IDispatchAccess.IDispatch? invokeTargetDispatch) || (invokeTargetDispatch == null))
            {
                throw new ArgumentException(
                    $"The target of type '{invokeTarget?.GetType().FullName ?? "null"}' does not implement IDispatch, but the cached invoker for it was generated for an IDispatch target",
                    nameof(invokeTarget)
                );
            }
            return invokeTargetDispatch;
        }

        private GetterInfo GenerateGetInvoker(object target, string? optionalName, object?[] arguments, bool allowPrivateAccess, bool onlyConsiderMethods)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (arguments == null)
                throw new ArgumentNullException(nameof(arguments));

            object?[] argumentsArray = arguments;//.ToArray();
            Type targetType = target.GetType();
            if (targetType.IsArray)
            {
                if (targetType.GetArrayRank() != argumentsArray.Length)
                    throw new SubscriptOutOfRangeException("Argument count (" + argumentsArray.Length + ") does not match array rank (" + targetType.GetArrayRank() + ")");

                ParameterExpression arrayTargetParameter = Expression.Parameter(typeof(object), "target");
                ParameterExpression indexesParameter = Expression.Parameter(typeof(object[]), "arguments");
                ParameterExpression arrayAccessExceptionParameter = Expression.Parameter(typeof(Exception), "e");
                var getterFunc = Expression.Lambda<Func<object, object?[], object>>(
                    Expression.TryCatch(
                        Expression.Convert(
                            Expression.ArrayAccess(
                                Expression.Convert(arrayTargetParameter, targetType),
                                Enumerable.Range(0, argumentsArray.Length).Select(index =>
                                    GetVBScriptStyleArrayIndexParsingExpression(
                                        Expression.ArrayAccess(indexesParameter, Expression.Constant(index))
                                    )
                                )
                            ),
                            typeof(object) // Without this we may get an "ParsingExpression of type 'System.Int32' cannot be used for return type 'System.Object'" or similar
                        ),
                        Expression.Catch(
                            arrayAccessExceptionParameter,
                            Expression.Throw(
                                GetArrayAccessException(arrayAccessExceptionParameter, indexesParameter),
                                typeof(object)
                            )
                        )
                    ),
                    new[]
                    {
                        arrayTargetParameter,
                        indexesParameter
                    }
                ).Compile();

                return new GetterInfo(getterFunc, "Array", null, usesIReflect: false); // Array
            }

            if (IDispatchAccess.ImplementsIDispatch(target, out IDispatchAccess.IDispatch? targetDispatch))
            {
                Func<object, object?[], object> getterFunc = (invokeTarget, invokeArguments) =>
                {
                    // As above, don't try to wrap any errors here
                    int dispId;
                    if (optionalName == null)
                    {
                        dispId = 0;
                    }
                    else
                    {
                        // We don't use the nameRewriter here since we won't have rewritten the COM component, it's the C# generated from the
                        // VBScript source that we may have rewritten (don't try to catch exceptions here - it may be important to the caller
                        // if there was an IDispatchAccessException with particular values)
                        // The invoker is cached per target type and every COM object has the type System.__ComObject, so the DISPID must be resolved
                        // on the call-time object, not the object that this invoker was generated for (see issue #41)
                        dispId = IDispatchAccess.GetDispId(GetIDispatchForInvokeTarget(invokeTarget), optionalName);
                    }
                    return IDispatchAccess.Invoke<object>(
                        invokeTarget,
                        onlyConsiderMethods
                            ? IDispatchAccess.InvokeFlags.DISPATCH_METHOD
                            : IDispatchAccess.InvokeFlags.DISPATCH_METHOD | IDispatchAccess.InvokeFlags.DISPATCH_PROPERTYGET,
                        optionalName,
                        dispId,
                        invokeArguments.ToArray()
                    );
                };
                return new GetterInfo(getterFunc, $"IDispatch::{optionalName}", null, usesIReflect: false); // IDispatch
            }

            if (target is IReflect targetIReflect)
            {
                // Note: An InvalidCastException will be raised if the arguments are not of appropriate types, so there's a temptation
                // to wrap that up into a "Type mismatch" error. But it's possible that the member was called with correctly-typed
                // arguments and the InvalidCastException originated from an operation inside it. There's no way to know so it's
                // better to err on the side of caution and not try to wrap up that error.
                BindingFlags invokeAttributes = BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.InvokeMethod | BindingFlags.GetProperty | BindingFlags.IgnoreCase | BindingFlags.OptionalParamBinding;
                if (allowPrivateAccess)
                    invokeAttributes = invokeAttributes | BindingFlags.NonPublic;

                // a class of the script names a member with the name of a C# keyword (Add, Remove, Lock) "rewritten_Add" (issue #385)
                string? reflectName = MemberNameOf(target, optionalName);
                MemberInfo[] members = targetIReflect.GetMember(reflectName ?? "[DISPID=0]", invokeAttributes); //  IReflect can receive a member name like "[DISPID=0]", but it will not treat it as a normal identifier.
                MemberInfo? member = members.Length switch
                {
                    0 => null, // see below
                    1 => members[0],
                    _ => null // hmmm, argc?
                };
                if (members.Length == 0)
                {
                    var allMembers = targetIReflect.GetMembers(invokeAttributes);
                    foreach (var m in allMembers)
                    {
                        var dispidAttr = m.GetCustomAttributes<DispIdAttribute>().FirstOrDefault();
                        if (dispidAttr != null && dispidAttr.Value == 0)
                        {
                            member = m;
                            break;
                        }
                    }
                }
                else if (members.Length > 1)
                {

                }
                MethodInfo? ireflectInvokeMember = typeof(IReflect).GetMethod("InvokeMember");
                // a member of a class of the script (with an indexed property: TranslatedPropertyIReflectImplementation) with another number of
                // arguments ("o.F 1, 2", "o" of a default Property Get P(a)) is error 450, as with VBScript - it was 438 or a message of .NET (issue #422 F23)
                bool ofTheScript = target is Skrypton.RuntimeSupport.Compat.TranslatedPropertyIReflectImplementation;
                bool memberOfTheScript = ofTheScript && (members.Any(CanBeCalled) || ((member != null) && CanBeCalled(member))); // not a Property Let / Set only: 438 (issue #422 F27)
                // the default member of a class of the script without one ("x = o" without Set) is error 438, as with VBScript - "[DISPID=0]" of a
                // .NET type without a default member was its ToString (a String - issue #422 F23)
                if (ofTheScript && (optionalName == null) && !Enumerable.Range(0, MaximumArgumentCountForArityCheck).Any(count => GetDefaultGetMethods(targetType, count, allowPrivateAccess).Length > 0))
                    throw new ObjectDoesNotSupportPropertyOrMemberException($"Missing default member for type '{targetType.FullName}.'", null);
                Func<object, object?[], object> getterFunc = (invokeTarget, invokeArguments) =>
                {
                    // The invoker is cached per target type, so it must call the call-time object's InvokeMember (an IReflect implementation may
                    // dispatch on "this" rather than on the target argument) - not the object that this invoker was generated for (see issue #41)
                    try
                    {
                        return ((IReflect)invokeTarget).InvokeMember(
                            reflectName ?? "[DISPID=0]", // IReflect can receive a member name like "[DISPID=0]", but it will not treat it as a normal identifier.
                            invokeAttributes,
                            binder: null,
                            target: invokeTarget,
                            args: invokeArguments,
                            modifiers: null,
                            culture: null,
                            namedParameters: null
                        );
                    }
                    catch (Exception e) when ((ofTheScript && (e is TargetParameterCountException)) || (memberOfTheScript && (e is MissingMethodException)))
                    {
                        throw WrongNumberOfArguments(ProcedureNameOf(targetType, optionalName)); // the member, as VBScript ('M' - issue #422 D5-B)
                    }
                };

                return new GetterInfo(getterFunc, $"IReflect::{optionalName}", member, usesIReflect: false); // IReflect
            }

            // TODO: There is a problem here with things like "source.Get(abc)" because it could be a call to a method "Get" on the source reference or it could be that "Get"
            // is a property that we need to retrieve and then make a member-less request against
            //string defaultMemberName = null;
            //if (optionalName == null)
            //{
            //    defaultMemberName = TryGetDefaultMethodName(targetType); // ? [DefaultMember("Item")] or [DispId(0)] [IsDefault]
            //    if (defaultMemberName != null)
            //    {
            //        //optionalName = defaultMemberName;
            //    }
            //}

            MethodInfo method;
            if (optionalName == null)
            {
                method = GetDefaultGetMethods(targetType, argumentsArray.Length, allowPrivateAccess).FirstOrDefault();
            }
            else
            {
                method = GetNamedGetMethods(targetType, optionalName, argumentsArray.Length, allowPrivateAccess).FirstOrDefault();
            }
            if (method == null)
            {
                if (optionalName == null)
                {
                    //.throw new MissingMemberException(targetType.FullName);
                    //throw new IDispatchAccess.IDispatchAccessException($"Missing default member for type '{targetType.FullName}.'", target, null, -99, IDispatchAccess.CommonErrors.DISP_E_MEMBERNOTFOUND);
                    // a default member with other arguments (y = dict, without Set: Item(key)) is error 450, as with VBScript (issue #257)
                    if (Enumerable.Range(0, MaximumArgumentCountForArityCheck).Any(count => (count != argumentsArray.Length) && (GetDefaultGetMethods(targetType, count, allowPrivateAccess).Length > 0)))
                        throw WrongNumberOfArguments();
                    throw new ObjectDoesNotSupportPropertyOrMemberException($"Missing default member for type '{targetType.FullName}.'", null);
                }
                else
                {
                    // As with VBScript / COM: obj.Member(args) where Member takes no arguments is obj.Member followed by the default member of its
                    // value with those arguments - eg. match.SubMatches(0) is match.SubMatches.Item(0) (verified with cscript)
                    if (argumentsArray.Length > 0)
                    {
                        MethodInfo? parameterLessMember = GetNamedGetMethods(targetType, optionalName, 0, allowPrivateAccess).FirstOrDefault();
                        if ((parameterLessMember != null) && IsCodeOfTheScript(targetType) && !parameterLessMember.IsSpecialName)
                        {
                            // Not for a Function (or Property Get) of the script: F(args) with a parameterless F is error 450, as with VBScript - inside F
                            // the default member of its return value would call F again (issue #161). A variable of a script class (a C# property, its
                            // getter is a special name) is indexed: o.Items(0) with an array in Public Items (issue #210)
                            return new GetterInfo(
                                (invokeTarget, invokeArguments) => throw WrongNumberOfArguments(ProcedureNameOf(targetType, optionalName)),
                                $"{targetType.FullName}::{optionalName}(450)",
                                null,
                                usesIReflect: false
                            );
                        }
                        if (parameterLessMember != null)
                        {
                            GetterInfo memberGetter = GenerateCompiledLinqExpressionGetInvoker(targetType, parameterLessMember, 0);
                            return new GetterInfo(
                                (invokeTarget, invokeArguments) =>
                                {
                                    object memberValue = memberGetter.DelegateFunc(invokeTarget, Array.Empty<object?>());
                                    if (memberValue == null)
                                    {
                                        // Empty in a variable of a script class: 438, as with VBScript (issue #210)
                                        if (IsCodeOfTheScript(targetType))
                                            throw new ObjectDoesNotSupportPropertyOrMemberException($"'{optionalName}' (Empty) can not be called with arguments", null);
                                        throw new ObjectRequiredException($"'{optionalName}' (Nothing) can not be called with arguments");
                                    }
                                    // a value (5, "ab") in a variable of a script class has no members: 438, as with VBScript - not the default
                                    // member of its .NET type (String.Chars on .NET Framework, issue #389)
                                    if (IsCodeOfTheScript(targetType) && !(memberValue is Array) && IsVBScriptValueType(memberValue))
                                        throw new ObjectDoesNotSupportPropertyOrMemberException($"'{optionalName}' (a value) can not be called with arguments", null);
                                    // of a component it is error 451, as with VBScript - r.Pattern(1), m.Count(1) (issue #422 F35)
                                    if (!(memberValue is Array) && IsVBScriptValueType(memberValue))
                                        throw new ObjectNotCollectionException($"'{optionalName}' (a value) can not be called with arguments");
                                    return InvokeGetter(memberValue, null, invokeArguments, allowPrivateAccess: false, onlyConsiderMethods: false)!;
                                },
                                $"{targetType.FullName}::{optionalName}().[default]",
                                null,
                                usesIReflect: false
                            );
                        }
                    }

                    string argstext = "";
                    for (int aix = 0; aix < argumentsArray.Length; aix++)
                    {
                        if (aix > 0)
                        {
                            argstext += ", ";
                        }
                        object? argval = argumentsArray[aix];
                        string marker = "";
                        if (argval != null && (argval is string || argval is DateTime || argval is Guid))
                        {
                            marker = "\"";
                        }

                        argstext += marker + argval + marker;
                    }

                    // the member with another number of arguments: error 450, as with VBScript (F2(1) for Function F2(a, b) - issue #257)
                    if (Enumerable.Range(0, MaximumArgumentCountForArityCheck).Any(count => (count != argumentsArray.Length) && GetNamedGetMethods(targetType, optionalName, count, allowPrivateAccess).Any(method => !IsPropertyLetOrSet(method))))
                    {
                        return new GetterInfo((invokeTarget, invokeArguments) => throw WrongNumberOfArguments(ProcedureNameOf(targetType, optionalName)), $"{targetType.FullName}::{optionalName}(450)", null, usesIReflect: false);
                    }

                    var missingMember = new MissingMemberException(targetType.FullName, $" | Name:{optionalName} args({argstext})");
                    missingMember.Data[Exceptions.VBScriptErrorInfo.MemberNameDataKey] = optionalName; // "Object doesn't support this property or method: 'NoSuch'" (issue #258)
                    throw missingMember;
                }
            }

            return GenerateCompiledLinqExpressionGetInvoker(targetType, method, argumentsArray.Length);
        }
        //private static string TryGetDefaultMethodName(Type targetType)
        //{
        //    // ? [DefaultMember("Item")] or [DispId(0)] [IsDefault] for multiples
        //    DefaultMemberAttribute aDefaultMember = targetType.GetCustomAttribute<DefaultMemberAttribute>();
        //    if (aDefaultMember != null)
        //    {
        //        return aDefaultMember.MemberName;
        //    }

        //    return null;
        //}

        private const int MaximumArgumentCountForArityCheck = 16;

        private static Exceptions.CustomException WrongNumberOfArguments(string? name = null) =>
            new Exceptions.CustomException(450, Exceptions.VBScriptErrorInfo.RuntimeErrorSource, Exceptions.VBScriptErrorInfo.StandardDescription(450) ?? "") { HostTarget = name };

        /// <summary>
        /// The name that VBScript gives a Sub / Function of the script or a member of an object in an error ("Wrong number of arguments or invalid
        /// property assignment: 'S'", "o.M 1, 2": 'M' - issue #422 T1, D5-B), as it is declared ("s 1, 2": 'S'); a member of the script named like
        /// a C# keyword without its prefix ("rewritten_Add": 'Add')
        /// </summary>
        private static string? ProcedureNameOf(Type targetType, string? name)
        {
            if (name == null)
                return null;
            string declared = targetType.GetMethods().FirstOrDefault(m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase) || string.Equals(m.Name, "rewritten_" + name, StringComparison.OrdinalIgnoreCase))?.Name ?? name;
            return declared.StartsWith("rewritten_", StringComparison.Ordinal) ? declared.Substring("rewritten_".Length) : declared;
        }

        private GetterInfo GenerateCompiledLinqExpressionGetInvoker(Type targetType, MethodInfo method, int numberOfArguments)
        {
            if (targetType == null)
                throw new ArgumentNullException(nameof(targetType));
            if (method == null)
                throw new ArgumentNullException(nameof(method));

            ParameterExpression targetParameter = Expression.Parameter(typeof(object), "target");
            UnaryExpression targetValue = Expression.Convert(targetParameter, targetType);

            ParameterExpression argumentsParameter = Expression.Parameter(typeof(object[]), "arguments");

            // If there are any ByRef arguments then we need local variables that are of ByRef types. These will be populated with values from the
            // arguments array before the method call, then used AS arguments in the method call, then their values copied back into the slots in
            // the arguments array that they came from.
            ParameterInfo[] methodParameters = method.GetParameters();
            Expression[] argExpressions;
            IEnumerable<Expression> byRefArgAssignmentsForMethodCall, byRefArgAssignmentsForReturn;
            ParameterExpression[] variablesToDeclareForHandlingOfArguments;
            if ((numberOfArguments == 0) && methodParameters.All(p => p.CustomAttributes.Any(attribute => attribute.AttributeType == typeof(OptionalAttribute))))
            {
                // This is related to the "even-cruder support for [Optional] parameters" referenced in GetGetMethods - if an argument-less member
                // is requested then we'll match a method that has all [Optional]-annotated parameters (this may be used when trying to coerce an
                // object reference into a value type where the default member has an [Optional] parameter). This is described as being "crude"
                // because it doesn't deal with the case of providing SOME arguments and then leaving some of the [Optional] parameters without
                // values - this would be much more complex and I don't currently require it anywhere.
                argExpressions = Enumerable.Range(0, methodParameters.Length).Select(i => Expression.Constant(Missing.Value, typeof(object))).ToArray();
                byRefArgAssignmentsForMethodCall = [];
                byRefArgAssignmentsForReturn = [];
                variablesToDeclareForHandlingOfArguments = [];
            }
            else if ((methodParameters.Length == 1) && ParameterIsObjectParamsArray(methodParameters[0]))
            {
                // Add support for the rudimentary params support considered by the "GetGetMethods" function - if the target function has a single
                // argument of type params object[] then pass the arguments array straight in for that argument (no need to try to break it down
                // into individual entries for multiple arguments, since there is only a single argument!). C# does not support "ref params" and
                // so we won't worry about passing "by ref" here.
                argExpressions = new[] { argumentsParameter };
                byRefArgAssignmentsForMethodCall = [];
                byRefArgAssignmentsForReturn = [];
                variablesToDeclareForHandlingOfArguments = [];
            }
            else
            {
                var argParameters = methodParameters.Select((p, index) => new { Parameter = p, Index = index });
                MethodInfo? changeTypeMethod = typeof(VBScriptEsqueValueRetriever).GetMethod(nameof(ChangeTypeForParameter), BindingFlags.NonPublic | BindingFlags.Instance);
                argExpressions = argParameters
                    .Select(a =>
                    {
                        if (a.Index >= numberOfArguments)
                        {
                            // An [Optional] parameter that no argument was provided for (GetGetMethods only matches a method with fewer arguments than
                            // parameters if all of the remaining parameters are [Optional]) - use its default value, or Missing (see issue #49)
                            return (Expression)GetOptionalParameterValue(a.Parameter);
                        }
                        if (a.Parameter.ParameterType.IsByRef)
                        {
                            return (Expression)Expression.Variable(
                                GetNonByRefType(a.Parameter.ParameterType),
                                a.Parameter.Name
                            );
                        }

                        Expression argumentParameterInArray = Expression.ArrayAccess(argumentsParameter, Expression.Constant(a.Index));

                        // An array passed to a ByVal parameter of a procedure of the script is a copy of it, as in VBScript (issue #203)
                        if (IsCodeOfTheScript(method.DeclaringType!))
                        {
                            argumentParameterInArray = Expression.Call(
                                typeof(VBScriptEsqueValueRetriever).GetMethod(nameof(CopyIfArray), BindingFlags.NonPublic | BindingFlags.Static)!,
                                argumentParameterInArray
                            );
                        }

                        // If this parameter's type can only hold VBScript value types - wrap the argument access in a VAL call
                        if (IsCLRTypeVBScriptValueType(a.Parameter.ParameterType))
                        {
                            MethodInfo? coerceToVBSValueTypeMethod = typeof(VBScriptEsqueValueRetriever).GetMethod("VAL", new[] { typeof(object), typeof(string) });
                            argumentParameterInArray = Expression.Call(
                                Expression.Constant(this),
                                coerceToVBSValueTypeMethod,
                                argumentParameterInArray,
                                Expression.Constant("GenerateGetInvoker (parameter of value type)")
                            );
                        }

                        return Expression.Condition(
                            Expression.TypeIs(argumentParameterInArray, a.Parameter.ParameterType),
                            Expression.Convert(argumentParameterInArray, a.Parameter.ParameterType),
                            Expression.Condition(
                                // The argument may be null (when Empty is passed in), in which case the default value for the parameter type will be used
                                Expression.Equal(argumentParameterInArray, Expression.Constant(null, typeof(object))),
                                Expression.Default(a.Parameter.ParameterType),
                                Expression.Convert(
                                    Expression.Call(
                                        Expression.Constant(this),
                                        changeTypeMethod,
                                        argumentParameterInArray,
                                        Expression.Constant(a.Parameter.ParameterType)
                                    ),
                                    a.Parameter.ParameterType
                                )
                            )
                        );
                    })
                    .ToArray();
                byRefArgAssignmentsForMethodCall = argExpressions
                    .Select((a, index) => new { Parameter = a, Index = index })
                    .Where(a => a.Parameter is ParameterExpression)
                    .Select(a =>
                    {
                        IndexExpression argumentParameterInArray = Expression.ArrayAccess(argumentsParameter, Expression.Constant(a.Index));
                        return (Expression)Expression.Assign(
                            a.Parameter,
                            Expression.Condition(
                                Expression.TypeIs(argumentParameterInArray, a.Parameter.Type),
                                Expression.Convert(argumentParameterInArray, a.Parameter.Type),
                                Expression.Condition(
                                    // The argument may be null (when Empty is passed in), in which case the default value for the parameter type will be used
                                    Expression.Equal(argumentParameterInArray, Expression.Constant(null, typeof(object))),
                                    Expression.Default(a.Parameter.Type),
                                    Expression.Convert(
                                        Expression.Call(
                                            Expression.Constant(this),
                                            changeTypeMethod,
                                            argumentParameterInArray,
                                            Expression.Constant(a.Parameter.Type)
                                        ),
                                        a.Parameter.Type
                                    )
                                )
                            )
                        );
                    });
                byRefArgAssignmentsForReturn = argExpressions
                    .Select((a, index) => new { Parameter = a, Index = index })
                    .Where(a => a.Parameter is ParameterExpression)
                    .Select(a =>
                        Expression.Assign(
                            Expression.ArrayAccess(argumentsParameter, Expression.Constant(a.Index)),
                            a.Parameter.Type.IsValueType ? Expression.Convert(a.Parameter, typeof(object)) : a.Parameter // Value types need to be boxed when pushed back into the arguments array
                        )
                    );
                variablesToDeclareForHandlingOfArguments = argExpressions.OfType<ParameterExpression>().ToArray();
            }

            // The call of a member of a host object: the arguments are evaluated (converted) first, then an exception that the call throws is marked
            // as thrown by the host object and rethrown - it keeps its HRESULT (issue #201). The mark does not depend on the
            // frames of the stack trace: a small host member can be inlined (Release).
            List<Expression> argumentEvaluations = new List<Expression>();
            if (VBScriptErrorInfo.IsHostObjectType(targetType))
            {
                argExpressions = argExpressions
                    .Select(argument =>
                    {
                        if (argument is ParameterExpression)
                            return argument;
                        ParameterExpression evaluated = Expression.Variable(argument.Type);
                        argumentEvaluations.Add(Expression.Assign(evaluated, argument));
                        return evaluated;
                    })
                    .ToArray();
                variablesToDeclareForHandlingOfArguments = variablesToDeclareForHandlingOfArguments
                    .Concat(argumentEvaluations.Cast<BinaryExpression>().Select(assignment => (ParameterExpression)assignment.Left))
                    .ToArray();
            }
            MethodCallExpression methodCallOnly = Expression.Call(
                targetValue,
                method,
                argExpressions
            );
            Expression methodCall = methodCallOnly;
            if (VBScriptErrorInfo.IsHostObjectType(targetType))
            {
                ParameterExpression hostException = Expression.Parameter(typeof(Exception), "hostException");
                methodCall = Expression.TryCatch(
                    methodCallOnly,
                    Expression.Catch(
                        hostException,
                        Expression.Block(
                            methodCallOnly.Type,
                            Expression.Call(typeof(VBScriptErrorInfo).GetMethod(nameof(VBScriptErrorInfo.MarkAsThrownByHostObject), BindingFlags.NonPublic | BindingFlags.Static)!, hostException),
                            Expression.Rethrow(methodCallOnly.Type) // rethrow: the stack trace stays (an exception filter is not supported in a DynamicMethod on .NET Framework)
                        )
                    )
                );
            }

            Expression[] methodCallAndAndResultAssignments;
            ParameterExpression resultVariable = Expression.Variable(typeof(object));
            if (method.ReturnType == typeof(void))
            {
                // If the method has no return type then we'll need to just return null since the GetInvoker delegate that
                // we're trying to compile to has a return type of "object" (so execute methodCall and then set the result
                // variable to null)
                methodCallAndAndResultAssignments = new Expression[]
                {
                    methodCall,
                    Expression.Assign(
                        resultVariable,
                        Expression.Constant(null, typeof(object))
                    )
                };
            }
            else
            {
                // If there IS a a return type then assign the method call's return value to the result variable
                Expression result = methodCall.Type.IsValueType ? (Expression)Expression.Convert(methodCall, typeof(object)) : methodCall;
                methodCallAndAndResultAssignments = new Expression[]
                {
                    Expression.Assign(
                        resultVariable,
                        result
                    )
                };
                if (TypeIsComVisible(method.ReturnType) && !IsCLRTypeVBScriptValueType(method.ReturnType))
                {
                    // If the return type is ComVisible (but not just the base object type) then VBScript would translate a
                    // null return value into Nothing (aka. new DispatchWrapper(null)). We can only do this when retrieving
                    // values over reflection in this manner, there's no way for us to try to add this behaviour to IDispatch
                    // or IReflect calls, we'll have to hope that those classes behave properly already.
                    /*
                    ConstructorInfo? dispatchWrapperConstructor = typeof(DispatchWrapper).GetConstructor(new[] { typeof(object) });
                    methodCallAndAndResultAssignments = methodCallAndAndResultAssignments
                        .Concat(new[]
                        {
                            Expression.IfThen(
                                Expression.Equal(resultVariable, Expression.Constant(null, method.ReturnType)),
                                Expression.Assign(
                                    resultVariable,
                                    Expression.New(dispatchWrapperConstructor, Expression.Constant(null, typeof(object)))
                                )
                            )
                        })
                        .ToArray();*/
                }
            }

            // Note: The Throw codeExpression will require a return type to be specified since the Try block has a return type
            // - without this a runtime "Body of catch must have the same type as body of try" exception will be raised
            Expression methodCallResultAssignmentsAndResultSettingExpression = Expression.Block(
                methodCallAndAndResultAssignments.Concat(new[] { resultVariable })
            );
            if (byRefArgAssignmentsForReturn.Any())
            {
                // If there are ByRef arguments that need setting then this must be done in a finally block, since they must
                // be set even if the target method throws an exception at some point. If there are no ByRef arguments then
                // don't generate a try..finally block at all since there will be an exception thrown about a block
                // for the finally that is an empty codeExpression collection.
                methodCallResultAssignmentsAndResultSettingExpression = Expression.TryFinally(
                    methodCallResultAssignmentsAndResultSettingExpression,
                    Expression.Block(byRefArgAssignmentsForReturn) // Finally block (always set any ByRef arguments, even if an exception is thrown)
                );
            }
            IEnumerable<ParameterExpression> variablesToDeclare = variablesToDeclareForHandlingOfArguments.Concat(new[] { resultVariable });
            var getterFunc = Expression.Lambda<Func<object, object?[], object>>(
                Expression.Block(
                    variablesToDeclare,
                    Expression.Block(
                        byRefArgAssignmentsForMethodCall.Cast<Expression>().Concat(argumentEvaluations).Concat(new[] { methodCallResultAssignmentsAndResultSettingExpression })
                    )
                ),
                targetParameter,
                argumentsParameter
            ).Compile();
            return new GetterInfo(getterFunc, $"{method.DeclaringType!.FullName}::{method.Name}", method, usesIReflect: false); // MethodInfo
        }

        private delegate void SetInvoker(object target, object[] arguments, object value);
        private SetInvoker GenerateSetInvoker(object target, string? optionalMemberAccessor, IEnumerable<object> arguments, bool allowPrivateAccess)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (arguments == null)
                throw new ArgumentNullException(nameof(arguments));

            // If there are no member accessors but there are arguments then firstly attempt array access, this is the only time that array access is acceptable
            // (o.Names(0) is not allowed by VBScript if the "Names" property is an array, it will only work if Names is a Function or indexed Property and since
            // we're attempting a set here, it will only work if it's an indexed Property)
            object[] argumentsArray = arguments.ToArray();
            Type targetType = target.GetType();
            if ((optionalMemberAccessor == null) && targetType.IsArray)
            {
                if (targetType.GetArrayRank() != argumentsArray.Length)
                    throw new ArgumentException("Argument count (" + argumentsArray.Length + ") does not match array rank (" + targetType.GetArrayRank() + ")");

                // Without the targetType.GetElementType() specified for the ParsingExpression.Catch, a "Body of catch must have the same type as body of try" exception
                // will be raised. Since I would have expected the try block to return nothing (void) I'm not quite sure why this is.
                ParameterExpression arrayTargetParameter = Expression.Parameter(typeof(object), "target");
                ParameterExpression indexesParameter = Expression.Parameter(typeof(object[]), "arguments");
                ParameterExpression arrayAccessExceptionParameter = Expression.Parameter(typeof(Exception), "e");
                ParameterExpression arrayValueParameter = Expression.Parameter(typeof(object), "value");
                return Expression.Lambda<SetInvoker>(
                    Expression.TryCatch(
                        Expression.Assign(
                            Expression.ArrayAccess(
                                Expression.Convert(arrayTargetParameter, targetType),
                                Enumerable.Range(0, argumentsArray.Length).Select(index =>
                                    GetVBScriptStyleArrayIndexParsingExpression(
                                        Expression.ArrayAccess(indexesParameter, Expression.Constant(index))
                                    )
                                )
                            ),
                            Expression.Convert(
                                arrayValueParameter,
                                targetType.GetElementType()
                            )
                        ),
                        Expression.Catch(
                            arrayAccessExceptionParameter,
                            Expression.Throw(
                                GetArrayAccessException(arrayAccessExceptionParameter, indexesParameter),
                                targetType.GetElementType()
                            )
                        )
                    ),
                    new[]
                    {
                        arrayTargetParameter,
                        indexesParameter,
                        arrayValueParameter
                    }
                ).Compile();
            }

            if (IDispatchAccess.ImplementsIDispatch(target, out IDispatchAccess.IDispatch? targetDispatch))
            {
                return (invokeTarget, invokeArguments, value) =>
                {
                    int dispId;
                    if (optionalMemberAccessor == null)
                    {
                        dispId = 0;
                    }
                    else
                    {
                        // We don't use the nameRewriter here since we won't have rewritten the COM component, it's the C# generated from the
                        // VBScript source that we may have rewritten
                        dispId = IDispatchAccess.GetDispId(GetIDispatchForInvokeTarget(invokeTarget), optionalMemberAccessor); // see issue #41
                    }
                    IDispatchAccess.Invoke<object>(
                        invokeTarget,
                        IsVBScriptValueType(value) ? IDispatchAccess.InvokeFlags.DISPATCH_PROPERTYPUT : IDispatchAccess.InvokeFlags.DISPATCH_PROPERTYPUTREF,
                        optionalMemberAccessor,
                        dispId,
                        invokeArguments.Concat(new[] { value }).ToArray()
                    );
                };
            }

            if (target is IReflect)
            {
                return (invokeTarget, invokeArguments, value) =>
                {
                    BindingFlags invokeAttributes = BindingFlags.Public | BindingFlags.Instance | BindingFlags.SetProperty | BindingFlags.IgnoreCase; // Instance is required, matching the getter flags (see issue #45)
                    if (allowPrivateAccess)
                    {
                        invokeAttributes = invokeAttributes | BindingFlags.NonPublic;
                    }

                    object[] combinedArguments = invokeArguments.Concat(new[] { value }).ToArray();
                    ((IReflect)invokeTarget).InvokeMember(
                        name: MemberNameOf(invokeTarget, optionalMemberAccessor) ?? "[DISPID=0]",
                        invokeAttr: invokeAttributes,
                        binder: null,
                        target: invokeTarget,
                        args: combinedArguments,
                        modifiers: null,
                        culture: null,
                        namedParameters: null
                    );
                    // Ensure that any ByRef-altered arguments are propagated back onto the callers arguments array (note that VBScript does not support
                    // the value reference being changed ByRef but it does support the index arguments - if any - being altered ByRef)
                    for (int i = 0; i < invokeArguments.Length; i++)
                        invokeArguments[i] = combinedArguments[i];
                };
            }

            MethodInfo method;
            if (optionalMemberAccessor != null)
            {
                // If there is a non-null optionalMemberAccessor but no arguments then try setting the non-indexed property, no defaults considered.
                // If there is a non-null optionalMemberAccessor and there are arguments then no defaults are considered and the member accessor
                // must be an indexed property, it can not be an array (see note above about the only place that array access is permitted).
                method = GetNamedSetMethods(targetType, optionalMemberAccessor, argumentsArray.Length, allowPrivateAccess).FirstOrDefault();
                if ((method == null) && (argumentsArray.Length > 0) && IsCodeOfTheScript(targetType))
                {
                    // A variable of a script class (a C# property, its getter is a special name) that holds an array: o.Items(0) = value sets the
                    // element (issue #210)
                    MethodInfo? variableGetter = GetNamedGetMethods(targetType, optionalMemberAccessor, 0, allowPrivateAccess).FirstOrDefault(m => m.IsSpecialName);
                    if (variableGetter != null)
                    {
                        return (invokeTarget, invokeArguments, value) =>
                        {
                            object? variableValue = variableGetter.Invoke(invokeTarget, null);
                            if (variableValue == null)
                                throw new ObjectDoesNotSupportPropertyOrMemberException($"'{optionalMemberAccessor}' (Empty) can not be set with arguments", null); // 438, as with VBScript
                            if (!(variableValue is Array) && IsVBScriptValueType(variableValue))
                                throw new ObjectDoesNotSupportPropertyOrMemberException($"'{optionalMemberAccessor}' (a value) can not be set with arguments", null); // 438 (issue #389)
                            InvokeSetter(variableValue, invokeArguments, value);
                        };
                    }
                }
                if (method == null)
                    throw new MissingMemberException(targetType.FullName, optionalMemberAccessor + " | SET");
            }
            else
            {
                // Try accessing a default indexed property (either a a native C# property or a method with IsDefault and TranslatedProperty attributes)
                MethodInfo[] mis = GetDefaultSetMethods(targetType, argumentsArray.Length, allowPrivateAccess);
                method = mis.FirstOrDefault();
                if (method == null)
                    throw new MissingMemberException(targetType.FullName, "(?)");
            }

            // Rather than trying to do more LINQ ParsingExpression generation, we'll reuse the GenerateCompiledLinqExpressionGetInvoker logic and wrap it so
            // that the index-arguments-plus-value get flattened into a single arguments array
            GetterInfo getInvoker = GenerateCompiledLinqExpressionGetInvoker(targetType, method, argumentsArray.Length + 1); // + 1: the value to set is passed as the last argument
            // a property of a class of the script with a Property Let and a Property Set: the Set for an object, the Let for a value (issue #386)
            MethodInfo? propertySetMethod = (optionalMemberAccessor != null)
                ? GetSetMethods(targetType, RewriteName(optionalMemberAccessor) + TranslatedPropertyAttribute.PropertySetSuffix, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.Precise, argumentsArray.Length, allowPrivateAccess).FirstOrDefault()
                : null;
            GetterInfo? propertySetInvoker = (propertySetMethod != null) ? GenerateCompiledLinqExpressionGetInvoker(targetType, propertySetMethod, argumentsArray.Length + 1) : null;
            return (invokeTarget, invokeArguments, value) =>
            {
                object[] combinedArguments = invokeArguments.Concat(new[] { value }).ToArray();
                if ((propertySetInvoker != null) && !IsVBScriptValueType(value))
                {
                    propertySetInvoker.DelegateFunc(invokeTarget, combinedArguments);
                    for (int i = 0; i < invokeArguments.Length; i++)
                        invokeArguments[i] = combinedArguments[i];
                    return;
                }

                // lubo:workaround for VBScript Int16 to 'Enum' Property setter;
                if (value is Int16 && invokeArguments.Length == 0 && getInvoker._member != null && getInvoker._member is MethodInfo methodX && methodX.GetParameters().Length == 1 && methodX.GetParameters()[0].ParameterType.IsEnum)
                {
                    combinedArguments = [Enum.ToObject(methodX.GetParameters()[0].ParameterType, value)];
                }
                getInvoker.DelegateFunc(invokeTarget, combinedArguments);

                // Ensure that any ByRef-altered arguments are propagated back onto the callers arguments array (note that VBScript does not support
                // the value reference being changed ByRef but it does support the index arguments - if any - being altered ByRef)
                for (int i = 0; i < invokeArguments.Length; i++)
                {
                    invokeArguments[i] = combinedArguments[i];
                }
            };
        }

        /// <summary>
        /// VBScript expects integer array index values but will accept fractional values or even strings representing integers or fractional values.
        /// Any fractional values are rounded to the closest even number (so 1.5 rounds to 2, 2.5 also rounds to 2, 3.5 rounds to 4, etc..)
        /// </summary>
        private static BlockExpression GetVBScriptStyleArrayIndexParsingExpression(Expression index)
        {
            if (index == null)
                throw new ArgumentNullException(nameof(index));

            ParameterExpression returnValueParameter = Expression.Parameter(typeof(int), "retVal");
            return Expression.Block(
                typeof(int),
                new[] { returnValueParameter },
                Expression.IfThenElse(
                    Expression.TypeIs(index, typeof(int)),
                    Expression.Assign(
                        returnValueParameter,
                        Expression.Convert(
                            index,
                            typeof(int)
                        )
                    ),
                    Expression.IfThenElse(
                        Expression.TypeIs(index, typeof(double)),
                        Expression.Assign(
                            returnValueParameter,
                            Expression.Convert(
                                Expression.Call(
                                    null,
                                    typeof(Math).GetMethod("Round", new[] { typeof(double), typeof(MidpointRounding) }),
                                    Expression.Convert(
                                        index,
                                        typeof(double)
                                    ),
                                    Expression.Constant(MidpointRounding.ToEven)
                                ),
                                typeof(int)
                            )
                        ),
                        Expression.Assign(
                            returnValueParameter,
                            Expression.Invoke(
                                Expression.Constant((Func<object?, int>)ArrayIndex),
                                Expression.Convert(index, typeof(object))
                            )
                        )
                    )
                ),
                returnValueParameter
            );
        }

        /// <summary>
        /// The exception of a failed array access: an index out of range is "Subscript out of range" (error 9) naming the index as VBScript does
        /// ("[number: 5]"), other failures (eg. a non-numeric index) as before
        /// </summary>
        private static MethodCallExpression GetArrayAccessException(ParameterExpression exceptionParameter, ParameterExpression indexesParameter)
        {
            return Expression.Call(
                typeof(VBScriptEsqueValueRetriever).GetMethod(nameof(CreateArrayAccessException), BindingFlags.NonPublic | BindingFlags.Static)!,
                exceptionParameter,
                indexesParameter);
        }

        /// <summary>
        /// An index of an array that is not an Integer or a Double, with the rules of VBScript (issue #422 F45): Empty is 0, a Boolean -1 / 0, a number
        /// or a numeric string is rounded to even ("1.5" with the separator of the locale); Null, another string and an object are a Type mismatch,
        /// named as VBScript names them ('Null', '[string: "x"]', '[object]') - it was a message of .NET
        /// </summary>
        private static int ArrayIndex(object? index)
        {
            switch (index)
            {
                case null:
                    return 0;
                case bool flag:
                    return flag ? -1 : 0;
                case DBNull _:
                    throw new TypeMismatchException("array index") { HostTarget = "Null" };
                case string text:
                    if (TryParseNumberString(text, CultureInfo.CurrentCulture, out double number))
                        return (int)Math.Round(number, MidpointRounding.ToEven);
                    throw new TypeMismatchException("array index") { HostTarget = ValueText(text) };
                case IConvertible convertible when !(index is DateTime) && !(index is char):
                    return (int)Math.Round(convertible.ToDouble(CultureInfo.InvariantCulture), MidpointRounding.ToEven);
                default:
                    throw new TypeMismatchException("array index") { HostTarget = "[object]" };
            }
        }

        private static Exception CreateArrayAccessException(Exception exception, object?[] indexes)
        {
            if (exception is IndexOutOfRangeException)
                return new SubscriptOutOfRangeException("array index", exception) { HostTarget = ArrayIndexText(indexes) };
            if (exception is SpecificVBScriptException)
                return exception; // a Type mismatch of an index (ArrayIndex)
            return new ArgumentException("Error accessing array with specified indexes (likely a non-numeric array index/argument or index-out-of-bounds): " + exception, exception);
        }

        /// <summary>
        /// How VBScript names an array index in "Subscript out of range" - "[number: 5]" ("[string: "x"]" for text)
        /// </summary>
        /// <summary>
        /// How VBScript names a value in an error ('[string: "a"]', '[number: 5]', 'Null') - null if it does not name it
        /// </summary>
        internal static string? ValueTextOf(object? value) => (value == null) ? null : ValueText(value);

        private static string? ValueText(object value)
        {
            if (value is string text)
                return "[string: \"" + text + "\"]";
            if (value == DBNull.Value)
                return "Null"; // "Object required: 'Null'" (Set x = Null - issue #422 T7)
            if ((value is byte) || (value is short) || (value is int) || (value is float) || (value is double) || (value is decimal))
                return "[number: " + Convert.ToString(value, CultureInfo.InvariantCulture) + "]";
            return null;
        }

        private static string? ArrayIndexText(object?[] indexes)
        {
            if (indexes.Length == 0)
                return null;
            object? index = indexes[indexes.Length - 1];
            return (index is string text) ? "[string: \"" + text + "\"]" : "[number: " + Convert.ToString(index, CultureInfo.InvariantCulture) + "]";
        }

        private static Type GetNonByRefType(Type byRefType)
        {
            if (byRefType == null)
                throw new ArgumentNullException(nameof(byRefType));
            if (!byRefType.IsByRef)
                throw new ArgumentException("Must be a type which reports IsByRef true");

            string? byRefFullName = byRefType.FullName;
            string nonByRefFullName = byRefFullName.Substring(0, byRefFullName.Length - 1);
            return Type.GetType(
                byRefType.AssemblyQualifiedName.Replace(byRefFullName, nonByRefFullName, StringComparison.Ordinal),
                true
            );
        }

        //private static int ApplyVBScriptIndexLogicToNonIntegerValue(double value)
        //{
        //    return (int)Math.Round(value, MidpointRounding.ToEven); // This is what effectively what VBScript does
        //}

        private object? WalkMemberAccessors(object target, IEnumerable<string> memberAccessors, bool allowPrivateAccess, bool onlyConsiderMethods)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            if (memberAccessors == null)
                throw new ArgumentNullException(nameof(memberAccessors));

            string? previous = null;
            foreach (string? memberAccessor in memberAccessors)
            {
                if (string.IsNullOrWhiteSpace(memberAccessor))
                    throw new ArgumentException("Encountered null/blank in memberAccessors set");

                // the value of the member before is not an object (Empty, Nothing, a value): error 424 that names that member, as VBScript ("o.V.W"
                // of an Empty V: "Object required: 'V'" - it was a message of .NET, issue #422 D5-B)
                if (previous != null)
                    ThrowIfNotAnObjectForAMember(target, previous, memberAccessor);

                object? targetX = InvokeGetter(target, memberAccessor, [], allowPrivateAccess, onlyConsiderMethods);
                if (targetX == null)
                {
                    //throw new ArgumentException($"Encountered null in member resolving. memberAccessor:{memberAccessor}");
                }
                target = targetX!;
                previous = memberAccessor;
            }
            return target;
        }

        private MethodInfo[] GetDefaultGetMethods(Type type, int numberOfArguments, bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));
            if (numberOfArguments < 0)
                throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

            return GetGetMethods(type, null, DefaultMemberBehaviourOptions.MustBeDefault, MemberNameMatchBehaviourOptions.Precise, numberOfArguments, allowPrivateAccess);
        }

        private MethodInfo[] GetDefaultSetMethods(Type type, int numberOfArguments, bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));
            if (numberOfArguments < 0)
                throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

            return GetSetMethods(type, null, DefaultMemberBehaviourOptions.MustBeDefault, MemberNameMatchBehaviourOptions.Precise, numberOfArguments, allowPrivateAccess);
        }

        private IEnumerable<MethodInfo> GetNamedGetMethods(Type type, string name, int numberOfArguments, bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Null/blank name specified");
            if (numberOfArguments < 0)
                throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

            // There the nameRewriter WILL be considered in case it's trying to access classes we've translated. However, there's also a chance that
            // we could be accessing a non-IDispatch CLR type from somewhere, so GetNamedGetMethods will try to match using the nameRewriter first and
            // then fallback to a perfect match non-rewritten name and finally to a case-insensitive match to a non-rewritten name.
            MethodInfo[] mis1 = GetGetMethods(type, name, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.UseNameRewriter, numberOfArguments, allowPrivateAccess).ToArray();
            //.Concat(
            MethodInfo[] mis2 = GetGetMethods(type, name, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.Precise, numberOfArguments, allowPrivateAccess).ToArray();
            //)
            //.Concat(
            MethodInfo[] mis3 = GetGetMethods(type, name, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.CaseInsensitive, numberOfArguments, allowPrivateAccess).ToArray();
            //);
            return mis1.Concat(mis2).Concat(mis3);
        }

        private IEnumerable<MethodInfo> GetNamedSetMethods(Type type, string name, int numberOfArguments, bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Null/blank name specified");
            if (numberOfArguments < 0)
                throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

            // There the nameRewriter WILL be considered in case it's trying to access classes we've translated. However, there's also a chance that
            // we could be accessing a non-IDispatch CLR type from somewhere, so GetNamedGetMethods will try to match using the nameRewriter first and
            // then fallback to a perfect match non-rewritten name and finally to a case-insensitive match to a non-rewritten name.
            return GetSetMethods(type, name, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.UseNameRewriter, numberOfArguments, allowPrivateAccess)
                .Concat(
                    GetSetMethods(type, name, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.Precise, numberOfArguments, allowPrivateAccess)
                )
                .Concat(
                    GetSetMethods(type, name, DefaultMemberBehaviourOptions.DoesNotMatter, MemberNameMatchBehaviourOptions.CaseInsensitive, numberOfArguments, allowPrivateAccess)
                );
        }

        private MethodInfo[] GetGetMethods(
            Type type,
            string? optionalName,
            DefaultMemberBehaviourOptions defaultMemberBehaviour,
            MemberNameMatchBehaviourOptions memberNameMatchBehaviour,
            int numberOfArguments, // lubo better argumentNames
            bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));
            if (!Enum.IsDefined(typeof(DefaultMemberBehaviourOptions), defaultMemberBehaviour))
                throw new ArgumentOutOfRangeException(nameof(defaultMemberBehaviour));
            if (!Enum.IsDefined(typeof(MemberNameMatchBehaviourOptions), memberNameMatchBehaviour))
                throw new ArgumentOutOfRangeException(nameof(memberNameMatchBehaviour));
            if (numberOfArguments < 0)
                throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

            // There is some crazy behaviour around default member accesses when VBScript and COM are combined, which need to be reflected here. For
            // example, if C# class is wrapped up as a COM object and consumed by VBScript and that class is decorated with ComVisible(true) and an
            // unnamed parameter-less member access is made against that object - eg.
            //
            //   Set o = CreateObject("My.ComComponent")
            //   If (o = "Test") Then
            //    ' Something
            //   End If
            //
            // then various options are considered. If there is a method or property with DispId(0) then that is an obvious place to start, but an
            // error will be raised if has arguments, since zero arguments are being passed in. Also, if multiple members are marked with DispId(0)
            // then it doesn't know which to choose and they are all ignored. In this case, or the case of no DispId(0) members, there are further
            // alternatives considered: If there is a method or property called "Value" with zero arguments then this will queried. If this is not
            // available then the parameter-less "ToString" method will be called - but only if the type or one of its explicit base types declares
            // ComVisible(true). All classes implicitly inherit the base type Object, which declares ComVisible(true), but if that is the only type
            // in the inheritance tree that does then the "ToString" fallback is not considered. The "Value" property / method fallback is acceptable
            // if it is on a type with ComVisible(false) so long as elsewhere in the inheritance tree there is a type other than Object which specifies
            // ComVisible(true). This magic is actually something that happens when the class is exposed as COM and introduced by the C# compiler, it
            // will set the ToString method to have DispId zero if nothing else does and if DispId(0) attributes are found for multiple methods (any-
            // where in a type's inheritance tree) then it will also force the ToString method to have DispId zero (this is talked about in the book
            // ".NET and COM: The Complete Interoperability Guide", though I'm yet to find a definitive reference for the default "Value" member
            // assignment). Depending upon how the component is exposed when consumed through .net, none of this may be required - if we get true
            // back when we call IDispatchAccess.ImplementsIDispatch(target) then IDispatch will be used to query the object and this code path
            // will not be visited. This reflection-based approach is much more complex, but it allows us to cache a lambda for this particular
            // member access on this target type, which means that we'll get some performance benefits if it's called many times. I fully suspect
            // that, at this time, there are various scenarios which are not being handled correctly - I'm trying to cover the obvious cases that
            // VBScript code would have to deal with and need to read ".NET and COM: The Complete Interoperability Guide" more thoroughly and try
            // to apply all of that knowledge when I absorb it!
            //
            // One final thing to consider: these special cases should not apply to classes that were translated from VBScript source since these edge
            // cases are something applied by the C# compiler and so would not have been applied to the original VBScript classes (if a VBScript class
            // has no default method or property and is accessed in a manner as illustrated above, where the object reference needs to be processed as
            // a value reference, then a Type Mismatch error would be raised - a parameter-less "Value" property would be no help if it wasn't explicitly
            // declared to be default). Translated classes will have the "SourceClassName" attribute specifiede on them, which is what the following code
            // uses to differentiate between translated classes and everything else.

            // Try to locate methods and/or properties that meet the criteria; have the correct number of arguments and match the name or are default, if
            // default member access is desired (dealing with the differing logic for translated-from-VBScript types and non-translated-from-VBScript).
            Predicate<string> nameMatcher = (optionalName != null) ? GetNameMatcher(optionalName, memberNameMatchBehaviour) : (name => true);
            bool typeWasTranslatedFromVBScript = TypeIsTranslatedFromVBScript(type);
            // An interface is what a COM client binds to (it is the dispatch interface), so its DispId(0) member is its default member (see issue #49)
            bool typeIsComVisible = type.IsInterface || TypeIsComVisible(type);
            bool typeHasAnyDispIdZeroMember = AnyDispIdZeroMemberExists(type);
            bool typeHasAmbiguousDispIdZeroMember = typeHasAnyDispIdZeroMember && DispIdZeroIsAmbiguous(type);
            MethodInfo[] allMethods = GetMethodsThatAreNotRelatedToProperties(type, allowPrivateAccess);
            Predicate<MethodInfo> matchesArgumentCount = m =>
            {
                ParameterInfo[] args = m.GetParameters();
                if (args.Length == numberOfArguments)
                    return true;

                // Add some crude support for params array arguments - only dealing with the case where the target method has a single argument of type
                // params object[] (there is corresponding code the in the GenerateGetInvoker for dealing with methods of this form)
                if ((args.Length == 1) && ParameterIsObjectParamsArray(args[0]))
                    return true;

                // Add even-cruder support for [Optional] parameters - there are probably some very complicated rules to try to work out for cases where
                // fewer arguments are provided than the total number of parameters but where there are enough values for all of the non-[Optional] parameters
                // and zero, one or more of the [Optional] parameters as well.. all I need for now is for default-member lookups to work where zero arguments
                // are provided and all of the default method parameters are [Optional]. GenerateGetInvoker needs code to deal with this.
                if ((numberOfArguments == 0) && args.All(arg => arg.CustomAttributes.Any(attribute => attribute.AttributeType == typeof(OptionalAttribute))))
                    return true;

                if (numberOfArguments > 0 && numberOfArguments < args.Length && args.Skip(numberOfArguments).All(arg => arg.CustomAttributes.Any(attribute => attribute.AttributeType == typeof(OptionalAttribute))))
                    return true; // lubo

                return false;
            };
            /*
            MethodInfo[] applicableMethods = allMethods
                    .Where(m => nameMatcher(m.Name))
                    .Where(m =>
                        (defaultMemberBehaviour == DefaultMemberBehaviourOptions.DoesNotMatter) ||
                        (m.GetCustomAttributes(typeof(IsDefaultAttribute), true).Length != 0) ||
                        (!typeWasTranslatedFromVBScript && typeIsComVisible && !typeHasAmbiguousDispIdZeroMember && (MemberHasDispIdZero(m) || IsDefaultMember(m)))
                    )
                    .Where(m => matchesArgumentCount(m))
                    .ToArray();*/
            MethodInfo[] applicableMethods = allMethods.Where(m =>
                    {
                        if (nameMatcher(m.Name))
                        {
                            if ((defaultMemberBehaviour == DefaultMemberBehaviourOptions.DoesNotMatter) ||
                                (m.GetCustomAttributes(typeof(IsDefaultAttribute), true).Length != 0) ||
                                (!typeWasTranslatedFromVBScript && typeIsComVisible && !typeHasAmbiguousDispIdZeroMember && (MemberHasDispIdZero(m) || IsDefaultMember(m))))
                            {
                                if (matchesArgumentCount(m))
                                {
                                    return true;
                                }
                                else
                                {
                                    // skipped due to it's parameter count
                                }
                            }
                            else
                            {
                                // skipped due to it's behavior
                            }
                        }
                        else
                        {
                            // skipped due to its name
                        }
                        return false;
                    }).ToArray();
            PropertyInfo[] readableProperties = type.GetProperties().Where(p => p.CanRead).ToArray();
            MethodInfo[] applicableProperties = readableProperties
                .Where(p => nameMatcher(p.Name))
                .Where(p =>
                    (defaultMemberBehaviour == DefaultMemberBehaviourOptions.DoesNotMatter) ||
                    (p.GetCustomAttributes(typeof(IsDefaultAttribute), true).Length != 0) ||
                    (!typeWasTranslatedFromVBScript && typeIsComVisible && !typeHasAmbiguousDispIdZeroMember && (MemberHasDispIdZero(p) || IsDefaultMember(p)))
                )
                .Select(p => p.GetGetMethod())
                .Where(m => matchesArgumentCount(m))
                .ToArray();

            // If no matches were found and we're looking for a parameter-less default member access and the target type was not translated from VBScript
            // source, then apply the other fallbacks that the C# compiler would have added to the IDispatch interface
            MethodInfo[] allOptions = applicableMethods.Concat(applicableProperties).ToArray();
            if ((allOptions.Length == 0) && !typeWasTranslatedFromVBScript)
            {
                // A COM client reaches a host object through its (dispatch) interface, so members that the class only implements explicitly are still
                // members of the object - if the class itself has no match, look at the interfaces that it implements (see issue #49)
                allOptions = GetBindableInterfaces(type)
                    .SelectMany(i => GetGetMethods(i, optionalName, defaultMemberBehaviour, memberNameMatchBehaviour, numberOfArguments, allowPrivateAccess: false))
                    .ToArray();
            }
            if (allOptions.Length == 0 && (defaultMemberBehaviour == DefaultMemberBehaviourOptions.MustBeDefault) && (numberOfArguments == 0) && !typeWasTranslatedFromVBScript && typeIsComVisible && !type.IsInterface)
            {
                allOptions = allMethods.Where(m => m.GetParameters().Length == 0 && m.Name.Equals("Value", StringComparison.OrdinalIgnoreCase))
                    .Concat(readableProperties.Where(p => p.GetIndexParameters().Length == 0 && p.Name.Equals("Value", StringComparison.OrdinalIgnoreCase)).Select(p => p.GetGetMethod()))
                    .ToArray();
                if (allOptions.Length == 0)
                    allOptions = new[] { type.GetMethod("ToString", Type.EmptyTypes) };
            }

            // In the cases where multiple options are identified, sort by the most specific (members declared on the current type those declared further
            // down in the inheritance tree)
            if ((allOptions.Length > 1) && allOptions.All(m => (m.DeclaringType != null) && m.DeclaringType.IsAssignableFrom(type) && !m.DeclaringType.IsInterface))
                return allOptions.OrderByDescending(m => GetMemberInheritanceDepth(m, type)).ToArray();
            return allOptions;
        }

        /// <summary>
        /// The interfaces of a host (non-translated) CLR type whose members are bound like a COM dispatch interface (see issue #49) - System interfaces
        /// (IEnumerable, IDisposable, IReflect, ..) are excluded since they are not a host object's scripting interface
        /// </summary>
        private static Type[] GetBindableInterfaces(Type type)
        {
            if (type.IsInterface)
                return Type.EmptyTypes;
            return type.GetInterfaces()
                .Where(i => !(i.Namespace ?? "").StartsWith("System", StringComparison.Ordinal) && !(i.Namespace ?? "").StartsWith("Microsoft", StringComparison.Ordinal))
                .ToArray();
        }

        private static Expression GetOptionalParameterValue(ParameterInfo parameter)
        {
            Type parameterType = parameter.ParameterType.IsByRef ? parameter.ParameterType.GetElementType()! : parameter.ParameterType;
            if (parameter.HasDefaultValue && (parameter.DefaultValue != null) && (parameter.DefaultValue != DBNull.Value))
            {
                object defaultValue = parameterType.IsInstanceOfType(parameter.DefaultValue)
                    ? parameter.DefaultValue
                    : Convert.ChangeType(parameter.DefaultValue, Nullable.GetUnderlyingType(parameterType) ?? parameterType, CultureInfo.InvariantCulture);
                return Expression.Constant(defaultValue, parameterType);
            }
            if (parameterType == typeof(object))
                return Expression.Constant(Missing.Value, typeof(object));
            return Expression.Default(parameterType);
        }

        private static bool ParameterIsObjectParamsArray(ParameterInfo parameter)
        {
            if (parameter == null)
                throw new ArgumentNullException(nameof(parameter));

            return (parameter.ParameterType == typeof(object[])) && (parameter.GetCustomAttributes(typeof(ParamArrayAttribute), false).Length > 0);
        }

        private MethodInfo[] GetSetMethods(
            Type type,
            string? optionalName,
            DefaultMemberBehaviourOptions defaultMemberBehaviour,
            MemberNameMatchBehaviourOptions memberNameMatchBehaviour,
            int numberOfArguments,
            bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));
            if (!Enum.IsDefined(typeof(DefaultMemberBehaviourOptions), defaultMemberBehaviour))
                throw new ArgumentOutOfRangeException(nameof(defaultMemberBehaviour));
            if (!Enum.IsDefined(typeof(MemberNameMatchBehaviourOptions), memberNameMatchBehaviour))
                throw new ArgumentOutOfRangeException(nameof(memberNameMatchBehaviour));
            if (numberOfArguments < 0)
                throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

            Predicate<string> nameMatcher = (optionalName != null) ? GetNameMatcher(optionalName, memberNameMatchBehaviour) : (name => true);
            return
                GetMethodsThatAreNotRelatedToProperties(type, allowPrivateAccess)
                    .Where(m => nameMatcher(m.Name))
                    .Where(m => m.GetParameters().Length == (numberOfArguments + 1)) // Method takes property arguments plus one for the value
                    .Where(m =>
                        (defaultMemberBehaviour == DefaultMemberBehaviourOptions.DoesNotMatter) ||
                        IsDefaultMember(m) ||
                        (m.GetCustomAttributes(true).Cast<Attribute>().Any(a => a is IsDefaultAttribute))
                    )
                .Concat(
                    type.GetProperties()
                        .Where(p => p.CanWrite)
                        .Where(p => nameMatcher(p.Name))
                        .Where(p => p.GetIndexParameters().Length == numberOfArguments)
                        .Where(p =>
                            (defaultMemberBehaviour == DefaultMemberBehaviourOptions.DoesNotMatter) ||
                            IsDefaultMember(p) ||
                            (p.GetCustomAttributes(true).Cast<Attribute>().Any(a => a is IsDefaultAttribute))
                        )
                        .Select(p => p.GetSetMethod())
                )
                .ToArray()
                is MethodInfo[] classOptions && ((classOptions.Length != 0) || TypeIsTranslatedFromVBScript(type))
                    ? classOptions
                    // As for getters: members that a host class only implements explicitly are reached through its interfaces (see issue #49)
                    : GetBindableInterfaces(type)
                        .SelectMany(i => GetSetMethods(i, optionalName, defaultMemberBehaviour, memberNameMatchBehaviour, numberOfArguments, allowPrivateAccess: false))
                        .ToArray();
        }

        private static MethodInfo[] GetMethodsThatAreNotRelatedToProperties(Type type, bool allowPrivateAccess)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            BindingFlags bindingFlags = BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static; // This gets all public methods, whether they're declared in the specified type or anywhere in its inheritance tree
            if (allowPrivateAccess)
            {
                bindingFlags = bindingFlags | BindingFlags.NonPublic;
            }
            MethodInfo[] mis = type.GetMethods(bindingFlags)
                .Where(x => x.DeclaringType != typeof(object)) // ToString, GetType, HashCode
                .Except(type.GetProperties().Where(p => p.CanRead).Select(p => p.GetGetMethod()))
                .Except(type.GetProperties().Where(p => p.CanWrite).Select(p => p.GetSetMethod()))
                .ToArray();
            return mis;
        }

        private static int GetMemberInheritanceDepth(MemberInfo memberInfo, Type type)
        {
            if (memberInfo == null)
                throw new ArgumentNullException(nameof(memberInfo));
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            if (memberInfo.DeclaringType == type)
                return 0;
            if (type.BaseType == null)
                throw new ArgumentException("memberInfo is not declared on type or anywhere in its inheritance tree");
            return GetMemberInheritanceDepth(memberInfo, type.BaseType) + 1;
        }

        private Predicate<string> GetNameMatcher(string name, MemberNameMatchBehaviourOptions memberNameMatchBehaviour)
        {
            if (name == null)
                throw new ArgumentNullException(nameof(name));
            if (!Enum.IsDefined(typeof(MemberNameMatchBehaviourOptions), memberNameMatchBehaviour))
                throw new ArgumentOutOfRangeException(nameof(memberNameMatchBehaviour));

            if (memberNameMatchBehaviour == MemberNameMatchBehaviourOptions.CaseInsensitive)
                return n => n.Equals(name, StringComparison.OrdinalIgnoreCase);
            if (memberNameMatchBehaviour == MemberNameMatchBehaviourOptions.Precise)
                return n => n.Equals(name, StringComparison.OrdinalIgnoreCase);
            if (memberNameMatchBehaviour == MemberNameMatchBehaviourOptions.UseNameRewriter)
            {
                string? rewritterName = _nameRewriter(name, 0);
                return n => n == rewritterName;
            }
            throw new ArgumentOutOfRangeException(nameof(memberNameMatchBehaviour));
        }

        private enum DefaultMemberBehaviourOptions
        {
            DoesNotMatter,
            MustBeDefault
        }

        private enum MemberNameMatchBehaviourOptions
        {
            CaseInsensitive,
            Precise,
            UseNameRewriter
        }

        private static bool TypeIsTranslatedFromVBScript(Type type)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            return type.GetCustomAttributes(typeof(SourceClassNameAttribute), true).Length != 0;
        }

        private static bool TypeIsComVisible(Type type)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            // For a type to be considered ComVisible, there must be a ComVisible(true) attribute on it or one of its explicitly derived types, having it
            // only on object (which everything implicitly derives from) is not sufficient since then everything would be ComVisible (since object has
            // the ComVisible(true) attribute set)
            if (type == typeof(object))
                return false;

            // We need to consider the ComVisible attributes on every class in the hierarchy (other than object - see above), so we specify inherit: false
            // here and walk up the tree until we find a ComVisible(true) - any ComVisible(false) settings encountered can be ignored so long as one of
            // the classes in the hierarchy has ComVisible(true).
            if (type.GetCustomAttributes(typeof(ComVisibleAttribute), inherit: false).Cast<ComVisibleAttribute>().Any(a => a.Value))
                return true;

            if (type.BaseType == null)
                return false;

            return TypeIsComVisible(type.BaseType);
        }

        private static bool MemberHasDispIdZero(MemberInfo memberInfo)
        {
            if (memberInfo == null)
                throw new ArgumentNullException(nameof(memberInfo));

            return memberInfo.GetCustomAttributes(typeof(DispIdAttribute), inherit: true)
                .Cast<DispIdAttribute>()
                .Any(attribute => attribute.Value == 0);
        }

        private static bool IsDefaultMember(MemberInfo memberInfo)
        {
            if (memberInfo == null)
                throw new ArgumentNullException(nameof(memberInfo));

            DefaultMemberAttribute? defaultMemberAttributeForContainingType = memberInfo.DeclaringType.GetCustomAttribute<DefaultMemberAttribute>(inherit: true);
            return (defaultMemberAttributeForContainingType != null) && (defaultMemberAttributeForContainingType.MemberName == memberInfo.Name);
        }

        private static bool AnyDispIdZeroMemberExists(Type type)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            return type.GetMembers().Any(m => MemberHasDispIdZero(m));
        }

        private static bool DispIdZeroIsAmbiguous(Type type)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            // 2016-03-03 DWR: Used to just check whether there were multiple members with DispId zero, however this would result in a false positive for a property such as:
            //
            //   [DispId(0)]
            //   public string this[int key]
            //   {
            //     [DispId(0)] get { return _data[key]; }
            //   }
            //
            // While the double [DispId(0)] may not strictly be necessary, if those two occurrences are the only places where [DispId(0)] is present then it's not really
            // an ambiguous match (both the property member and the property getter method member will be identified as having [DispId(0)], but they both refere to the
            // same thing).

            PropertyInfo[] allProperties = type.GetProperties();
            PropertyInfo[] dispIdZeroProperties = allProperties.Where(m => MemberHasDispIdZero(m)).ToArray();

            MethodInfo[] methodsRelatingToDispIdZeroProperties = dispIdZeroProperties
                .SelectMany(p =>
                {
                    List<MethodInfo> relatedMethods = new List<MethodInfo>();
                    if (p.CanRead)
                        relatedMethods.Add(p.GetGetMethod());
                    if (p.CanWrite)
                        relatedMethods.Add(p.GetSetMethod());
                    return relatedMethods;
                }).ToArray();

            MethodInfo[] allMethods = type.GetMethods();
            MethodInfo[] dispIdZeroMethodsThatAreNotRelatedToDispIdZeroProperties = allMethods
                .Where(m => MemberHasDispIdZero(m))
                .Except(methodsRelatingToDispIdZeroProperties)
                .ToArray();

            MemberInfo[] otherDispIdZeroMembers = type.GetMembers()
                .Where(m => MemberHasDispIdZero(m))
                .Except(allProperties)
                .Except(allMethods)
                .ToArray();

            MemberInfo[] rslt = otherDispIdZeroMembers
                .Cast<MemberInfo>()
                .Concat(dispIdZeroProperties)
                .Concat(dispIdZeroMethodsThatAreNotRelatedToDispIdZeroProperties)
                .ToArray();
            return rslt.Length > 1;
        }

        [DebuggerDisplay("{DebugText}")]
        private sealed class InvokerCacheKey
        {
            private readonly int _hashCode;
            public InvokerCacheKey(Type targetType, string? optionalName, int numberOfArguments, bool allowPrivateAccess, bool onlyConsiderMethods)
            {
                if (numberOfArguments < 0)
                    throw new ArgumentOutOfRangeException(nameof(numberOfArguments), "must be zero or greater");

                TargetType = targetType ?? throw new ArgumentNullException(nameof(targetType));
                OptionalName = optionalName;
                NumberOfArguments = numberOfArguments;
                AllowPrivateAccess = allowPrivateAccess;
                OnlyConsiderMethods = onlyConsiderMethods;

                // Courtesy of http://stackoverflow.com/a/263416/3813189
                unchecked // Overflow is fine, just wrap
                {
                    _hashCode = (int)2166136261;
                    _hashCode = (_hashCode * 16777619) ^ TargetType.GetHashCode();
                    _hashCode = (_hashCode * 16777619) ^ ((OptionalName == null) ? 0 : OptionalName.GetHashCode(StringComparison.Ordinal));
                    _hashCode = (_hashCode * 16777619) ^ NumberOfArguments;
                    _hashCode = (_hashCode * 16777619) ^ AllowPrivateAccess.GetHashCode();
                    _hashCode = (_hashCode * 16777619) ^ OnlyConsiderMethods.GetHashCode();
                }

                DebugText = $"{targetType.FullName}/{optionalName}/{numberOfArguments}/{allowPrivateAccess}/{onlyConsiderMethods}";
            }
            internal readonly string DebugText;

            /// <summary>
            /// This will never be null
            /// </summary>
            public object TargetType { get; }

            /// <summary>
            /// This is optional and may be null
            /// </summary>
            public string? OptionalName { get; }

            /// <summary>
            /// This will always be zero or greater
            /// </summary>
            public int NumberOfArguments { get; }

            public bool AllowPrivateAccess { get; }

            /// <summary>
            /// Some member accesses will only consider methods - eg. "a.Name()" requires that "Name" be a method rather than a property on external references. Note
            /// that VBScript internally treats properties as method, so if "a" is a VBScript class with a public, readable, argument-less property "Name" then "a.Name()"
            /// will retrieve its value, as "a.Name" will. But if "a" is an IDispatch reference then it will only be queried for methods, so if it has a "Name" property
            /// then the call will fail if the interface does not also expose that property as a method.
            /// </summary>
            public bool OnlyConsiderMethods { get; }

            public override int GetHashCode()
            {
                return _hashCode;
            }

            public override bool Equals(object obj)
            {
                InvokerCacheKey? cacheKey = obj as InvokerCacheKey;
                if (cacheKey == null)
                    return false;
                return (
                    (TargetType == cacheKey.TargetType) &&
                    (OptionalName == cacheKey.OptionalName) &&
                    (NumberOfArguments == cacheKey.NumberOfArguments) &&
                    (AllowPrivateAccess == cacheKey.AllowPrivateAccess) &&
                    (OnlyConsiderMethods == cacheKey.OnlyConsiderMethods)
                );
            }
        }

        private sealed class ManagedEnumeratorWrapper : IEnumerable
        {
            private readonly IEnumerator _enumerator;
            public ManagedEnumeratorWrapper(IEnumerator enumerator)
            {
                _enumerator = enumerator ?? throw new ArgumentNullException(nameof(enumerator));
            }

            public IEnumerator GetEnumerator()
            {
                return _enumerator;
            }
        }

        private sealed class IDispatchEnumeratorWrapper : IEnumerator
        {
            private readonly IEnumVariant _enumerator;
            private object? _current;
            public IDispatchEnumeratorWrapper(IEnumVariant enumerator)
            {
                _enumerator = enumerator ?? throw new ArgumentNullException(nameof(enumerator));
                _current = null;
            }

            public object? Current { get { return _current; } }

            public bool MoveNext()
            {
                uint fetched;
                _enumerator.Next(1, out _current, out fetched);
                return fetched != 0;
            }

            public void Reset()
            {
                _enumerator.Reset();
            }
        }

        private sealed class DuckTypingEnumeratorWrapper : IEnumerator
        {
            private readonly object _enumerator;
            private readonly Func<object, bool> _moveNext;
            private readonly Func<object, object> _getCurrent;
            private readonly Action<object> _reset;
            public DuckTypingEnumeratorWrapper(object enumerator, Func<object, bool> moveNext, Func<object, object> getCurrent, Action<object> reset)
            {
                _enumerator = enumerator ?? throw new ArgumentNullException(nameof(enumerator));
                _moveNext = moveNext ?? throw new ArgumentNullException(nameof(moveNext));
                _getCurrent = getCurrent ?? throw new ArgumentNullException(nameof(getCurrent));
                _reset = reset ?? throw new ArgumentNullException(nameof(reset));
            }
            public object Current { get { return _getCurrent(_enumerator); } }
            public bool MoveNext() { return _moveNext(_enumerator); }
            public void Reset() { _reset(_enumerator); }
        }


        [ComImport(), Guid("00020404-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IEnumVariant
        {
            // From https://github.com/mosa/Mono-Class-Libraries/blob/master/mcs/class/CustomMarshalers/System.Runtime.InteropServices.CustomMarshalers/EnumeratorToEnumVariantMarshaler.cs
            [MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            void Next(int celt, out object rgvar, out uint pceltFetched);
            [MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            void Skip(uint celt);
            [MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            void Reset();
            [return: MarshalAs(UnmanagedType.Interface)]
            [MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            IEnumVariant Clone();
        }
    }
}
