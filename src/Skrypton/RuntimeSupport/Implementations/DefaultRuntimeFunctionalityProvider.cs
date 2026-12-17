using Microsoft.CodeAnalysis.CSharp.Syntax;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using System;
using System.Collections;
using System.Collections.Frozen;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Skrypton.RuntimeSupport.Implementations
{
    /// <summary>
    /// Instances of this class should be used only by a single request and so is not written to be thread safe. This is partly because the SETERROR and
    /// CLEARANYERROR methods have no explicit way to be associated with a specific request (which is not a problem if each instance is associated with
    /// one specific request) but also so that it can be explicitly disposed after each request completes to ensure that any unmanaged resources are
    /// cleaned up. VBScript's deterministic garbage collector can tidy up more aggressively, relying upon reference counting, the best that we can do
    /// with the C# code is for this to implement IDiposable and to ensure that everything is tidy when the request completes and Dispose is called.
    /// </summary>
    public sealed partial class DefaultRuntimeFunctionalityProvider : IProvideVBScriptCompatFunctionalityToIndividualRequests
    {
        /// <summary>
        /// VBScript has a string length limited by its data storage mechanism; each character is represented by two bytes and the index into that
        /// array of data must be an signed int, since it is capped at half of int.MaxValue.. minus one. I'm not sure if the minus one is to do with
        /// a requirement for there to be a null terminator at the end or some VBScript one-based-index weirdness.. or something else.
        /// </summary>
        private const int MAX_VBSCRIPT_STRING_LENGTH = (int.MaxValue / 2) - 1;

        private readonly IRuntimeHost _runtimeHost;
        private readonly IRuntimeLogger _runtimeLogger;
        private IAccessValuesUsingVBScriptRules _valueRetriever; // SetLocale: one for the culture of the run
        private CultureInfo _culture; // SetLocale changes it for the run
        private readonly List<IDisposable> _disposableReferencesToClearAfterTheRequest;
        private readonly Queue<int> _availableErrorTokens;
        private readonly Dictionary<int, ErrorTokenState> _activeErrorTokens;
        private readonly DefaultArithmeticFunctionalityProvider _arithmeticHandler;
        private int _randomSeed;
        private Exception? _trappedErrorIfAny;

        public DefaultRuntimeFunctionalityProvider(IRuntimeHost hostServices, IRuntimeLogger runtimeLogger, IAccessValuesUsingVBScriptRules valueRetriever, CultureInfo culture)
        {
            _runtimeHost = hostServices ?? throw new ArgumentNullException(nameof(hostServices));
            _runtimeLogger = runtimeLogger ?? throw new ArgumentNullException(nameof(runtimeLogger));
            _valueRetriever = valueRetriever ?? throw new ArgumentNullException(nameof(valueRetriever));
            _culture = culture ?? throw new ArgumentNullException(nameof(culture));
            _disposableReferencesToClearAfterTheRequest = new List<IDisposable>();
            _availableErrorTokens = new Queue<int>();
            _activeErrorTokens = new Dictionary<int, ErrorTokenState>();
            _arithmeticHandler = new DefaultArithmeticFunctionalityProvider(valueRetriever);
            DateLiteralParser = DateParser.ForCulture(culture);
            _randomSeed = 0; // Doesn't really matter what this is initially, just that it's always the same
            _trappedErrorIfAny = null;
        }

        void IProvideVBScriptCompatFunctionalityToIndividualRequests.ValidateDateTimeLiteralAgainstCurrentCulture(params Tuple<string, int>[] literalsToValidate)
        {
            foreach (var dateLiteralValueAndLineNumbers in literalsToValidate)
            {
                try { DateLiteralParser.Parse(dateLiteralValueAndLineNumbers.Item1, _culture); }
                catch
                {
                    throw new SyntaxError($@"Invalid date literal '{dateLiteralValueAndLineNumbers.Item1}' on line:{dateLiteralValueAndLineNumbers.Item2}");
                }
            }
        }

        private readonly Dictionary<string, Func<string?, object>> _objectCreateFactories = new Dictionary<string, Func<string?, object>>(StringComparer.OrdinalIgnoreCase);

        public void RegisterObjectCreateFactory(string progId, Func<string?, object> factory)
        {
            if (string.IsNullOrEmpty(progId))
                throw new ArgumentException("Value can not be null or empty", nameof(progId));
            _objectCreateFactories[progId] = factory ?? throw new ArgumentNullException(nameof(factory));
        }

        /// <summary>
        /// Explicitly register Skrypton's built-in, managed Scripting.Dictionary (scrrun semantics, no COM needed) as the factory for
        /// CreateObject("Scripting.Dictionary"), see issue #50. This is not required - the built-in dictionary is already used when nothing else
        /// provides "Scripting.Dictionary" - but it takes precedence over a host IHostObjectFactoryHostService registration. A registration made
        /// after this one (RegisterObjectCreateFactory) replaces it.
        /// </summary>
        /// <summary>
        /// The built-in, managed replacements for COM objects (in RuntimeSupport\Components), used by CreateObject when no factory is registered
        /// for the ProgID - null if there is no built-in object for it
        /// </summary>
        private object? TryCreateBuiltInObject(string classProgId)
        {
            if (classProgId.Equals(Components.ScriptonScriptingDictionary.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonScriptingDictionary();
            if (classProgId.Equals("VBScript.RegExp", StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonVBScriptRegExp();
            if (Components.ScriptonMsxml2DOMDocument.ProgIds.Contains(classProgId))
                return new Components.ScriptonMsxml2DOMDocument(_runtimeHost);
            if (Components.ScriptonMsxml2DOMDocument60.ProgIds.Contains(classProgId))
                return new Components.ScriptonMsxml2DOMDocument60(_runtimeHost);
            if (Components.ScriptonXmlSchemaCache.ProgIds.Contains(classProgId))
                return Components.ScriptonXmlSchemaCache.Create(classProgId.EndsWith(".6.0", StringComparison.Ordinal));
            if (Components.ScriptonServerXMLHTTP60.ProgIds.Contains(classProgId))
                return new Components.ScriptonServerXMLHTTP60(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonWinHttpRequest.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonWinHttpRequest(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonCdoMessage.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonCdoMessage(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonCdoConfiguration.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonCdoConfiguration();
            if (classProgId.Equals(Components.ScriptonMapiSession.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonMapiSession(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonWScriptShell.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonWScriptShell(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonFileSystemObject.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonFileSystemObject(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonSWbemLocator.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonSWbemLocator(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonSWbemSink.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonSWbemSink();
            if (classProgId.Equals(Components.ScriptonSWbemNamedValueSet.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonSWbemNamedValueSet();
            if (classProgId.Equals(Components.ScriptonSWbemObjectPath.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonSWbemObjectPath();
            if (classProgId.Equals(Components.ScriptonSWbemDateTime.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonSWbemDateTime();
            if (classProgId.Equals(Components.ScriptonShellApplication.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonShellApplication(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonADODBConnection.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonADODBConnection(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonADODBRecordset.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonADODBRecordset(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonADODBCommand.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonADODBCommand(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonADODBStream.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonADODBStream(_runtimeHost);
            if (classProgId.Equals("Scriptlet.TypeLib", StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonScriptletTypeLib(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonInternetExplorerApplication.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonInternetExplorerApplication(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonHtmlFile.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonHtmlFile(_runtimeHost);
            if (classProgId.Equals(Components.ScriptonWordApplication.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonWordApplication(_runtimeHost, value => CSTR(value!)); // values become text as with VBScript's CStr
            if (classProgId.Equals(Components.ScriptonExcelApplication.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonExcelApplication(_runtimeHost, value => CSTR(value!));
            if (classProgId.Equals(Components.ScriptonOutlookApplication.ProgId, StringComparison.OrdinalIgnoreCase))
                return new Components.ScriptonOutlookApplication(_runtimeHost);
            return null;
        }

        public void RegisterScriptingDictionaryCpuAny()
        {
            RegisterObjectCreateFactory(Components.ScriptonScriptingDictionary.ProgId, _ => new Components.ScriptonScriptingDictionary());
        }

        private enum ErrorTokenState
        {
            OnErrorResumeNext,
            OnErrorGoto0
        }

        ~DefaultRuntimeFunctionalityProvider()
        {
            Dispose(false);
        }

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        private void Dispose(bool disposing)
        {
            if (disposing)
            {
                foreach (IDisposable disposableResource in _disposableReferencesToClearAfterTheRequest)
                {
#pragma warning disable CA1031 // Do not catch general exception types
                    try { disposableResource.Dispose(); }
                    catch { }
#pragma warning restore CA1031 // Do not catch general exception types
                }
            }
        }

        // Arithmetic operators
        public object ADD(object l, object r) { return _arithmeticHandler.ADD(l, r); }

        public object OPN(string op, object l, object r, string? leftName, string? rightName, string? leftConversion, string? rightConversion)
        {
            try
            {
                object left = Converted(l, leftConversion);
                object right = Converted(r, rightConversion);
                return op switch
                {
                    "POW" => POW(left, right),
                    "DIV" => DIV(left, right),
                    "MULT" => MULT(left, right),
                    "INTDIV" => INTDIV(left, right),
                    "MOD" => MOD(left, right),
                    "ADD" => ADD(left, right),
                    "SUBT" => SUBT(left, right),
                    "AND" => AND(left, right),
                    "OR" => OR(left, right),
                    "XOR" => XOR(left, right),
                    "EQV" => EQV(left, right),
                    "IMP" => IMP(left, right),
                    "EQ" => EQ(left, right),
                    "NOTEQ" => NOTEQ(left, right),
                    "LT" => LT(left, right),
                    "GT" => GT(left, right),
                    "LTE" => LTE(left, right),
                    "GTE" => GTE(left, right),
                    _ => throw new ArgumentOutOfRangeException(nameof(op), op)
                };
            }
            catch (SpecificVBScriptException e) when (NameTheOperand(e, l, leftName) || NameTheOperand(e, r, rightName))
            {
                throw; // never: NameTheOperand only names the operand of the error (false)
            }
        }

        public object OPN1(string op, object o, string name)
        {
            try
            {
                return op switch
                {
                    "NOT" => NOT(o),
                    "SUBT" => SUBT(o),
                    _ => throw new ArgumentOutOfRangeException(nameof(op), op)
                };
            }
            catch (SpecificVBScriptException e) when (NameTheOperand(e, o, name))
            {
                throw; // never: NameTheOperand only names the operand of the error (false)
            }
        }

        private object Converted(object value, string? conversion) => conversion switch
        {
            null => value,
            "NUM" => _valueRetriever.NullableNUM(value),
            "DATE" => _valueRetriever.NullableDATE(value),
            "STR" => _valueRetriever.NullableSTR(value),
            _ => throw new ArgumentOutOfRangeException(nameof(conversion), conversion)
        };

        /// <summary>
        /// A Type mismatch that names the value of the operand (its value text) names the variable instead, as VBScript in a procedure (issue #422
        /// D5-B) - always false (an exception filter: the exception goes on as it is)
        /// </summary>
        private static bool NameTheOperand(SpecificVBScriptException error, object operand, string? name)
        {
            if ((name != null) && (error is TypeMismatchException) && (error.HostTarget != null) && (error.HostTarget == VBScriptEsqueValueRetriever.ValueTextOf(operand)))
                error.HostTarget = name;
            return false;
        }
        public object SUBT(object o) { return _arithmeticHandler.SUBT(o); }
        public object SUBT(object l, object r) { return _arithmeticHandler.SUBT(l, r); }
        public object MULT(object l, object r) { return _arithmeticHandler.MULT(l, r); }
        public object DIV(object l, object r) { return _arithmeticHandler.DIV(l, r); }
        public object INTDIV(object l, object r) { return _arithmeticHandler.INTDIV(l, r); }
        public object POW(object l, object r) { return _arithmeticHandler.POW(l, r); }
        public object MOD(object l, object r) { return _arithmeticHandler.MOD(l, r); }

        // String concatenation
        public object CONCAT(object? l, object? r)
        {
            // Try to get both values as value types - if either is Nothing or an object without a default parameterless member, then it's an ObjectVariableNotSetException
            // or ObjectDoesNotSupportPropertyOrMemberException, resp. If one is an object WITH a default parameterless member, but the value of that member is not a value
            // type, then it's a TypeMismatchException. (If the values are value types to begin with, or are objects with default parameterless member that has a value
            // type, then there's nothing to worry about).
            bool parameterLessDefaultMemberWasAvailable;
            if (!TryVAL(l, out parameterLessDefaultMemberWasAvailable, out l))
            {
                if (parameterLessDefaultMemberWasAvailable)
                    throw new TypeMismatchException("left parameterLessDefaultMemberWasAvailable");
                if (IsVBScriptNothing(l))
                    throw new ObjectVariableNotSetException("left is nothing");
                throw new ObjectDoesNotSupportPropertyOrMemberException($"l:{l}");
            }
            if (!TryVAL(r, out parameterLessDefaultMemberWasAvailable, out r))
            {
                if (parameterLessDefaultMemberWasAvailable)
                    throw new TypeMismatchException("right parameterLessDefaultMemberWasAvailable");
                if (IsVBScriptNothing(r))
                    throw new ObjectVariableNotSetException("right is nothing");
                throw new ObjectDoesNotSupportPropertyOrMemberException($"r:{r}");
            }
            if ((l == DBNull.Value) && (r == DBNull.Value))
                return DBNull.Value;
            // a byte array is the string of its bytes (as VBScript), a string with an odd number of bytes is joined with the bytes that follow it (issue #93)
            string lString = (l == DBNull.Value) ? "" : ((l is byte[] lBytes) ? VBScriptByteStrings.GetString(lBytes) : _valueRetriever.STR(l));
            string rString = (r == DBNull.Value) ? "" : ((r is byte[] rBytes) ? VBScriptByteStrings.GetString(rBytes) : _valueRetriever.STR(r));
            if ((lString.Length + rString.Length) > MAX_VBSCRIPT_STRING_LENGTH)
                throw new OutOfStringSpaceException($"l:{lString.Length}, r:{rString.Length}");
            if (VBScriptByteStrings.EndsWithSingleByte(lString))
                return VBScriptByteStrings.Concat(lString, rString);
            return lString + rString;
        }

        /// <summary>
        /// This may never be called with less than two values (otherwise an exception will be thrown)
        /// </summary>
        public object CONCAT(params object[] values)
        {
            if (values == null)
                throw new ArgumentNullException(nameof(values));

            if (values.Length < 2)
                throw new ArgumentException("There must be at least two values specified for the CONCAT operation");

            // Concatenate the first two values (using the standard two-value version of the method) and then concatenate each further values on to
            // this accumulator. This could very likely be done in a more efficient manner by recursively splitting the array of values but this will
            // do for now.
            object combinedValue = CONCAT(values[0], values[1]);
            foreach (object additionalValue in values.Skip(2))
                combinedValue = CONCAT(combinedValue, additionalValue);
            return combinedValue;
        }

        // Logical operators (these return VBScript Null if one or both sides of the comparison are VBScript Null)
        // - Read http://blogs.msdn.com/b/ericlippert/archive/2004/07/15/184431.aspx
        public object NOT(object o)
        {
            Tuple<IEnumerable<int?>, Func<int, object>, Type> bitwiseOperationValues = GetForBitwiseOperations("'Not'", o);
            int? valueToNot = bitwiseOperationValues.Item1.Single();
            if (valueToNot == null)
            {
                // GetForBitwiseOperations returns nullable int values - since VBScript's Empty (ie. C#'s null) will be interpreted as zero then any
                // null values here mean VBScript's null (ie. DBNull.Value), and so that is what must be returned from this function
                return DBNull.Value;
            }
            return bitwiseOperationValues.Item2(~valueToNot.Value); // Note: VBScript's Not operation is bitwise, not logical (so the ~ operator is used)
        }
        /// <summary>
        /// VBScript's And is a bitwise operation and never short-circuits: both operands have already been evaluated by the time that this is called
        /// (see issue #40). If either value is Null then Null is returned, unless the other value is zero (False), in which case the result is zero.
        /// </summary>
        public object AND(object l, object r)
        {
            Tuple<IEnumerable<int?>, Func<int, object>, Type> bitwiseOperationValues = GetForBitwiseOperations("'And'", l, r);
            int? left = bitwiseOperationValues.Item1.First();
            int? right = bitwiseOperationValues.Item1.Skip(1).Single();
            if ((left == null) && (right == null))
                return DBNull.Value;
            if ((left == null) || (right == null))
            {
                // Null And False is False (whatever the Null might be, the result must be zero) but Null And anything-else is Null
                return ((left ?? right) == 0) ? GetForBitwiseOperations("'And'", (left == null) ? r : l).Item2(0) : DBNull.Value;
            }
            return bitwiseOperationValues.Item2(left.Value & right.Value);
        }
        public object OR(object? l, object? r)
        {
            Tuple<IEnumerable<int?>, Func<int, object>, Type> bitwiseOperationValues = GetForBitwiseOperations("'Or'", l, r);
            int? left = bitwiseOperationValues.Item1.First();
            int? right = bitwiseOperationValues.Item1.Skip(1).Single();
            // With Null (issue #228): Null Or x is x (of its type - Null Or True is the Boolean True, Null Or CByte(6) the Byte 6) unless x is zero, then Null
            if ((left == null) && (right == null))
                return DBNull.Value;
            if (left == null)
                return (right == 0) ? DBNull.Value : GetForBitwiseOperations("'Or'", r).Item2(right!.Value);
            if (right == null)
                return (left == 0) ? DBNull.Value : GetForBitwiseOperations("'Or'", l).Item2(left.Value);
            return bitwiseOperationValues.Item2(left.Value | right.Value);
        }
        public object XOR(object l, object r)
        {
            Tuple<IEnumerable<int?>, Func<int, object>, Type> bitwiseOperationValues = GetForBitwiseOperations("'Xor'", l, r);
            int? left = bitwiseOperationValues.Item1.First();
            int? right = bitwiseOperationValues.Item1.Skip(1).Single();
            if ((left == null) || (right == null))
            {
                // If GetForBitwiseOperations returns null values then it means there were VBScript Null values provided. When XOR'ing, if either (or both)
                // values are Null then Null is returned.
                return DBNull.Value;
            }
            return bitwiseOperationValues.Item2(left.Value ^ right.Value);
        }

        // Comparison operators (these return VBScript Null if one or both sides of the comparison are VBScript Null)
        /// <summary>
        /// This will return DBNull.Value or boolean value. VBScript has rules about comparisons between "hard-typed" values (aka literals), such
        /// that a comparison between (a = 1) requires that the value "a" be parsed into a numeric value (resulting in a Type Mismatch if this is
        /// not possible). However, this logic must be handled by the translation process before the EQ method is called. Both comparison values
        /// must be treated as non-object-references, so if they are not when passed in then the method will try to retrieve non-object values
        /// from them - if this fails then a Type Mismatch error will be raised. If there are no issues in preparing both comparison values,
        /// this will return DBNull.Value if either value is DBNull.Value and a boolean otherwise.
        /// </summary>
        public object EQ(object l, object r) { return ToVBScriptNullable(EQ_Internal(l, r)); }
        private bool? EQ_Internal(object? l, object? r)
        {
            // Both sides of the comparison must be simple VBScript values (ie. not object references) - pushing both values through VAL will handle
            // that (an exception will be raised if this operation fails and the value will not be affect if it was already an acceptable type)
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);

            // Let's get the outliers out of the way; VBScript Null and Empty..
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return null; // If one or both sides of the comparison are "Null" then this is what is returned
            if ((l == null) && (r == null))
                return true; // If both sides are Empty then they are considered to match
            else if ((l == null) || (r == null))
            {
                // The default values of VBScript primitives (number, strings and booleans) are considered to match Empty
                object nonNullValue = l ?? r!;
#pragma warning disable CA1820 // Test for empty strings using string length
                if ((IsDotNetNumericType(nonNullValue) && (Convert.ToDouble(nonNullValue, CultureInfo.InvariantCulture)) == 0)
                || ((nonNullValue as string) == "")
                || ((nonNullValue is bool) && !(bool)nonNullValue))
                    return true;
#pragma warning restore CA1820 // Test for empty strings using string length
                return false;
            }

            // Booleans have some funny behaviour in that they will match values of other types (numbers, but not strings unless string literals
            // are in the comparison, which is not logic that this method has to deal with). If one of the values is a boolean and the other isn't,
            // and none of the special cases are met, then there must not be a match.
            if ((l is bool) && (r is bool))
                return (bool)l == (bool)r;
            else if ((l is bool) || (r is bool))
            {
                bool boolValue = (bool)((l is bool) ? l : r);
                object nonBoolValue = (l is bool) ? r : l;
                if (!IsDotNetNumericType(nonBoolValue))
                    return false;
                return (boolValue && (Convert.ToDouble(nonBoolValue, CultureInfo.InvariantCulture) == -1)) || (!boolValue && (Convert.ToDouble(nonBoolValue, CultureInfo.InvariantCulture) == 0));
            }

            // A Date compared with a number is compared by its number of days (OLE Automation date): DateSerial(2020, 1, 1) = 43831 (issue #229)
            if ((l is DateTime lDate) && IsDotNetNumericType(r))
                return lDate.ToOADate() == Convert.ToDouble(r, CultureInfo.InvariantCulture);
            if ((r is DateTime rDate) && IsDotNetNumericType(l))
                return Convert.ToDouble(l, CultureInfo.InvariantCulture) == rDate.ToOADate();

            // Now consider numbers on one or both sides - all special cases are out of the way now so they're either equal or they're not (both
            // sides must be numbers, otherwise it's a non-match)
            if (IsDotNetNumericType(l) && IsDotNetNumericType(r))
                return Convert.ToDouble(l, CultureInfo.InvariantCulture) == Convert.ToDouble(r, CultureInfo.InvariantCulture);
            else if (IsDotNetNumericType(l) || IsDotNetNumericType(r))
            {
                // a number and a string (of variables) are never equal - the number is less (a literal is converted by the translator: n = "3")
                return false;
            }

            // Now do the same for strings and then dates - same deal; they must have consistent types AND values
            if ((l is string) && (r is string))
                return (string)l == (string)r;
            else if ((l is string) || (r is string))
                return false;
            if ((l is DateTime) && (r is DateTime))
                return (DateTime)l == (DateTime)r;

            // Frankly, if we get here then I have no idea what's happened. It will be much easier to identify issues (if any are encountered) if an
            // exception is raised rather than a false response return
            throw NotSupportedExceptionFactory.Create($"Don't know how to compare values of type {TYPENAME(l)} ({l.GetType().FullName}: {l}) and {TYPENAME(r)} ({r.GetType().FullName}: {r})");
        }

        public object NOTEQ(object l, object r)
        {
            // We can just reverse EQ_Internal's result here, unless it returns null - if it returns null then it means that comparison was not
            // meaningful (one or both sides were DBNull.Value) and so DBNull.Value should be returned.
            bool? opposingEqualityResult = EQ_Internal(l, r);
            if (opposingEqualityResult == null)
                return DBNull.Value; // Null (it was Empty - issue #228)
            return !opposingEqualityResult.Value;
        }

        public object LT(object l, object r) { return ToVBScriptNullable(LT_Internal(l, r, allowEquals: false)); }
        public object LTE(object l, object r) { return ToVBScriptNullable(LT_Internal(l, r, allowEquals: true)); }
        /// <summary>
        /// This takes the logic from LT but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which LT has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        public bool StrictLT(object l, object r)
        {
            bool? result = LT_Internal(l, r, allowEquals: false);
            if (result == null)
                throw new InvalidUseOfNullException("result ");
            return result.Value;
        }
        /// <summary>
        /// This takes the logic from LTE but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which LTE has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        public bool StrictLTE(object l, object r)
        {
            bool? result = LT_Internal(l, r, allowEquals: true);
            if (result == null)
                throw new InvalidUseOfNullException("result is null");
            return result.Value;
        }
        private bool? LT_Internal(object? l, object? r, bool allowEquals)
        {
            // Both sides of the comparison must be simple VBScript values (ie. not object references) - pushing both values through VAL will handle
            // that (an exception will be raised if this operation fails and the value will not be affect if it was already an acceptable type)
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);

            // If one or both sides of the comparison as VBScript Null then that is what is returned
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return null;

            // Check the equality case first, since there may be an early exit we can make (this should return a true or false since the "Null" cases
            // have been handled) - if the values ARE equal then either return true (if allowEquals is true) or false (if allowEquals is false). If
            // not then we'll have to do more work.
            bool? eq = EQ_Internal(l, r);
            if (eq == null)
                throw NotSupportedExceptionFactory.Create($"Don't know how to compare values of type {TYPENAME(l)} ({l?.GetType().FullName ?? "Empty"}: {l}) and {TYPENAME(r)} ({r?.GetType().FullName ?? "Empty"}: {r})");
            if (eq.Value)
                return allowEquals;

            // Deal with string special cases next - if both are strings then perform a string comparison. If only one is a string, and it is not blank,
            // then that value is bigger (so if it's on the left then return false and if it's on the right then return true). Blank strings get special
            // handling and are effectively treated as zero (see further down).
            string? lString = l as string;
            string? rString = r as string;
            if ((lString != null) && (rString != null))
            {
                int? stringComparisonResult = STRCOMP_Internal(lString, rString, 0);
                if ((stringComparisonResult == null) || (stringComparisonResult.Value == 0))
                    throw NotSupportedExceptionFactory.Create($"Don't know how to compare values of type {TYPENAME(l)} ({l?.GetType().FullName ?? "Empty"}: {l}) and {TYPENAME(r)} ({r?.GetType().FullName ?? "Empty"}: {r})");
                return stringComparisonResult.Value < 0;
            }
#pragma warning disable CA1820 // Test for empty strings using string length
            if ((lString != null) && (lString != ""))
                return false;
            if ((rString != null) && (rString != ""))
                return true;

            // Now we should only have values which can treated as numeric
            // - Actual numbers
            // - Booleans (which return zero or minus one when passed through CDBL)
            // - Null aka VBScript Empty (which returns zero when passed through CDBL)
            // - Blank strings (which can not be passed through CDBL without causing an error, but which we can treat as zero)
            double lNumeric = (lString == "") ? 0 : CDBL_Precise(l);
            double rNumeric = (rString == "") ? 0 : CDBL_Precise(r);
#pragma warning restore CA1820 // Test for empty strings using string length
            return lNumeric < rNumeric;
        }

        public object GT(object l, object r) { return ToVBScriptNullable(GT_Internal(l, r, allowEquals: false)); }
        public object GTE(object l, object r) { return ToVBScriptNullable(GT_Internal(l, r, allowEquals: true)); }
        /// <summary>
        /// This takes the logic from GT but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which GT has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        public bool StrictGT(object l, object r)
        {
            bool? result = GT_Internal(l, r, allowEquals: false);
            if (result == null)
                throw new InvalidUseOfNullException("result is null");
            return result.Value;
        }
        /// <summary>
        /// This takes the logic from GTE but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which GTE has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        public bool StrictGTE(object l, object r)
        {
            bool? result = GT_Internal(l, r, allowEquals: true);
            if (result == null)
                throw new InvalidUseOfNullException("result is null");
            return result.Value;
        }
        private bool? GT_Internal(object l, object r, bool allowEquals)
        {
            // This can just LT_Internal, rather than trying to deal with too much logic itself. When calling LT_Internal, the "allowEquals" value must be
            // the opposite of what we have here - if we are considering GTE then we want !LT (since the equality case should be a match here and not a
            // result which is inverted), if we are considering GT here then we want !LTE (since then equality case would not be a match and LTE would
            // return true for equal l and r values and we would want to invert that result). If LT_Internal returns null, then it means that the
            // comparison is not meaningful (in other words, DBNull.Value was on one or both sides and so DBNull.Value should be returned for
            // any comparison - whether EQ, NOTEQ, LT, GT, etc..)
            bool? opposingLessThanResult = LT_Internal(l, r, !allowEquals);
            if (opposingLessThanResult == null)
                return null;
            return !opposingLessThanResult.Value;
        }

        public bool IS(object l, object r)
        {
            if (IsVBScriptNothing(l) && IsVBScriptNothing(r))
                return true;
            if ((l == null) || (r == null))
                throw new ObjectRequiredException("Empty in Is"); // no name, as VBScript - Empty is not an object: "e Is Nothing" is error 424, as VBScript (issue #422 T7, decision D1-B)
            return _valueRetriever.OBJ(l, "'Is'") == _valueRetriever.OBJ(r, "'Is'");
        }

        // Builtin functions - TODO: These are not fully specified yet (eg. LEFT requires more than one parameter and INSTR requires multiple parameters and
        // overloads to deal with optional parameters)
        // - Type conversions
        public byte CBYTE(object value)
        {
            // As VBScript (issues #236, #240): rounded half to even, outside of 0-255 an Overflow (CByte(255.5), CByte(-0.6), CByte("256")), Null is error 94, ""
            // a Type mismatch, True is 255
            object? valueSafe = _valueRetriever.VAL(value, "'CByte'");
            if (valueSafe == DBNull.Value)
                throw new InvalidUseOfNullException("'CByte'");
            if (valueSafe == null)
                return 0;
            if (valueSafe is bool boolValue)
                return boolValue ? (byte)255 : (byte)0;
            if ((valueSafe is string text) && (text.Trim().Length == 0))
                throw new TypeMismatchException("'CByte'");
            double rounded = Math.Round(GetAsNumber<double>(valueSafe, "'CByte'", Convert.ToDouble), MidpointRounding.ToEven);
            if ((rounded < byte.MinValue) || (rounded > byte.MaxValue))
                throw new VBScriptOverflowException("'CByte'");
            return (byte)rounded;
        }

        private static readonly Encoding Windows1252 = InitializeEncodingWindows1252();

        private static Encoding InitializeEncodingWindows1252()
        {
            Encoding.RegisterProvider(provider: CodePagesEncodingProvider.Instance); // from nuget package 'System.Text.Encoding.CodePages'
            Encoding windows1252 = Encoding.GetEncoding("Windows-1252");
            return windows1252;
        }

        private byte CBYTECore(object? value, string exceptionMessageForInvalidContent)
        {
            if (value == null)
            {
                return 0;
            }
            // Chr(Null) is error 94 and Chr("") error 13, as with VBScript - they were Chr(0) (issue #422 F42)
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");

            object? valueX = _valueRetriever.VAL(value, exceptionMessageForInvalidContent);
            //return GetAsNumber<byte>(valueX, exceptionMessageForInvalidContent, Convert.ToByte);
            return GetAsNumber<byte>(valueX, exceptionMessageForInvalidContent, ConvertToByte, true);
        }
#pragma warning disable SA1204 // Static elements should appear before instance elements
        private static byte ConvertToByte(object value)
#pragma warning restore SA1204 // Static elements should appear before instance elements
        {
            // Convert the int code point to char
            byte b;
            if (value is int valueInt32)
            {
                char c = (char)(int)valueInt32; // 8364 -> '€'
                b = Windows1252.GetBytes(new[] { c })[0];
                return b;
            }
            else
            {
                try
                {
                    b = Convert.ToByte(value, CultureInfo.InvariantCulture); // double, null, empty
                    return b;
                }
                catch (System.OverflowException e) // for -0.6
                {
                    throw new InvalidProcedureCallOrArgumentException("'Chr'", e);
                }
            }
        }
        public bool CBOOL(object value) { return BOOL(value, "'CBool'"); }
        private bool CBOOL(object value, string exceptionMessageForInvalidContent) { return _valueRetriever.BOOL(value, exceptionMessageForInvalidContent); }
        public decimal CCUR(object value) { return CCUR(value, "'CCur'"); }
        private decimal CCUR(object value, string exceptionMessageForInvalidContent)
        {
            // A Currency has 4 decimal places: rounded half to even - of a Double in its own arithmetic, as VBScript (CCur(0.00005) is 0.0001, CCur(1.23456)
            // 1.2346 - issue #235)
            object? numberValue = _valueRetriever.VAL(value, exceptionMessageForInvalidContent);
            decimal currencyValue;
            if ((numberValue is double) || (numberValue is float)) // a string is converted exactly (decimal)
            {
                double doubleValue = (numberValue is double rawDouble) ? rawDouble : ((numberValue is float rawSingle) ? rawSingle : GetAsNumber<double>(value, exceptionMessageForInvalidContent, Convert.ToDouble));
                if (double.IsNaN(doubleValue) || double.IsInfinity(doubleValue) || (Math.Abs(doubleValue) >= 922337203685477.6)) // outside of the range of Currency
                    throw new VBScriptOverflowException("'CCur' (" + doubleValue.ToString(CultureInfo.InvariantCulture) + ")");
                currencyValue = (decimal)RoundToCurrencyUnits(doubleValue) / 10000m;
            }
            else
            {
                currencyValue = Math.Round(GetAsNumber<decimal>(value, exceptionMessageForInvalidContent, Convert.ToDecimal), 4, MidpointRounding.ToEven);
            }
            if ((currencyValue < VBScriptConstants.MinCurrencyValue) || (currencyValue > VBScriptConstants.MaxCurrencyValue))
                throw new VBScriptOverflowException("'CCur' (" + currencyValue.ToString(CultureInfo.InvariantCulture) + ")");
            return currencyValue;
        }
        /// <summary>
        /// The value times 10000 rounded half to even - of the exact binary value of the Double, as VBScript: 0.00005 is 0.0000500000000000000024 (1 unit),
        /// 0.00035 is 0.000349999999999999977 (3 units), although both products are exact halves in Double arithmetic (issue #235)
        /// </summary>
        private static long RoundToCurrencyUnits(double value)
        {
            long bits = BitConverter.DoubleToInt64Bits(value);
            bool negative = bits < 0;
            int exponent = (int)((bits >> 52) & 0x7FF);
            long mantissa = bits & 0xFFFFFFFFFFFFFL;
            if (exponent == 0)
                exponent = 1;
            else
                mantissa |= 1L << 52;
            exponent -= 1075; // the value is mantissa * 2^exponent
            System.Numerics.BigInteger units = (System.Numerics.BigInteger)mantissa * 10000;
            if (exponent >= 0)
            {
                units <<= exponent;
            }
            else
            {
                System.Numerics.BigInteger divisor = System.Numerics.BigInteger.One << -exponent;
                units = System.Numerics.BigInteger.DivRem(units, divisor, out System.Numerics.BigInteger remainder);
                int half = (remainder * 2).CompareTo(divisor);
                if ((half > 0) || ((half == 0) && !units.IsEven))
                    units += 1;
            }
            return negative ? -(long)units : (long)units;
        }

        public double CDBL(object value)
        {
            // When working with CDBL / CDATE, it seemed like some precision was getting lost when values are passed back and forth through them - eg. if 40000.01
            // is passed into CDATE and then back through CDBL then 40000.01 should come back out. This can be emulate with a double-decimal-double conversion so
            // that these sort of translations seem consistent. However, when trying to parse numbers for other purposes internally, this shouldn't be done since
            // the precision may be important (there are some edge cases in DATEADD where this applies - eg. adding 1.999999999999999 seconds (15x 9s) to a date
            // results in 1 second being added, while adding 1.9999999999999999 seconds (16x 9s) results in 2 seconds being added. I don't think there's a way
            // to perfectly recreate all of VBScript's precision oddities in all cases, so I'm just trying to stick to it being consistent in as many places
            // as possible (which unfortunately means that there's a discrepancy between the internal and public CDBL implementations here).
            double doubleValue = CDBL_Precise(value, "'CDbl'");
            // (only within the range of decimal: CDbl("1E30") and CDbl("1.7976931348623157E308") were an Overflow - issue #236)
            return (Math.Abs(doubleValue) < 7.9E27) ? (double)((decimal)doubleValue) : doubleValue;
        }
        private double CDBL_Precise(object? value) { return CDBL_Precise(value, null); }
        private double CDBL_Precise(object? value, string? optionalExceptionMessageForInvalidContent)
        {
            double result = GetAsNumber<double>(value, optionalExceptionMessageForInvalidContent, Convert.ToDouble);
            if (double.IsInfinity(result))
                throw new VBScriptOverflowException(optionalExceptionMessageForInvalidContent ?? ""); // "1.8E308" parses to infinity on .NET (issue #236)
            return result;
        }
        public DateTime CDATE(object value) { return CDATECore(value, "'CDate'"); }
        private DateTime CDATECore(object? value, string exceptionMessageForInvalidContent)
        {
            if (string.IsNullOrWhiteSpace(exceptionMessageForInvalidContent))
                throw new ArgumentException("Null/blank exceptionMessageForInvalidContent specified");

            // Hand off all parsing here to the base valueRetriever.DATE to avoid code duplication
            return _valueRetriever.DATE(value, exceptionMessageForInvalidContent);
        }
        public Int16 CINT(object value) { return CINT(value, "'CInt'"); }
        private Int16 CINT(object value, string exceptionMessageForInvalidContent)
        {
            // a hex / octal string of 16 bits is an Integer in two's complement: CInt("&HFFFF") is -1 (issue #241)
            if ((_valueRetriever.VAL(value) is string text) && VBScriptEsqueValueRetriever.TryParseHexOrOctalString(text, out double number) && (number > Int16.MaxValue) && (number <= UInt16.MaxValue))
                return unchecked((Int16)(UInt16)number);
            return GetAsNumber<Int16>(value, exceptionMessageForInvalidContent, Convert.ToInt16);
        }
        public int CLNG(object? value) { return CLNG(value, "'CLng'"); }
        public int CLNG(object? value, string exceptionMessageForInvalidContent) { return GetAsNumber<int>(value, exceptionMessageForInvalidContent, Convert.ToInt32); }
        public float CSNG(object? value) { return CSNG(value, "'CSng'"); }
        private float CSNG(object? value, string exceptionMessageForInvalidContent)
        {
            // outside of the range of a Single: Overflow (CSng(1E39) was infinity - issue #236)
            double doubleValue = GetAsNumber<double>(value, exceptionMessageForInvalidContent, Convert.ToDouble);
            if (Math.Abs(doubleValue) > float.MaxValue)
                throw new VBScriptOverflowException(exceptionMessageForInvalidContent);
            return (float)doubleValue;
        }
        public string CSTR(object value) { return CSTR(value, "'CStr'"); }
        private string CSTR(object value, string exceptionMessageForInvalidContent)
        {
            if (string.IsNullOrWhiteSpace(exceptionMessageForInvalidContent))
                throw new ArgumentException("Null/blank exceptionMessageForInvalidContent specified");

            // Hand off all parsing here to the base valueRetriever.STR to avoid code duplication
            return _valueRetriever.STR(value, exceptionMessageForInvalidContent);
        }
#pragma warning disable CA1720 // Identifier contains type name
        public object INT(object? value)
#pragma warning restore CA1720 // Identifier contains type name
        {
            value = _valueRetriever.VAL(value);

            // Deal with null-like cases
            if (value == DBNull.Value)
                return value;
            if (value == null)
                return (Int16)0;

            // Deal with value type that don't need changing
            if ((value is byte) || (value is Int16) || (value is Int32))
                return value;

            // Deal with a couple of simple case; boolean -> Int16 and Date -> Date (though without any time component)
            if (value is bool)
                return (Int16)((bool)value ? -1 : 0);
            if (value is DateTime)
                return ((DateTime)value).Date;
            bool valueWasSingle = value is Single;
            bool valueWasDecimal = value is Decimal;
            double valueDouble = GetAsNumber<double>(value, "'Int' (" + value.ToString() + ")", Convert.ToDouble);
            valueDouble = Math.Floor(valueDouble);
            if (valueWasSingle)
                return (Single)valueDouble;
            else if (valueWasDecimal)
                return (Decimal)valueDouble;
            return valueDouble;
        }
#pragma warning disable CA1720 // Identifier contains type name
        public string STRING(object? numberOfTimesToRepeat, object? character)
#pragma warning restore CA1720 // Identifier contains type name
        {
#pragma warning disable CA1820 // Test for empty strings using string length

            character = _valueRetriever.VAL(character, "'String'");
            numberOfTimesToRepeat = _valueRetriever.VAL(numberOfTimesToRepeat, "'String'");
            if ((numberOfTimesToRepeat == DBNull.Value) || (character == DBNull.Value))
                throw new InvalidUseOfNullException("'Null'");
            int numberOfTimesToRepeatNumber;
            if (numberOfTimesToRepeat == null)
                numberOfTimesToRepeatNumber = 0;
            else
            {
                numberOfTimesToRepeatNumber = CLNG(numberOfTimesToRepeat, "'String'");
                if (numberOfTimesToRepeatNumber < 0)
                    throw new InvalidProcedureCallOrArgumentException("'String'");
            }
            char characterChar;
            if (character == null)
                characterChar = '\0';
            else
            {
                string? characterString = character as string;
                if (characterString != null)
                {
                    if (characterString == "")
                        throw new InvalidProcedureCallOrArgumentException("'String'");
                    characterChar = characterString[0];
                }
                else
                {
                    short characterCode = CINT(character, "'String'");
                    if (characterCode > 256)
                        characterCode = (short)(characterCode % 256);
                    else if (characterCode < 0)
                    {
                        double numberOf256sToAdd = Math.Ceiling(Math.Abs((double)characterCode / 256));
                        characterCode += (short)(numberOf256sToAdd * 256);
                    }
                    characterChar = (char)characterCode;
                }
            }
#pragma warning restore CA1820 // Test for empty strings using string length

            if (numberOfTimesToRepeatNumber > MAX_VBSCRIPT_STRING_LENGTH)
                throw new OutOfStringSpaceException("'String'");
            if (numberOfTimesToRepeatNumber == 0)
                return "";
            return new string(characterChar, numberOfTimesToRepeatNumber);
        }
        // - Randomisation functions
        public void RANDOMIZE() { RANDOMIZE(DateTime.Now.TimeOfDay.TotalSeconds); }
        public void RANDOMIZE(object seed)
        {
            // The very first time that RANDOMIZE is called with a particular value, the following sequence of random numbers that is produced should be the same. However, if
            // RANDOMIZE is called later with the same seed number then there is no guarantee that the same sequence will be generated. This is why the new seed value that is
            // calculated here takes into account the RANDOMIZE value *and* the current seed. See the note "Repeatedly passing the same number to Randomize doesn’t cause Rnd
            // to repeat the same sequence of random numbers." from https://www.safaribooksonline.com/library/view/vbscript-in-a/1565927206/re148.htm
            // Note: The seed should only have the precision of the Single type (in VBScript, though it's the same in .NET) ad so precision after a certain point will have no
            // effect. For example, the following two seeds will result in the same sequence being generated:
            //   Randomize 1.111111
            //   Randomize 1.1111111
            int valueFromSeed = CSNG(seed).GetHashCode();
            double randomValueFromCurrentSeed = GenerateRandomDouble();
            _randomSeed = (valueFromSeed * randomValueFromCurrentSeed).GetHashCode();
        }
        private double GenerateRandomDouble()
        {
#pragma warning disable CA5394 // Do not use insecure randomness
            return new Random(_randomSeed).NextDouble();
#pragma warning restore CA5394 // Do not use insecure randomness
        }
        // - Number functions
        public object ABS(object? value)
        {
            // The subtype stays, as with VBScript (issue #216): Empty is Integer 0, Null stays Null, the absolute value of the smallest Integer is a
            // Long and of the smallest Long a Double, Single, Currency and Date stay, a string is a Double
            value = _valueRetriever.VAL(value, "'Abs'");
            switch (value)
            {
                case null: return (Int16)0;
                case DBNull _: return DBNull.Value;
                case bool boolValue: return boolValue ? (Int16)1 : (Int16)0;
                case byte _: return value;
                case Int16 int16Value: return (int16Value == Int16.MinValue) ? (object)(-(int)int16Value) : (Int16)Math.Abs(int16Value);
                case int int32Value: return (int32Value == int.MinValue) ? (object)(-(double)int32Value) : Math.Abs(int32Value);
                case float singleValue: return Math.Abs(singleValue);
                case decimal currencyValue: return Math.Abs(currencyValue);
                case DateTime dateValue: return DateTime.FromOADate(Math.Abs(dateValue.ToOADate()));
                default: return Math.Abs(CDBL_Precise(value, "'Abs'"));
            }
        }
        public object ATN(object value)
        {
            // TODO: Tests need to confirm that double precision is used (eg. COS returns different values for 1.111111 and 1.1111111)
            double radians = CDBL_Precise(value, "'Atn'");
            return Math.Atan(radians);
        }
        public object COS(object value)
        {
            // TODO: Tests need to confirm that double precision is used (eg. COS returns different values for 1.111111 and 1.1111111)
            double radians = CDBL_Precise(value, "'Cos'");
            return Math.Cos(radians);
        }
        public float RND()
        {
            return RND(1); // Any value greater than zero passed to RND will just get the next random number, so calling RND(1) should be the same as VBScript calling just "RND()"
        }
        public float RND(object? value)
        {
            value = _valueRetriever.VAL(value, "'Rnd'");
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");

            // See https://msdn.microsoft.com/en-us/library/e566zd96(v=vs.84).aspx
            float valueAsSingle = CSNG(value);
            if (valueAsSingle == 0)
            {
                // Return the most recently generated number (if called repeatedly, the same number should be returned - so no changes to the seed should be mde
                return (float)GenerateRandomDouble();
            }
            else if (valueAsSingle < 0)
            {
                // Use the provided value as the seed (always return the same number and change the sequence for any subsequent numbers - ie. don't just use the
                // value as the seed here but update the global seed)
                _randomSeed = valueAsSingle.GetHashCode();
                return (float)GenerateRandomDouble();
            }

            // Greater than zero => next random number in the sequence (this should move the sequence along, so we need to change the global seed before getting
            // the next number - if RND(0) is called next then the same number will be returned, as required for compatibility)
#pragma warning disable CA5394 // Do not use insecure randomness
            _randomSeed = new Random(_randomSeed).Next();
#pragma warning restore CA5394 // Do not use insecure randomness
            return (float)GenerateRandomDouble();
        }
        public object ROUND(object expression) => ROUNDCore(expression, 0);
        public object ROUND(object expression, object numDecimalPlaces)
        {
            int nDecimals = GetAsNumber<int>(numDecimalPlaces, "'Round'", Convert.ToInt32);
            return ROUNDCore(expression, nDecimals);
        }
        private object ROUNDCore(object value, int nDecimals)
        {
            // The result keeps the subtype of the value, as with VBScript (issue #220): Empty is Integer 0, Boolean / Byte / Integer / Long stay as they are, Single,
            // Double, Currency and Date are rounded (half to even, of the Double value times 10 ^ decimal places - Round(1.005, 2) is 1, Round(2.675, 2) 2.68,
            // Round(1.275, 2) 1.27), a string is a Double; a negative number of decimal places or more than 16 is error 5 (issue #397)
            if ((nDecimals < 0) || (nDecimals > 16))
                throw new InvalidProcedureCallOrArgumentException("'Round'");
            object? valueSafe = _valueRetriever.VAL(value, "'Round'");
            switch (valueSafe)
            {
                case null: return (Int16)0;
                case DBNull _: throw new InvalidUseOfNullException("'Round'");
                case bool _:
                case byte _:
                case Int16 _:
                case int _:
                    return valueSafe;
                case float singleValue: return (float)RoundHalfToEven(singleValue, nDecimals);
                case decimal currencyValue: return Math.Round(currencyValue, Math.Min(nDecimals, 28), MidpointRounding.ToEven);
                case DateTime dateValue: return DateTime.FromOADate(RoundHalfToEven(dateValue.ToOADate(), nDecimals));
                default: return RoundHalfToEven(GetAsNumber<double>(valueSafe, "'Round'", Convert.ToDouble), nDecimals);
            }
        }

        /// <summary>
        /// As VBScript (oleaut VarRound): the Double value times 10 ^ decimal places, rounded half to even, divided again - 2.675 * 100 is 267.5 (rounded to
        /// 268), 1.275 * 100 is 127.49999999999999 (127), -1.245 * 100 is -124.50000000000001 (-125); not through a Decimal of 15 significant digits
        /// (Round(1.275, 2) was 1.28 - issue #397). A value that has no fraction at that scale stays as it is.
        /// </summary>
        private static double RoundHalfToEven(double value, int nDecimals)
        {
            double factor = Math.Pow(10, nDecimals);
            double scaled = value * factor;
            if (double.IsInfinity(scaled) || double.IsNaN(scaled) || (Math.Abs(scaled) >= 4503599627370496.0)) // 2 ^ 52: every Double is an integer
                return value;
            return Math.Round(scaled, MidpointRounding.ToEven) / factor;
        }
        public object SIN(object value)
        {
            // TODO: Tests need to confirm that double precision is used (eg. COS returns different values for 1.111111 and 1.1111111)
            double radians = CDBL_Precise(value, "'Sin'");
            return Math.Sin(radians);
        }
        public object SQR(object value)
        {
            // TODO: Require tests
            // - Always returns double
            // - Accepts double precision input (eg. 1.111111 vs 1.1111111)
            // - Negative values => InvalidProcedureCallOrArgumentException (though zero is, of course, an acceptable input)
            double numericValue = CDBL_Precise(value, "'Sqr'");
            if (numericValue < 0)
                throw new InvalidProcedureCallOrArgumentException($"'Sqr' (numericValue must be positive. value:{value})");
            return Math.Sqrt(numericValue);
        }
        /// <summary>
        /// Returns the number of seconds that have elapsed since midnight
        /// </summary>
        public float TIMER()
        {
            // VBScript returns it as a "Single" (which is equivalent to a .NET float aka Single) and only appears to return up to two decimal place
            return (float)Math.Round((decimal)DateTime.Now.TimeOfDay.TotalSeconds, decimals: 2);
        }
        // - String functions
        public short ASC(object value)
        {
            var valueSafe = _valueRetriever.VAL(value);
            if (valueSafe == null)
                throw new InvalidProcedureCallOrArgumentException("'Asc' (Empty)");
            if (valueSafe == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");

            string s = CSTR(valueSafe);
#pragma warning disable CA1820 // Test for empty strings using string length
            if (VBScriptByteStrings.CharacterLength(s) == 0) // also a single byte (ChrB(65)) - issue #237
                throw new InvalidProcedureCallOrArgumentException("'Asc' (an empty string)");
#pragma warning restore CA1820 // Test for empty strings using string length

            char characterValue = s[0];
            return (short)Windows1252.GetBytes(new[] { characterValue })[0]; // the ANSI code page, as VBScript (Encoding.Default is UTF-8 on .NET - issue #237)
        }
        public short ASCW(object value)
        {
            var valueSafe = _valueRetriever.VAL(value);
            if (valueSafe == null)
                throw new InvalidProcedureCallOrArgumentException("'AscW' (Empty)");
            if (valueSafe == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");

            string s = CSTR(valueSafe);
#pragma warning disable CA1820 // Test for empty strings using string length
            if (VBScriptByteStrings.CharacterLength(s) == 0) // also a single byte (ChrB(65)) - issue #237
                throw new InvalidProcedureCallOrArgumentException("'AscW' (an empty string)");
#pragma warning restore CA1820 // Test for empty strings using string length

            return (short)s[0];
        }
        public string CHR(object value) // lubo:return the character associated with a specific ASCII (or ANSI) code. test with 125 : vbscript(Windows-1252) is different than (char)155 in .net (Unicode)
        {
            //lubo:Encoding.Default on Windows corresponds to ANSI code page (e.g. Windows-1252 for en-US).
            // Windows-1252 maps '€' (Unicode U+20AC = 8364) to a single byte 0x80. => cannot just cast 8364 to byte! => encode the character to bytes using Encoding!
            try
            {
                byte b = CBYTECore(value, "'Chr'");
                char result = Windows1252.GetChars([b])[0]; // not Encoding.UTF8 for VBScript
                return new string(result, 1);
            }
            catch (VBScriptOverflowException e)
            {
                throw new InvalidProcedureCallOrArgumentException("'Chr'", e);
            }
        }

        public object FORMATDATETIME(object dateValue)
        {
            return FORMATDATETIMECore(dateValue, 0);
        }
        public object FORMATDATETIME(object dateValue, object format)
        {
            object? formatValue = _valueRetriever.VAL(format, "'FormatDateTime'");
            return FORMATDATETIMECore(dateValue, (formatValue == null) ? 0 : CLNG(formatValue, "'FormatDateTime'"));
        }

        /// <summary>
        /// As VBScript (verified with cscript - issue #239): 0 (vbGeneralDate) is the text of the date as CStr writes it (the date, the time or both), 1
        /// (vbLongDate) the long date, 2 (vbShortDate) the short date, 3 (vbLongTime) the long time, 4 (vbShortTime) hours and minutes on the 24-hour clock
        /// ("17:06"); any other format is error 5, Null a Type mismatch
        /// </summary>
        private string FORMATDATETIMECore(object value, int format)
        {
            if ((format < 0) || (format > 4))
                throw new InvalidProcedureCallOrArgumentException("'FormatDateTime'");
            if (_valueRetriever.VAL(value, "'FormatDateTime'") == DBNull.Value)
                throw new TypeMismatchException("'FormatDateTime'");
            DateTime unrounded = CDATECore(value, "'FormatDateTime'");
            DateTime dt = ToClosestSecond(unrounded); // as it is shown (issue #401)
            if ((format == 3) || (format == 4))
            {
                // the time of the date rounded to the second (as VBScript: the time part first - 23:59:59.6 is 24:00, as a long time the date 12/31/1899)
                long seconds = (long)Math.Floor((Math.Abs(unrounded.ToOADate() - Math.Truncate(unrounded.ToOADate())) * 86400) + 0.5);
                if (format == 4)
                    return (seconds / 3600).ToString("00", CultureInfo.InvariantCulture) + ":" + (seconds % 3600 / 60).ToString("00", CultureInfo.InvariantCulture);
                DateTime time = VBScriptConstants.ZeroDate.AddSeconds(seconds);
                return (seconds >= 86400) ? _valueRetriever.STR(time) : DateParser.DateTimeToLongTimeString(time, _culture);
            }
            switch (format)
            {
                case 1:
                    return dt.ToString("D", _culture);
                case 2:
                    return DateParser.DateTimeToShortDateString(dt, _culture, includeTime: false);
                case 3:
                    return DateParser.DateTimeToLongTimeString(dt, _culture);
                case 4:
                    return dt.ToString("HH:mm", CultureInfo.InvariantCulture);
                default:
                    return _valueRetriever.STR(dt);
            }
        }
        public object HEX(object? value)
        {
            value = _valueRetriever.VAL(value, "'Hex'");
            if (value == DBNull.Value)
                return DBNull.Value;

            bool useShortFormatForNegativeValues = (value is bool) || (value is short);
            int numericValue = CLNG(value, "'Hex'");
            if (numericValue >= 0)
                return numericValue.ToString("X", CultureInfo.InvariantCulture);

            // For "short" values (ie. VBScript Ints and Booleans), -1 should be returned as FFFF -2 as as FFFE while for other values (Single, Long, Double, etc..)
            // -1 should be returned as FFFFFFFF and -2 as FFFFFFFE
            return ((useShortFormatForNegativeValues ? 0x10000 : 0x100000000) + numericValue).ToString("X", CultureInfo.InvariantCulture);
        }

        public object INSTR(object valueToSearch, object valueToSearchFor) { return INSTR(1, valueToSearch, valueToSearchFor); }
        public object INSTR(object startIndex, object valueToSearch, object valueToSearchFor) { return INSTR(startIndex, valueToSearch, valueToSearchFor, 0); }
        public object INSTR(object? startIndex, object? valueToSearch, object? valueToSearchFor, object? compareMode)
        {
            // Validate input
            startIndex = _valueRetriever.VAL(startIndex, "'InStr'");
            valueToSearch = _valueRetriever.VAL(valueToSearch, "'InStr'");
            valueToSearchFor = _valueRetriever.VAL(valueToSearchFor, "'InStr'");
            compareMode = _valueRetriever.VAL(compareMode, "'InStr'");
            if (startIndex == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int startIndexInt = CLNG(startIndex, "'InStr'");
            if (startIndexInt <= 0)
                throw new InvalidProcedureCallOrArgumentException("'InStr' (startIndex must be a positive integer)");
            if (compareMode == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int compareModeInt = CLNG(compareMode, "'InStr'");
            if ((compareModeInt != 0) && (compareModeInt != 1))
                throw new InvalidProcedureCallOrArgumentException("'InStr' (compareMode may only be 0 or 1)");

            // Deal with null-ish special cases
            if ((valueToSearch == DBNull.Value) || (valueToSearchFor == DBNull.Value))
                return DBNull.Value;
            // An empty string to search for is found at the start - unless the start is after the end (InStr(4, "abc", "") is 0 - issue #242); Empty is ""
            string valueToSearchString = (valueToSearch == null) ? "" : _valueRetriever.STR(valueToSearch);
            string valueToSearchForString = (valueToSearchFor == null) ? "" : _valueRetriever.STR(valueToSearchFor);
            if (valueToSearchForString.Length == 0)
                return (startIndexInt <= valueToSearchString.Length) ? startIndexInt : 0;

            // If the startIndex would go past the end of valueToSearch then return zero
            // - Since startIndex is one-based, we need to subtract one from it to perform this test
            if (valueToSearchForString.Length + (startIndexInt - 1) > valueToSearchString.Length)
                return 0;

            // vbTextCompare compares with the rules of the locale, as StrComp (CompareString - InStr(1, "Straße", "SS", 1) is 5 - issue #399)
            bool useCaseInsensitiveTextComparisonMode = (compareModeInt == 1);
            int zeroBasedMatchIndex = useCaseInsensitiveTextComparisonMode
                ? _culture.CompareInfo.IndexOf(valueToSearchString, valueToSearchForString, startIndexInt - 1, CompareOptions.IgnoreCase)
                : valueToSearchString.IndexOf(valueToSearchForString, startIndexInt - 1, StringComparison.Ordinal); // one-based in VBScript, zero-based in C#
            return zeroBasedMatchIndex + 1;
        }

        public object INSTRREV(object? valueToSearch, object valueToSearchFor)
        {
            // Unlike INSTR, we have to do some work if no startIndex is specified since the default value should be indicate the last character in
            // valueToSearch, if that can be transformed into a non-blank string (if it can not be transformed into a non-object reference at all then
            // throw an exception, and if it is considered to be the equivalent of blank string then default to a startIndex of one, since it's not
            // valid to have a startIndex of zero)
            return INSTRREV(valueToSearch, valueToSearchFor, -1); // -1: from the end (issue #242)
        }
        public object INSTRREV(object? valueToSearch, object? valueToSearchFor, object? startIndex) { return INSTRREV(valueToSearch, valueToSearchFor, startIndex, 0); }
        public object INSTRREV(object? valueToSearch, object? valueToSearchFor, object? startIndex, object? compareMode)
        {
            // Validate input
            startIndex = _valueRetriever.VAL(startIndex, "'InStrRev'");
            valueToSearch = _valueRetriever.VAL(valueToSearch, "'InStrRev'");
            valueToSearchFor = _valueRetriever.VAL(valueToSearchFor, "'InStrRev'");
            compareMode = _valueRetriever.VAL(compareMode, "'InStrRev'");
            if (startIndex == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int startIndexInt = CLNG(startIndex, "'InStrRev'");
            if ((startIndexInt == 0) || (startIndexInt < -1))
                throw new InvalidProcedureCallOrArgumentException("'InStrRev' (startIndex must be a positive integer or -1)");
            if (compareMode == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int compareModeInt = CLNG(compareMode, "'InStrRev'");
            if ((compareModeInt != 0) && (compareModeInt != 1))
                throw new InvalidProcedureCallOrArgumentException("'InStrRev' (compareMode may only be 0 or 1)");

            // Deal with null-ish special cases
            if ((valueToSearch == DBNull.Value) || (valueToSearchFor == DBNull.Value))
                return DBNull.Value;
            // For INSTRREV, the startIndex is taken from the start of the string, like INSTR. But, unlike INSTR, the content to consider is the content
            // preceding this point, rather than the content following it. As such, there is different past-the-end-of-the-content logic to consider and
            // different substring matching logic to apply.
            // - If the startIndex goes beyond the end of the valueToSearch then no match is allowed, similarly if the startIndex indicates a point in
            //   the valueToSearch where there is insufficient content to match valueToSearchFor
            string valueToSearchString = (valueToSearch == null) ? "" : _valueRetriever.STR(valueToSearch);
            string valueToSearchForString = (valueToSearchFor == null) ? "" : _valueRetriever.STR(valueToSearchFor);
            if (startIndexInt == -1)
                startIndexInt = valueToSearchString.Length; // -1 is the end of the string (issue #242)
            if (valueToSearchForString.Length == 0)
                return (startIndexInt <= valueToSearchString.Length) ? startIndexInt : 0; // an empty string is found at the start (InStrRev("abc", "") is 3)
            if ((startIndexInt > valueToSearchString.Length) || (valueToSearchForString.Length > startIndexInt))
                return 0;

            // When searching for a match, only consider the allowed substring of valueToSearch
            bool useCaseInsensitiveTextComparisonMode = (compareModeInt == 1);
            string searched = valueToSearchString.Substring(0, startIndexInt);
            int zeroBasedMatchIndex = useCaseInsensitiveTextComparisonMode
                ? _culture.CompareInfo.LastIndexOf(searched, valueToSearchForString, CompareOptions.IgnoreCase) // the rules of the locale (issue #399)
                : searched.LastIndexOf(valueToSearchForString, StringComparison.Ordinal);
            return zeroBasedMatchIndex + 1;
        }

        public object MID(object value, object start) => MidCore(value, start, null);
        public object MID(object value, object start, object length) => MidCore(value, start, length);

        /// <summary>
        /// As VBScript (issue #242): Mid(Null, ..) is Null, a start below 1 or a negative length is error 5 (it was 9), a start after the end is ""
        /// </summary>
        private object MidCore(object value, object start, object? length)
        {
            int startAsNumber = CLNG(start, "'Mid'");
            int? lengthIfAny = (length == null) ? (int?)null : CLNG(length, "'Mid'");
            if ((startAsNumber < 1) || (lengthIfAny < 0))
                throw new InvalidProcedureCallOrArgumentException("'Mid'");
            if (_valueRetriever.VAL(value, "'Mid'") == DBNull.Value)
                return DBNull.Value;
            string valueString = CSTR(value, "'Mid'");
            int lengthAsNumber = lengthIfAny ?? valueString.Length;
            int startIndex = startAsNumber - 1;
            if (startIndex >= valueString.Length)
                return "";
            return valueString.Substring(startIndex, Math.Min(lengthAsNumber, valueString.Length - startIndex));
        }
        public object LEN(object? value)
        {
            value = _valueRetriever.VAL(value, "'Len'");
            if (value == null)
                return 0;
            else if (value == DBNull.Value)
                return DBNull.Value;
            return VBScriptByteStrings.CharacterLength(_valueRetriever.STR(value)); // a trailing single byte is not a character: Len(ChrB(65)) is 0 (issue #237)
        }
        public object LEFT(object value, object maxLength)
        {
            // Validate inputs first
            var valueSafe = _valueRetriever.VAL(value, "'Left'");
            var maxLengthSafe = _valueRetriever.VAL(maxLength, "'Left'");
            if (maxLengthSafe == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int maxLengthInt = CLNG(maxLengthSafe, "'Left'");
            if (maxLengthInt < 0)
                throw new InvalidProcedureCallOrArgumentException("'Left' (maxLength may not be a negative value)");

            // Deal with special cases
            if (valueSafe == null)
                return "";
            if (valueSafe == DBNull.Value)
                return DBNull.Value;

            string valueString = _valueRetriever.STR(valueSafe);
            maxLengthInt = Math.Min(valueString.Length, maxLengthInt);
            return valueString.Substring(0, maxLengthInt);
        }
        public object RGB(object red, object green, object blue)
        {
            // low byte = red, middle = green, high = blue (a Long) - verified with cscript
            return RgbComponent(red) | (RgbComponent(green) << 8) | (RgbComponent(blue) << 16);
        }
        /// <summary>
        /// A component of RGB: a whole number as CLng (rounded to even; Null: Invalid use of Null, too large: Overflow, not a number: Type mismatch) -
        /// above 255 it is 255 (as MSDN says), negative (also True) is Invalid procedure call or argument (verified with cscript)
        /// </summary>
        private int RgbComponent(object value)
        {
            int component = CLNG(value, "'RGB'");
            if (component < 0)
                throw new InvalidProcedureCallOrArgumentException("'RGB'");
            return Math.Min(component, 255);
        }

        public object RIGHT(object value, object maxLength)
        {
            // Validate inputs first
            var valueSafe = _valueRetriever.VAL(value, "'Right'");
            var maxLengthSafe = _valueRetriever.VAL(maxLength, "'Right'");
            if (maxLengthSafe == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int maxLengthInt = CLNG(maxLengthSafe, "'Right'");
            if (maxLengthInt < 0)
                throw new InvalidProcedureCallOrArgumentException("'Right' (maxLength may not be a negative value)");

            // Deal with special cases
            if (valueSafe == null)
                return "";
            if (valueSafe == DBNull.Value)
                return DBNull.Value;

            string valueString = _valueRetriever.STR(valueSafe);
            maxLengthInt = Math.Min(valueString.Length, maxLengthInt);
            return valueString.Substring(valueString.Length - maxLengthInt);
        }
        public string REPLACE(object value, object toSearchFor, object toReplaceWith) { return REPLACE(value, toSearchFor, toReplaceWith, 1); }
        public string REPLACE(object value, object toSearchFor, object toReplaceWith, object startIndex) { return REPLACE(value, toSearchFor, toReplaceWith, startIndex, -1); }
        public string REPLACE(object value, object toSearchFor, object toReplaceWith, object startIndex, object maxNumberOfReplacements) { return REPLACE(value, toSearchFor, toReplaceWith, startIndex, maxNumberOfReplacements, 0); }
        public string REPLACE(object value, object toSearchFor, object toReplaceWith, object? startIndex, object? maxNumberOfReplacements, object? compareMode)
        {
            // Input validation / type-enforcing
            compareMode = _valueRetriever.VAL(compareMode, "'Replace'");
            if (compareMode == DBNull.Value)
                throw new InvalidUseOfNullException("'Replace'");
            int compareModeNumber = CLNG(compareMode, "'Replace'");
            if ((compareModeNumber != 0) && (compareModeNumber != 1))
                throw new InvalidProcedureCallOrArgumentException("'Replace'");
            maxNumberOfReplacements = _valueRetriever.VAL(maxNumberOfReplacements, "'Replace'");
            if (maxNumberOfReplacements == DBNull.Value)
                throw new InvalidUseOfNullException("'Replace'");
            int maxNumberOfReplacementsNumber = CLNG(maxNumberOfReplacements);
            if (maxNumberOfReplacementsNumber < -1)
                throw new InvalidProcedureCallOrArgumentException("'Replace'");
            startIndex = _valueRetriever.VAL(startIndex, "'Replace'");
            if (startIndex == DBNull.Value)
                throw new InvalidUseOfNullException("'Replace'");
            int startIndexNumber = CLNG(startIndex);
            if ((startIndexNumber < 1) || (startIndexNumber > MAX_VBSCRIPT_STRING_LENGTH))
                throw new InvalidProcedureCallOrArgumentException("'Replace'");
            string toReplaceWithString = _valueRetriever.STR(toReplaceWith, "'Replace'");
            string toSearchForString = _valueRetriever.STR(toSearchFor, "'Replace'");
            string valueString = _valueRetriever.STR(value, "'Replace'");
#pragma warning disable CA1820 // Test for empty strings using string length
            // The result begins at the start position, as with VBScript (issue #223): Replace("abcdef", "c", "X", 3) is "Xdef", a start after the end ""
            if (startIndexNumber > valueString.Length)
                return "";
            if ((maxNumberOfReplacementsNumber == 0) || (toSearchForString == ""))
                return valueString.Substring(startIndexNumber - 1);
#pragma warning restore CA1820 // Test for empty strings using string length

            // Real work (2017-08-10 DWR: This loops has been rewritten to use a string builder to try to reduce the string allocations - inspired by https://stackoverflow.com/a/244933/3813189)
            StringBuilder sb = new StringBuilder();
            int indexToStartAt = startIndexNumber - 1;
            StringComparison comparison = (compareModeNumber == 0) ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            while ((maxNumberOfReplacementsNumber == -1) || (maxNumberOfReplacementsNumber > 0))
            {
                int index = valueString.IndexOf(toSearchForString, indexToStartAt, comparison);
                if (index == -1)
                    break;

                sb.Append(valueString.AsSpanX(indexToStartAt, index - indexToStartAt));
                sb.Append(toReplaceWithString);
                index += toSearchForString.Length;

                indexToStartAt = index;
                if (maxNumberOfReplacementsNumber != -1)
                    maxNumberOfReplacementsNumber--;
            }
            sb.Append(valueString.AsSpanX(indexToStartAt));
            return sb.ToString();
        }
        public object SPACE(object value)
        {
            object? numberOfSpaces = _valueRetriever.VAL(value, "'Space'");
            if (numberOfSpaces == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int numberOfSpacesNumber;
            if (numberOfSpaces == null)
                numberOfSpacesNumber = 0;
            else
            {
                numberOfSpacesNumber = CLNG(numberOfSpaces, "'Space'");
                if (numberOfSpacesNumber < 0)
                    throw new InvalidProcedureCallOrArgumentException("'Space'");
            }

            return new string(' ', numberOfSpacesNumber);
        }
        public object[] SPLIT(object value) { return SPLIT(value, " "); }
        public object[] SPLIT(object? value, object? delimiter) { return SPLIT(value, delimiter, -1, VBScriptConstants.vbBinaryCompare); }
        public object[] SPLIT(object? value, object? delimiter, object? count) { return SPLIT(value, delimiter, count, VBScriptConstants.vbBinaryCompare); }

        /// <summary>
        /// Split(expression, delimiter, count, compare): count -1 is all substrings, otherwise at most count (the last one has the rest), compare
        /// vbBinaryCompare (0) or vbTextCompare (1); another count or compare is error 5, Null error 94 (issue #284)
        /// </summary>
        public object[] SPLIT(object? value, object? delimiter, object? count, object? compare)
        {
            int countValue = CLNG(NotNull(count, "'Split'"), "'Split'");
            int compareValue = CLNG(NotNull(compare, "'Split'"), "'Split'");
            if ((countValue < -1) || ((compareValue != VBScriptConstants.vbBinaryCompare) && (compareValue != VBScriptConstants.vbTextCompare)))
                throw new InvalidProcedureCallOrArgumentException("'Split'");
            return SPLITCore(value, delimiter, countValue, compareValue == VBScriptConstants.vbTextCompare);
        }

        private object NotNull(object? value, string function)
        {
            object? argument = _valueRetriever.VAL(value, function);
            if (argument == DBNull.Value)
                throw new InvalidUseOfNullException(function);
            return argument!;
        }

        private object[] SPLITCore(object? value, object? delimiter, int count, bool textCompare)
        {
            // Basic input validation
            delimiter = _valueRetriever.VAL(delimiter, "'Split'");
            if (delimiter == DBNull.Value)
                throw new InvalidUseOfNullException("'Split'");
            value = _valueRetriever.VAL(value, "'Split'");
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Split'");

            // Should be fine to translate both values into strings using the standard mechanism (no exception should arise)
            // Note that Empty and blank string are special cases; always return an empty array, NOT an array with a single element (which would seem more logical)
            // - eg. Split(" ", ",") returns an array with a single element " " while Split("", ",") returns an empty array
            string valueString = _valueRetriever.STR(value, "'Split'");
            string delimiterString = _valueRetriever.STR(delimiter, "'Split'");
            if (string.IsNullOrEmpty(valueString))
                return [];
            if ((count == 0) || (delimiterString.Length == 0))
                return (count == 0) ? [] : [valueString];
            var parts = new List<object>();
            int start = 0;
            while ((count == -1) || (parts.Count < count - 1))
            {
                int index = textCompare
                    ? _culture.CompareInfo.IndexOf(valueString, delimiterString, start, CompareOptions.IgnoreCase)
                    : valueString.IndexOf(delimiterString, start, StringComparison.Ordinal);
                if (index < 0)
                    break;
                parts.Add(valueString.Substring(start, index - start));
                start = index + delimiterString.Length;
            }
            parts.Add(valueString.Substring(start));
            return parts.ToArray();
        }
        public object STRCOMP(object string1, object string2) { return STRCOMP(string1, string2, 0); }
        public object STRCOMP(object string1, object string2, object compare) { return ToVBScriptNullable<Int16>(STRCOMP_Internal(string1, string2, compare)); }
        private Int16? STRCOMP_Internal(object? string1, object? string2, object compare)
        {
            // As with VBScript (issue #222): the result is the Integer -1, 0 or 1; compare is 0 (binary, ordinal) or 1 (text, the locale's comparison ignoring case),
            // Null is error 94 and any other value (also True) error 5; a Null string gives Null, Empty is ""
            object? compareValue = _valueRetriever.VAL(compare, "'StrComp'");
            if (compareValue == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            int compareModeCode = (compareValue == null) ? 0 : CLNG(compareValue, "'StrComp'");
            if ((compareModeCode != 0) && (compareModeCode != 1))
                throw new InvalidProcedureCallOrArgumentException("'StrComp'");
            object? value1 = _valueRetriever.VAL(string1, "'StrComp'");
            object? value2 = _valueRetriever.VAL(string2, "'StrComp'");
            if ((value1 == DBNull.Value) || (value2 == DBNull.Value))
                return null;
            string text1 = (value1 == null) ? "" : _valueRetriever.STR(value1);
            string text2 = (value2 == null) ? "" : _valueRetriever.STR(value2);
            int comparison = (compareModeCode == 1)
                ? _culture.CompareInfo.Compare(text1, text2, CompareOptions.IgnoreCase)
                : string.CompareOrdinal(text1, text2);
            return (Int16)Math.Sign(comparison);
        }
        public object TRIM(object? value)
        {
            value = _valueRetriever.VAL(value, "'Trim'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                return DBNull.Value;
            return _valueRetriever.STR(value).Trim(' ');
        }
        public object LTRIM(object? value)
        {
            value = _valueRetriever.VAL(value, "'LTrim'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                return DBNull.Value;
            return _valueRetriever.STR(value).TrimStart(' ');
        }
        public object RTRIM(object? value)
        {
            value = _valueRetriever.VAL(value, "'RTrim'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                return DBNull.Value;
            return _valueRetriever.STR(value).TrimEnd(' ');
        }
        public object LCASE(object? value)
        {
            value = _valueRetriever.VAL(value, "'LCase'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                return DBNull.Value;
#pragma warning disable CA1308
            return _valueRetriever.STR(value).ToLower(CultureInfo.InvariantCulture);
#pragma warning restore CA1308
        }
        public object UCASE(object? value)
        {
            value = _valueRetriever.VAL(value, "'UCase'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                return DBNull.Value;
#pragma warning disable CA1304 // Specify CultureInfo
            return _valueRetriever.STR(value).ToUpper(CultureInfo.InvariantCulture);
#pragma warning restore CA1304 // Specify CultureInfo
        }
        private const string NonEscapedChars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789@*_+-./";
        public object ESCAPE(object? value)
        {
            value = _valueRetriever.VAL(value, "'Escape'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Escape'"); // error 94, as with VBScript (issue #242)

            string valueString = _valueRetriever.STR(value);
#pragma warning disable CA1820 // Test for empty strings using string length
            if (valueString == "")
                return "";
#pragma warning restore CA1820 // Test for empty strings using string length

            StringBuilder sb = new StringBuilder();
            foreach (char c in valueString)
            {
                if (NonEscapedChars.Contains(c, StringComparison.Ordinal))
                {
                    sb.Append(c);
                }
                else if (c <= 0xFF)
                {
                    sb.Append('%');
                    sb.Append(((int)c).ToString("X2", CultureInfo.InvariantCulture));
                }
                else
                {
                    sb.Append("%u");
                    sb.Append(((int)c).ToString("X4", CultureInfo.InvariantCulture));
                }
            }

            return sb.ToString();
        }
        private static int? HexDigitToInt(char digit)
        {
            if (digit >= '0' && digit <= '9')
                return digit - '0';
            if (digit >= 'A' && digit <= 'F')
                return (digit - 'A') + 0xA;
            if (digit >= 'a' && digit <= 'f')
                return (digit - 'a') + 0xA;

            return null;
        }
        public object UNESCAPE(object? value)
        {
            value = _valueRetriever.VAL(value, "'Unescape'");
            if (value == null)
                return "";
            else if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Unescape'"); // error 94, as with VBScript (issue #242)

            string valueString = _valueRetriever.STR(value);
#pragma warning disable CA1820 // Test for empty strings using string length
            if (valueString == "")
                return "";
#pragma warning restore CA1820 // Test for empty strings using string length

            int length = valueString.Length;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < length; i++)
            {
                if (valueString[i] == '%')
                {
                    // Try to parse a %uXXXX sequence
                    if (i + 5 < length && valueString[i + 1] == 'u')
                    {
                        int? digit1 = HexDigitToInt(valueString[i + 2]);
                        int? digit2 = HexDigitToInt(valueString[i + 3]);
                        int? digit3 = HexDigitToInt(valueString[i + 4]);
                        int? digit4 = HexDigitToInt(valueString[i + 5]);

                        if (digit1.HasValue && digit2.HasValue && digit3.HasValue && digit4.HasValue)
                        {
                            sb.Append((char)((digit1 << 12) + (digit2 << 8) + (digit3 << 4) + digit4));
                            i += 5;
                            continue;
                        }
                    }

                    // Try to parse a %XX sequence
                    if (i + 2 < length)
                    {
                        int? digit1 = HexDigitToInt(valueString[i + 1]);
                        int? digit2 = HexDigitToInt(valueString[i + 2]);

                        if (digit1.HasValue && digit2.HasValue)
                        {
                            sb.Append((char)((digit1 << 4) + digit2));
                            i += 2;
                            continue;
                        }
                    }
                }

                // Add the character as-is
                sb.Append(valueString[i]);
            }

            return sb.ToString();
        }
        // - Type comparisons
        public bool ISARRAY(object? value)
        {
            // Use the same approach as for ISEMPTY..
            try
            {
                bool parameterLessDefaultMemberWasAvailable;
                if (!_valueRetriever.TryVAL(value, out parameterLessDefaultMemberWasAvailable, out object? valueVal))
                    return false;
                return (valueVal != null) && valueVal.GetType().IsArray;
            }
#pragma warning disable CA1031 // Do not catch general exception types
            catch (Exception e)
            {
                SETERROR(e);
                return false;
            }
#pragma warning restore CA1031 // Do not catch general exception types
        }
        public bool ISDATE(object value)
        {
            // Use the same basic approach as for ISEMPTY..
            bool swallowAnyError = false;
            try
            {
                bool parameterLessDefaultMemberWasAvailable;
                if (!_valueRetriever.TryVAL(value, out parameterLessDefaultMemberWasAvailable, out object? valueVal))
                    return false;

                // Any error encountered in evaluating the default member (if required to coerce value into a value type) should be recorded with
                // SETERROR, but if the value is not a valid date and an exception is thrown by the DateParser, then that should NOT be recorded
                swallowAnyError = true;
                if (valueVal == null)
                    return false;
                if (valueVal is DateTime)
                    return true;
                if (!(valueVal is string))
                    return false; // only a Date or a string is a date: IsDate(1.5) is False, as IsDate(2) (issue #376)
                DateParser.ForCulture(_culture).Parse(valueVal.ToString(), _culture); // If this doesn't throw an exception then it must be a valid-for-VBScript date string
                return true;
            }
#pragma warning disable CA1031 // Do not catch general exception types
            catch (Exception e)
            {
                if (!swallowAnyError)
                    SETERROR(e);
                return false;
            }
#pragma warning restore CA1031 // Do not catch general exception types
        }
        public bool ISEMPTY(object value)
        {
            try
            {
                // If this can not be coerced into a value type then it can't be Empty, so return false
                bool parameterLessDefaultMemberWasAvailable;
                if (!_valueRetriever.TryVAL(value, out parameterLessDefaultMemberWasAvailable, out object? valueVal))
                {
                    if (value is ScriptDispatchWrapper dw)
                    {
                        return false;//return dw.WrappedObject == null; // value is an object variable containing Nothing, not Empty, BUT lubo checks for null :-))
                    }
                    return false;
                }

                // If it IS a value type, or was manipulated into one, then check for null (aka VBScript's Empty)
                return valueVal == null;
            }
#pragma warning disable CA1031 // Do not catch general exception types
            catch (Exception e)
            {
                // If an exception was raised while evaluating a default member (meaning "value" was not a value but it had a default member that could
                // be investigated.. but an exception was raised within the evaluation of that member) then record the error and return false (as is
                // consistent with VBScript's behaviour)
                SETERROR(e);
                return false;
            }
#pragma warning restore CA1031 // Do not catch general exception types
        }
        public bool ISNULL(object value)
        {
            // Use the same approach as for ISEMPTY..
            try
            {
                bool parameterLessDefaultMemberWasAvailable;
                if (!_valueRetriever.TryVAL(value, out parameterLessDefaultMemberWasAvailable, out object? valueVal))
                    return false;
                return valueVal == DBNull.Value;
            }
#pragma warning disable CA1031 // Do not catch general exception types
            catch (Exception e)
            {
                SETERROR(e);
                return false;
            }
#pragma warning restore CA1031 // Do not catch general exception types
        }
        public bool ISNUMERIC(object value)
        {
            // Use the same basic approach as for ISEMPTY..
            try
            {
                bool parameterLessDefaultMemberWasAvailable;
                if (!_valueRetriever.TryVAL(value, out parameterLessDefaultMemberWasAvailable, out object? valueVal))
                    return false;
                if (valueVal == null)
                    return true; // Empty is identified as numeric in VBScript
                                 // double.TryParse seems to match VBScript's pretty well (see the test cases for more details) with one exception; VBScript will tolerate whitespace between
                                 // a negative sign and the start of the content, so we need to do consider replacements (any "-" followed by whitespace should become just "-")
                if (valueVal is bool)
                    return true; // True is -1 (issue #240)
                if (valueVal is DateTime)
                    return false;
                // "&H10", "$1,000.50", "(1)", "1d2" are numeric, "1e400" is not (issues #240, #241)
                return VBScriptEsqueValueRetriever.TryParseNumberString(valueVal.ToString(), _culture, out double _);
            }
#pragma warning disable CA1031 // Do not catch general exception types
            catch (Exception e)
            {
                SETERROR(e);
                return false;
            }
#pragma warning restore CA1031 // Do not catch general exception types
        }
        public bool ISOBJECT(object value)
        {
            return !(value is System.Reflection.Missing) && !_valueRetriever.IsVBScriptValueType(value); // an omitted argument is VT_ERROR (issue #154)
        }
        public string TYPENAME(object? value)
        {
            if (value == null)
                return "Empty";
            if (value == DBNull.Value)
                return "Null";
            if (IsVBScriptNothing(value))
                return "Nothing";
            if (value is System.Reflection.Missing)
                return "Error"; // an omitted argument (VT_ERROR - issue #154)
            if (value is Delegate)
                return "Object"; // GetRef (issue #256)

            Type type = value.GetType();
            if (type.IsArray && (type.GetElementType() == typeof(Object)))
                return "Variant()";
            if (type.IsArray && (type.GetElementType() is Type elementType) && elementType.IsClass && (elementType != typeof(string)))
                return "Object()"; // an array of objects of a component (VT_ARRAY | VT_DISPATCH, eg. the Fields of ADO's WillChangeField)
            if (_valueRetriever.IsVBScriptValueType(value))
            {
                if (type == typeof(bool))
                    return "Boolean";
                if (type == typeof(byte))
                    return "Byte";
                if (type == typeof(Int16))
                    return "Integer";
                if (type == typeof(Int32))
                    return "Long";
                if (type == typeof(double))
                    return "Double";
                if (type == typeof(DateTime))
                    return "Date";
                if (type == typeof(Decimal))
                    return "Currency";
                return Information.TypeName(value, _culture);
            }

            if (type.IsCOMObject)
            {
                string typeDescriptorClassName = TypeDescriptor.GetClassName(value);
                if (!string.IsNullOrWhiteSpace(typeDescriptorClassName))
                    return typeDescriptorClassName;
            }
            SourceClassNameAttribute? sourceClassName = type.GetCustomAttributes(typeof(SourceClassNameAttribute), inherit: true).OfType<SourceClassNameAttribute>().FirstOrDefault();
            if (sourceClassName != null)
                return sourceClassName.Name;
            VBScriptTypeNameAttribute? typeName = type.GetCustomAttribute<VBScriptTypeNameAttribute>(inherit: false);
            if (typeName != null)
                return typeName.Name;

            // This will always fall through to Object if it finds nothing better along the way
            while (true)
            {
                ComVisibleAttribute? comVisibleAttributeIfAny = type.GetCustomAttributes(typeof(ComVisibleAttribute), inherit: false).OfType<ComVisibleAttribute>().FirstOrDefault();
                if ((comVisibleAttributeIfAny != null) && comVisibleAttributeIfAny.Value)
                    return type.Name;
                type = type.BaseType;
            }
        }
        private static bool HasExplicitParameterLessDefaultMember(Type type)
        {
            static bool IsParameterLess(MemberInfo member) => member switch
            {
                PropertyInfo property => property.CanRead && (property.GetIndexParameters().Length == 0),
                MethodInfo method => method.GetParameters().Length == 0,
                FieldInfo _ => true,
                _ => false
            };

            MemberInfo[] members = type.GetMembers(BindingFlags.Public | BindingFlags.Instance);
            string? defaultMemberName = type.GetCustomAttribute<DefaultMemberAttribute>(inherit: true)?.MemberName;
            return members.Any(m =>
                IsParameterLess(m)
                && (((defaultMemberName != null) && m.Name.Equals(defaultMemberName, StringComparison.Ordinal))
                    || (m.GetCustomAttribute<DispIdAttribute>()?.Value == 0)
                    || (m.GetCustomAttribute<Attributes.IsDefaultAttribute>() != null)));
        }

        public object VARTYPE(object value)
        {
            if (value == null)
                return (short)MyVarEnum.VT_EMPTY; // VarType(Empty) is 0 (an Integer), not the enum name
            if (value is System.Reflection.Missing)
                return (short)MyVarEnum.VT_ERROR; // an omitted argument (issue #154)
            if (value is Delegate)
                return (short)MyVarEnum.VT_DISPATCH; // GetRef: vbObject (issue #256)
            MyVarEnum variantType = IDispatchAccess.GetVariantType(value!);
            if ((variantType == MyVarEnum.VT_DISPATCH) && !((value is ScriptDispatchWrapper wrapper) && (wrapper.WrappedObject == null)))
            {
                // As in VBScript, VarType of an object with a parameter-less default property is the type of its value (eg. VarType(rs("name")) is 8
                // for a text ADODB Field, VarType(CreateObject("ADODB.Connection")) is 8 - verified with cscript, ADO and SQL Server); objects
                // without one (eg. Scripting.Dictionary, VBScript.RegExp) and Nothing are 9 (vbObject)
                object? defaultValue = null;
                bool hasDefaultValue;
                try
                {
                    // Only an explicit default member counts (DispId(0), [DefaultMember] or [IsDefault]) - not the "ToString" fallback that VAL applies
                    // to COM-visible CLR objects (eg. VarType(CreateObject("Scripting.FileSystemObject")) is 9, verified with cscript)
                    hasDefaultValue = (Marshal.IsComObject(value) || HasExplicitParameterLessDefaultMember(value.GetType()))
                        && _valueRetriever.TryVAL(value, out bool parameterLessDefaultMemberWasAvailable, out defaultValue) && parameterLessDefaultMemberWasAvailable;
                }
                catch (ObjectDoesNotSupportPropertyOrMemberException)
                {
                    hasDefaultValue = false;
                    defaultValue = null;
                }
                if (hasDefaultValue)
                    return (defaultValue == null) ? (short)MyVarEnum.VT_EMPTY : (short)VBScriptVariantType(defaultValue);
            }
            return (short)VBScriptVariantType(value);
        }

        /// <summary>
        /// A decimal is the Currency of the script (TypeName is "Currency"): VarType 6, not 14 (issue #235)
        /// </summary>
        private static MyVarEnum VBScriptVariantType(object value)
        {
            return (value is decimal) ? MyVarEnum.VT_CY : IDispatchAccess.GetVariantType(value);
        }

        // - Array functions
        public object ARRAY(params object[] value)
        {
            if (value == null)
                throw new ArgumentNullException(nameof(value));
            return value;
        }
        public void ERASE(object target, Action<object> targetSetter)
        {
            if (targetSetter == null) throw new ArgumentNullException(nameof(targetSetter));
            // ERASE is more like a keyword in VBScript than a function - none of the builtin VBScript functions take arguments by-ref and nearly all of them apply a lot of
            // similar handling to inputs such as raising invalid-use-of-null errors where VBScript Null is not expected and considering parameter-less default properties
            // and function when expected a value type and receiving an object reference. ERASE does not do that; if the target is not an array then it's a type mismatch,
            // doesn't matter whether it's Empty, Null, Nothing, a number, a string, a date, an object reference with a default parameterless property; it's type mismatch!
            // - Note: A "targetSetter" is required to update the array, rather than just taking the target argument as by-ref, since it would be common for translated
            //   code to call "_.ERASE(ref outer.names)", which would be invalid C# code since "ref" cannot be used with property accessors
            if ((target == null) || !target.GetType().IsArray)
                throw new TypeMismatchException("'Erase'");
            targetSetter(VBScriptConstants.UnallocatedArray); // a dynamic array without elements: UBound is error 9 (issue #232)
        }
        /// <summary>
        /// Erase of a fixed-size array (Dim a(2)): its elements are Empty, its size stays (issue #232)
        /// </summary>
        /// <summary>
        /// An assignment to a variable declared as an array (Dim a(2), Dim c()): the value is evaluated, then it is a Type mismatch (issue #232)
        /// </summary>
        public void ASSIGNARRAYVARIABLE(object value, string name) => throw new TypeMismatchException($"an array variable can not be assigned: {name} = {TYPENAME(value)}", null);

        public void ERASEFIXED(object target)
        {
            if (!(target is Array array))
                throw new TypeMismatchException("'Erase'");
            Array.Clear(array, 0, array.Length);
        }
        public void ERASE(object target, params object[] arguments)
        {
            // This variation of ERASE is similarly strict to the one above (target must be an array or it's a type mismatch, no matter what!) but the arguments are then
            // evaluated and interpreted as array index values - if this fails then it's a type mismatch as well. The indices must point at an element in the array that
            // is also an array, that is what will get erased. If the argument count does not match the array rank then it's a subscript-out-of-range failure (this
            // includes the case of zero arguments, which is what "ERASE a()" is translated into - it needs to get to this point at runtime so that the type of
            // "a" can be checked, which determines whether the failure is a type-mismatch or subscript-out-of-range).
            Array? targetArray = target as Array;
            if (targetArray == null)
                throw new TypeMismatchException("'Erase'");
            if ((arguments == null) || (arguments.Length == 0))
                throw new SubscriptOutOfRangeException("'Erase'");
            int[] numericArguments = arguments.Select(a => CLNG(a, "'Erase'")).ToArray();
            if (targetArray.Rank != numericArguments.Length)
                throw new SubscriptOutOfRangeException("'Erase'");
            object elementValue;
            try
            {
                elementValue = targetArray.GetValue(numericArguments);
            }
            catch (Exception e)
            {
                throw new SubscriptOutOfRangeException("'Erase'", e);
            }
            if ((elementValue as Array) == null)
            {
                // The element in the target array must also so be an array since that is what's effectively getting erased
                throw new TypeMismatchException("'Erase'");
            }
            targetArray.SetValue(VBScriptConstants.UnallocatedArray, numericArguments);
        }
        public string JOIN(object value) { return JOIN(value, " "); }
        public string JOIN(object? value, object? delimiter)
        {
            delimiter = _valueRetriever.VAL(delimiter, "'Join'");
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Join'");
            value = _valueRetriever.VAL(value, "'Join'");
            if (delimiter == DBNull.Value)
                throw new InvalidUseOfNullException("'Join'");
            if (value == null)
                throw new TypeMismatchException("'Join'");
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Join'");
            Type valueType = value.GetType();
            if (!valueType.IsArray)
                throw new TypeMismatchException("'Join'");
            int arrayRank = valueType.GetArrayRank();
            if (arrayRank == 0)
                return "";
            else if (arrayRank > 1)
                throw new TypeMismatchException("'Join'");
            return string.Join(
                (delimiter == null) ? "" : _valueRetriever.STR(delimiter),
                ((Array)value)
                    .Cast<object>()
                    .Select(element =>
                    {
                        var elementVal = _valueRetriever.VAL(element, "'Join'");
                        if (elementVal == DBNull.Value)
                            throw new TypeMismatchException("'Join'");
                        return (elementVal == null) ? "" : _valueRetriever.STR(elementVal);
                    })
            );
        }
        public int LBOUND(object value) { return LBOUND(value, 1); }
        public int LBOUND(object? value, object dimension)
        {
            // If both the value and dimension are invalid values, the dimension errors should be raised first (so try to process that value first)
            int dimensionInt = CLNG(dimension, "'LBound'");
            Array? array = _valueRetriever.VAL(value, "'LBound'") as Array;
            if (array == null)
                throw new TypeMismatchException("'LBound'");
            if (ReferenceEquals(array, VBScriptConstants.UnallocatedArray))
                throw new SubscriptOutOfRangeException("'LBound'"); // Dim c() without ReDim, or after Erase (issue #232)
            if ((dimensionInt < 1) || (dimensionInt > array.Rank))
                throw new SubscriptOutOfRangeException("'LBound'");
            return array.GetLowerBound(dimensionInt - 1); // Note: VBScript uses one-based a dimension value here while C# is zero-based, hence the -1
        }
        public int UBOUND(object value) { return UBOUND(value, 1); }
        public int UBOUND(object value, object dimension)
        {
            // If both the value and dimension are invalid values, the dimension errors should be raised first (so try to process that value first)
            int dimensionInt = CLNG(dimension, "'UBound'");
            Array? array = _valueRetriever.VAL(value, "'UBound'") as Array;
            if (array == null)
                throw new TypeMismatchException("'UBound'");
            if (ReferenceEquals(array, VBScriptConstants.UnallocatedArray))
                throw new SubscriptOutOfRangeException("'UBound'"); // Dim c() without ReDim, or after Erase (issue #232)
            if ((dimensionInt < 1) || (dimensionInt > array.Rank))
                throw new SubscriptOutOfRangeException("'UBound'");
            return array.GetUpperBound(dimensionInt - 1); // Note: VBScript uses one-based a dimension value here while C# is zero-based, hence the -1
        }
        // - Date functions
        public DateTime NOW() { return DateTime.Now; }
        public DateTime DATE() { return DateTime.Now.Date; }
        public DateTime TIME() { return new DateTime(DateTime.Now.TimeOfDay.Ticks); }
        public object DATEADD(object? interval, object? number, object? value)
        {
            // DateAdd seems to be an usual functions - it ignores fractions in "number" rather than rounding them (so adding 101, 101.5 or 101.9 is the same as adding 101).
            // It's also unusual in that it won't overflow for enormous numeric values, it always falls back to an invalid-procedure-call-or-argument error (if the number
            // would result in an unrepresentable date). On top of this, it doesn't validate all of its arguments before considering any work - DateAdd("x", "y", Null)
            // returns Null, despite the fact that the "interval" and "number" arguments are nonsense; DateAdd("x", "y", Now()) would result in a type-mismatch error.
            value = _valueRetriever.VAL(value, "'DateAdd'");
            if (value == DBNull.Value)
                return DBNull.Value; // Don't even check the other arguments if we got a Null value argument
            DateTime dateValue = CDATECore(value, "'DateAdd'");
            // The MSDN documentation (for VBA, but which is the closest I could find: https://msdn.microsoft.com/en-us/library/aa262710%28v=vs.60%29.aspx) says that "If
            // number isn't a Long value, it is rounded to the nearest whole number before being evaluated." However, testing with VBScript shows this not to be the case.
            // For example, adding (for any interval) 103, 103.1, 103.5 or 103.9 all have the same effect, as do adding 102, 102.1, 102.5 or 102.9, which indicates that
            // the fractional part of the number is being ignored, not rounded. Pushing the limits shows that 1.999999999999999 (15x 9s) will result in 1 being added while
            // 1.9999999999999999 (16x 9s) will result in 2 being added. With 10.9999 it's still 15 vs 16 9s where it changes (from 10 to 11), while with 100.999 it's
            // 14 vs 15 9s. This is consistent with double precision in .net and using CDBL_Precise and then truncating the value will achieve the same effect.
            // - On top of this, if the number lies outside the Int32 range ("Long" in VBScript), then it initially looks like it rolls over.. but actually it just rolls
            //   over and gets stuck at Int32.MinValue; for example any of the following number values will result in the same as if -2147483648 (Int32.MinValue) had been
            //   specified as the number argument: 2147483648 (Int32.MaxValue + 1), 21474836470 (Int32.MaxValue * 10), 1844674407370955161500 (UInt64.MaxValue * 10)
            int intNumber;
            double doubleNumber = Math.Truncate(CDBL_Precise(number, "'DateAdd'"));
            if ((doubleNumber < int.MinValue) || (doubleNumber > int.MaxValue))
                intNumber = int.MinValue;
            else
                intNumber = (int)doubleNumber;
            interval = _valueRetriever.VAL(interval, "'DateAdd'");
            if (interval == DBNull.Value)
                throw new InvalidUseOfNullException("'DateAdd'");
            string? intervalString = interval as string;
            if (intervalString == null)
                throw new InvalidProcedureCallOrArgumentException("'DateAdd'");
            Func<DateTime, int, DateTime> dateManipulator;
#pragma warning disable CA1308
            switch (intervalString.ToLower(CultureInfo.InvariantCulture)) // Interval matching is case-insensitive in VBScript (it won't allow leading or trailing whitespace, though)
#pragma warning restore CA1308
            {
                default:
                    throw new InvalidProcedureCallOrArgumentException("'DateAdd'");
                case "yyyy":
                    dateManipulator = (date, increment) => date.AddYears(increment);
                    break;
                case "q":
                    dateManipulator = (date, increment) => date.AddMonths(increment * 3); // quarter
                    break;
                case "m":
                    dateManipulator = (date, increment) => date.AddMonths(increment);
                    break;
                case "ww":
                    dateManipulator = (date, increment) => date.AddDays(increment * 7); // week
                    break;
                case "y":
                case "d":
                case "w":
                    // Any of "y" (Day of year), "d" (Day) or "w" (weekday) may be used to alter the date, apparently, according to an MSDN article (but this also says that fractional number
                    // values are rounded to the NEAREST whole number, which they aren't, so what does it know.. https://msdn.microsoft.com/en-us/library/aa262710%28v=vs.60%29.aspx). Presumably
                    // these three values are all supported for consistency with related functions such as DATEPART, where the three values will NOT act the same)
                    dateManipulator = (date, increment) => date.AddDays(increment);
                    break;
                case "h":
                    dateManipulator = (date, increment) => date.AddHours(increment);
                    break;
                case "n":
                    dateManipulator = (date, increment) => date.AddMinutes(increment); // This is minutes since "m" is used for months (and don't differentiate between "M" and "m", unlike .net)
                    break;
                case "s":
                    dateManipulator = (date, increment) => date.AddSeconds(increment);
                    break;
            }
            try
            {
                dateValue = dateManipulator(dateValue, intNumber);
            }
            catch (Exception e)
            {
                throw new InvalidProcedureCallOrArgumentException("'DateAdd'", e);
            }
            if ((dateValue < VBScriptConstants.EarliestPossibleDate) || (dateValue.Date > VBScriptConstants.LatestPossibleDate.Date))
                throw new InvalidProcedureCallOrArgumentException("'DateAdd'");
            return dateValue;
        }
        public object DATEDIFF(object interval, object date1, object date2) => DATEDIFF(interval, date1, date2, VBScriptConstants.vbSunday, 1);

        public object DATEDIFF(object interval, object date1, object date2, object firstDayOfWeek) => DATEDIFF(interval, date1, date2, firstDayOfWeek, 1);

        /// <summary>
        /// DateDiff(interval, date1, date2, [firstdayofweek], [firstweekofyear]) - the number of interval boundaries between the dates (issues #253, #255):
        /// yyyy, q, m by the calendar, y and d days, w whole weeks, ww the first days of the week, h, n, s; a Long (a Double beyond its range),
        /// Null if a date is Null; another interval or firstdayofweek is error 5
        /// </summary>
        public object DATEDIFF(object interval, object date1, object date2, object firstDayOfWeek, object firstWeekOfYear)
        {
            object? intervalValue = _valueRetriever.VAL(interval, "'DateDiff'");
            if (intervalValue == DBNull.Value)
                throw new InvalidUseOfNullException("'DateDiff'");
            string intervalText = _valueRetriever.STR(intervalValue, "'DateDiff'").ToUpperInvariant();
            object? value1 = _valueRetriever.VAL(date1, "'DateDiff'");
            object? value2 = _valueRetriever.VAL(date2, "'DateDiff'");
            int firstDay = FirstDayOfWeek(firstDayOfWeek, "'DateDiff'");
            object? weekOfYear = _valueRetriever.VAL(firstWeekOfYear, "'DateDiff'");
            if (weekOfYear == DBNull.Value)
                throw new InvalidUseOfNullException("'DateDiff'");
            if ((value1 == DBNull.Value) || (value2 == DBNull.Value))
                return DBNull.Value;
            DateTime d1 = ToClosestSecond(CDATECore(value1, "'DateDiff'")); // the dates as they are shown (issue #401)
            DateTime d2 = ToClosestSecond(CDATECore(value2, "'DateDiff'"));

            long days = (long)(d2.Date - d1.Date).TotalDays;
            long difference;
            switch (intervalText)
            {
                case "YYYY":
                    difference = d2.Year - d1.Year;
                    break;
                case "Q":
                    difference = ((d2.Year * 4L) + ((d2.Month - 1) / 3)) - ((d1.Year * 4L) + ((d1.Month - 1) / 3));
                    break;
                case "M":
                    difference = ((d2.Year * 12L) + d2.Month) - ((d1.Year * 12L) + d1.Month);
                    break;
                case "Y":
                case "D":
                    difference = days;
                    break;
                case "W":
                    difference = days / 7; // whole weeks (towards zero)
                    break;
                case "WW":
                    difference = (StartOfWeek(d2, firstDay) - StartOfWeek(d1, firstDay)).Days / 7;
                    break;
                case "H":
                    difference = (days * 24) + (d2.Hour - d1.Hour);
                    break;
                case "N":
                    difference = (((days * 24) + (d2.Hour - d1.Hour)) * 60) + (d2.Minute - d1.Minute);
                    break;
                case "S":
                    difference = (((((days * 24) + (d2.Hour - d1.Hour)) * 60) + (d2.Minute - d1.Minute)) * 60) + (d2.Second - d1.Second);
                    break;
                default:
                    throw new InvalidProcedureCallOrArgumentException($"'DateDiff' (interval '{intervalText}')");
            }
            return ((difference >= int.MinValue) && (difference <= int.MaxValue)) ? (object)(int)difference : (double)difference;
        }

        private static DateTime StartOfWeek(DateTime date, int firstDayOfWeek)
        {
            int dayOfWeek = (int)date.DayOfWeek + 1; // 1 is Sunday, as VBScript
            return date.Date.AddDays(-((dayOfWeek - firstDayOfWeek + 7) % 7));
        }

        /// <summary>
        /// The firstdayofweek argument: 1 (vbSunday) - 7 (vbSaturday), 0 the first day of the week of the system; another value is error 5, Null error 94
        /// </summary>
        private int FirstDayOfWeek(object firstDayOfWeek, string function)
        {
            object? value = _valueRetriever.VAL(firstDayOfWeek, function);
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException(function);
            int day = CLNG(value, function);
            if (day == VBScriptConstants.vbUseSystemDayOfWeek)
                day = (int)_culture.DateTimeFormat.FirstDayOfWeek + 1;
            if ((day < 1) || (day > 7))
                throw new InvalidProcedureCallOrArgumentException(function);
            return day;
        }
        public object DATESERIAL(object year, object month, object day)
        {
            // As VBScript (verified with cscript - issue #238): months outside of 1-12 carry into the year (DateSerial(2020, 0, 1) is December 2019), then a year of
            // two digits is in the two-digit year window of the system (eg. 1950-2049; a negative year counts back from 2000 - DateSerial(99, 14, 10) is 2/10/100 since the
            // month makes the year 100 first), the day is counted from the first of the month (day 0 is the last day of the month before, day 32 one in the
            // month after); a date outside of the years 100-9999 is error 5
            int numericYear = CLNG(year);
            int numericMonth = CLNG(month);
            int numericDay = CLNG(day);

            int yearsFromMonths = (int)Math.Floor((numericMonth - 1) / 12.0);
            numericYear += yearsFromMonths;
            numericMonth -= yearsFromMonths * 12;
            if ((numericYear >= 0) && (numericYear <= 99))
                numericYear = _culture.Calendar.ToFourDigitYear(numericYear); // the two-digit year window of the system (2029 or 2049)
            else if (numericYear < 0)
                numericYear += 2000;
            if ((numericYear < 100) || (numericYear > 9999))
                throw new InvalidProcedureCallOrArgumentException("'DateSerial'");

            double days = new DateTime(numericYear, numericMonth, 1).ToOADate() + (numericDay - 1.0);
            if ((days < VBScriptConstants.EarliestPossibleDate.ToOADate()) || (days > VBScriptConstants.LatestPossibleDate.ToOADate()))
                throw new InvalidProcedureCallOrArgumentException("'DateSerial'");
            return DateTime.FromOADate(days);
        }
        public DateTime DATEVALUE(object? value)
        {
            // In summary, this will do a subset of the processing of CDATE (it will accept a DateTime or a parse-able string, but not a numeric value such as 123.45) and return only the date:
            //   "The reasons for using DateValue and TimeValue to convert a string instead of CDate may not be immediately obvious. Consider the example above. CDate is creating a Date value for the entire supplied
            //    string.  DateValue and TimeValue will allow you to create Date values containing only the specified portion of the string while ignoring the rest."
            // - http://www.aspfree.com/c/a/windows-scripting/working-with-dates-and-times-in-vbscript/
            value = _valueRetriever.VAL(value, "'DateValue'");
            if (value == null)
                throw new TypeMismatchException("'DateValue'");
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            DateTime dateValue;
            if (value is DateTime)
                dateValue = (DateTime)value;
            else
            {
                try
                {
                    dateValue = DateParser.ForCulture(_culture).Parse(value.ToString(), _culture);
                }
                catch (Exception e)
                {
                    throw new TypeMismatchException("'DateValue'", e);
                }
            }
            return ToClosestSecond(dateValue).Date; // rounded to the second first: 23:59:59.6 is the next day (issue #401)
        }
        public DateTime TIMESERIAL(object hours, object minutes, object seconds)
        {
            short secondsAsNumber = CINT(seconds, "'TimeSerial'");
            short minutesAsNumber = CINT(minutes, "'TimeSerial'");
            short hoursAsNumber = CINT(hours, "'TimeSerial'");

            minutesAsNumber += GetQuantityAtNextLargestUnit(ref secondsAsNumber, 60);
            hoursAsNumber += GetQuantityAtNextLargestUnit(ref minutesAsNumber, 60);
            short days = GetQuantityAtNextLargestUnit(ref hoursAsNumber, 24);

            // I have no idea what the original VBScript library authors must have been thinking when they wrote their code, I've just tried to work out an algorithm
            // that matches their results. The first oddity is that (2, 0, 0) and (-2, 0, 0) both return the same value, as if the "-" from -2 is ignored. However,
            // (2, 1, 0) and (-2, 1, 0) do NOT return the same, so the "-" clearly isn't ignore; the first returns is interpreted as "02:01:00" while the second as
            // "01:59:00" as if it flipped the signs and decided to treat it as (2, -1, 0). This sign-flipping-for-negative-values seems to work for every set of
            // values that I've put at it (including large positive and negative minutes and seconds values, such as +/-8000). Note that it seems to be the first
            // non-zero term that triggers the sign-flipping if it is negative, not just the hours values; for example (0, 13, 20) and (0, -13, -20) both return
            // the same result (1899-12-30 00:13:20). To make it even crazier, it is the first non-zero term AFTER values have been shifted around in order to
            // ensure that the seconds and minutes values are smaller than sixty - for example, (2, 0, -8000) is adjusted by realising that -8000s is the same
            // as -2h, -13m and -20s and so the hours value is cancelled out (2 - 2), leaving the three time values as (0, -13, -20) and so the final result
            // from VBScript is 1899-12-30 00:13:20.
            short[] nonZeroTermsInDescendingMagnitude = new[] { days, hoursAsNumber, minutesAsNumber, secondsAsNumber }.Where(value => value != 0).ToArray();
            int multiplier = (nonZeroTermsInDescendingMagnitude.Length != 0 && (nonZeroTermsInDescendingMagnitude.First() < 0)) ? -1 : 1;
            return VBScriptConstants.ZeroDate
                .AddDays(days)
                .AddHours(hoursAsNumber * multiplier)
                .AddMinutes(minutesAsNumber * multiplier)
                .AddSeconds(secondsAsNumber * multiplier);
        }
        private static short GetQuantityAtNextLargestUnit(ref short value, short numberInNextUnit)
        {
            short valueOfNextUnit = (value > 0) ? (short)Math.Floor(value / (double)numberInNextUnit) : (short)Math.Ceiling(value / (double)numberInNextUnit);
            value = (short)(value - (valueOfNextUnit * numberInNextUnit));
            return valueOfNextUnit;
        }
        public DateTime TIMEVALUE(object? value)
        {
            // In summary, this will do a subset of the processing of CDATE (it will accept a DateTime or a parse-able string, but not a numeric value such as 123.45) and return only the time component:
            //   "The reasons for using DateValue and TimeValue to convert a string instead of CDate may not be immediately obvious. Consider the example above. CDate is creating a Date value for the entire supplied
            //    string.  DateValue and TimeValue will allow you to create Date values containing only the specified portion of the string while ignoring the rest."
            // - http://www.aspfree.com/c/a/windows-scripting/working-with-dates-and-times-in-vbscript/
            value = _valueRetriever.VAL(value, "'TimeValue'");
            if (value == null)
                throw new TypeMismatchException("'TimeValue'");
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'Null'");
            DateTime dateValue;
            if (value is DateTime)
                dateValue = (DateTime)value;
            else
            {
                try
                {
                    dateValue = DateParser.ForCulture(_culture).Parse(value.ToString(), _culture);
                }
                catch (Exception e)
                {
                    throw new TypeMismatchException("'TimeValue'", e);
                }
            }
            // VBScript represents times by taking its "zero date" and adding hours / minutes / seconds to it
            return VBScriptConstants.ZeroDate.Add(ToClosestSecond(dateValue).TimeOfDay); // rounded to the second first, as VBScript (issue #401)
        }
        public object DAY(object? value)
        {
            value = _valueRetriever.VAL(value, "'Day'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            return (Int16)ToClosestSecond(CDATECore(value, "'Day'")).Day; // an Integer (issue #241)
        }
        public object MONTH(object? value)
        {
            value = _valueRetriever.VAL(value, "'Month'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            return (Int16)ToClosestSecond(CDATECore(value, "'Month'")).Month; // an Integer (issue #241)
        }
        public object YEAR(object? value)
        {
            value = _valueRetriever.VAL(value, "'Year'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            return (Int16)ToClosestSecond(CDATECore(value, "'Year'")).Year; // an Integer (issue #241)
        }
        public object WEEKDAY(object value)
        {
            return WEEKDAY(value, VBScriptConstants.vbSunday);
        }
        public object WEEKDAY(object? value, object firstDayOfWeek)
        {
            value = _valueRetriever.VAL(value, "'Weekday'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            DateTime date = ToClosestSecond(CDATECore(value, "'Weekday'"));

            // NOTE: VBScript weekdays go from Sunday (1) to Saturday (7) (unless overriden by firstDayOfWeek), while .NET DayOfWeek goes from Sunday (0) to Saturday (6)
            int vbsFirstDayOfWeek = CLNG(firstDayOfWeek, "'Weekday'");
            if (vbsFirstDayOfWeek < 0 || vbsFirstDayOfWeek > 7)
                throw new InvalidProcedureCallOrArgumentException("'Weekday'");
            if (vbsFirstDayOfWeek == VBScriptConstants.vbUseSystemDayOfWeek)
                vbsFirstDayOfWeek = (int)_culture.DateTimeFormat.FirstDayOfWeek + 1;

            return (Int16)((((int)date.DayOfWeek + (8 - vbsFirstDayOfWeek)) % 7) + 1); // an Integer (issue #241)
        }
        public object WEEKDAYNAME(object value) { return WEEKDAYNAME(value, abbreviate: false); }
        public object WEEKDAYNAME(object value, object abbreviate) { return WEEKDAYNAME(value, abbreviate, firstDayOfWeek: VBScriptConstants.vbSunday); }
        public object WEEKDAYNAME(object value, object abbreviate, object firstDayOfWeek)
        {
            int numericValue = CLNG(value, "'WeekdayName'");
            if ((numericValue < 1) || (numericValue > 7))
                throw new InvalidProcedureCallOrArgumentException($"'WeekdayName' ({numericValue} is not 1 to 7)");

            bool booleanAbbreviate = !(abbreviate is System.Reflection.Missing) && CBOOL(abbreviate, "'WeekdayName'"); // omitted: False (issue #284) // TODO: Ensure that this behaviour is correct (including errors) and ensure evaluate arguments in correct order

            // the day numbers count from firstdayofweek: WeekdayName(1, False, vbMonday) is "Monday" (issue #255)
            int numericFirstDayOfWeek = FirstDayOfWeek(firstDayOfWeek, "'WeekdayName'");
            int sundayBasedDay = ((numericValue + numericFirstDayOfWeek - 2) % 7) + 1;

            // The first day in January 2017 is Sunday and VBScript treats day 1 as Sunday, so we can just take our 1-7 range and use that as the day number in Jan 2017
            // (then we take the name of the day for the generated date and we're all done)
            return new DateTime(2017, 1, sundayBasedDay).ToString(booleanAbbreviate ? "ddd" : "dddd", _culture); // the names of the locale (SetLocale)
        }
        public object HOUR(object? value)
        {
            value = _valueRetriever.VAL(value, "'Hour'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            return (Int16)ToClosestSecond(CDATECore(value, "'Hour'")).Hour; // an Integer (issue #241)
        }
        public object MINUTE(object? value)
        {
            value = _valueRetriever.VAL(value, "'Minute'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            return (Int16)ToClosestSecond(CDATECore(value, "'Minute'")).Minute; // an Integer (issue #241)
        }
        public object SECOND(object? value)
        {
            value = _valueRetriever.VAL(value, "'Second'");
            if (value == DBNull.Value)
                return DBNull.Value; // This is special case is the only real difference between the logic here and in CDATE
            return (Int16)ToClosestSecond(CDATECore(value, "'Second'")).Second; // an Integer (issue #241)
        }
        private static DateTime ToClosestSecond(DateTime value) => DateParser.ToClosestSecond(value);
        // - Object creation
        public object CREATEOBJECT(object value)
        {
            string classProgId = _valueRetriever.STR(value);
            if (string.IsNullOrEmpty(classProgId))
                throw new InvalidOperationException("object id:" + value);
            return CREATEOBJECTCore(classProgId, optionalMonikerValues: null);
        }

        private object CREATEOBJECTCore(string classProgId, string? optionalMonikerValues)
        {
            // Creates a new instance of the specified COM object
            // => Set obj = CreateObject("Excel.Application") → always starts a new Excel process
            // => for files: Cannot open persisted objects from file
            // => Works as long as the ProgID is valid
            // Automating applications by starting fresh

            if (string.IsNullOrEmpty(classProgId))
                throw new ArgumentException("object prog-id cannot be null or empty.", nameof(classProgId));
            if (_objectCreateFactories.TryGetValue(classProgId, out Func<string?, object> objectFactory))
                return objectFactory(optionalMonikerValues);
            if ((SafeSubset?.Invoke() == true) && !SafeForScriptingProgIds.Contains(classProgId) && (_runtimeHost.TryGetRuntimeHostService<IHostObjectFactoryHostService>()?.TryGetObjectFactoryRegistration(classProgId) == null))
                throw ActiveXComponentCantCreateObjectException.ForProgId(classProgId, $"CreateObject(\"{classProgId}\"): the object is not safe for scripting (ScriptControl.UseSafeSubset)");

            try
            {
                IHostObjectFactoryHostService? objectFactories = _runtimeHost.TryGetRuntimeHostService<IHostObjectFactoryHostService>();
                if (objectFactories != null)
                {
                    Func<IRuntimeHost, object>? creator = objectFactories.TryGetObjectFactoryRegistration(classProgId);
                    if (creator != null)
                    {
                        return (IReflect)creator(_runtimeHost);
                    }
                }

                // Built-in objects: used only when neither RegisterObjectCreateFactory nor the host's IHostObjectFactoryHostService provides the
                // ProgID, so they just work and can still be overridden (see issue #50)
                object? builtInObject = TryCreateBuiltInObject(classProgId);
                if (builtInObject != null)
                    return builtInObject;

                // The host's COM activation (eg. registered COM classes, opt-in) comes last, so built-ins and factories win (issue #103)
                object? comObject = _runtimeHost.TryGetRuntimeHostService<IHostComActivationHostService>()?.TryCreateObject(classProgId);
                if (comObject != null)
                    return comObject;

                // Error 429 as with Windows VBScript (issue #103)
                throw ActiveXComponentCantCreateObjectException.ForProgId(
                    classProgId,
                    $"CreateObject(\"{classProgId}\"): no object factory is registered for this ProgID (register one with RegisterObjectCreateFactory, an {nameof(IHostObjectFactoryHostService)} or an {nameof(IHostComActivationHostService)})");
            }
            catch (Exception ex) when (!(ex is ActiveXComponentCantCreateObjectException))
            {
                throw new InvalidOperationException($"Failed to create com object for '{classProgId}'", ex);
            }
        }

        public object GETOBJECT(object path, object value)
        {
            return GETOBJECTCore(path, value);
        }
        public object GETOBJECT(object value)
        {
            return GETOBJECTCore(null, value);
        }
        private object GETOBJECTCore(object? unused, object value)
        {
            if (SafeSubset?.Invoke() == true)
                throw ActiveXComponentCantCreateObjectException.ForProgId("GetObject", "GetObject: not in the safe subset (ScriptControl.UseSafeSubset)"); // as MSScriptControl
            // Retrieves an existing instance of a running object, or loads from a file
            // => Set obj = GetObject(, "Excel.Application") → attaches to an already running Excel
            // => Can open objects stored in files (e.g., GetObject("C:\MyDoc.doc"))
            // => Fails if no instance exists and no file is specified (Run-time error 429)
            // Controlling or reusing an already running application instance
            // Designed to bind to system services via monikers not ProgId (progid is for CreateObject)
            // Samples:
            //   "winmgmts:"
            //   "winMgmts::Win32_scheduledJob"
            //   "winMgmts:{impersonationLevel=impersonate}!\\" & strComputer & "\Root\CIMv2:Win32_ScheduledJob""
            //   "LDAP:"
            //   "IIS:"

            /*
            A moniker is a COM naming string that tells Windows how to bind to an object or service.
            It:
            - Often ends with a colon :
            - Can include a path or server info

            Examples of Monikers
              GetObject("winmgmts:")
              GetObject("LDAP://CN=Users,DC=domain,DC=com")
              GetObject("IIS://localhost/W3SVC")

            File moniker:
                Set obj = GetObject("C:\Windows\System32\notepad.exe")
                Set obj = GetObject(".\MyComObject.dll")
             */
            string valueText = _valueRetriever.STR(value, $"'{nameof(GETOBJECT)}'");
            // ADSI: "LDAP://RootDSE", "LDAP://CN=..", "GC://.." - the directory of the host
            if (valueText.StartsWith("LDAP:", StringComparison.OrdinalIgnoreCase) || valueText.StartsWith("GC:", StringComparison.OrdinalIgnoreCase))
                return Components.ScriptonADsObject.Bind(_runtimeHost, valueText);

            string[] tokens = valueText.Split([':'], StringSplitOptions.RemoveEmptyEntries);

            if (tokens[0].Length == 1) // C:\\
                throw new InvalidOperationException("Local file moniker not supported:" + valueText);

            if (valueText.StartsWith('\\', StringComparison.Ordinal)) // \\192.01.01.01\sharedfiles\
                throw new InvalidOperationException("Shared file moniker not supported:" + valueText);

            string? progid = TryResolveMonikerName(tokens[0]);
            if (progid == null)
            {
                return CREATEOBJECTCore(valueText, null);
                //throw new InvalidOperationException($"Unsupported moniker name: '{tokens[0]}'");
            }

            string optionalMonikerValues = valueText.Substring(tokens[0].Length + 1); // after "name:"
            object monikerObject = CREATEOBJECTCore(progid, optionalMonikerValues);
            if (monikerObject is Components.ScriptonSWbemLocator locator)
                return locator.BindToPath(optionalMonikerValues); // winmgmts: - the server and the namespace of the moniker
            IMyMoniker moniker = (IMyMoniker)monikerObject;
            Guid riid = Guid.Empty;
            object bindedInstance = moniker.BindToObject(null, null, ref riid);
            return bindedInstance;

            //if (tokens.Length == 1)
            //{
            //}
            //else
            //{
            //    //IMyMoniker svc = (IMyMoniker)unbindedInstance;
            //    //return unbindedInstance;
            //    throw new NotImplementedException($"{valueText} > {optionalMonikerValues}");
            //}
        }

        private static FrozenDictionary<string, string> _monikerToProgIdMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
            { "winmgmts", "WbemScripting.SWbemLocator"}
        }.ToFrozenDictionary();
        private static string? TryResolveMonikerName(string monikerName)
        {
            return _monikerToProgIdMap.TryGetValue(monikerName, out string? progid) ? progid : null;
        }


        // The code that is known when the script is translated is translated with the script (issue #256); code of the run time is not implemented
        // yet. Execute / ExecuteGlobal of a value that is not a string (Empty, Null, a number) is a Type mismatch, Execute "" does nothing; Eval(Empty)
        // is Empty (as Windows VBScript)
        public object STATEMENTCALL(object? context) => new StatementCallContext(context);

        public void CALLSTATEMENT(object value)
        {
            // Nothing and the values that are not objects: Type mismatch (verified with cscript - issue #328)
            if ((value is ScriptDispatchWrapper nothing) && (nothing.WrappedObject == null))
                throw new TypeMismatchException("");
            if (value is Delegate)
            {
                _valueRetriever.VAL(value); // a GetRef procedure: it runs
                return;
            }
            MyVarEnum variantType;
            try
            {
                variantType = IDispatchAccess.GetVariantType(value);
            }
            catch (NotSupportedException)
            {
                variantType = MyVarEnum.VT_DISPATCH; // another .NET object: as an object
            }
            if (variantType != MyVarEnum.VT_DISPATCH)
                throw new TypeMismatchException("");
            // an object: its parameter-less default member runs - without one: Object doesn't support this property or method
            if (!_valueRetriever.TryVAL(value, out bool parameterLessDefaultMemberWasAvailable, out object? _) || !parameterLessDefaultMemberWasAvailable)
                throw new ObjectDoesNotSupportPropertyOrMemberException("");
        }

        public object EVAL(object value) => EVAL(null, value);
        public object EXECUTE(object value) => EXECUTE(null, value);
        public object EXECUTEGLOBAL(object value) => ExecuteCode(null, value, "ExecuteGlobal")!;

        public object EVAL(Scopes.IScriptScope? callingScope, object value)
        {
            if (value == null)
                return null!;
            if ((callingScope == null) || (ScriptChunkRunner == null))
                throw new NotImplementedException("Dynamic script evaluation. Code:" + value);
            if ((value is string code) && string.IsNullOrWhiteSpace(code))
                throw new SyntaxError("'Eval' (no expression)"); // Eval("") is error 1002, as with VBScript - it was 450 (issue #422 F43)
            return ScriptChunkRunner.Evaluate(this, callingScope, (value as string) ?? CSTR(value))!;
        }

        public object EXECUTE(Scopes.IScriptScope? callingScope, object value) => ExecuteCode(callingScope, value, "Execute")!;

        public object EXECUTEGLOBAL(Scopes.IGlobalScriptScope globalScope, object value) => ExecuteCode(globalScope, value, "ExecuteGlobal")!;

        private object? ExecuteCode(Scopes.IScriptScope? scope, object value, string statementName)
        {
            if (!(value is string code))
                throw new TypeMismatchException("'" + statementName + "'");
            if (string.IsNullOrWhiteSpace(code))
                return null;
            if ((scope == null) || (ScriptChunkRunner == null))
                throw new NotImplementedException("Dynamic script execution. Code:" + code); // "script in script" (in a procedure: not yet - issue #256)
            ScriptChunkRunner.Execute(this, scope, code);
            return null;
        }

        /// <summary>
        /// Translates, compiles and runs code of the run time (issue #256) - the engine (ScriptControl) sets it
        /// </summary>
        internal ScriptControlSupport.ScriptChunkRunner? ScriptChunkRunner { get; set; }
        // - Misc
        public object GETREF(object value) => throw new InvalidProcedureCallOrArgumentException("'GetRef' (the procedures of the script are not known)");

        /// <summary>
        /// GetRef("Name"): a reference to a Function or Sub of the script (the translation passes the object of the script as scriptProcedures) - a
        /// delegate that the script calls as f(args), also with ByRef arguments; another name is error 5, Null error 13 (issue #256)
        /// </summary>
        public object GETREF(object value, object scriptProcedures)
        {
            if (scriptProcedures == null)
                throw new ArgumentNullException(nameof(scriptProcedures));
            object? nameValue = _valueRetriever.VAL(value, "'GetRef'");
            if (nameValue == DBNull.Value)
                throw new TypeMismatchException("'GetRef'");
            string name = _valueRetriever.STR(nameValue, "'GetRef'");
            string translatedName = ((name.Length > 0) && (_valueRetriever is VBScriptEsqueValueRetriever retriever)) ? retriever.RewriteName(name) : name; // "Add" is the C# method @Add, its name "Add" (issue #422 F49)
            MethodInfo? procedure = scriptProcedures.GetType()
                .GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
                .FirstOrDefault(m => !m.IsSpecialName && string.Equals(m.Name, translatedName, StringComparison.OrdinalIgnoreCase));
            if (procedure == null)
            {
                // a procedure that code of the run time defined (ExecuteGlobal "Sub P ..") - its delegate (#256)
                if ((scriptProcedures is GlobalReferencesBase script) && (name.Length > 0) && (script.GetVariableValue(name) is Delegate defined))
                    return defined;
                throw new InvalidProcedureCallOrArgumentException("'GetRef'");
            }

            // a delegate with the parameters of the procedure (object, or ByRef object) - DynamicInvoke writes ByRef values back into the arguments
            System.Linq.Expressions.ParameterExpression[] parameters = procedure.GetParameters()
                .Select(p => System.Linq.Expressions.Expression.Parameter(p.ParameterType, p.Name))
                .ToArray();
            System.Linq.Expressions.Expression call = System.Linq.Expressions.Expression.Call(System.Linq.Expressions.Expression.Constant(scriptProcedures), procedure, parameters);
            return System.Linq.Expressions.Expression.Lambda(call, parameters).Compile();
        }
        public object LETREF(object procedure) => (procedure is Delegate reference) ? new ScriptProcedureReference(reference) : VAL(procedure)!;

        // InputBox(prompt[, title[, default]]) - one overload per number of arguments: the translation matches the built-in function by it
        public object INPUTBOX(object prompt) => INPUTBOXCore(prompt, null, null);
        public object INPUTBOX(object prompt, object title) => INPUTBOXCore(prompt, title, null);
        public object INPUTBOX(object prompt, object title, object defaultValue) => INPUTBOXCore(prompt, title, defaultValue);

        private string INPUTBOXCore(object prompt, object? title, object? defaultValue)
        {
            DenyUIUnlessAllowed("'InputBox'");
            // If the user clicks OK or presses ENTER, the InputBox function returns whatever is in the text box.
            // If the user clicks Cancel, it returns a zero-length string ("").
            // he maximum length of prompt is approximately 1024 characters.
            string promptText = _valueRetriever.TryRetrieveStringOrEmpty(prompt);
            string? titleText = _valueRetriever.TryRetrieveStringOrEmpty(title);
            string? defaultText = _valueRetriever.TryRetrieveStringOrEmpty(defaultValue);

            IHostInputBoxHostService svc = _runtimeHost.TryGetRuntimeHostService<IHostInputBoxHostService>() ?? throw new InvalidOperationException($"Host service '{nameof(IHostMessageBoxHostService)}' not registered.");
            string result = svc.ShowInputBox(promptText, titleText, defaultText);
            return result;
        }
        /// <summary>
        /// LoadPicture(picturename): a StdPicture object (TypeName "Picture"; its default property is Handle) - the file is read through the file
        /// system of the host. Null: Invalid use of Null; another value is the name of a file (as Windows VBScript).
        /// </summary>
        public object LOADPICTURE(object value)
        {
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'LoadPicture'");
            Components.IHostFileSystemHostService fileSystem = _runtimeHost.TryGetRuntimeHostService<Components.IHostFileSystemHostService>() ?? Components.DefaultHostFileSystemHostService.Instance;
            return Components.ScriptonStdPicture.Load(fileSystem, CSTR(value));
        }
        public object MSGBOX(object value)
        {
            string prompt = _valueRetriever.STR(value);
            return MSGBOXCore(prompt, null, null);
        }
        public object MSGBOX(object value, object buttons)
        {
            string prompt = _valueRetriever.STR(value);
            short buttonsNum = Convert.ToInt16(_valueRetriever.NUM(buttons), CultureInfo.InvariantCulture);
            return MSGBOXCore(prompt, buttonsNum, null);
        }
        public object MSGBOX(object value, object buttons, object title)
        {
            string prompt = _valueRetriever.STR(value);
            short buttonsNum = Convert.ToInt16(_valueRetriever.NUM(buttons), CultureInfo.InvariantCulture);
            string titleString = _valueRetriever.STR(title);
            return MSGBOXCore(prompt, buttonsNum, titleString);
        }
        private object MSGBOXCore(string prompt, short? buttons = null, string? title = null)
        {
            DenyUIUnlessAllowed("'MsgBox'");
            IHostMessageBoxHostService svc = _runtimeHost.TryGetRuntimeHostService<IHostMessageBoxHostService>() ?? throw new InvalidOperationException($"Host service '{nameof(IHostMessageBoxHostService)}' not registered.");
            MessageBoxResult result = svc.ShowMessageBox(prompt, (MessageBoxButtons)buttons.GetValueOrDefault(0), title ?? "Application");
            return (int)result;
        }
        /// <summary>
        /// SetLocale(lcid): the locale of the run of the script (not of the process or of other scripts) - the culture-dependent functions use it from
        /// now on; it returns the previous LCID (a Long). An LCID, a locale name ("de-de") or a number as a string; 0 or no argument: the default
        /// locale of the user; Null: Invalid use of Null; an LCID that does not exist: 447 Object doesn't support current locale setting (verified
        /// with cscript)
        /// </summary>
        public object SETLOCALE() => SetLocale(CultureInfo.CurrentCulture);

        public object SETLOCALE(object value)
        {
            if (value == DBNull.Value)
                throw new InvalidUseOfNullException("'SetLocale'");
            if ((value is string name) && !double.TryParse(name, NumberStyles.Float, CultureInfo.InvariantCulture, out _))
            {
                CultureInfo? named = null;
                try
                {
                    named = CultureInfo.GetCultureInfo(name);
                }
                catch (CultureNotFoundException)
                {
                    // a name that does not exist: VBScript sets a custom locale without an error - the locale stays as it is
                }
                return (named == null) ? _culture.LCID : SetLocale(named);
            }
            int lcid = CLNG(value, "'SetLocale'");
            if (lcid == 0)
                return SetLocale(CultureInfo.CurrentCulture);
            CultureInfo culture;
            try
            {
                culture = CultureInfo.GetCultureInfo(lcid);
            }
            catch (CultureNotFoundException)
            {
                throw new CustomException(447, "", ""); // Object doesn't support current locale setting
            }
            return SetLocale(culture);
        }

        private int SetLocale(CultureInfo culture)
        {
            int previous = _culture.LCID;
            _culture = culture;
            if (_valueRetriever is VBScriptEsqueValueRetriever retriever)
                _valueRetriever = retriever.WithCulture(culture);
            return previous;
        }

        /// <summary>
        /// This returns the value without any immediate processing, but may keep a reference to it and dispose of it (where applicable) after
        /// the request completes (to try to avoid resources from not being cleaned up in the absence of the VBScript deterministic garbage
        /// collection - classes with a Class_Terminate function are translated into IDisposable types and, while IDisposable.Dispose will not
        /// be called by the translated code, it may be called after the request ends if the requests are tracked here. This will throw an
        /// exception for a null value.
        /// </summary>
        public object NEW(object value)
        {
            if (value == null)
                throw new ArgumentNullException(nameof(value));

            IDisposable? disposableResource = value as IDisposable;
            if (disposableResource != null)
                _disposableReferencesToClearAfterTheRequest.Add(disposableResource);
            return value;
        }

        // Array definitions
        public object NEWARRAY(IEnumerable<object> dimensions)
        {
            if (dimensions == null)
                throw new ArgumentNullException(nameof(dimensions));

            // Note that VBScript specifies upper bounds for arrays, rather than the size - so ReDim a(2) means that the array "a" needs three
            // elements (0, 1 and 2) and so must be declared in C# as object[3]. In VBScript, if negative ranges are specified below -1 (since
            // -1 means zero in C#, which is not an unreasonable request - eg. object[0]) then an out-of-memory error is raised. It shouldn't
            // be possible for this to be called without any dimensions from translated code since that would be a syntax error (and so may
            // be an ArgumentException rather than a specialise VBScript exception).
            int[] dimensionSizes = dimensions.Select(d => CLNG(d, "'NewArray'") + 1).ToArray();
            if (dimensionSizes.Length == 0)
                throw new ArgumentException("No dimensions specified for NEWARRAY");
            if (dimensionSizes.Any(d => d < 0))
                throw new InvalidOperationException("Invalid negative dimensions used for NEWARRAY call");
            return Array.CreateInstance(typeof(object), dimensionSizes);
        }

        public object RESIZEARRAY(object array, IEnumerable<object> dimensions)
        {
            // Note: Don't even check "array" for null until the dimensions have been evaluated
            if (dimensions == null)
                throw new ArgumentNullException(nameof(dimensions));

            // Note that VBScript specifies upper bounds for arrays, rather than the size - so ReDim a(2) means that the array "a" needs three
            // elements (0, 1 and 2) and so must be declared in C# as object[3]. In VBScript, if negative ranges are specified below -1 (since
            // -1 means zero in C#, which is not an unreasonable request - eg. object[0]) then an out-of-memory error is raised. It shouldn't
            // be possible for this to be called without any dimensions from translated code since that would be a syntax error (and so may
            // be an ArgumentException rather than a specialise VBScript exception).
            // - The dimensions are evaulated before the target array is validated (before it is even checked for null, even) in order to
            //   be consistent with VBScript's runtime behaviour
            int[] dimensionSizes = dimensions.Select(d => CLNG(d, "'ResizeArray'") + 1).ToArray();
            if (dimensionSizes.Length == 0)
                throw new ArgumentException("No dimensions specified for RESIZEARRAY");
            Array? arrayTyped = array as Array;
            if (arrayTyped == null)
                throw new TypeMismatchException("'ResizeArray' target not an array");
            if (dimensionSizes.Length != arrayTyped.Rank)
                throw new SubscriptOutOfRangeException("Inconsistent number of dimensions specified for RESIZEARRAY");
            if (dimensionSizes.Any(d => d < 0))
                throw new InvalidOperationException("Invalid negative dimensions used for RESIZEARRAY call");

            for (int dimension = 0; dimension < arrayTyped.Rank - 1; dimension++)
            {
                if (arrayTyped.GetLength(dimension) != dimensionSizes[dimension])
                    throw new SubscriptOutOfRangeException("Invalid dimensions specified for RESIZEARRAY - only the last dimension may vary in size");
            }

            if (dimensionSizes.Length == 1)
            {
                // Copying a 1D array is easy..
                object[] newArray = new object[dimensionSizes[0]];
                Array.Copy(arrayTyped, newArray, Math.Min(arrayTyped.Length, dimensionSizes[0]));
                return newArray;
            }
            else if (dimensionSizes.Length == 2)
            {
                // Copying a 2D array can be done column-by-column, so there's only one loop and an Array.Copy per iteration..
#pragma warning disable CA1814 // Prefer jagged arrays over multidimensional
                object[,] newArray = new object[dimensionSizes[0], dimensionSizes[1]];
#pragma warning restore CA1814 // Prefer jagged arrays over multidimensional
                int numberOfElementsToCopyEachTime = Math.Min(arrayTyped.GetLength(1), dimensionSizes[1]);
                if (numberOfElementsToCopyEachTime > 0)
                {
                    for (int i = 0; i < dimensionSizes[0]; i++)
                    {
                        Array.Copy(
                            arrayTyped,
                            i * arrayTyped.GetLength(1),
                            newArray,
                            i * dimensionSizes[1],
                            numberOfElementsToCopyEachTime
                        );
                    }
                }
                return newArray;
            }
            else
            {
                // Copying an array with more dimensions is more awkward.. the only way I can think of is to go through every element of the
                // new array and copy each value from the old array, so long as the element exists in the old array. This is MUCH less
                // efficient than the process for the 1D or 2D arrays.
                Array newArray = Array.CreateInstance(typeof(object), dimensionSizes);
                int totalNumberOfElements = dimensionSizes.Aggregate(1, (acc, value) => acc * value);
                int[] indicesOfElementToCopy = new int[dimensionSizes.Length];
                for (int i = 0; i < totalNumberOfElements; i++)
                {
                    if (i > 0)
                    {
                        int indexToIncrementNext = 0;
                        while (true)
                        {
                            if (indicesOfElementToCopy[indexToIncrementNext] < (dimensionSizes[indexToIncrementNext] - 1))
                            {
                                indicesOfElementToCopy[indexToIncrementNext]++;
                                break;
                            }
                            indicesOfElementToCopy[indexToIncrementNext] = 0;
                            indexToIncrementNext++;
                        }
                    }
                    bool elementDoesNotExistInSource = false;
                    for (int j = 0; j < indicesOfElementToCopy.Length; j++)
                    {
                        if (arrayTyped.GetLength(j) <= indicesOfElementToCopy[j])
                        {
                            elementDoesNotExistInSource = true;
                            break;
                        }
                    }
                    if (!elementDoesNotExistInSource)
                        newArray.SetValue(arrayTyped.GetValue(indicesOfElementToCopy), indicesOfElementToCopy);
                }
                return newArray;
            }
        }

        public object NEWREGEXP()
        {
            // TODO: Ideally, the object returned here would be a managed implementation of "VBScript.RegExp" (which has a fairly simple interface), to reduce the
            // number of dependencies. But this works and so will do for the time being.
            return CREATEOBJECTCore("VBScript.RegExp", optionalMonikerValues: null);
        }

        private string? _errHelpFile;
        private int _errHelpContext;
        private string _errAssignedSource = "";
        private string _errAssignedDescription = "";

        private void ResetErrAssignments()
        {
            _errHelpFile = null;
            _errHelpContext = 0;
            _errAssignedSource = "";
            _errAssignedDescription = "";
        }

        /// <summary>
        /// Err.Number = 5, Err.Description = "x", ..: the assigned values are the current error (as given - setting the Number does not set the Description, as
        /// with VBScript); all of them zero / empty is no error (issue #252)
        /// </summary>
        private void OnErrAssigned(ErrorDetails err)
        {
            _errHelpFile = err.HelpFile;
            _errHelpContext = err.HelpContext;
            // Number 0 is no error, but the assigned Description and Source stay (Err.Number = 0 after Err.Description = "x" keeps "x")
            _trappedErrorIfAny = (err.Number == 0) ? null : CustomException.AsGiven(err.Number, err.Source, err.Description);
            _errAssignedSource = (err.Number == 0) ? err.Source : "";
            _errAssignedDescription = (err.Number == 0) ? err.Description : "";
        }

        /// <summary>
        /// This will never be null (if there is no error then an ErrorDetails with Number zero will be returned)
        /// </summary>
        public ErrorDetails ERR
        {
            get
            {
                Exception? currentError = _trappedErrorIfAny;
                if (currentError == null)
                    return new ErrorDetails(0, _errAssignedSource, "", _errAssignedDescription, null, OnErrAssigned).WithHelp(_errHelpFile, _errHelpContext);
                // Number, Description and Source as Windows VBScript has them (issue #85)
                VBScriptErrorInfo info = VBScriptErrorInfo.From(currentError);
                return new ErrorDetails(
                    number: info.Number,
                    source: info.Source,
                    text: currentError.Message,
                    description: info.Description,
                    originalExceptionIfKnown: currentError,
                    onChange: OnErrAssigned
                ).WithHelp(_errHelpFile, _errHelpContext);
            }
        }

        /// <summary>
        /// There are some occassions when the translated code needs to throw a runtime exception based on the content of the source code - eg.
        ///   WScript.Echo 1()
        /// It is clear that "1" is a numeric constant and not a function, and so may not be called as one. However, this is not invalid VBScript and so is
        /// not a compile time error, it is something that must result in an exception at runtime. In these cases, where it is known at the time of translation
        /// that an exception must be thrown, this method may be used to do so at runtime. This is different to SETERROR, since that records an exception that
        /// has already been thrown - this throws the specified exception (it returns an object, rather than void, for the same reason as the below signatures).
        /// </summary>
        public object RAISEERROR(Exception e)
        {
            if (e == null)
                throw new ArgumentNullException(nameof(e));

            throw e;
        }

        // These method signatures have to return a value since these are what are called when the source code includes "Err.Raise 123", which VBScript allows
        // to exist in the form "If (Err.Raise(123)) Then" - if these didn't return values then there could be compile errors in the generated C# that were
        // valid VBScript.
        public object RAISEERROR(object number) => RAISEERRORCore(number, System.Reflection.Missing.Value, description: null, helpFile: null, helpContext: null);
        public object RAISEERROR(object number, object source) => RAISEERRORCore(number, source, description: null, helpFile: null, helpContext: null);

        public object RAISEERROR(object number, object source, object description) => RAISEERRORCore(number, source, description, helpFile: null, helpContext: null);

        public object RAISEERROR(object number, object source, object description, object helpFile) => RAISEERRORCore(number, source, description, helpFile, helpContext: null);
        public object RAISEERROR(object number, object source, object description, object helpFile, object helpContext) => RAISEERRORCore(number, source, description, helpFile, helpContext);
        private object RAISEERRORCore(object number, object source, object? description, object? helpFile, object? helpContext)
        {
            // This is another function (like ERASE) that doesn't give many clues - almost every failure is a "Type mismatch" (Null values do not result in
            // "Invalid use of null" and Nothing does not result in "Object variable not set"). However, if "number" is zero then the other two arguments
            // are not evaluated - this only happens if the value for number is ok. And if number is zero then it DOES get a different error :S
            int numericNumber;
            try
            {
                numericNumber = CLNG(number);
            }
            catch (VBScriptOverflowException)
            {
                throw; // Err.Raise 4294967295 is an Overflow (issue #257)
            }
            catch (Exception e)
            {
                throw new TypeMismatchException("Err.Raise", e);
            }
            if ((numericNumber == 0) || (numericNumber > 65535))
                throw new InvalidProcedureCallOrArgumentException("Err.Raise"); // also a number above 65535 (Err.Raise 65536 is error 5 - issue #257)
            // an omitted argument ("Err.Raise n, , description") is the value that Err has (not cleared): "Err.Raise Err.Number" raises the error
            // again with its source and description, Err.Source = "x" before Err.Raise 13 is the source of the error (issue #373)
            bool sourceGiven = !((source == null) || (source is System.Reflection.Missing));
            bool descriptionGiven = !((description == null) || (description is System.Reflection.Missing));
            ErrorDetails current = ERR;
            string sourceString, descriptionString;
            try
            {
                sourceString = sourceGiven ? _valueRetriever.STR(source) : current.Source;
                descriptionString = descriptionGiven ? _valueRetriever.STR(description) : current.Description;
            }
            catch (Exception e)
            {
                throw new TypeMismatchException("Err.Raise", e);
            }
            // a negative number (an HRESULT, vbObjectError + n) has no description of VBScript: Err.Raise -1 has the description "" (issue #257)
            if (numericNumber > 0)
            {
                // none given and none in Err: those of the VBScript error ("Unknown runtime error" for a number without one - issue #258); a given ""
                // stays empty
                if (!sourceGiven && (sourceString.Length == 0))
                    sourceString = VBScriptErrorInfo.RuntimeErrorSource;
                if (!descriptionGiven && (descriptionString.Length == 0))
                    descriptionString = VBScriptErrorInfo.StandardDescription(numericNumber) ?? "Unknown runtime error";
            }
            throw CustomException.AsGiven(numericNumber, sourceString, descriptionString);
        }

        public void SETERROR(Exception e)
        {
            // Note that there is (at most) only a single error associated with an executing request. If the error-trapping is enabled and a function F1()
            // executes code that raises an error but then goes and calls F2() which also raises an error, the error recorded from the code in F1 that
            // occured before calling F2 is lost, it is overwritten by F2. So there is no need to try to map trapped errors onto error tokens, there is
            // only one per request (or zero - if there has been no error trapped, or if there HAS been an error trapped that has then been cleared).
            // An aborted run (time limit, cancellation) is not an error that can be trapped (issue #202)
            if (ScriptAbortedException.Find(e) is ScriptAbortedException aborted)
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(aborted).Throw();
            SetErrorCore(e);
        }
        /// <summary>
        /// Log an error to the runtime logger of the engine - a logger that fails never changes the run, in every ScriptDomainScenario (issue #459 S1):
        /// its exception goes to the trace listeners
        /// </summary>
        private void Log(Exception e)
        {
            try
            {
                _runtimeLogger.LogException(e);
            }
            catch (Exception loggerFailure) when (!(loggerFailure is OutOfMemoryException))
            {
                System.Diagnostics.Trace.WriteLine(loggerFailure, "Skrypton");
            }
        }

        private void SetErrorCore(Exception e)
        {
            if (e == null)
                throw new ArgumentNullException(nameof(e));
            Log(e);
            _trappedErrorIfAny = e;
            _errAssignedSource = ""; // a new error replaces assigned Err values (issue #252)
            _errAssignedDescription = "";
        }

        public void CLEARANYERROR()
        {
            // This should be called by translated code that originates from an ON ERROR GOTO 0 with no corresponding ON ERROR RESUME NEXT - the translation
            // process will not emit code to call GETERRORTRAPPINGTOKEN since the source is not trying to trap any errors. However, any error information
            // must be cleared nonetheless, since there was an ON ERROR GOTO 0 in the source. It will also be required when Err.Clear is called.
            _trappedErrorIfAny = null;
            ResetErrAssignments();
        }

        public int GETERRORTRAPPINGTOKEN()
        {
            // Every time error-trapping is enabled within a function (or the outermost scope, where code doesn't run within a function in VBScript), the
            // translated code must request an "error trapping token". This is used to keep track of where error-trapping is and isn't enabled. If, for
            // example, a function F1 includes an ON ERROR RESUME NEXT and then calls F2 which includes its own ON ERROR RESUME NEXT and then later an
            // ON ERROR GOTO 0, this must only disable error-trapping within F2, the error-trapping that was enabled in F1 must continue to be enabled.
            // It isn't known at translation time how many error tokens may be required since this depends upon how the code executes - if F2 calls
            // itself then within its ON ERROR RESUME NEXT .. ON ERROR GOTO 0 region, an ON ERROR GOTO 0 call from that second call to F2 must not
            // disable error-trapping in the context of the first F2 call. So error tokens need to be handled dynamically. To try to only maintain as
            // many as strictly necessary, there is a queue of available tokens that is used to service GETERRORTRAPPINGTOKEN calls - after an error
            // token is returned (through RELEASEERRORTRAPPINGTOKEN), it goes back into the queue to potentially be used again. If the queue is empty
            // when this method is called then a new token is created. The token values are incremented each time this happens to ensure that they are
            // unique. This is why it's important that tokens are properly released - either when error-trapping is disabled (through an explicit ON
            // ERROR GOTO 0 or through an error being trapped or through a function scope ending where ON ERROR RESUME NEXT was set).
            // Note: When tokens are first requested, they default to the "OnErrorGoto0" state - meaning that error-trapping is not enabled currently
            // for that token. Error-trapping is enabled through a subsequent call to STARTERRORTRAPPINGANDCLEARANYERROR.
            int token;
            if (_availableErrorTokens.Count != 0)
                token = _availableErrorTokens.Dequeue();
            else
                token = _availableErrorTokens.Count + _activeErrorTokens.Count + 1;
            _activeErrorTokens.Add(token, ErrorTokenState.OnErrorGoto0);
            return token;
        }

        public void RELEASEERRORTRAPPINGTOKEN(int errorToken)
        {
            if (!_activeErrorTokens.ContainsKey(errorToken))
                throw new InvalidOperationException("This error token is not active - this indicates mismatched error token (de)registrations in the translated code");
            _activeErrorTokens.Remove(errorToken);
            _availableErrorTokens.Enqueue(errorToken);
        }

        public void STARTERRORTRAPPINGANDCLEARANYERROR(int errorToken)
        {
            // Note: Whenever error trapping is explicitly enabled or disabled, any error is cleared. If two methods are called within an OERN..
            //   ON ERROR RESUME Next
            //   F1()
            //   F2()
            // .. and F1() raises an error, that error's information will be maintained while F2 is called (if it is called without an error being
            // raised) unless F2 or any code it calls contains On Error Resume Next or On Error Goto - if this is the case then the error from F1
            // is lost forever. This is why _trappedErrorIfAny is set to null here and in STOPERRORTRAPPINGANDCLEARANYERROR.
            if (!_activeErrorTokens.ContainsKey(errorToken))
                throw new InvalidOperationException("This error token is not active - this indicates mismatched error token (de)registrations in the translated code");
            _activeErrorTokens[errorToken] = ErrorTokenState.OnErrorResumeNext;
            _trappedErrorIfAny = null;
        }

        public void STOPERRORTRAPPINGANDCLEARANYERROR(int errorToken)
        {
            if (!_activeErrorTokens.ContainsKey(errorToken))
                throw new InvalidOperationException("This error token is not active - this indicates mismatched error token (de)registrations in the translated code");
            _activeErrorTokens[errorToken] = ErrorTokenState.OnErrorGoto0;
            _trappedErrorIfAny = null;
        }

        /// <summary>
        /// Whether the script may show user interface (ScriptControl.AllowUI): if this says no, MsgBox and InputBox are error 70 Permission denied
        /// (the host gets "Permission denied: 'MsgBox'"), as MSScriptControl; null: always allowed
        /// </summary>
        internal Func<bool>? AllowsUI { get; set; }

        /// <summary>
        /// Whether the script runs in the safe subset (ScriptControl.UseSafeSubset): CreateObject creates only the objects that are safe for
        /// scripting (SafeForScriptingProgIds; the objects of the host's own factories too), GetObject is error 429, as MSScriptControl
        /// </summary>
        internal Func<bool>? SafeSubset { get; set; }

        /// <summary>
        /// The ProgIDs of the built-in objects that Windows registers as safe for scripting (verified with MSScriptControl, UseSafeSubset True)
        /// </summary>
        private static readonly HashSet<string> SafeForScriptingProgIds = new HashSet<string>(
            new[]
            {
                Components.ScriptonScriptingDictionary.ProgId, "VBScript.RegExp", Components.ScriptonADODBConnection.ProgId, Components.ScriptonADODBRecordset.ProgId,
                "Msxml2.XMLHTTP", "Msxml2.XMLHTTP.3.0", "Msxml2.XMLHTTP.6.0", "Microsoft.XMLHTTP", Components.ScriptonShellApplication.ProgId,
                Components.ScriptonHtmlFile.ProgId, Components.ScriptonSWbemDateTime.ProgId,
            }.Concat(Components.ScriptonMsxml2DOMDocument.ProgIds).Concat(Components.ScriptonMsxml2DOMDocument60.ProgIds),
            StringComparer.OrdinalIgnoreCase);

        private void DenyUIUnlessAllowed(string functionName)
        {
            if (AllowsUI?.Invoke() == false)
                throw new PermissionDeniedException(functionName);
        }

        /// <summary>
        /// The abort token of the current run (issue #202): cancelled when its execution time limit is exceeded or the host cancels it
        /// </summary>
        internal CancellationToken AbortToken { get; set; }

        /// <summary>
        /// True if the abort token was cancelled by the execution time limit (rather than by the host)
        /// </summary>
        internal Func<bool>? AbortIsTimeout { get; set; }

        /// <summary>
        /// The end of the execution time limit of the current run (a Stopwatch timestamp, 0 for none): the limit holds also when the thread pool is
        /// busy and the timer of the abort token runs late (a loop of 300 ms ran 64 s on a busy build agent)
        /// </summary>
        internal long AbortDeadline { get; set; }

        /// <summary>
        /// The Stopwatch timestamp at which a time limit that starts now ends (0 for no limit)
        /// </summary>
        internal static long DeadlineAfter(TimeSpan limit) => ((limit <= TimeSpan.Zero) || (limit == Timeout.InfiniteTimeSpan))
            ? 0
            : System.Diagnostics.Stopwatch.GetTimestamp() + (long)(limit.TotalSeconds * System.Diagnostics.Stopwatch.Frequency);

        public void CHECKABORT()
        {
            if (AbortToken.IsCancellationRequested)
                throw new ScriptAbortedException(timedOut: AbortIsTimeout?.Invoke() ?? true);
            long deadline = AbortDeadline;
            if ((deadline != 0) && (System.Diagnostics.Stopwatch.GetTimestamp() > deadline))
                throw new ScriptAbortedException(timedOut: true);
        }

        // TODO: Disable debugger attribute? Does it help??
        public void HANDLEERROR(int errorToken, Action action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            if (!_activeErrorTokens.ContainsKey(errorToken))
                throw new InvalidOperationException("This error token is not active - this indicates mismatched error token (de)registrations in the translated code");

            try
            {
                action();
            }
            catch (Exception e) when ((ScriptQuitException.Find(e) == null) && (ScriptAbortedException.Find(e) == null)) // WScript.Quit ends the script, an aborted run (issue #202) too, neither is an error that can be trapped
            {
                // Translated programs shouldn't provide any actions that register or unregister error tokens, but since we've just gone off and
                // attempted to do some unknown work, it's best to check
                if (!_activeErrorTokens.TryGetValue(errorToken, out ErrorTokenState errorState))
                    throw new InvalidOperationException("This error token is not active - this indicates mismatched error token (de)registrations in the translated code", e);

                if (errorState == ErrorTokenState.OnErrorResumeNext)
                {
                    SETERROR(e);
                }
                else
                {
                    RELEASEERRORTRAPPINGTOKEN(errorToken);
                    throw;
                }
            }
        }

        /// <summary>
        /// This layers error-handling on top of the IAccessValuesUsingVBScriptRules.IF method, if error-handling is enabled for the specified
        /// token then evaluation of the value will be attempted - if an error occurs then it will be recorded and the condition will be treated
        /// as true, since this is VBScript's behaviour. It will throw an exception for a null valueEvaluator or an invalid errorToken.
        /// </summary>
        public bool IF(Func<object> valueEvaluator, int errorToken)
        {
            if (valueEvaluator == null)
                throw new ArgumentNullException(nameof(valueEvaluator));

            // VBScript's behaviour is quite mad here; if error-trapping is enabled when an IF condition must be evaluated, and if that evaluation results in
            // and error being raised, then act as if the condition was met. So we default to true and then try to perform the evalaluation with HANDLEERROR.
            // If an error is thrown and error-trapping is enabled, then true will be returned. If an error is throw an error-trapping is NOT enabled, then
            // that error will be allowed to propagate up. If there is no error raised then the result of the IF evaluation is returned.
            // - Note: In http://blogs.msdn.com/b/ericlippert/archive/2004/08/19/error-handling-in-vbscript-part-one.aspx, Eric Lippert does sort of
            //   describe this in passing (see the note that reads "If Blah raises an error then it resumes on the Print "Hello" in either case")
            bool result = true;
            HANDLEERROR(
                errorToken,
                () => { result = _valueRetriever.IF(valueEvaluator()); }
            );
            return result;
        }

        /// <summary>
        /// This is used by implementation of CINT, CSNG, CDBL and the like - it handles special cases of types such as Empty or booleans (and with error cases
        /// such as blanks string or VBScript Null) to try to extract a number. This number will be passed through the specified converter to ensure that it is
        /// translated into the desired type. If there are no applicable special cases then the value will be passed through the VAL function and then through
        /// the processor (if this fails then a TypeMismatchException will be raised).
        /// </summary>
        /// <summary>
        /// Whether the name of the function in the message ("'CInt'", "'CLng' (detail)") is of a conversion function - its errors name it, the errors of
        /// another function name the value of the argument (verified with cscript - issue #422 F46)
        /// </summary>
        private static bool IsConversionFunction(string message) => ConversionFunctionNames.Any(name => message.StartsWith(name, StringComparison.OrdinalIgnoreCase));

        private static readonly string[] ConversionFunctionNames = { "'CBool'", "'CByte'", "'CCur'", "'CDate'", "'CDbl'", "'CInt'", "'CLng'", "'CSng'", "'CStr'" };

        private T GetAsNumber<T>(object? value, string? optionalExceptionMessageForInvalidContent, Func<object, T> converter, bool rethrowUn = false) where T : struct
        {
            if (converter == null)
                throw new ArgumentNullException(nameof(converter));

            value = _valueRetriever.VAL(value, optionalExceptionMessageForInvalidContent);
            try
            {
                value = _valueRetriever.NUM(value);
            }
            catch (TypeMismatchException e) when (optionalExceptionMessageForInvalidContent != null)
            {
                // "abc" is not a number: the error of a conversion function names it (CInt("abc") is "Type mismatch: 'CInt'", as with VBScript), of
                // another function the value (Abs("a"): "Type mismatch: '[string: "a"]'" - issue #422 F46)
                if (!IsConversionFunction(optionalExceptionMessageForInvalidContent) && (e.HostTarget != null))
                    throw;
                throw new TypeMismatchException(optionalExceptionMessageForInvalidContent, e);
            }
            catch (InvalidUseOfNullException e) when (optionalExceptionMessageForInvalidContent != null)
            {
                // "Invalid use of Null: 'CInt'" (issue #258) - of another function "Invalid use of Null: 'Null'" (Mid("a", Null) - issue #422 F46)
                throw new InvalidUseOfNullException(IsConversionFunction(optionalExceptionMessageForInvalidContent) ? optionalExceptionMessageForInvalidContent : "'Null'", e);
            }
            if (value is DateTime)
                value = DateToDouble((DateTime)value);
            if (value is T)
                return (T)value;
            try
            {
                return converter(value);
            }
            catch (OverflowException e)
            {
                // "Overflow: 'CInt'", as with VBScript (issue #258)
                throw (optionalExceptionMessageForInvalidContent != null) ? new VBScriptOverflowException(optionalExceptionMessageForInvalidContent, e) : new VBScriptOverflowException(Convert.ToDouble(value, CultureInfo.InvariantCulture), e);
            }
            catch (Exception e)
            {
                if (rethrowUn)
                    throw;
                else
                    throw new TypeMismatchException(optionalExceptionMessageForInvalidContent, e);
            }
        }

        /// <summary>
        /// Given a set of values, this will return nullable ints for each of the values - null if the value was a VBScript null (ie. DBNull.Value) and an int
        /// otherwise. Along with this set, it will return a lambda which will transform an int into the largest common bitwise-applicable value type that was
        /// encountered across the values (if all of the values were booleans, then this will transform an int into a boolean, if all of the values were booleans
        /// or bytes then it will transform an int into a byte - the range of types are, in ascending order: boolean, byte, Int16, Int32). If it is is not possible
        /// to translate any of the values into an int (or if there were no values specified) then an exception will be raised. This is because the VBScript "logical"
        /// operators actually perform bitwise operations, limiting the size of those numbers to int aka Int32 aka VBScript "Long" (so any number that won't fit into
        /// the range of an Int32 will result in an overflow). After VBScript performs the operation, it will return a value that relates to the inputs - so if two
        /// booleans were operated on then a boolean will be returned, if an "Integer" (Int16) or a "Long" (Int32) were operated on then an Int32 will be returned
        /// (this is what the lambda is for).
        /// </summary>
        /// <summary>
        /// A value of And / Or / Xor / Not / Eqv / Imp as a Long - a string that is not a number is named as VBScript names the value: "Type mismatch:
        /// '[string: "a"]'" (issue #422 F44)
        /// </summary>
        private int BitwiseValue(object value, string exceptionMessageForInvalidContent)
        {
            try
            {
                return CLNG(value, exceptionMessageForInvalidContent);
            }
            catch (TypeMismatchException e) when (value is string text)
            {
                throw new TypeMismatchException(exceptionMessageForInvalidContent, e) { HostTarget = "[string: \"" + text + "\"]" };
            }
        }

        private Tuple<IEnumerable<int?>, Func<int, object>, Type> GetForBitwiseOperations(string exceptionMessageForInvalidContent, params object?[] values)
        {
            if (values == null)
                throw new ArgumentNullException(nameof(values));
            if (values.Length == 0)
                throw new ArgumentException("At least one value must be specified");
            if (string.IsNullOrWhiteSpace(exceptionMessageForInvalidContent))
                throw new ArgumentException("Null/blank exceptionMessageForInvalidContent specified");

            // 1. Ensure that all values are of acceptable types (note that Empty will be parsed as a number, becoming an Int32 since it has no explicit type)
            //    and DBNull.Value will remain as DBNull.Value
            values = values.Select(v => _valueRetriever.VAL(v, exceptionMessageForInvalidContent)).ToArray();

            // 2. Determine the return type based upon all of the values types and generate a lambda that will transform an Int32 into this type
            //    - It seems that VBScript does not do anything as simple as choosing the smallest data type (boolean, byte, Int16, Int32).. while in MOST cases it does
            //      that (eg. boolean and Int16 => Int16, boolean and Int32 => Int32, Int16 and Int32 => Int32, boolean and Int32 => Int32) if there is a boolean and a
            //      byte then it jumps to Int16. In fairness, I imagine this is because byte is an unsigned type and so can not represent -1, which is what boolean True
            //      is represented by as a number - so Int16 is the smallest type that can contain all boolean AND byte values.
            Func<int, object> returnTypeConverter;
            Type returnType;
            if (values.All(v => v is bool))
            {
                returnType = typeof(bool);
                returnTypeConverter = finalValue => (finalValue != 0);
            }
            else if (values.All(v => v is byte))
            {
                returnType = typeof(byte);
                returnTypeConverter = finalValue => Convert.ToByte(finalValue & byte.MaxValue);
            }
            else if (values.All(v => (v is bool) || (v is byte) || (v is Int16)))
            {
                // This is the only complicated type conversion, really. To translate from an Int32 into an Int16, we want to take the last 8 (of 16) bits. For
                // example, if this is part of a NOT operation that is given an Int16 value of one, then that will be translated into a long (see below) and then
                // manipulated by the caller - in this case, changing from binary "0000000000000001" to "1111111111111110" (-2 in decimal). If we mask out the last
                // 8 bits then we get "11111110" and need only cast that to an Int16. This is why we can't use Convert.ToInt16 - since the long value we have manipulated
                // could easily cause an overflow (as it would in the example here).
                returnTypeConverter = finalValue => (Int16)(finalValue & 0xffff);
                returnType = typeof(Int16);
            }
            else
            {
                returnType = typeof(int);
                returnTypeConverter = finalValue => finalValue;
            }

            // 3. Return the values as null (where VBScript Null values were found) or as Int32 values - using the convention of a C# null for a VBScript null
            //    (despite the fact that they're not the same elsewhere VBScript Null = DBNull.Value in C#, VBScript Empty = null in C#) allows us to take
            //    advantage of the Nullable<int> type, rather than having to return IEnumerable<object> where everything is either Int32 or DBNull.Value
            return Tuple.Create(
                values.Select(v => (v == DBNull.Value) ? (int?)null : BitwiseValue(v!, exceptionMessageForInvalidContent)),
                returnTypeConverter,
                returnType
            );
        }

        private static bool IsDotNetNumericType(object? l)
        {
            if (l == null)
                return false;
            return
                IsDotNetIntegerType(l) ||
                (l is decimal) || (l is double) || (l is float);
        }

        private static bool IsDotNetIntegerType(object? l)
        {
            if (l == null)
                return false;
            if (l.GetType().IsEnum)
                return true;
            return (l is byte) || (l is char) || (l is int) || (l is long) || (l is sbyte) || (l is short) || (l is uint) || (l is ulong) || (l is ushort);
        }

        /// <summary>
        /// The comparison (o == VBScriptConstants.Nothing) will return false even if o is VBScriptConstants.Nothing due to the implementation details of
        /// DispatchWrapper. This method delivers a reliable way to test for it.
        /// </summary>
        private static bool IsVBScriptNothing(object? o)
        {
            return o != null && ((o is ScriptDispatchWrapper) && ((ScriptDispatchWrapper)o).WrappedObject == null);
        }

        private static double DateToDouble(DateTime value)
        {
            // When VBScript describes a date as a number, it applies somewhat counter-intuitive handling to the date component; 400.2 and -400.2 both
            // represent that same time (but on different days). Which means that -400.2 comes AFTER -400.0 chronologically, where as -400.2 comes
            // BEFORE -400 on the number scale. This behaviour needs to be reflected when we translate back from a DateTime to a double, the time
            // needs to be applied differently to a positive value than a negative. -400.2 is equivalent to "25/11/1898 04:48:00". If this date was
            // naively translated back into a number (by taking the total number of days, both whole and fractional, between the value and VBScript's
            // "zero date") then it would become -399.8. Instead the date component must be used to calculate -400 and then this SUBTRACTED from the
            // value for negatives, rather than added, so -400 becomes -400.2 (a subtraction of 0.2 from -400).
            double valueDouble;
            if (value < VBScriptConstants.ZeroDate)
                valueDouble = value.Date.Subtract(VBScriptConstants.ZeroDate).Subtract(value.TimeOfDay).TotalDays;
            else
                valueDouble = value.Date.Subtract(VBScriptConstants.ZeroDate).Add(value.TimeOfDay).TotalDays;
            return valueDouble;
        }

        /// <summary>
        /// VBScript has comparisons that will return true, false or Null (meaning DBNull.Value) which is a return type that is difficult to represent
        /// without resorting to "object" (which could be anything) or an enum (which wouldn't be the end of the world). I think the best approach,
        /// though, is to return a nullable bool from methods internally and then translate this for VBScript (so null becomes DBNull.Value).
        /// The same approach works for other non-nullable types.
        /// </summary>
        private static object ToVBScriptNullable<T>(T? value) where T : struct
        {
            if (value == null)
                return DBNull.Value;
            return value.Value;
        }

        // Feed all of these straight through to the _valueRetriever we have
        public IBuildCallArgumentProviders ARGS
        {
            get { return _valueRetriever.ARGS; }
        }
        public object? CALL(object? context, object target, IReadOnlyCollection<string> members, IProvideCallArguments argumentProvider, [CallerLineNumber] int line = 0)
        {
            try
            {
                return _valueRetriever.CALL(context, target, members, argumentProvider, line);// ?? VBScriptConstants.Nothing;
            }
            catch (Exception e) when (NameTheMemberWithItsVariable(e, target, members))
            {
                throw; // never: NameTheMemberWithItsVariable only names the member of the error (false)
            }
        }

        // the target of the last member access and its name (NnO) - the variable that VBScript names with the member in error 438 / 450
        private object? _lastNamedTarget;
        private string? _lastTargetName;

        /// <summary>
        /// Error 438 / 450 of the member of a variable that VBScript names ("Object doesn't support this property or method: 'p.NoSuch'", "Wrong
        /// number of arguments or invalid property assignment: 'l.M'" - a variable of a procedure, an undeclared name - issue #422 D5-B): the member
        /// with the name of its variable - always false (an exception filter: the exception goes on as it is)
        /// </summary>
        private bool NameTheMemberWithItsVariable(Exception error, object target, IReadOnlyCollection<string> members)
        {
            if ((members == null) || (members.Count != 1) || (_lastTargetName == null) || !ReferenceEquals(target, _lastNamedTarget))
                return false;
            string member = members.First();
            if ((error is CustomException custom) && (custom.ErrorNumber == 450) && string.Equals(custom.HostTarget, member, StringComparison.OrdinalIgnoreCase))
                custom.HostTarget = _lastTargetName + "." + custom.HostTarget;
            else if ((error.Data[VBScriptErrorInfo.MemberNameDataKey] is string name) && string.Equals(name, member, StringComparison.OrdinalIgnoreCase))
                error.Data[VBScriptErrorInfo.MemberNameDataKey] = _lastTargetName + "." + name;
            return false;
        }
        public void SET(object? context, object target, string? optionalMemberAccessor, IProvideCallArguments argumentProvider, object? valueToSetTo)
        {
            _valueRetriever.SET(context, target, optionalMemberAccessor, argumentProvider, valueToSetTo);
        }
        public bool IsVBScriptValueType(object o)
        {
            return _valueRetriever.IsVBScriptValueType(o);
        }
        public bool TryVAL(object? o, out bool parameterLessDefaultMemberWasAvailable, out object? asValueType)
        {
            return _valueRetriever.TryVAL(o, out parameterLessDefaultMemberWasAvailable, out asValueType);
        }
        public object? VAL(object? o, string? exceptionMessageForInvalidContent = null)
        {
            // the VAL of the translated code (assignments, return values): an array is a value, the result is a copy of it (issue #203)
            return VBScriptEsqueValueRetriever.CopyIfArray(_valueRetriever.VAL(o, exceptionMessageForInvalidContent));
        }
        public object OBJ(object o, string? optionalExceptionMessageForInvalidContent = null)
        {
            return _valueRetriever.OBJ(o, optionalExceptionMessageForInvalidContent);
        }
        public bool BOOL(object o, string? optionalExceptionMessageForInvalidContent = null)
        {
            return _valueRetriever.BOOL(o, optionalExceptionMessageForInvalidContent);
        }
        public object NUM(object? o, params object[] numericValuesTheTypeMustBeAbleToContain)
        {
            return _valueRetriever.NUM(o, numericValuesTheTypeMustBeAbleToContain);
        }
        public object NullableNUM(object o)
        {
            return _valueRetriever.NullableNUM(o);
        }
        public object NullableDATE(object o)
        {
            return _valueRetriever.NullableDATE(o);
        }
        public DateTime DATE(object? o, string? optionalExceptionMessageForInvalidContent = null)
        {
            return _valueRetriever.DATE(o);
        }
        public object NullableSTR(object o) => _valueRetriever.NullableSTR(o);
        public string TryRetrieveStringOrEmpty(object? o) => _valueRetriever.TryRetrieveStringOrEmpty(o);

        public string STR(object? o, string? optionalExceptionMessageForInvalidContent = null)
        {
            return _valueRetriever.STR(o);
        }
        public bool IF(object o)
        {
            return _valueRetriever.IF(o);
        }
        public IEnumerable ENUMERABLE(object o)
        {
            return _valueRetriever.ENUMERABLE(o);
        }

        /// <summary>
        /// Where date literals were present in the source code, in a format that does not specify a date, they must be translated into dates at
        /// runtime. They must all be expanded to have whatever year it was when the request started - if the request happens to take sufficient
        /// time that the year ticks over during processing, all date literals (without explicit years) must be associated with the year when
        /// the request started. Note that if a new request starts with a different year, then date literals without years within that request
        /// must be associatedw ith the new year (this is consistent with how the VBScript interpreter would re-process the script each time).
        /// </summary>
        public DateParser DateLiteralParser { get; private set; }

        public T NnT<T>(T? targetInstance, string targetName) where T : class
        {
            if (targetInstance == null)
            {
                throw new InvalidOperationException($"Reference not set:({targetName})");
            }
            return targetInstance;
        }
        /// <summary>
        /// The target of a member access or call (targetName: the source text of a local variable or parameter, null for a global variable). If
        /// it is Empty or Nothing then the member access raises error 424, whose description names what VBScript names (issue #84): the local
        /// variable or parameter, or for a global variable its value ('' for Empty, nothing for Nothing).
        /// </summary>
        public object NnO(object? targetInstance, string? targetName)
        {
            _lastNamedTarget = targetInstance;
            _lastTargetName = targetName;
            if (targetInstance == null)
                throw ObjectRequiredException.ForScriptTarget(targetName ?? "", $"Empty '{targetName ?? "(global)"}' is not an object");
            if ((targetName != null) && (targetInstance is ScriptDispatchWrapper wrapper) && (wrapper.WrappedObject == null))
                return new ScriptDispatchWrapper(null, targetName); // Nothing, with the name for the error that a member access raises
            // a value that is not an object (l = 1 : l.Foo) is error 424 with the name of the variable, as VBScript - not its value (issue #422 D5-B)
            if ((targetName != null) && ((targetInstance is string) || (targetInstance is DBNull) || (targetInstance is DateTime) || targetInstance.GetType().IsPrimitive || (targetInstance is decimal)))
                throw ObjectRequiredException.ForScriptTarget(targetName, $"'{targetName}' is not an object");
            return targetInstance;
        }
    }

    public interface IMyMoniker
    {
        object BindToObject(object? pbc, object? pmkToLeft, ref Guid riid);
    }
}
