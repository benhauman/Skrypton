using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// Note that the SETERROR and CLEARANYERROR methods in this class have no explicit way to be associated with a specific request, so there
    /// should either be instances of implementations of this interface for each request (so that, in a very explicit manner, the error information
    /// from one request can never spread over the error information from another request) or some sort of ThreadLocal or ThreadStatic trickery
    /// may be required to separate this data.
    /// </summary>
    public interface IProvideVBScriptCompatFunctionalityToIndividualRequests : IAccessValuesUsingVBScriptRules, IDisposable
    {
        // Arithemetic operators
        object POW(object l, object r);

        /// <summary>
        /// An operator (op: "ADD", "GT", ..) whose operand is a variable that VBScript names in a Type mismatch (in a procedure: "Type mismatch: 'p'",
        /// not its value - issue #422 D5-B): the operands are converted first (leftConversion / rightConversion: "NUM", "DATE", "STR" as NullableNUM /
        /// NullableDATE / NullableSTR, null: none); an error of an operand with a name is named by it
        /// </summary>
        object OPN(string op, object l, object r, string? leftName, string? rightName, string? leftConversion, string? rightConversion);

        /// <summary>
        /// A unary operator ("NOT", "SUBT" as negation) of a variable that VBScript names in a Type mismatch (issue #422 D5-B)
        /// </summary>
        object OPN1(string op, object o, string name);
        object DIV(object l, object r);
        object MULT(object l, object r);
        object INTDIV(object l, object r);
#pragma warning disable CA1716 // Identifiers should not match keywords
        object MOD(object l, object r);
#pragma warning restore CA1716 // Identifiers should not match keywords
        object ADD(object l, object r);
        object SUBT(object o);
        object SUBT(object l, object r);

        // String concatenation
        object CONCAT(object l, object r);
        /// <summary>
        /// This may never be called with less than two values (otherwise an exception will be thrown)
        /// </summary>
        object CONCAT(params object[] values);

        // Logical operators (these return VBScript Null if one or both sides of the comparison are VBScript Null)
#pragma warning disable CA1716 // Identifiers should not match keywords
        object NOT(object o);
        object AND(object l, object r);
        object OR(object l, object r);
        object XOR(object l, object r);
#pragma warning restore CA1716 // Identifiers should not match keywords

        // Comparison operators
        /// <summary>
        /// This will return DBNull.Value or boolean value. VBScript has rules about comparisons between "hard-typed" values (aka literals), such
        /// that a comparison between (a = 1) requires that the value "a" be parsed into a numeric value (resulting in a Type Mismatch if this is
        /// not possible). However, this logic must be handled by the translation process before the EQ method is called. Both comparison values
        /// must be treated as non-object-references, so if they are not when passed in then the method will try to retrieve non-object values
        /// from them - if this fails then a Type Mismatch error will be raised (equivalent to calling VAL for both values). If there are no
        /// issues in preparing both comparison values, this will return DBNull.Value if either value is DBNull.Value and a boolean otherwise.
        /// </summary>
        object EQ(object l, object r);
        object? NOTEQ(object l, object r);
        object LT(object l, object r);
        object GT(object l, object r);
        object LTE(object l, object r);
        object GTE(object l, object r);
#pragma warning disable CA1716 // Identifiers should not match keywords
        bool IS(object l, object r);
#pragma warning restore CA1716 // Identifiers should not match keywords
        object EQV(object l, object r);
        object IMP(object l, object r);
        /// <summary>
        /// This takes the logic from LT but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which LT has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        bool StrictLT(object l, object r);
        /// <summary>
        /// This takes the logic from LTE but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which LTE has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        bool StrictLTE(object l, object r);
        /// <summary>
        /// This takes the logic from GT but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which GT has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        bool StrictGT(object l, object r);
        /// <summary>
        /// This takes the logic from GTE but throws an exception if a DBNull.Value is taken as part of the comparison (which is how it is able to
        /// return a boolean, rather than an object - which GTE has to since it may return a boolean OR DBNull.Value)
        /// </summary>
        bool StrictGTE(object l, object r);

        /// <summary>
        /// This returns the value without any immediate processing, but may keep a reference to it and dispose of it (where applicable) after
        /// the request completes (to try to avoid resources from not being cleaned up in the absence of the VBScript deterministic garbage
        /// collection - classes with a Class_Terminate function are translated into IDisposable types and, while IDisposable.Dispose will not
        /// be called by the translated code, it may be called after the request ends if the requests are tracked here. This will throw an
        /// exception for a null value.
        /// </summary>
#pragma warning disable CA1716 // Identifiers should not match keywords
        object NEW(object value);
#pragma warning restore CA1716 // Identifiers should not match keywords

        // Note that dimensions may be an empty set for NEWARRAY (such that "Dim a()" creates an empty array), though it is not permissible for
        // RESIZEARRAY (since "ReDim b()" is not valid, nor is "ReDim b", there must be at least one dimension). If an empty set of dimensions
        // is specified, the returned reference should be (object[])null, not an empty array such as new object[0]. -1 is a valid dimension size,
        // meaning there should be zero elements in that dimension (but the returned returned should be null). Some error conditions will result
        // in the target being set to null as well as an error being raised - eg. if a non-numeric string value is passed as one of the dimensions.
        // Some error conditions will not result in the target being changed - eg. if RESIZEARRAY is requested to change the array to give it
        // different dimensions, from (1, 1) to (1, 1, 1), for example. This is to be consistent with VBScript's behaviour.
        object NEWARRAY(IEnumerable<object> dimensions);
        object RESIZEARRAY(object array, IEnumerable<object> dimensions);

        // Builtin functions - TODO: These are not fully specified yet (eg. LEFT requires more than one parameter and INSTR requires multiple
        // parameters and overloads to deal with optional parameters)
        // - Type conversions
#pragma warning disable CA1716 // Identifiers should not match keywords
        byte CBYTE(object value);
        bool CBOOL(object value);
#pragma warning restore CA1716 // Identifiers should not match keywords
        decimal CCUR(object value);
#pragma warning disable CA1716 // Identifiers should not match keywords
        double CDBL(object value);
        DateTime CDATE(object value);
        Int16 CINT(object value);
        int CLNG(object value);
        float CSNG(object value);
        string CSTR(object value);
#pragma warning restore CA1716 // Identifiers should not match keywords
#pragma warning disable CA1720 // Identifier contains type name
        object INT(object value);
#pragma warning disable CA1716 // Identifiers should not match keywords
        string STRING(object numberOfTimesToRepeat, object character);
#pragma warning restore CA1716 // Identifiers should not match keywords
#pragma warning restore CA1720 // Identifier contains type name

        // - Number functions
        object ABS(object value);
        object ATN(object value);
        object COS(object value);
        object EXP(object value);
        object FIX(object value);
        object LOG(object value);
        object OCT(object value);
        float RND();
        float RND(object value);
        object ROUND(object expression); // TODO: See http://blogs.msdn.com/b/ericlippert/archive/2003/09/26/bankers-rounding.aspx
        object ROUND(object expression, object numDecimalPlaces); // TODO: See http://blogs.msdn.com/b/ericlippert/archive/2003/09/26/bankers-rounding.aspx
        object SGN(object value);
        object SIN(object value);
        object SQR(object value);
        object TAN(object value);
        // - String functions
        short ASC(object value);
        object ASCB(object value);
        short ASCW(object value);
        string CHR(object value);
        object CHRB(object value);
        object CHRW(object value);
        object ESCAPE(object value);
        object FORMATCURRENCY(object expression);
        object FORMATCURRENCY(object expression, object numDigitsAfterDecimal);
        object FORMATCURRENCY(object expression, object numDigitsAfterDecimal, object includeLeadingDigit);
        object FORMATCURRENCY(object expression, object numDigitsAfterDecimal, object includeLeadingDigit, object useParensForNegativeNumbers);
        object FORMATCURRENCY(object expression, object numDigitsAfterDecimal, object includeLeadingDigit, object useParensForNegativeNumbers, object groupDigits);
        object FORMATDATETIME(object dateValue);
        object FORMATDATETIME(object dateValue, object format);
        object FORMATNUMBER(object expression); // TODO: See http://blogs.msdn.com/b/ericlippert/archive/2003/09/26/53112.aspx
        object FORMATNUMBER(object expression, object numDigitsAfterDecimal);
        object FORMATNUMBER(object expression, object numDigitsAfterDecimal, object includeLeadingDigit);
        object FORMATNUMBER(object expression, object numDigitsAfterDecimal, object includeLeadingDigit, object useParensForNegativeNumbers);
        object FORMATNUMBER(object expression, object numDigitsAfterDecimal, object includeLeadingDigit, object useParensForNegativeNumbers, object groupDigits);
        object FORMATPERCENT(object expression);
        object FORMATPERCENT(object expression, object numDigitsAfterDecimal);
        object FORMATPERCENT(object expression, object numDigitsAfterDecimal, object includeLeadingDigit);
        object FORMATPERCENT(object expression, object numDigitsAfterDecimal, object includeLeadingDigit, object useParensForNegativeNumbers);
        object FORMATPERCENT(object expression, object numDigitsAfterDecimal, object includeLeadingDigit, object useParensForNegativeNumbers, object groupDigits);
        object FILTER(object inputStrings, object value);
        object FILTER(object inputStrings, object value, object include);
        object FILTER(object inputStrings, object value, object include, object compare);
        object HEX(object value);
        object INSTR(object valueToSearch, object valueToSearchFor);
        object INSTR(object startIndex, object valueToSearch, object valueToSearchFor);
        object INSTR(object startIndex, object valueToSearch, object valueToSearchFor, object compareMode);
        object INSTRB(object valueToSearch, object valueToSearchFor);
        object INSTRB(object startIndex, object valueToSearch, object valueToSearchFor);
        object INSTRB(object startIndex, object valueToSearch, object valueToSearchFor, object compareMode);
        object INSTRREV(object valueToSearch, object valueToSearchFor);
        object INSTRREV(object valueToSearch, object valueToSearchFor, object startIndex);
        object INSTRREV(object valueToSearch, object valueToSearchFor, object startIndex, object compareMode);
        object LEN(object value);
        object LENB(object value);
        object LEFT(object value, object maxLength);
        object LEFTB(object value, object maxLength);
        object MIDB(object value, object start);
        object MIDB(object value, object start, object length);
        object MID(object value, object start);
        object MID(object value, object start, object length);
        object RGB(object red, object green, object blue);
        object RIGHT(object value, object maxLength);
        object RIGHTB(object value, object maxLength);
        string REPLACE(object value, object toSearchFor, object toReplaceWith);
        string REPLACE(object value, object toSearchFor, object toReplaceWith, object startIndex);
        string REPLACE(object value, object toSearchFor, object toReplaceWith, object startIndex, object maxNumberOfReplacements);
        string REPLACE(object value, object toSearchFor, object toReplaceWith, object startIndex, object maxNumberOfReplacements, object compareMode);
        object SPACE(object value);
        object[] SPLIT(object value);
        object[] SPLIT(object value, object delimiter);
        object[] SPLIT(object value, object delimiter, object count);
        object[] SPLIT(object value, object delimiter, object count, object compare);
        object STRCOMP(object string1, object string2);
        object STRCOMP(object string1, object string2, object compare);
        object STRREVERSE(object value);
        object TRIM(object value);
        object LTRIM(object value);
        object RTRIM(object value);
        object LCASE(object value);
        object UNESCAPE(object value);
        object UCASE(object value);
        // - Type comparisons
        bool ISARRAY(object value);
        bool ISDATE(object value);
        bool ISEMPTY(object value);
        bool ISNULL(object value);
        bool ISNUMERIC(object value);
        bool ISOBJECT(object value);
        string TYPENAME(object value);
        object VARTYPE(object value);
        // - Array functions
        object ARRAY(params object[] value);
#pragma warning disable CA1716 // Identifiers should not match keywords
        void ERASE(object target, Action<object> targetSetter);
        void ERASE(object target, params object[] arguments);
        void ERASEFIXED(object target);
        void ASSIGNARRAYVARIABLE(object value, string name);
#pragma warning restore CA1716 // Identifiers should not match keywords
        string JOIN(object value);
        string JOIN(object value, object delimiter);
        int LBOUND(object value, object dimension);
        int LBOUND(object value);
        int UBOUND(object value);
        int UBOUND(object value, object dimension);
        // - Date functions
        DateTime NOW();
#pragma warning disable CA1716 // Identifiers should not match keywords
        DateTime DATE();
#pragma warning restore CA1716 // Identifiers should not match keywords
        DateTime TIME();
        object DATEADD(object interval, object number, object value);
        object DATEDIFF(object interval, object date1, object date2);
        object DATEDIFF(object interval, object date1, object date2, object firstDayOfWeek);
        object DATEDIFF(object interval, object date1, object date2, object firstDayOfWeek, object firstWeekOfYear);
        object DATEPART(object interval, object valueDate);
        object DATEPART(object interval, object valueDate, object firstDayOfWeek);
        object DATEPART(object interval, object valueDate, object firstDayOfWeek, object firstWeekOfYear);
        object DATESERIAL(object year, object month, object day);
        DateTime DATEVALUE(object value);
        object DAY(object value);
        object MONTH(object value);
        object MONTHNAME(object value);
        object MONTHNAME(object value, object abbreviate);
        object YEAR(object value);
        object WEEKDAY(object value);
        object WEEKDAY(object value, object firstDayOfWeek);
        object WEEKDAYNAME(object value);
        object WEEKDAYNAME(object value, object abbreviate);
        object WEEKDAYNAME(object value, object abbreviate, object firstDayOfWeek);
        object HOUR(object value);
        object MINUTE(object value);
        object SECOND(object value);
        DateTime TIMESERIAL(object hours, object minutes, object seconds);
        DateTime TIMEVALUE(object value);
        // - Object creation
        object CREATEOBJECT(object value);
        object GETOBJECT(object value);
        object GETOBJECT(object path, object value); // for 'DesiredNumberOfArgumentsMatchedAgainst'
        /// <summary>
        /// A statement that is only a name ("x") - VBScript calls it (issue #328): an object with a parameter-less default member (also a GetRef
        /// procedure) runs it; another object is 438 Object doesn't support this property or method; a value that is not an object (Empty, a number,
        /// a string, Null, an array) or Nothing is 13 Type mismatch
        /// </summary>
        void CALLSTATEMENT(object value);
        /// <summary>
        /// The context of a call statement with a member or arguments ("d.Count", "o.M 1", "d("a")") for CALL: the member is called as a method, as
        /// VBScript does (COM: DISPATCH_METHOD) - a property of an object is error 438, a variable of a class of the script error 5 (issue #422 T5)
        /// </summary>
        object STATEMENTCALL(object? context);
        object EVAL(object value);
        object EXECUTE(object value);
        object EXECUTEGLOBAL(object value);
        // code of the run time (issue #256): the scope that the code runs in comes first - the translation passes it
        object EVAL(Scopes.IScriptScope? callingScope, object value);
        object EXECUTE(Scopes.IScriptScope? callingScope, object value);
        object EXECUTEGLOBAL(Scopes.IGlobalScriptScope globalScope, object value);
        // - Misc
        object GETLOCALE();
        object GETUILANGUAGE();
        object GETREF(object value);
        object GETREF(object value, object scriptProcedures);

        /// <summary>
        /// The value of "obj.Member = GetRef(..)" (Let): the procedure is kept for SET - a property that takes an IDispatch (MSXML's
        /// onreadystatechange) gets the procedure itself, any other target its value (the procedure is called), as VBScript
        /// </summary>
        object LETREF(object procedure);
        object INPUTBOX(object prompt);
        object INPUTBOX(object prompt, object title);
        object INPUTBOX(object prompt, object title, object defaultValue);
        object LOADPICTURE(object value);
        object MSGBOX(object value);
        object MSGBOX(object value, object buttons);
        object MSGBOX(object value, object buttons, object title);
        string SCRIPTENGINE();
        int SCRIPTENGINEBUILDVERSION();
        int SCRIPTENGINEMAJORVERSION();
        int SCRIPTENGINEMINORVERSION();
        object SETLOCALE();
        object SETLOCALE(object value);

        object NEWREGEXP(); // TODO

        /// <summary>
        /// This will never be null (if there is no error then an ErrorDetails with Number zero will be returned)
        /// </summary>
        ErrorDetails ERR { get; }

        /// <summary>
        /// Returns the number of seconds that have elapsed since midnight
        /// </summary>
        Single TIMER();

        void RANDOMIZE();
        void RANDOMIZE(object seed);

        /// <summary>
        /// There are some occassions when the translated code needs to throw a runtime exception based on the content of the source code - eg.
        ///   WScript.Echo 1()
        /// It is clear that "1" is a numeric constant and not a function, and so may not be called as one. However, this is not invalid VBScript and so is
        /// not a compile time error, it is something that must result in an exception at runtime. In these cases, where it is known at the time of translation
        /// that an exception must be thrown, this method may be used to do so at runtime. This is different to SETERROR, since that records an exception that
        /// has already been thrown - this throws the specified exception (it returns an object, rather than void, for the same reason as the below signatures).
        /// </summary>
        object RAISEERROR(Exception e);

        // These method signatures have to return a value since these are what are called when the source code includes "Err.Raise 123", which VBScript allows
        // to exist in the form "If (Err.Raise(123)) Then" - if these didn't return values then there could be compile errors in the generated C# that were
        // valid VBScript.
        object RAISEERROR(object number);
        object RAISEERROR(object number, object source);
        object RAISEERROR(object number, object source, object description);
        object RAISEERROR(object number, object source, object description, object helpFile);
        object RAISEERROR(object number, object source, object description, object helpFile, object helpContext);

        void CLEARANYERROR();
        void SETERROR(Exception e);

        int GETERRORTRAPPINGTOKEN();
        void RELEASEERRORTRAPPINGTOKEN(int errorToken);

        void STARTERRORTRAPPINGANDCLEARANYERROR(int errorToken);
        void STOPERRORTRAPPINGANDCLEARANYERROR(int errorToken);

        // If this allows an error to be raised (ie. the error token does not have error-trapping currently enabled) then the token is then implicitly
        // released (so RELEASEERRORTRAPPINGTOKEN must be called at scope termination points if no errors occur or if they are all trapped, but if
        // there is an early exit due to an error not being caught, then the token will still be released)
        void HANDLEERROR(int errorToken, Action action);

        // Called by the translated code at the start of every loop iteration and procedure: aborts the run (ScriptAbortedException) when its execution
        // time limit is exceeded or the host cancelled it (issue #202)
        void CHECKABORT();

        // The error-handling IF behaviour described below sounds unbelievable, but it's true as demonstrated by the script -
        //
        //   On Error Resume Next
        //   If (GetValue()) Then
        //     WScript.Echo "Yes"
        //   End If
        //   Function GetValue()
        //     Err.Raise vbObjectError, "Test", "Test"
        //   End Function
        //
        // This example WILL enter the conditional, even though the GetValue function raises an error and doesn't even try to set its return value
        // to true. An even simplier example is to replace the GetValue() call with 1/0, which will result in a "Division by zero" error if ON
        // ERROR RESUME NEXT is not present, but which will result in both of the above loops being entered if it IS present).
        /// <summary>
        /// This layers error-handling on top of the IAccessValuesUsingVBScriptRules.IF method, if error-handling is enabled for the specified
        /// token then evaluation of the value will be attempted - if an error occurs then it will be recorded and the condition will be treated
        /// as true, since this is VBScript's behaviour. It will throw an exception for a null valueEvaluator or an invalid errorToken.
        /// </summary>
#pragma warning disable CA1716 // Identifiers should not match keywords
        bool IF(Func<object> valueEvaluator, int errorToken);
#pragma warning restore CA1716 // Identifiers should not match keywords
        void ValidateDateTimeLiteralAgainstCurrentCulture(params Tuple<string, int>[] literalsToValidate); // datetimeText, sourceLineNumber

        /// <summary>
        /// Where date literals were present in the source code, in a format that does not specify a date, they must be translated into dates at
        /// runtime. They must all be expanded to have whatever year it was when the request started - if the request happens to take sufficient
        /// time that the year ticks over during processing, all date literals (without explicit years) must be associated with the year when
        /// the request started. Note that if a new request starts with a different year, then date literals without years within that request
        /// must be associated with the new year (this is consistent with how the VBScript interpreter would re-process the script each time).
        /// </summary>
        DateParser DateLiteralParser { get; }

        T NnT<T>(T? targetInstance, string targetName) where T : class;
        object NnO(object? targetInstance, string? targetName);
    }
}
