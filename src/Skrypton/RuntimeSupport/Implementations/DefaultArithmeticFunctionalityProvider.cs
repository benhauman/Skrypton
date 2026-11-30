using Skrypton.RuntimeSupport.Exceptions;
using System;
using System.Globalization;
using System.Runtime.InteropServices;

namespace Skrypton.RuntimeSupport.Implementations
{
    /// <summary>
    /// This handles a subset of IProvideVBScriptCompatFunctionalityToIndividualRequests - the arithmetic functions. In VBScript, these are no simple task due to the wide
    /// variety of behaviours that are exhibited, depending upon the type of the value(s) being manipulated.
    /// </summary>
    public class DefaultArithmeticFunctionalityProvider
    {
        // These are going to be used repeatedly so let's calculate them once and reuse them
        private readonly static double MIN_DATE_VALUE_AS_DOUBLE = VBScriptConstants.EarliestPossibleDate.Subtract(VBScriptConstants.ZeroDate).TotalDays;
        private readonly static double MAX_DATE_VALUE_AS_DOUBLE = VBScriptConstants.LatestPossibleDate.Subtract(VBScriptConstants.ZeroDate).TotalDays;

        private readonly IAccessValuesUsingVBScriptRules _valueRetriever;
        public DefaultArithmeticFunctionalityProvider(IAccessValuesUsingVBScriptRules valueRetriever)
        {
            _valueRetriever = valueRetriever ?? throw new ArgumentNullException(nameof(valueRetriever));
        }

        public object ADD(object a, object b) => FiniteOrOverflow(AddOrSubtract(a, b, subtract: false), a, b);

        public object SUBT(object l, object r) => FiniteOrOverflow(AddOrSubtract(l, r, subtract: true), l, r);

        /// <summary>
        /// A Double (or Single) result that is infinite is an Overflow, as with VBScript (1E308 * 10 - issue #236)
        /// </summary>
        private static object FiniteOrOverflow(object result, object? a, object? b)
        {
            if (((result is double doubleResult) && double.IsInfinity(doubleResult)) || ((result is float singleResult) && float.IsInfinity(singleResult)))
                throw new VBScriptOverflowException("a:" + a + ", b:" + b);
            return result;
        }

        /// <summary>
        /// "+" and "-" with the subtype rules of VBScript (verified with cscript - issues #219, #221, #227):
        /// - Null with anything is Null, Empty with Empty an Integer 0
        /// - "+" of two strings (or a string and Empty) concatenates them, "-" of strings is a Double
        /// - Currency with anything but a Date is a Currency (an overflow is an error); Currency with a Date is a Date
        /// - a Date with a number is a Date (a Double if the result is outside of the Date range); Date + Date is a Date, Date - Date a Double
        /// - a string with a number is a Double
        /// - Single with Empty / Boolean / Byte / Integer / Single is a Single (a Double on overflow), with Long or Double a Double
        /// - Byte with Byte / Empty is a Byte if the result is 0-255; with a Boolean (also two Booleans) at least an Integer; Integer overflows into Long,
        ///   Long into Double
        /// </summary>
        private object AddOrSubtract(object? a, object? b, bool subtract)
        {
            object? l = _valueRetriever.VAL(a);
            object? r = _valueRetriever.VAL(b);
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return DBNull.Value;
            if ((l == null) && (r == null))
                return (Int16)0;

            string? lString = l as string;
            string? rString = r as string;
            if (!subtract)
            {
                if ((lString != null) && (rString != null))
                    return lString + rString;
                if (((lString != null) && (r == null)) || ((rString != null) && (l == null)))
                    return lString ?? rString!;
            }

            decimal? lCurrency = TryToCoerceIntoCurrency(l);
            decimal? rCurrency = TryToCoerceIntoCurrency(r);
            DateTime? lDate = TryToCoerceInto<DateTime>(l);
            DateTime? rDate = TryToCoerceInto<DateTime>(r);
            if (((lCurrency != null) && (rDate == null)) || ((rCurrency != null) && (lDate == null)))
            {
                decimal lValue = lCurrency ?? AsCurrencyOperand(l, a, b);
                decimal rValue = rCurrency ?? AsCurrencyOperand(r, a, b);
                decimal result;
                try
                {
                    result = subtract ? (lValue - rValue) : (lValue + rValue);
                }
                catch (OverflowException e)
                {
                    throw new VBScriptOverflowException($"a:{a}, b:{b}", e);
                }
                if ((result < VBScriptConstants.MinCurrencyValue) || (result > VBScriptConstants.MaxCurrencyValue))
                    throw new VBScriptOverflowException($"a:{a}, b:{b}");
                return result;
            }

            if ((lDate != null) || (rDate != null))
            {
                double lValue = (lDate != null) ? lDate.Value.ToOADate() : (lCurrency.HasValue ? (double)lCurrency.Value : AsDouble(l));
                double rValue = (rDate != null) ? rDate.Value.ToOADate() : (rCurrency.HasValue ? (double)rCurrency.Value : AsDouble(r));
                double result = subtract ? (lValue - rValue) : (lValue + rValue);
                if (subtract && (lDate != null) && (rDate != null))
                    return result; // the difference of two Dates is a number of days
                return DateOrDouble(result);
            }

            if ((lString != null) || (rString != null))
                return subtract ? (AsDouble(l) - AsDouble(r)) : (AsDouble(l) + AsDouble(r));

            if ((l is float) || (r is float))
            {
                double singleOrDoubleResult = subtract ? (AsDouble(l) - AsDouble(r)) : (AsDouble(l) + AsDouble(r));
                if (IsSingleSizedOperand(l) && IsSingleSizedOperand(r) && (singleOrDoubleResult >= float.MinValue) && (singleOrDoubleResult <= float.MaxValue))
                    return (float)singleOrDoubleResult;
                return singleOrDoubleResult;
            }

            if (!IsWholeNumberOperand(l) || !IsWholeNumberOperand(r))
                return subtract ? (AsDouble(l) - AsDouble(r)) : (AsDouble(l) + AsDouble(r));

            long wholeResult = subtract ? (WholeNumberValue(l) - WholeNumberValue(r)) : (WholeNumberValue(l) + WholeNumberValue(r));
            if (((l is byte) || (l == null)) && ((r is byte) || (r == null)) && (wholeResult >= byte.MinValue) && (wholeResult <= byte.MaxValue))
                return (byte)wholeResult;
            if (!(l is int) && !(r is int) && (wholeResult >= Int16.MinValue) && (wholeResult <= Int16.MaxValue))
                return (Int16)wholeResult;
            if ((wholeResult >= Int32.MinValue) && (wholeResult <= Int32.MaxValue))
                return (Int32)wholeResult;
            return (double)wholeResult;
        }

        /// <summary>
        /// The operand of a Currency operation that is not a Currency (nor a Date) as a Currency value - an overflow is an error
        /// </summary>
        private decimal AsCurrencyOperand(object? value, object? a, object? b)
        {
            try
            {
                return Convert.ToDecimal(AsDouble(value));
            }
            catch (OverflowException e)
            {
                throw new VBScriptOverflowException($"a:{a}, b:{b}", e);
            }
        }

        /// <summary>
        /// A number of days as a Date - or as a Double if it is outside of the range of Date (OLE Automation date, so that negative values are dates before 1899
        /// with a positive time of day)
        /// </summary>
        private static object DateOrDouble(double days)
        {
            if ((days >= MIN_DATE_VALUE_AS_DOUBLE) && (days <= MAX_DATE_VALUE_AS_DOUBLE))
                return DateTime.FromOADate(days);
            return days;
        }

        /// <summary>
        /// A number, or the number of days of a Date (OLE Automation date)
        /// </summary>
        private double AsDoubleOrDays(object? value) => (value is DateTime dateValue) ? dateValue.ToOADate() : AsDouble(value);

        private static bool IsSingleSizedOperand(object? value) => (value == null) || (value is bool) || (value is byte) || (value is Int16) || (value is float);

        private static bool IsWholeNumberOperand(object? value) => (value == null) || (value is bool) || (value is byte) || (value is Int16) || (value is int);

        private static long WholeNumberValue(object? value)
        {
            switch (value)
            {
                case null: return 0;
                case bool boolValue: return boolValue ? -1 : 0;
                case byte byteValue: return byteValue;
                case Int16 integerValue: return integerValue;
                default: return (int)value;
            }
        }

        public object SUBT(object value)
        {
            var valueSafe = _valueRetriever.VAL(value);
            if (valueSafe == null)
                return (Int16)0;
            else if (valueSafe == DBNull.Value)
                return DBNull.Value;

            // -True is the Integer 1, -False the Integer 0 (issue #227), a numeric string is negated as a Double
            if (valueSafe is bool boolValue)
                return boolValue ? (Int16)1 : (Int16)0;
            if (valueSafe is string)
                return -AsDouble(valueSafe);
            if (valueSafe is float singleValue)
                return -singleValue;

            // Force the value into a number (this will ensure that strings are parsed if they are numeric, but not if they're string representations of booleans
            // or dates, which aren't valid for this operation)
            valueSafe = _valueRetriever.NUM(valueSafe);

            // Bytes are easy - they're either zero, which is a no-op, or they need negating and returning as an Integer (Int16)
            var valueByte = TryToCoerceInto<byte>(valueSafe);
            if (valueByte != null)
            {
                if (valueByte.Value == 0)
                    return valueByte.Value;
                return (Int16)(-valueByte.Value);
            }

            // VBScript Integers (ie. Int16) are fairly simple - they are negated unless they are the one value that would overflow (-32768), in which case it will
            // become a Long (Int32)
            var valueInteger = TryToCoerceInto<Int16>(valueSafe);
            if (valueInteger != null)
            {
                if (valueInteger == Int16.MinValue)
                    return -valueInteger; // The minus operator will change the type to Int32 here (which is what we want)
                return (Int16)(-valueInteger);
            }

            // VBScript Longs (Int32) are basically the same as Integers
            var valueLong = TryToCoerceInto<Int32>(valueSafe);
            if (valueLong != null)
            {
                if (valueLong == Int32.MinValue)
                    return -((double)valueLong); // The minus operator will keep the type as Int32, which will overflow back to where we came from if we negate it - so cast to double first
                return (Int32)(-valueLong);
            }

            // Same sort of deal applies to Dates..
            var valueDate = TryToCoerceInto<DateTime>(valueSafe);
            if (valueDate != null)
                return DateOrDouble(-valueDate.Value.ToOADate());

            // Currency has no edge cases issues since the min Currency value = -(max Currency value)
            var valueCurrency = TryToCoerceInto<Decimal>(valueSafe);
            if (valueCurrency != null)
            {
                // the smallest Currency has no positive counterpart (-922337203685477.5808 to 922337203685477.5807 - issue #235)
                if (-valueCurrency.Value > VBScriptConstants.MaxCurrencyValue)
                    throw new VBScriptOverflowException("value:" + value);
                return -valueCurrency.Value;
            }

            // Fall back to a Double if all else fails
            return -AsDouble(valueSafe);
        }

        public object MULT(object? l, object? r) => FiniteOrOverflow(MultiplyCore(l, r), l, r);

        private object MultiplyCore(object? l, object? r)
        {
            // Address simplest cases first - ensure both values are non-object references (or may be coerced into value types), then check for double-Empty (Integer zero),
            // one-or-both-Null (Null), both-strings (concatenate) or one-string-with-Empty (return string). Note that single-Empty is not a simple case - for most values
            // it is (CInt(1) + Empty = CInt(1), for example) but when Empty is added to a Boolean then the type changes to an Integer.
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return DBNull.Value;
            if ((l == null) && (r == null))
                return (Int16)0;

            // Single with Empty / Boolean / Byte / Integer / Single is a Single (a Double on overflow), with anything else (Long, Currency, Double, Date, string) a
            // Double, as with VBScript (issue #221)
            if ((l is float) || (r is float))
            {
                double singleOrDoubleResult = AsDoubleOrDays(l) * AsDoubleOrDays(r);
                if (IsSingleSizedOperand(l) && IsSingleSizedOperand(r) && (singleOrDoubleResult >= float.MinValue) && (singleOrDoubleResult <= float.MaxValue))
                    return (float)singleOrDoubleResult;
                return singleOrDoubleResult;
            }

            // Multiplying two Booleans always returns an Integer, so the smallest type is the Byte - a Byte is only returned if BOTH values are Bytes or if one is a Byte
            // and the other is Empty (in which case a zero of type Byte will be returned)
            // by Empty will be an Integer zero.
            var lByte = TryToCoerceInto<byte>(l);
            var rByte = TryToCoerceInto<byte>(r);
            if ((lByte != null) && (rByte != null))
            {
                int overflowSafeResult = lByte.Value * rByte.Value; // 200 * 200 is the Long 40000 (it wrapped into an Integer)
                if (overflowSafeResult <= byte.MaxValue)
                    return (byte)overflowSafeResult;
                if (overflowSafeResult <= Int16.MaxValue)
                    return (Int16)overflowSafeResult;
                return overflowSafeResult;
            }
            if (((lByte != null) && (r == null)) || ((rByte != null) && (l == null)))
                return (byte)0;

            // Since multiplying Integers or Integers with Booleans or Integers with Bytes or Bytes with Booleans all result in an Integer being returned (unless an
            // overflow into a Long is required), we'll treat any Byte or Boolean values here as Integer. An Integer or Byte or Boolean multipled by Empty results
            // in an Integer zero.
            var lInteger = (lByte != null) ? ((Int16)lByte.Value) : TryToCoerceInto<Int16>(l);
            if (lInteger == null)
            {
                var lBoolean = TryToCoerceInto<bool>(l);
                if (lBoolean != null)
                    lInteger = lBoolean.Value ? (Int16)(-1) : (Int16)0;
            }
            var rInteger = (rByte != null) ? ((Int16)rByte.Value) : TryToCoerceInto<Int16>(r);
            if (rInteger == null)
            {
                var rBoolean = TryToCoerceInto<bool>(r);
                if (rBoolean != null)
                    rInteger = rBoolean.Value ? (Int16)(-1) : (Int16)0;
            }
            if ((lInteger != null) && (rInteger != null))
            {
                var overflowSafeResult = lInteger.Value * rInteger.Value;
                if ((overflowSafeResult >= Int16.MinValue) && (overflowSafeResult <= Int16.MaxValue))
                    return (Int16)overflowSafeResult;
                return overflowSafeResult;
            }
            if (((lInteger != null) && (r == null)) || ((rInteger != null) && (l == null)))
                return (Int16)0;

            // Long (aka Int32) is similar to Integer (Int16) - if both values are Longs or if one is Long and the other is a smaller type (Boolean, Byte, Integer) then
            // then Long, unless an overflow into Double is required
            var lLong = TryToCoerceInto<Int32>(l);
            var rLong = TryToCoerceInto<Int32>(r);
            if ((lLong == null) && (lInteger != null))
                lLong = (Int32)lInteger; // This will already have considered Boolean and Byte values where applicable (see above)
            if ((rLong == null) && (rInteger != null))
                rLong = (Int32)rInteger; // This will already have considered Boolean and Byte values where applicable (see above)
            if ((lLong != null) && (rLong != null))
            {
                var result = (Double)lLong.Value * (Double)rLong.Value;
                if ((result >= Int32.MinValue) && (result <= Int32.MaxValue))
                    return (Int32)result;
                return result;
            }
            if (((lLong != null) && (r == null)) || ((rLong != null) && (l == null)))
                return 0;

            // Two Currency value multiplied will result in a Currency. If the result is an overflow then an error is raised, rather than moving up to a Double. A Currency
            // multiplied by a Date or Double results in a Double, but any other type results in a Currency.
            var lCurrency = TryToCoerceInto<Decimal>(l);
            var rCurrency = TryToCoerceInto<Decimal>(r);
            if ((lCurrency != null) || (rCurrency != null))
            {
                Tuple<Decimal, Decimal>? currencyValuesToMultiplyIfAvailable;
                if ((lCurrency != null) && (rCurrency != null))
                {
                    currencyValuesToMultiplyIfAvailable = Tuple.Create(lCurrency.Value, rCurrency.Value);
                }
                else if ((lCurrency != null) && (rLong != null))
                {
                    currencyValuesToMultiplyIfAvailable = Tuple.Create(lCurrency.Value, (Decimal)rLong.Value);
                }
                else if ((rCurrency != null) && (lLong != null))
                {
                    currencyValuesToMultiplyIfAvailable = Tuple.Create(rCurrency.Value, (Decimal)lLong.Value);
                }
                else if ((l == null) || (r == null))
                {
                    // We know that one of the value is a Currency so if either of the values is null then we're combining a Currency with null (Empty in VBScript)
                    return 0m;
                }
                else
                {
                    currencyValuesToMultiplyIfAvailable = null;
                }

                if (currencyValuesToMultiplyIfAvailable != null)
                {
                    Decimal result;
                    try
                    {
                        result = currencyValuesToMultiplyIfAvailable.Item1 * currencyValuesToMultiplyIfAvailable.Item2;
                    }
                    catch (OverflowException e)
                    {
                        throw new VBScriptOverflowException($"l:{l}, r:{r}", e);
                    }
                    if ((result < VBScriptConstants.MinCurrencyValue) || (result > VBScriptConstants.MaxCurrencyValue))
                    {
                        throw new VBScriptOverflowException($"l:{l}, r:{r}");
                    }

                    return result;
                }
            }

            // Multiplying Dates or multiplying anything BY a Date will result in a Double. Might as well wrap this into a final treat-as-Double if nothing else matched
            // fallback (this covers numeric string cases too)
            var lDate = TryToCoerceInto<DateTime>(l);
            var rDate = TryToCoerceInto<DateTime>(r);
            var lDouble = (lDate != null) ? lDate.Value.ToOADate() : AsDouble(l);
            var rDouble = (rDate != null) ? rDate.Value.ToOADate() : AsDouble(r);
            return lDouble * rDouble;
        }

        public object DIV(object? l, object? r)
        {
            // Note: Null values trump division-by zero (so check them first) but overflow trumps division-by-zero, so we can't throw as soon as we find that "r" is zero,
            // we need to continue until we confirm that "l" does not overflow. Unlike MOD and INTDIV, Empty/Empty or 0/0 results in an Overflow, not a Division-by-zero.
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);
            if (l == DBNull.Value || r == DBNull.Value)
                return DBNull.Value;

            // Coerce the left and right values into Double-precision numbers for doing the maths
            // DateTime get special treatment to match VBScript behaviour where the underlying "value" is the total number of days of the DateTime
            var lDate = TryToCoerceInto<DateTime>(l);
            var rDate = TryToCoerceInto<DateTime>(r);
            var lDouble = (lDate != null) ? lDate.Value.ToOADate() : AsDouble(l);
            var rDouble = (rDate != null) ? rDate.Value.ToOADate() : AsDouble(r);

            // Throw an error if the divisor (right-hand-side) is 0. For the case where the left-hand-side is non-zero, a Division-by-zero error is thrown, however if the
            // left-hand-side is also zero, an Overflow error is thrown instead.
            if (rDouble == 0)
            {
                if (lDouble == 0)
                    throw new VBScriptOverflowException($"l:{l}, r:{r}");
                else
                    throw new VBScriptDivisionByZeroException($"l:{l}, r:{r}");
            }

            var dblResult = lDouble / rDouble;
            if (dblResult == 0)
                dblResult = 0; // no negative zero (Empty / True is 0, not -0)

            // If the calculation goes outside the representable bounds of a double-precision number (e.g. CDbl(1.7976931348623157e+308) / CDbl(0.1)), throw an Overflow error.
            if (double.IsInfinity(dblResult))
                throw new VBScriptOverflowException($"l:{l}, r:{r}");

            // There are specific cases where the return type will be Single instead of Double, but I *think* those are the only possible return types apart from Null, covered above.
            // If one side of the codeExpression is a Single and the other side of the codeExpression is Bool, Byte, Integer or Single - the result will be a Single, as long as the result
            // doesn't overflow the range of a single-precision number. If the result would overflow a Single (e.g. CSng(3.402823000e+38) / CSng(0.1)), it gets promoted to a Double.
            // - Empty divided by a Boolean, Byte, Integer or Single is a Single too (verified with cscript - issue #221)
            if ((l is float && (r is bool || r is byte || r is short || r is float)) ||
                (r is float && (l == null || l is bool || l is byte || l is short || l is float)) ||
                (l == null && (r is bool || r is byte || r is short)))
            {
                if (dblResult >= float.MinValue && dblResult <= float.MaxValue)
                    return (float)dblResult;
            }

            // All is well, return the result as a Double
            return dblResult;
        }

        public object INTDIV(object? l, object? r)
        {
            // Both operands are rounded (banker's rounding) to whole numbers, then divided with the result truncated towards zero. Null trumps division-by-zero.
            // Like MOD (and unlike DIV), Empty \ Empty is a Division-by-zero, not an Overflow. The result is a Byte if both operands are Bytes, an Integer if both
            // are Byte/Integer/Boolean/Empty, otherwise a Long (an Overflow is raised if the rounded values or the result do not fit in a Long).
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return DBNull.Value;

            long lValue = ToWholeNumberForIntegerDivision(l, l, r);
            long rValue = ToWholeNumberForIntegerDivision(r, l, r);
            if (rValue == 0)
                throw new VBScriptDivisionByZeroException($"l:{l}, r:{r}");

            long result = lValue / rValue;
            if ((l is byte) && (r is byte))
                return (byte)result;
            if (IsIntegerSizedForIntegerDivision(l) && IsIntegerSizedForIntegerDivision(r) && (result >= Int16.MinValue) && (result <= Int16.MaxValue))
                return (Int16)result;
            if ((result < Int32.MinValue) || (result > Int32.MaxValue))
                throw new VBScriptOverflowException($"l:{l}, r:{r}");
            return (Int32)result;
        }

        private static bool IsIntegerSizedForIntegerDivision(object? value)
        {
            return (value == null) || (value is byte) || (value is Int16) || (value is bool);
        }

        private long ToWholeNumberForIntegerDivision(object? value, object? l, object? r)
        {
            if (value == null)
                return 0;
            double doubleValue;
            var dateValue = TryToCoerceInto<DateTime>(value);
            if (dateValue != null)
                doubleValue = dateValue.Value.ToOADate();
            else
                doubleValue = AsDouble(value);
            try
            {
                return Convert.ToInt32(doubleValue); // Convert.ToInt32 uses banker's rounding, consistent with VBScript
            }
            catch (OverflowException e)
            {
                throw new VBScriptOverflowException($"l:{l}, r:{r}", e);
            }
        }

        public object POW(object? l, object? r)
        {
            // The result is always a Double (or Null if either operand is Null). A negative number raised to a non-integer power is an Invalid procedure call and a
            // result that can not be represented as a Double is an Overflow.
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return DBNull.Value;

            var lDate = TryToCoerceInto<DateTime>(l);
            var rDate = TryToCoerceInto<DateTime>(r);
            var lDouble = (lDate != null) ? lDate.Value.ToOADate() : AsDouble(l);
            var rDouble = (rDate != null) ? rDate.Value.ToOADate() : AsDouble(r);
            if ((lDouble < 0) && (Math.Floor(rDouble) != rDouble))
                throw new InvalidProcedureCallOrArgumentException($"l:{l}, r:{r}");

            var result = Math.Pow(lDouble, rDouble);
            if (double.IsInfinity(result) || double.IsNaN(result))
                throw new VBScriptOverflowException($"l:{l}, r:{r}");
            return result;
        }

        public object MOD(object? l, object? r)
        {
            // Note: Null values trump division-by zero (so check them first) but overflow trumps division-by-zero, so we can't throw as soon as we find that "r" is zero,
            // we need to continue until we confirm that "l" does not overflow. With the exception of double-Empty; there's no chance of an overflow then, it's definitely
            // safe to division-by-zero it!
            l = _valueRetriever.VAL(l);
            r = _valueRetriever.VAL(r);
            if ((l == DBNull.Value) || (r == DBNull.Value))
                return DBNull.Value;
            if ((l == null) && (r == null))
                throw new VBScriptDivisionByZeroException($"l:{l}, r:{r}");

            var rByte = TryToCoerceInto<byte>(r);
            if ((l == null) && (rByte != null))
                return (Int16)0; // Empty gets treated as an Integer, so the combined result is an Integer
            var lByte = TryToCoerceInto<byte>(l);
            if ((lByte != null) && (rByte != null))
            {
                if (rByte == 0)
                    throw new VBScriptDivisionByZeroException($"l:{l}, r:{r}");
                return (byte)(lByte % rByte);
            }

            var rInteger = (rByte != null) ? (Int16?)rByte.Value : TryToCoerceInto<Int16>(r);
            if ((rInteger == null) && (r != null))
            {
                var rBoolean = TryToCoerceInto<bool>(r);
                if (rBoolean != null)
                    rInteger = rBoolean.Value ? (Int16)(-1) : (Int16)0;
            }
            if ((l == null) && (rInteger != null))
                return (Int16)0;
            var lInteger = (lByte != null) ? (Int16?)lByte.Value : TryToCoerceInto<Int16>(l);
            if ((lInteger == null) && (l != null))
            {
                var lBoolean = TryToCoerceInto<bool>(l);
                if (lBoolean != null)
                    lInteger = lBoolean.Value ? (Int16)(-1) : (Int16)0;
            }
            if ((lInteger != null) && (rInteger != null))
            {
                if (rInteger == 0)
                    throw new VBScriptDivisionByZeroException($"l:{l}, r:{r}");
                return (Int16)(lInteger.Value % rInteger.Value);
            }

            var rLong = (rInteger != null) ? (int?)rInteger.Value : TryToCoerceInto<Int32>(r);
            if ((rLong == null) && (r != null))
            {
                try
                {
                    var rDate = TryToCoerceInto<DateTime>(r);
                    if (rDate != null)
                        rLong = Convert.ToInt32(rDate.Value.ToOADate());
                    else
                        rLong = Convert.ToInt32(AsDouble(r));
                }
                catch (OverflowException e)
                {
                    throw new VBScriptOverflowException($"l:{l}, r:{r}", e);
                }
            }
            if ((l == null) && (rLong != null))
                return (Int32)0;
            var lLong = (lInteger != null) ? (int?)lInteger.Value : TryToCoerceInto<Int32>(l);
            if ((lLong == null) && (l != null))
            {
                try
                {
                    var lDate = TryToCoerceInto<DateTime>(l);
                    if (lDate != null)
                        lLong = Convert.ToInt32(lDate.Value.ToOADate());
                    else
                        lLong = Convert.ToInt32(AsDouble(l));
                }
                catch (OverflowException e)
                {
                    throw new VBScriptOverflowException($"l:{l}, r:{r}", e);
                }
            }
            if ((r == null) || (rLong == 0))
                throw new VBScriptDivisionByZeroException($"l:{l}, r:{r}");
            return lLong! % rLong!;
        }

        private double AsDouble(object? value)
        {
            // The rules that the NUM function must abide by are the same as the ones we want applied here - try to interpret a value as a string by ensuring it is
            // a value type (requiring a default parameterless member if not a value type, otherwise an exception will be raised) and then checking for the already-
            // numeric-esque types (Boolean, Integer, Date, etc..) and allowing some flexibility (strings are allowed if they are numeric, but not if they are string
            // representations of boolean or date values). Null is not acceptable but Empty is.
            if (value is double vDouble)
                return vDouble;
            var numericValue = _valueRetriever.NUM(value);
            if (numericValue is double valDouble)
                return valDouble;
            return Convert.ToDouble(numericValue, CultureInfo.InvariantCulture);
        }

        private static T? TryToCoerceInto<T>(object? value) where T : struct
        {
            if (value is T)
                return (T)value;
            return (T?)null;
        }

        private static decimal? TryToCoerceIntoCurrency(object? value)
        {
            if (value != null && value is ScriptCurrencyWrapper currencyWrapper)
                return currencyWrapper.WrappedObject;
            return TryToCoerceInto<decimal>(value);
        }
    }
}