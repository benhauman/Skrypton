using System;
using System.Globalization;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// The text of a Double, Single or Currency as VBScript converts it (CStr, "&amp;", WScript.Echo, the arguments of the built-in components)
    /// </summary>
    public static class VBScriptNumberText
    {
        /// <summary>
        /// The text of a Double (15 significant digits), a Single (7) or a Currency (up to 4 decimal places, no trailing zeros), with the decimal separator of
        /// the culture - null for any other value. Exp(1) is "2.71828182845905", not .NET's round-trip "2.718281828459045".
        /// </summary>
        public static string? TryFormat(object? value, CultureInfo culture)
        {
            if (culture == null)
                throw new ArgumentNullException(nameof(culture));
            switch (value)
            {
                // a negative zero (Round(-0.4), -1.5 * 0) is 0 (issue #375)
                case double doubleValue:
                    return WithExponentAsVBScript((doubleValue == 0) ? "0" : doubleValue.ToString("G15", culture), maximumDecimalPlaces: 15, culture);
                case float singleValue:
                    return WithExponentAsVBScript((singleValue == 0) ? "0" : singleValue.ToString("G7", culture), maximumDecimalPlaces: 7, culture);
                case decimal currencyValue:
                    return currencyValue.ToString("0.####", culture); // 5, not the 5.0 of a .NET decimal (see issue #235)
                default:
                    return null;
            }
        }

        /// <summary>
        /// VBScript writes a small number without an exponent while it needs no more than 15 decimal places (7 for a Single): 0.00001, 0.0000001234,
        /// 0.000000000000001 - but 1E-20, 1.234E-16; .NET's G format uses the exponent from 1E-05 (issue #234). The digits are those of the G format.
        /// A number below 1 that needs more decimal places has the exponent: 1/30 is 3.33333333333333E-02, not 0.0333333333333333 (issue #375).
        /// </summary>
        private static string WithExponentAsVBScript(string formatted, int maximumDecimalPlaces, CultureInfo culture)
        {
            int exponentIndex = formatted.IndexOf("E-", StringComparison.Ordinal);
            if (exponentIndex < 0)
                return WithSmallExponent(formatted, maximumDecimalPlaces, culture);
            int exponent = int.Parse(formatted.Substring(exponentIndex + 2), NumberStyles.None, CultureInfo.InvariantCulture);
            string mantissa = formatted.Substring(0, exponentIndex);
            bool negative = mantissa.StartsWith(culture.NumberFormat.NegativeSign, StringComparison.Ordinal);
            if (negative)
                mantissa = mantissa.Substring(culture.NumberFormat.NegativeSign.Length);
            string digits = mantissa.Replace(culture.NumberFormat.NumberDecimalSeparator, "", StringComparison.Ordinal);
            int decimalPlaces = exponent + digits.Length - 1;
            if (decimalPlaces > maximumDecimalPlaces)
                return formatted;
            return (negative ? culture.NumberFormat.NegativeSign : "") + "0" + culture.NumberFormat.NumberDecimalSeparator + new string('0', exponent - 1) + digits;
        }

        private static string WithSmallExponent(string formatted, int maximumDecimalPlaces, CultureInfo culture)
        {
            string negativeSign = culture.NumberFormat.NegativeSign;
            bool negative = formatted.StartsWith(negativeSign, StringComparison.Ordinal);
            string number = negative ? formatted.Substring(negativeSign.Length) : formatted;
            string prefix = "0" + culture.NumberFormat.NumberDecimalSeparator;
            if (!number.StartsWith(prefix, StringComparison.Ordinal))
                return formatted; // 1 or more, or without decimal places
            string fraction = number.Substring(prefix.Length);
            if (fraction.Length <= maximumDecimalPlaces)
                return formatted;
            string digits = fraction.TrimStart('0');
            int exponent = fraction.Length - digits.Length + 1;
            string mantissa = (digits.Length > 1) ? digits.Substring(0, 1) + culture.NumberFormat.NumberDecimalSeparator + digits.Substring(1) : digits;
            return (negative ? negativeSign : "") + mantissa + "E-" + exponent.ToString("00", CultureInfo.InvariantCulture);
        }
    }
}
