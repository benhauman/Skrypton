using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace Skrypton.RuntimeSupport
{
    public static class VBScriptConstants
    {
        public static object? Empty { get { return null; } }

        /// <summary>
        /// This is what VBScript considers null to be (as opposed to actual null, which is what it consider Empty to be)
        /// </summary>
        public static object Null { get { return DBNull.Value; } }

        /// <summary>
        /// VBScript's Nothing reference is an uninitialised object, not the same as Empty which is an uninitialised value type and not the same as Null
        /// which is DBNull.Value. What this means under the hood is that Nothing is a VARIANT with type VT_DISPATCH and a null pointer (VarType 9,
        /// vbObject), Null is a VARIANT with type VT_NULL and Empty is a VARIANT with type VT_EMPTY. This means Empty is equivalent to .net's null,
        /// VBScript's Null can be mapped to DBNull.Value and Nothing is mapped to a ScriptDispatchWrapper that wraps null (it must stay wrapped
        /// inside the runtime so that VarType and IsObject can tell it apart from Empty). Note that if this Nothing reference is passed from VBScript into a .net
        /// COM component then it will appear as a .net null. This is expected and consistent behaviour with a Nothing reference generated
        /// natively in VBScript. See http://www.informit.com/articles/article.aspx?p=27219&amp;seqNum=8 for more about the DispatchWrapper.
        /// </summary>
        public static object Nothing { get { return new ScriptDispatchWrapper(null); } }

        /// <summary>
        /// The value of a dynamic array that has no elements allocated (Dim c(), or after Erase): an array (TypeName "Variant()", IsArray True) whose
        /// UBound and LBound are error 9 - unlike Array() (UBound -1). It is this one instance (issue #232).
        /// </summary>
        public static object UnallocatedArray { get; } = Array.CreateInstance(typeof(object), 0);

        // VarType Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs57.htm)
        public static short vbEmpty { get { return 0; } }
        public static short vbNull { get { return 1; } }
        public static short vbInteger { get { return 2; } }
        public static short vbLong { get { return 3; } }
        public static short vbSingle { get { return 4; } }
        public static short vbDouble { get { return 5; } }
        public static short vbCurrency { get { return 6; } }
        public static short vbDate { get { return 7; } }
        public static short vbString { get { return 8; } }
        public static short vbObject { get { return 9; } }
        public static short vbError { get { return 10; } }
        public static short vbBoolean { get { return 11; } }
        public static short vbVariant { get { return 12; } }
        public static short vbDataObject { get { return 13; } }
        public static short vbDecimal { get { return 14; } }
        public static short vbByte { get { return 17; } }
        public static short vbArray { get { return 8192; } }

        // MsgBox Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs49.htm) - don't know why these are defined, but they are!
        public static short vbOKOnly { get { return 0; } }
        public static short vbOKCancel { get { return 1; } }
        public static short vbAbortRetryIgnore { get { return 2; } }
        public static short vbYesNoCancel { get { return 3; } }
        public static short vbYesNo { get { return 4; } }
        public static short vbRetryCancel { get { return 5; } }
        public static short vbCritical { get { return 16; } }
        public static short vbQuestion { get { return 32; } }
        public static short vbExclamation { get { return 48; } }
        public static short vbInformation { get { return 64; } }
        public static short vbDefaultButton1 { get { return 0; } }
        public static short vbDefaultButton2 { get { return 256; } }
        public static short vbDefaultButton3 { get { return 512; } }
        public static short vbDefaultButton4 { get { return 768; } }
        public static short vbApplicationModal { get { return 0; } }
        public static short vbSystemModal { get { return 4096; } }
        public static short vbOK { get { return 1; } }
        public static short vbCancel { get { return 2; } }
        public static short vbAbort { get { return 3; } }
        public static short vbRetry { get { return 4; } }
        public static short vbIgnore { get { return 5; } }
        public static short vbYes { get { return 6; } }
        public static short vbNo { get { return 7; } }
        public static int vbMsgBoxHelpButton { get { return 16384; } }
        public static int vbMsgBoxSetForeground { get { return 65536; } }
        public static int vbMsgBoxRight { get { return 524288; } }
        public static int vbMsgBoxRtlReading { get { return 1048576; } }

        // Tristate constants (FormatNumber, FormatCurrency, ..)
        public static short vbUseDefault { get { return -2; } }
        public static short vbTrue { get { return -1; } }
        public static short vbFalse { get { return 0; } }

        // String Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs53.htm) - Strings, not .NET chars (TypeName was "Char" - issue #243)
        public static string vbCr { get { return "\r"; } } // Chr(13)
        public static string vbCrLf { get { return "\r\n"; } }
        public static string vbFormFeed { get { return "\f"; } } // Chr(12)
        public static string vbLf { get { return "\n"; } } // Chr(10)
        public static string vbNewLine { get { return "\r\n"; } } // vbCrLf on every platform, as with VBScript
        public static string vbNullChar { get { return "\0"; } }
        public static string vbNullString { get { return ""; } } // a String (it was Empty)
        public static string vbTab { get { return "\t"; } }
        public static string vbVerticalTab { get { return "\v"; } } // Chr(11)

        // Miscellaneous Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs47.htm)
        public static int vbObjectError { get { return -2147221504; } }

        // Comparison Constants  (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs35.htm)
        public static short vbBinaryCompare { get { return 0; } }
        public static short vbTextCompare { get { return 1; } }

        // Date and Time Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs39.htm)
        public static short vbSunday { get { return 1; } }
        public static short vbMonday { get { return 2; } }
        public static short vbTuesday { get { return 3; } }
        public static short vbWednesday { get { return 4; } }
        public static short vbThursday { get { return 5; } }
        public static short vbFriday { get { return 6; } }
        public static short vbSaturday { get { return 7; } }
        public static short vbFirstJan1 { get { return 1; } }
        public static short vbFirstFourDays { get { return 2; } }
        public static short vbFirstFullWeek { get { return 3; } }
        public static short vbUseSystem { get { return 0; } }
        public static short vbUseSystemDayOfWeek { get { return 0; } }

        // Colour Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs33.htm)
        public static int vbBlack { get { return 0x00; } }
        public static int vbRed { get { return 0xFF; } }
        public static int vbGreen { get { return 0xFF00; } }
        public static int vbYellow { get { return 0xFFFF; } }
        public static int vbBlue { get { return 0xFF0000; } }
        public static int vbMagenta { get { return 0xFF00FF; } }
        public static int vbCyan { get { return 0xFFFF00; } }
        public static int vbWhite { get { return 0xFFFFFF; } }

        // Date Format Constants (http://www.csidata.com/custserv/onlinehelp/vbsdocs/vbs37.htm)
        public static short vbGeneralDate { get { return 0; } }
        public static short vbLongDate { get { return 1; } }
        public static short vbShortDate { get { return 2; } }
        public static short vbLongTime { get { return 3; } }
        public static short vbShortTime { get { return 4; } }

        /// <summary>
        /// This is the date that VBScript returns for CDate(0)
        /// </summary>
        public static DateTime ZeroDate { get { return new DateTime(1899, 12, 30); } }

        /// <summary>
        /// This is the date that VBScript returns for DateSerial(0, 0, 0)
        /// </summary>
        public static DateTime ZeroDateSerial { get { return new DateTime(1999, 11, 30); } }

        /// <summary>
        /// This is the earliest date that VBScript will represent - equivalent to DateAdd("d", -29, DateAdd("m", -10, DateAdd("yyyy", -1899, DateSerial(0, 0, 0))))
        /// </summary>
        public static DateTime EarliestPossibleDate { get { return new DateTime(100, 1, 1); } }

        /// <summary>
        /// This is the latest date that VBScript will represent - trying to call DateSerial with parameters for a later date or trying to cast a number to
        /// a date that would be later than this date will fail (the first with an "Invalid procedure call or argument" and the latter with an "Overflow")
        /// </summary>
        public static DateTime LatestPossibleDate { get { return new DateTime(9999, 12, 31, 23, 59, 59); } }

        public static Decimal MinCurrencyValue { get { return -922337203685477.5808m; } } // the range of a Currency (a 64-bit integer of 1/10000 - issue #235)
        public static Decimal MaxCurrencyValue { get { return 922337203685477.5807m; } }

        /// <summary>
        /// The numeric constants of VBScript by their name (case-insensitive), for the parser: a Const with the name and the value of a built-in
        /// constant (Const vbTextCompare = 1 - issue #380)
        /// </summary>
        internal static IReadOnlyDictionary<string, int> Numbers { get; } = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            [nameof(vbEmpty)] = vbEmpty,
            [nameof(vbNull)] = vbNull,
            [nameof(vbInteger)] = vbInteger,
            [nameof(vbLong)] = vbLong,
            [nameof(vbSingle)] = vbSingle,
            [nameof(vbDouble)] = vbDouble,
            [nameof(vbCurrency)] = vbCurrency,
            [nameof(vbDate)] = vbDate,
            [nameof(vbString)] = vbString,
            [nameof(vbObject)] = vbObject,
            [nameof(vbError)] = vbError,
            [nameof(vbBoolean)] = vbBoolean,
            [nameof(vbVariant)] = vbVariant,
            [nameof(vbDataObject)] = vbDataObject,
            [nameof(vbDecimal)] = vbDecimal,
            [nameof(vbByte)] = vbByte,
            [nameof(vbArray)] = vbArray,
            [nameof(vbOKOnly)] = vbOKOnly,
            [nameof(vbOKCancel)] = vbOKCancel,
            [nameof(vbAbortRetryIgnore)] = vbAbortRetryIgnore,
            [nameof(vbYesNoCancel)] = vbYesNoCancel,
            [nameof(vbYesNo)] = vbYesNo,
            [nameof(vbRetryCancel)] = vbRetryCancel,
            [nameof(vbCritical)] = vbCritical,
            [nameof(vbQuestion)] = vbQuestion,
            [nameof(vbExclamation)] = vbExclamation,
            [nameof(vbInformation)] = vbInformation,
            [nameof(vbDefaultButton1)] = vbDefaultButton1,
            [nameof(vbDefaultButton2)] = vbDefaultButton2,
            [nameof(vbDefaultButton3)] = vbDefaultButton3,
            [nameof(vbDefaultButton4)] = vbDefaultButton4,
            [nameof(vbApplicationModal)] = vbApplicationModal,
            [nameof(vbSystemModal)] = vbSystemModal,
            [nameof(vbOK)] = vbOK,
            [nameof(vbCancel)] = vbCancel,
            [nameof(vbAbort)] = vbAbort,
            [nameof(vbRetry)] = vbRetry,
            [nameof(vbIgnore)] = vbIgnore,
            [nameof(vbYes)] = vbYes,
            [nameof(vbNo)] = vbNo,
            [nameof(vbMsgBoxHelpButton)] = vbMsgBoxHelpButton,
            [nameof(vbMsgBoxSetForeground)] = vbMsgBoxSetForeground,
            [nameof(vbMsgBoxRight)] = vbMsgBoxRight,
            [nameof(vbMsgBoxRtlReading)] = vbMsgBoxRtlReading,
            [nameof(vbUseDefault)] = vbUseDefault,
            [nameof(vbTrue)] = vbTrue,
            [nameof(vbFalse)] = vbFalse,
            [nameof(vbObjectError)] = vbObjectError,
            [nameof(vbBinaryCompare)] = vbBinaryCompare,
            [nameof(vbTextCompare)] = vbTextCompare,
            [nameof(vbSunday)] = vbSunday,
            [nameof(vbMonday)] = vbMonday,
            [nameof(vbTuesday)] = vbTuesday,
            [nameof(vbWednesday)] = vbWednesday,
            [nameof(vbThursday)] = vbThursday,
            [nameof(vbFriday)] = vbFriday,
            [nameof(vbSaturday)] = vbSaturday,
            [nameof(vbFirstJan1)] = vbFirstJan1,
            [nameof(vbFirstFourDays)] = vbFirstFourDays,
            [nameof(vbFirstFullWeek)] = vbFirstFullWeek,
            [nameof(vbUseSystem)] = vbUseSystem,
            [nameof(vbUseSystemDayOfWeek)] = vbUseSystemDayOfWeek,
            [nameof(vbBlack)] = vbBlack,
            [nameof(vbRed)] = vbRed,
            [nameof(vbGreen)] = vbGreen,
            [nameof(vbYellow)] = vbYellow,
            [nameof(vbBlue)] = vbBlue,
            [nameof(vbMagenta)] = vbMagenta,
            [nameof(vbCyan)] = vbCyan,
            [nameof(vbWhite)] = vbWhite,
            [nameof(vbGeneralDate)] = vbGeneralDate,
            [nameof(vbLongDate)] = vbLongDate,
            [nameof(vbShortDate)] = vbShortDate,
            [nameof(vbLongTime)] = vbLongTime,
            [nameof(vbShortTime)] = vbShortTime,
        };
    }

    public sealed class ScriptDispatchWrapper
    {
        // Parameters:
        //   obj:
        //     The object to be wrapped and converted to System.Runtime.InteropServices.VarEnum.VT_DISPATCH.
        //
        //
        // Exceptions:
        //   T:System.ArgumentException:
        //     obj is not a class or an array. -or- obj does not support IDispatch.
        //
        //   T:System.InvalidOperationException:
        //     The obj parameter was marked with a System.Runtime.InteropServices.ComVisibleAttribute
        //     attribute that was passed a value of false. -or- The obj parameter inherits from
        //     a type marked with a System.Runtime.InteropServices.ComVisibleAttribute attribute
        //     that was passed a value of false.
        public ScriptDispatchWrapper(object? obj)
        {
            //_ = nameof(DispatchWrapper);
            WrappedObject = obj;
        }

        //
        // Summary:
        //     Gets the object wrapped by the System.Runtime.InteropServices.DispatchWrapper.
        //
        //
        // Returns:
        //     The object wrapped by the System.Runtime.InteropServices.DispatchWrapper.
        public object? WrappedObject { get; }

        internal ScriptDispatchWrapper(object? obj, string sourceName) : this(obj)
        {
            SourceName = sourceName;
        }

        /// <summary>
        /// The name of the local variable or parameter that this Nothing was read from, for the description of error 424 (see NnO)
        /// </summary>
        internal string? SourceName { get; }
    }

#pragma warning disable CA1812
    internal sealed class ScriptCurrencyWrapper
#pragma warning restore CA1812
    {
        public ScriptCurrencyWrapper(decimal? value)
        {
            //_ = nameof(CurrencyWrapper);
            WrappedObject = value;
        }
        //public ScriptCurrencyWrapper(object value)
        //{
        //    _ = nameof(CurrencyWrapper);
        //}
        public decimal? WrappedObject { get; }
    }
}
