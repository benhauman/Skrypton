using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// WbemScripting.SWbemDateTime: the CIM datetime of WMI ("yyyymmddHHMMSS.mmmmmmsUUU", the UTC offset in minutes; an interval
    /// "ddddddddHHMMSS.mmmmmm:000"; "*" for a field that is not specified) - Value, the fields, SetVarDate / GetVarDate (local time or UTC),
    /// SetFileTime / GetFileTime, as WMI (verified with cscript: a new one is "00000101000000.000000+000", an invalid value 0x80041021)
    /// </summary>
    [SourceClassName("SWbemDateTime")]
    [System.Reflection.DefaultMember("Value")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemDateTime : ScriptonIReflectOnClrType
    {
        public const string ProgId = "WbemScripting.SWbemDateTime";

        private static readonly Regex DateTimeFormat = new Regex(@"^(?<y>[\d*]{4})(?<mo>[\d*]{2})(?<d>[\d*]{2})(?<h>[\d*]{2})(?<mi>[\d*]{2})(?<s>[\d*]{2})\.(?<us>[\d*]{6})(?<sign>[+\-:])(?<utc>[\d*]{3})$", RegexOptions.CultureInvariant);
        private static readonly DateTime FileTimeEpoch = new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc);

        public ScriptonSWbemDateTime() : base(typeof(ScriptonSWbemDateTime))
        {
        }

        [DispId(10)] public int Year { get; set; }
        [DispId(11)] public int Month { get; set; } = 1;
        [DispId(12)] public int Day { get; set; } = 1;
        [DispId(13)] public int Hours { get; set; }
        [DispId(14)] public int Minutes { get; set; }
        [DispId(15)] public int Seconds { get; set; }
        [DispId(16)] public int Microseconds { get; set; }

        /// <summary>
        /// The offset from UTC in minutes
        /// </summary>
        [DispId(17)] public int UTC { get; set; }

        [DispId(18)] public bool IsInterval { get; set; }

        [DispId(20)] public bool YearSpecified { get; set; } = true;
        [DispId(21)] public bool MonthSpecified { get; set; } = true;
        [DispId(22)] public bool DaySpecified { get; set; } = true;
        [DispId(23)] public bool HoursSpecified { get; set; } = true;
        [DispId(24)] public bool MinutesSpecified { get; set; } = true;
        [DispId(25)] public bool SecondsSpecified { get; set; } = true;
        [DispId(26)] public bool MicrosecondsSpecified { get; set; } = true;
        [DispId(27)] public bool UTCSpecified { get; set; } = true;

        /// <summary>
        /// The CIM datetime text; an invalid one is 0x80041021 (Invalid syntax)
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public string Value
        {
            get
            {
                if (IsInterval)
                    return Field(Day, 8, DaySpecified) + Field(Hours, 2, HoursSpecified) + Field(Minutes, 2, MinutesSpecified) + Field(Seconds, 2, SecondsSpecified)
                        + "." + Field(Microseconds, 6, MicrosecondsSpecified) + ":000";
                return Field(Year, 4, YearSpecified) + Field(Month, 2, MonthSpecified) + Field(Day, 2, DaySpecified) + Field(Hours, 2, HoursSpecified)
                    + Field(Minutes, 2, MinutesSpecified) + Field(Seconds, 2, SecondsSpecified) + "." + Field(Microseconds, 6, MicrosecondsSpecified)
                    + ((UTC < 0) ? "-" : "+") + Field(Math.Abs(UTC), 3, UTCSpecified);
            }
            set
            {
                Match match = DateTimeFormat.Match(value ?? "");
                if (!match.Success)
                    throw CustomException.AsGiven(unchecked((int)0x80041021), "SWbemDateTime", "Invalid syntax ");
                IsInterval = match.Groups["sign"].Value == ":";
                if (IsInterval)
                {
                    string days = (value ?? "").Substring(0, 8);
                    (Day, DaySpecified) = Parse(days);
                    (Hours, HoursSpecified) = Parse(value!.Substring(8, 2));
                    (Minutes, MinutesSpecified) = Parse(value.Substring(10, 2));
                    (Seconds, SecondsSpecified) = Parse(value.Substring(12, 2));
                    (Microseconds, MicrosecondsSpecified) = Parse(value.Substring(15, 6));
                    return;
                }
                (Year, YearSpecified) = Parse(match.Groups["y"].Value);
                (Month, MonthSpecified) = Parse(match.Groups["mo"].Value);
                (Day, DaySpecified) = Parse(match.Groups["d"].Value);
                (Hours, HoursSpecified) = Parse(match.Groups["h"].Value);
                (Minutes, MinutesSpecified) = Parse(match.Groups["mi"].Value);
                (Seconds, SecondsSpecified) = Parse(match.Groups["s"].Value);
                (Microseconds, MicrosecondsSpecified) = Parse(match.Groups["us"].Value);
                (int utc, bool specified) = Parse(match.Groups["utc"].Value);
                UTC = (match.Groups["sign"].Value == "-") ? -utc : utc;
                UTCSpecified = specified;
            }
        }

        /// <summary>
        /// SetVarDate(dVarDate, [bIsLocal True]) - the date as local time (with the UTC offset of the time zone at that date) or as UTC (+000)
        /// </summary>
        [DispId(1)]
        public void SetVarDate(DateTime dVarDate, [Optional, DefaultParameterValue(true)] bool bIsLocal)
        {
            Set(dVarDate, bIsLocal ? (int)TimeZoneInfo.Local.GetUtcOffset(DateTime.SpecifyKind(dVarDate, DateTimeKind.Local)).TotalMinutes : 0);
        }

        /// <summary>
        /// GetVarDate([bIsLocal True]) - the date in local time, or in UTC
        /// </summary>
        [DispId(2)]
        public DateTime GetVarDate([Optional, DefaultParameterValue(true)] bool bIsLocal)
        {
            DateTime utc = ToUtc();
            return bIsLocal ? TimeZoneInfo.ConvertTimeFromUtc(utc, TimeZoneInfo.Local) : DateTime.SpecifyKind(utc, DateTimeKind.Unspecified);
        }

        /// <summary>
        /// SetFileTime(strFileTime, [bIsLocal True]) - a FILETIME (100 ns since 1601 UTC) as text
        /// </summary>
        [DispId(3)]
        public void SetFileTime(string strFileTime, [Optional, DefaultParameterValue(true)] bool bIsLocal)
        {
            DateTime utc = FileTimeEpoch.AddTicks(long.Parse(strFileTime ?? "0", CultureInfo.InvariantCulture));
            if (bIsLocal)
            {
                DateTime local = TimeZoneInfo.ConvertTimeFromUtc(utc, TimeZoneInfo.Local);
                Set(local, (int)TimeZoneInfo.Local.GetUtcOffset(utc).TotalMinutes);
            }
            else
            {
                Set(utc, 0);
            }
        }

        [DispId(4)]
        public string GetFileTime([Optional, DefaultParameterValue(true)] bool bIsLocal)
        {
            DateTime utc = ToUtc();
            DateTime time = bIsLocal ? TimeZoneInfo.ConvertTimeFromUtc(utc, TimeZoneInfo.Local) : utc;
            return (DateTime.SpecifyKind(time, DateTimeKind.Utc) - FileTimeEpoch).Ticks.ToString(CultureInfo.InvariantCulture);
        }

        private void Set(DateTime date, int utcOffset)
        {
            IsInterval = false;
            Year = date.Year;
            Month = date.Month;
            Day = date.Day;
            Hours = date.Hour;
            Minutes = date.Minute;
            Seconds = date.Second;
            Microseconds = (int)(date.Ticks % TimeSpan.TicksPerSecond / 10);
            UTC = utcOffset;
            YearSpecified = MonthSpecified = DaySpecified = HoursSpecified = MinutesSpecified = SecondsSpecified = MicrosecondsSpecified = UTCSpecified = true;
        }

        // an interval is no point in time: 0x80041001, as WMI
        private DateTime ToUtc()
        {
            if (IsInterval)
                throw CustomException.AsGiven(unchecked((int)0x80041001), "SWbemDateTime", "Generic failure ");
            return new DateTime(Math.Max(1, Year), Math.Max(1, Month), Math.Max(1, Day), Hours, Minutes, Seconds, DateTimeKind.Unspecified).AddTicks(Microseconds * 10L).AddMinutes(-UTC);
        }

        private static string Field(int value, int digits, bool specified) =>
            specified ? value.ToString(new string('0', digits), CultureInfo.InvariantCulture) : new string('*', digits);

        private static (int Value, bool Specified) Parse(string text) =>
            text.Contains("*") ? (0, false) : (int.Parse(text, CultureInfo.InvariantCulture), true);
    }
}
