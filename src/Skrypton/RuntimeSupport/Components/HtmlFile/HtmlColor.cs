using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The colors of a document (bgColor, fgColor, linkColor, alinkColor, vlinkColor) as MSHTML writes them, "#rrggbb" (verified with cscript): a
    /// color name of CSS, rgb(r, g, b), a number (0xRRGGBB; an Integer is 16 bits; more than 0xFFFFFF is white), "" (white), otherwise the legacy
    /// color value of HTML - the characters that are no hex digits are 0, the text is cut into three parts ("chucknorris" is #c00000,
    /// "#abc" #0a0b0c, "#12345" #123450). The system colors of Windows ("window", "ButtonFace") depend on the machine: they keep the color.
    /// </summary>
    internal static class HtmlColor
    {
        private static readonly Dictionary<string, int> Names = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            { "aliceblue", 0xf0f8ff }, { "antiquewhite", 0xfaebd7 }, { "aqua", 0x00ffff }, { "aquamarine", 0x7fffd4 }, { "azure", 0xf0ffff },
            { "beige", 0xf5f5dc }, { "bisque", 0xffe4c4 }, { "black", 0x000000 }, { "blanchedalmond", 0xffebcd }, { "blue", 0x0000ff },
            { "blueviolet", 0x8a2be2 }, { "brown", 0xa52a2a }, { "burlywood", 0xdeb887 }, { "cadetblue", 0x5f9ea0 }, { "chartreuse", 0x7fff00 },
            { "chocolate", 0xd2691e }, { "coral", 0xff7f50 }, { "cornflowerblue", 0x6495ed }, { "cornsilk", 0xfff8dc }, { "crimson", 0xdc143c },
            { "cyan", 0x00ffff }, { "darkblue", 0x00008b }, { "darkcyan", 0x008b8b }, { "darkgoldenrod", 0xb8860b }, { "darkgray", 0xa9a9a9 },
            { "darkgreen", 0x006400 }, { "darkgrey", 0xa9a9a9 }, { "darkkhaki", 0xbdb76b }, { "darkmagenta", 0x8b008b }, { "darkolivegreen", 0x556b2f },
            { "darkorange", 0xff8c00 }, { "darkorchid", 0x9932cc }, { "darkred", 0x8b0000 }, { "darksalmon", 0xe9967a }, { "darkseagreen", 0x8fbc8f },
            { "darkslateblue", 0x483d8b }, { "darkslategray", 0x2f4f4f }, { "darkslategrey", 0x2f4f4f }, { "darkturquoise", 0x00ced1 }, { "darkviolet", 0x9400d3 },
            { "deeppink", 0xff1493 }, { "deepskyblue", 0x00bfff }, { "dimgray", 0x696969 }, { "dimgrey", 0x696969 }, { "dodgerblue", 0x1e90ff },
            { "firebrick", 0xb22222 }, { "floralwhite", 0xfffaf0 }, { "forestgreen", 0x228b22 }, { "fuchsia", 0xff00ff }, { "gainsboro", 0xdcdcdc },
            { "ghostwhite", 0xf8f8ff }, { "gold", 0xffd700 }, { "goldenrod", 0xdaa520 }, { "gray", 0x808080 }, { "green", 0x008000 },
            { "greenyellow", 0xadff2f }, { "grey", 0x808080 }, { "honeydew", 0xf0fff0 }, { "hotpink", 0xff69b4 }, { "indianred", 0xcd5c5c },
            { "indigo", 0x4b0082 }, { "ivory", 0xfffff0 }, { "khaki", 0xf0e68c }, { "lavender", 0xe6e6fa }, { "lavenderblush", 0xfff0f5 },
            { "lawngreen", 0x7cfc00 }, { "lemonchiffon", 0xfffacd }, { "lightblue", 0xadd8e6 }, { "lightcoral", 0xf08080 }, { "lightcyan", 0xe0ffff },
            { "lightgoldenrodyellow", 0xfafad2 }, { "lightgray", 0xd3d3d3 }, { "lightgreen", 0x90ee90 }, { "lightgrey", 0xd3d3d3 }, { "lightpink", 0xffb6c1 },
            { "lightsalmon", 0xffa07a }, { "lightseagreen", 0x20b2aa }, { "lightskyblue", 0x87cefa }, { "lightslategray", 0x778899 }, { "lightslategrey", 0x778899 },
            { "lightsteelblue", 0xb0c4de }, { "lightyellow", 0xffffe0 }, { "lime", 0x00ff00 }, { "limegreen", 0x32cd32 }, { "linen", 0xfaf0e6 },
            { "magenta", 0xff00ff }, { "maroon", 0x800000 }, { "mediumaquamarine", 0x66cdaa }, { "mediumblue", 0x0000cd }, { "mediumorchid", 0xba55d3 },
            { "mediumpurple", 0x9370db }, { "mediumseagreen", 0x3cb371 }, { "mediumslateblue", 0x7b68ee }, { "mediumspringgreen", 0x00fa9a }, { "mediumturquoise", 0x48d1cc },
            { "mediumvioletred", 0xc71585 }, { "midnightblue", 0x191970 }, { "mintcream", 0xf5fffa }, { "mistyrose", 0xffe4e1 }, { "moccasin", 0xffe4b5 },
            { "navajowhite", 0xffdead }, { "navy", 0x000080 }, { "oldlace", 0xfdf5e6 }, { "olive", 0x808000 }, { "olivedrab", 0x6b8e23 },
            { "orange", 0xffa500 }, { "orangered", 0xff4500 }, { "orchid", 0xda70d6 }, { "palegoldenrod", 0xeee8aa }, { "palegreen", 0x98fb98 },
            { "paleturquoise", 0xafeeee }, { "palevioletred", 0xdb7093 }, { "papayawhip", 0xffefd5 }, { "peachpuff", 0xffdab9 }, { "peru", 0xcd853f },
            { "pink", 0xffc0cb }, { "plum", 0xdda0dd }, { "powderblue", 0xb0e0e6 }, { "purple", 0x800080 }, { "rebeccapurple", 0x663399 },
            { "red", 0xff0000 }, { "rosybrown", 0xbc8f8f }, { "royalblue", 0x4169e1 }, { "saddlebrown", 0x8b4513 }, { "salmon", 0xfa8072 },
            { "sandybrown", 0xf4a460 }, { "seagreen", 0x2e8b57 }, { "seashell", 0xfff5ee }, { "sienna", 0xa0522d }, { "silver", 0xc0c0c0 },
            { "skyblue", 0x87ceeb }, { "slateblue", 0x6a5acd }, { "slategray", 0x708090 }, { "slategrey", 0x708090 }, { "snow", 0xfffafa },
            { "springgreen", 0x00ff7f }, { "steelblue", 0x4682b4 }, { "tan", 0xd2b48c }, { "teal", 0x008080 }, { "thistle", 0xd8bfd8 },
            { "tomato", 0xff6347 }, { "turquoise", 0x40e0d0 }, { "violet", 0xee82ee }, { "wheat", 0xf5deb3 }, { "white", 0xffffff },
            { "whitesmoke", 0xf5f5f5 }, { "yellow", 0xffff00 }, { "yellowgreen", 0x9acd32 }, { "transparent", 0xffffff },
        };

        // the system colors of Windows: the color of the machine, not known here - the color is kept
        private static readonly HashSet<string> SystemColors = new HashSet<string>(
            new[]
            {
                "activeborder", "activecaption", "appworkspace", "background", "buttonface", "buttonhighlight", "buttonshadow", "buttontext",
                "captiontext", "graytext", "highlight", "highlighttext", "inactiveborder", "inactivecaption", "inactivecaptiontext", "infobackground",
                "infotext", "menu", "menutext", "scrollbar", "threeddarkshadow", "threedface", "threedhighlight", "threedlightshadow",
                "threedshadow", "window", "windowframe", "windowtext",
            },
            StringComparer.OrdinalIgnoreCase);

        private static readonly Regex Rgb = new Regex(@"^\s*rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)\s*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static string Normalize(object? value, string current)
        {
            switch (value)
            {
                case short integer:
                    return Format((ushort)integer); // an Integer of VBScript: its 16 bits (-1 is #00ffff, as MSHTML)
                case byte or int or long:
                    return Format(Math.Min(Math.Max(Convert.ToInt64(value, CultureInfo.InvariantCulture), 0), 0xFFFFFF));
                case double or float or decimal:
                    return Format(Math.Min(Math.Max((long)Math.Truncate(Convert.ToDouble(value, CultureInfo.InvariantCulture)), 0), 0xFFFFFF));
                case null or DBNull or bool:
                    return current; // MSHTML gives the color of a system color here
            }
            string text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
            if (text.Length == 0)
                return "#ffffff";
            string trimmed = text.Trim();
            if (Names.TryGetValue(trimmed, out int named))
                return Format(named);
            if (SystemColors.Contains(trimmed))
                return current;
            Match rgb = Rgb.Match(trimmed);
            if (rgb.Success)
                return Format((Channel(rgb.Groups[1].Value) << 16) | (Channel(rgb.Groups[2].Value) << 8) | Channel(rgb.Groups[3].Value));
            return Legacy(trimmed);
        }

        private static int Channel(string digits) => (int)Math.Min(255, long.Parse(digits.Length > 9 ? "999999999" : digits, CultureInfo.InvariantCulture));

        private static string Format(long rgb) => "#" + rgb.ToString("x6", CultureInfo.InvariantCulture);

        /// <summary>
        /// The rules for parsing a legacy color value of HTML (as MSHTML, without the "#rgb" shorthand of CSS)
        /// </summary>
        private static string Legacy(string text)
        {
            if (text.StartsWith("#", StringComparison.Ordinal))
                text = text.Substring(1);
            if (text.Length > 128)
                text = text.Substring(0, 128);
            var digits = new StringBuilder(new string(text.Select(c => Uri.IsHexDigit(c) ? c : '0').ToArray()));
            while ((digits.Length == 0) || (digits.Length % 3 != 0))
                digits.Append('0');
            int length = digits.Length / 3;
            string[] parts = { digits.ToString(0, length), digits.ToString(length, length), digits.ToString(2 * length, length) };
            if (length > 8)
            {
                parts = parts.Select(p => p.Substring(length - 8)).ToArray();
                length = 8;
            }
            while ((length > 2) && parts.All(p => p[0] == '0'))
            {
                parts = parts.Select(p => p.Substring(1)).ToArray();
                length--;
            }
            if (length > 2)
                parts = parts.Select(p => p.Substring(0, 2)).ToArray();
            return "#" + string.Concat(parts.Select(p => CultureInfo.InvariantCulture.TextInfo.ToLower(p.PadLeft(2, '0'))));
        }
    }
}
