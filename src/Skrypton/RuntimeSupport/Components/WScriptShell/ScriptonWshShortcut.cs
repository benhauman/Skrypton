using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The WshShortcut of WshShell.CreateShortcut("....lnk") on the host's IHostShellLink. As WSH (verified with cscript): Hotkey takes and returns
    /// the names of WSH ("Alt+Ctrl+N", other names are error 5), IconLocation is "path,index", RelativePath can only be set, FullName only read;
    /// Save writes the file ("Unable to save shortcut" with the error of the system).
    /// </summary>
    [SourceClassName("IWshShortcut")] // TypeName(CreateObject("WScript.Shell").CreateShortcut("x.lnk")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonWshShortcut : ScriptonIReflectOnClrType
    {
        private const int HotkeyShift = 1;
        private const int HotkeyControl = 2;
        private const int HotkeyAlt = 4;
        private const int HotkeyExt = 8;

        // the key names that WSH takes for a Hotkey (and returns with this case), with their virtual keys; also A - Z and 0 - 9
        private static readonly (string Name, int VirtualKey)[] KeyNames = new (string, int)[]
        {
            ("LBUTTON", 0x01), ("RBUTTON", 0x02), ("Cancel", 0x03), ("MBUTTON", 0x04), ("Back", 0x08), ("Tab", 0x09), ("Clear", 0x0C), ("Return", 0x0D),
            ("Shift", 0x10), ("Control", 0x11), ("Menu", 0x12), ("Pause", 0x13), ("Escape", 0x1B), ("Space", 0x20), ("Prior", 0x21), ("Next", 0x22),
            ("End", 0x23), ("Home", 0x24), ("Left", 0x25), ("Up", 0x26), ("Right", 0x27), ("Down", 0x28), ("Select", 0x29), ("Print", 0x2A),
            ("Execute", 0x2B), ("Snapshot", 0x2C), ("Insert", 0x2D), ("Delete", 0x2E), ("Help", 0x2F), ("LWIN", 0x5B), ("RWIN", 0x5C), ("APPS", 0x5D),
            ("MULTIPLY", 0x6A), ("ADD", 0x6B), ("SEPARATOR", 0x6C), ("SUBTRACT", 0x6D), ("DECIMAL", 0x6E), ("DIVIDE", 0x6F), ("NumLock", 0x90),
            ("Scroll", 0x91), ("LSHIFT", 0xA0), ("RSHIFT", 0xA1), ("LCONTROL", 0xA2), ("RCONTROL", 0xA3), ("LMENU", 0xA4), ("RMENU", 0xA5),
            ("PROCESSKEY", 0xE5), ("ATTN", 0xF6), ("CRSEL", 0xF7), ("EXSEL", 0xF8), ("EREOF", 0xF9), ("PLAY", 0xFA), ("ZOOM", 0xFB), ("NONAME", 0xFC),
            ("PA1", 0xFD), ("OEM_CLEAR", 0xFE),
        }
        .Concat(Enumerable.Range(0, 10).Select(i => ("NUMPAD" + i.ToString(CultureInfo.InvariantCulture), 0x60 + i)))
        .Concat(Enumerable.Range(1, 24).Select(i => ("F" + i.ToString(CultureInfo.InvariantCulture), 0x6F + i)))
        .Concat(Enumerable.Range('A', 26).Select(c => (((char)c).ToString(), c)))
        .Concat(Enumerable.Range('0', 10).Select(c => (((char)c).ToString(), c)))
        .ToArray();

        private readonly IHostShellLink _link;

        public ScriptonWshShortcut(string fullName, IHostShellLink link) : base(typeof(ScriptonWshShortcut))
        {
            FullName = fullName ?? throw new ArgumentNullException(nameof(fullName));
            _link = link ?? throw new ArgumentNullException(nameof(link));
        }

        [DispId(0)]
        public string FullName { get; }

        [DispId(1000)]
        public string Arguments
        {
            get => _link.Arguments;
            set => _link.Arguments = value ?? "";
        }

        [DispId(1001)]
        public string Description
        {
            get => _link.Description;
            set => _link.Description = value ?? "";
        }

        [DispId(1002)]
        public string Hotkey
        {
            get => HotkeyText(_link.Hotkey);
            set => _link.Hotkey = ParseHotkey(value ?? "");
        }

        /// <summary>
        /// "path,index" ("" is error 5; without a comma or with an index that is not a number the index is 0)
        /// </summary>
        [DispId(1003)]
        public string IconLocation
        {
            get => _link.IconPath + "," + _link.IconIndex.ToString(CultureInfo.InvariantCulture);
            set
            {
                string location = value ?? "";
                if (location.Length == 0)
                    throw new InvalidProcedureCallOrArgumentException("'WshShortcut.IconLocation' (a location is required)");
                int comma = location.LastIndexOf(',');
                int index = 0;
                if ((comma >= 0) && !int.TryParse(location.Substring(comma + 1).Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out index))
                    index = 0;
                _link.SetIconLocation((comma < 0) ? location : location.Substring(0, comma), index);
            }
        }

        /// <summary>
        /// RelativePath can only be set (reading it is error 438, as WSH)
        /// </summary>
        [DispId(1004)]
        public string RelativePath
        {
            get => throw new ObjectDoesNotSupportPropertyOrMemberException("'WshShortcut.RelativePath' can only be set");
            set => _link.SetRelativePath(value ?? "");
        }

        [DispId(1005)]
        public string TargetPath
        {
            get => _link.TargetPath;
            set => _link.TargetPath = value ?? "";
        }

        [DispId(1006)]
        public int WindowStyle
        {
            get => _link.WindowStyle;
            set => _link.WindowStyle = value;
        }

        [DispId(1007)]
        public string WorkingDirectory
        {
            get => _link.WorkingDirectory;
            set => _link.WorkingDirectory = value ?? "";
        }

        [DispId(2001)]
        public void Save()
        {
            try
            {
                _link.Save();
            }
            catch (Exception e) when (!(e is SpecificVBScriptException))
            {
                throw new CustomException(SystemError(e), "WshShortcut.Save", $"Unable to save shortcut \"{FullName}\".");
            }
        }

        /// <summary>
        /// The error of the system as an HRESULT (an exception of .NET for a Win32 error carries it), otherwise E_FAIL
        /// </summary>
        internal static int SystemError(Exception e)
        {
            return ((e.HResult & unchecked((int)0xFFFF0000)) == unchecked((int)0x80070000)) ? e.HResult : unchecked((int)0x80004005);
        }

        private static string HotkeyText(int hotkey)
        {
            if (hotkey == 0)
                return "";
            int modifiers = (hotkey >> 8) & 0xFF;
            var parts = new List<string>();
            if ((modifiers & HotkeyAlt) != 0)
                parts.Add("Alt");
            if ((modifiers & HotkeyControl) != 0)
                parts.Add("Ctrl");
            if ((modifiers & HotkeyShift) != 0)
                parts.Add("Shift");
            if ((modifiers & HotkeyExt) != 0)
                parts.Add("Ext");
            int virtualKey = hotkey & 0xFF;
            parts.Add(KeyNames.FirstOrDefault(k => k.VirtualKey == virtualKey).Name ?? "");
            return string.Join("+", parts);
        }

        private static int ParseHotkey(string text)
        {
            if (text.Length == 0)
                return 0;
            string[] parts = text.Split('+');
            int modifiers = 0;
            for (int i = 0; i < parts.Length - 1; i++)
            {
                switch (parts[i].ToUpperInvariant())
                {
                    case "ALT":
                        modifiers |= HotkeyAlt;
                        break;
                    case "CTRL":
                        modifiers |= HotkeyControl;
                        break;
                    case "SHIFT":
                        modifiers |= HotkeyShift;
                        break;
                    case "EXT":
                        modifiers |= HotkeyExt;
                        break;
                    default:
                        throw new InvalidProcedureCallOrArgumentException($"'WshShortcut.Hotkey' ('{parts[i]}' is not a modifier)");
                }
            }
            string key = parts[parts.Length - 1];
            int virtualKey = 0; // "Ctrl+" - a hotkey without a key, as WSH
            if (key.Length != 0)
            {
                int position = Array.FindIndex(KeyNames, k => k.Name.Equals(key, StringComparison.OrdinalIgnoreCase));
                if (position < 0)
                    throw new InvalidProcedureCallOrArgumentException($"'WshShortcut.Hotkey' ('{key}' is not a key name)");
                virtualKey = KeyNames[position].VirtualKey;
            }
            return (modifiers << 8) | virtualKey;
        }
    }

    /// <summary>
    /// The WshURLShortcut of WshShell.CreateShortcut("....url") on the host's IHostUrlShortcut
    /// </summary>
    [SourceClassName("IWshURLShortcut")] // TypeName(CreateObject("WScript.Shell").CreateShortcut("x.url")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonWshUrlShortcut : ScriptonIReflectOnClrType
    {
        private readonly IHostUrlShortcut _shortcut;

        public ScriptonWshUrlShortcut(string fullName, IHostUrlShortcut shortcut) : base(typeof(ScriptonWshUrlShortcut))
        {
            FullName = fullName ?? throw new ArgumentNullException(nameof(fullName));
            _shortcut = shortcut ?? throw new ArgumentNullException(nameof(shortcut));
        }

        [DispId(0)]
        public string FullName { get; }

        /// <summary>
        /// The URL; one that the shell cannot read is 0x80041001 (URL_E_INVALID_SYNTAX) "Invalid syntax in URL", as WSH
        /// </summary>
        [DispId(1005)]
        public string TargetPath
        {
            get => _shortcut.TargetPath;
            set
            {
                try
                {
                    _shortcut.TargetPath = value ?? "";
                }
                catch (FormatException)
                {
                    throw new CustomException(unchecked((int)0x80041001), "WshURLShortcut.TargetPath", $"Invalid syntax in URL: \"{value}\".");
                }
            }
        }

        [DispId(2001)]
        public void Save()
        {
            try
            {
                _shortcut.Save();
            }
            catch (Exception e) when (!(e is SpecificVBScriptException))
            {
                throw new CustomException(ScriptonWshShortcut.SystemError(e), "WshURLShortcut.Save", $"Unable to save shortcut \"{FullName}\".");
            }
        }
    }
}
