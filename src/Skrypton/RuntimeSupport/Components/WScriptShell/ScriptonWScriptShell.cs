using System;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in WScript.Shell (WshShell). Processes are started through the host's IHostProcessControlHostService - starting processes from a
    /// script is a decision for the host, so Run / Exec / AppActivate raise an error if the host has not registered one. Environment variables are
    /// resolved through the host's IHostEnvironmentHostService, or the process environment if there is none.
    /// </summary>
    [SourceClassName("IWshShell3")] // TypeName(CreateObject("WScript.Shell")) is "IWshShell3" (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonWScriptShell : ScriptonIReflectOnClrType
    {
        public const string ProgId = "WScript.Shell";

        private readonly IRuntimeHost _runtimeHost;
        private readonly IHostEnvironmentHostService _environment;

        public ScriptonWScriptShell(IRuntimeHost runtimeHost) : base(typeof(ScriptonWScriptShell))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
            _environment = runtimeHost.TryGetRuntimeHostService<IHostEnvironmentHostService>() ?? DefaultHostEnvironmentHostService.Instance;
        }

        /// <summary>
        /// Run(Command, [WindowStyle = 1], [WaitOnReturn = False]) - returns the exit code if WaitOnReturn is True, otherwise 0
        /// </summary>
        [DispId(1000)]
        public int Run([In, MarshalAs(UnmanagedType.BStr)] string Command, [In, MarshalAs(UnmanagedType.Struct), Optional, DefaultParameterValue(1)] object? WindowStyle, [In, MarshalAs(UnmanagedType.Struct), Optional, DefaultParameterValue(false)] object? WaitOnReturn)
        {
            if (string.IsNullOrWhiteSpace(Command))
                throw new ArgumentException("WshShell.Run: a command is required", nameof(Command));

            // 0 hidden, 1 normal (default), 2 minimized, 3 maximized, 4 normal without activating, 5 show, 6 minimize, 7 minimized without activating, ..
            byte windowStyle = IsMissing(WindowStyle) ? (byte)1 : Convert.ToByte(WindowStyle, CultureInfo.InvariantCulture);
            bool waitOnReturn = !IsMissing(WaitOnReturn) && ToBool(WaitOnReturn!);
            try
            {
                return ProcessControl("Run").ProcessStart(Command, windowStyle, waitOnReturn);
            }
            catch (System.ComponentModel.Win32Exception e) when (e.NativeErrorCode != 0)
            {
                throw StartError(e, source: "", describe: false); // WshShell.Run has no source and no description (as with WSH)
            }
        }

        /// <summary>
        /// Exec(Command) - starts the command line application and returns a WshScriptExec: with the host's IHostProcessExecHostService the
        /// application runs while the script goes on (Status 0, StdIn, StdOut / StdErr read while it runs, Terminate), as WSH; otherwise it runs
        /// to its end through IHostProcessControlHostService.ProcessExec before Exec returns (Status 1)
        /// </summary>
        [DispId(3012)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object Exec([In, MarshalAs(UnmanagedType.BStr)] string Command)
        {
            if (string.IsNullOrWhiteSpace(Command))
                throw new ArgumentException("WshShell.Exec: a command is required", nameof(Command));
            try
            {
                IHostProcessExecHostService? running = _runtimeHost.TryGetRuntimeHostService<IHostProcessExecHostService>();
                if (running != null)
                    return new ScriptonWshScriptExec(running.ProcessExecStart(Command));
                return new ScriptonWshScriptExec(ProcessControl("Exec").ProcessExec(Command));
            }
            catch (System.ComponentModel.Win32Exception e) when (e.NativeErrorCode != 0)
            {
                throw StartError(e, source: "WshShell.Exec", describe: true);
            }
        }

        /// <summary>
        /// The error of Windows Script Host for a program that can not be started (issue #165): the Windows error as HRESULT_FROM_WIN32 (eg.
        /// 0x80070002 file not found, 0x80070005 access denied) - with the message of Windows (and a line break) as the description for Exec
        /// </summary>
        private static Exceptions.CustomException StartError(System.ComponentModel.Win32Exception error, string source, bool describe)
        {
            int hresult = unchecked((int)0x80070000) | (error.NativeErrorCode & 0xFFFF);
            string message = new System.ComponentModel.Win32Exception(error.NativeErrorCode).Message.TrimEnd();
            if (!message.EndsWith(".", StringComparison.Ordinal))
                message += "."; // the message of Windows ends with a period - .NET Framework's Win32Exception removes it
            return Exceptions.CustomException.AsGiven(hresult, source, describe ? message + "\r\n" : "");
        }

        /// <summary>
        /// AppActivate(App) - App is a process id or the title of a window (the title as it is, else the window whose title begins, else ends with
        /// it, without case - as WSH); False if there is none. A title needs the host's IHostWindowActivationHostService.
        /// </summary>
        [DispId(3010)]
        public bool AppActivate([MarshalAs(UnmanagedType.Struct)] object App, [MarshalAs(UnmanagedType.Struct), Optional, DefaultParameterValue(null)] object? Wait)
        {
            if ((App is string title) && !int.TryParse(title, NumberStyles.Integer, CultureInfo.InvariantCulture, out _))
            {
                IHostWindowActivationHostService windows = _runtimeHost.TryGetRuntimeHostService<IHostWindowActivationHostService>() ?? throw new InvalidOperationException(
                    $"WshShell.AppActivate: activating a window by its title requires the host to register an {nameof(IHostWindowActivationHostService)}");
                return windows.ActivateWindow(title);
            }
            return ProcessControl("AppActivate").ProcessActivate(Convert.ToInt32(App, CultureInfo.InvariantCulture));
        }

        /// <summary>
        /// CurrentDirectory - the current directory, through the host's IHostFileSystemHostService (the process's current directory if the host has
        /// none). A relative path is relative to the current one. The errors are those of the system without a description, as WSH (verified with
        /// cscript): a directory that does not exist 0x80070002 (ERROR_FILE_NOT_FOUND) if its parent exists, otherwise 0x80070003
        /// (ERROR_PATH_NOT_FOUND); an empty or invalid name 0x8007007B (ERROR_INVALID_NAME); a file 0x8007010B (ERROR_DIRECTORY).
        /// </summary>
        [DispId(3013)]
        public string CurrentDirectory
        {
            get => FileSystem.GetCurrentDirectory();
            set
            {
                IHostFileSystemHostService fileSystem = FileSystem;
                string path = value ?? "";
                int error;
                try
                {
                    fileSystem.SetCurrentDirectory(path);
                    return;
                }
                catch (System.IO.DirectoryNotFoundException)
                {
                    string? parent = (path.Length == 0) ? null : System.IO.Path.GetDirectoryName(path.TrimEnd('\\', '/'));
                    bool parentExists = (parent != null) && fileSystem.DirectoryExists((parent.Length == 0) ? "." : parent);
                    error = parentExists ? unchecked((int)0x80070002) : unchecked((int)0x80070003);
                }
                catch (ArgumentException)
                {
                    error = unchecked((int)0x8007007B);
                }
                catch (System.IO.IOException e) when ((e.HResult & unchecked((int)0xFFFF0000)) == unchecked((int)0x80070000))
                {
                    error = e.HResult; // a Win32 error (eg. ERROR_DIRECTORY for a file)
                }
                throw Skrypton.RuntimeSupport.Exceptions.CustomException.AsGiven(error, "", "");
            }
        }

        /// <summary>
        /// SpecialFolders - the WshSpecialFolders collection (see ScriptonWshSpecialFolders); SpecialFolders(name) is its Item (as VBScript applies the
        /// arguments of a property without parameters to the default member of its value)
        /// </summary>
        [DispId(100)]
        public object SpecialFolders([In, MarshalAs(UnmanagedType.Struct), Optional] object? Index)
        {
            var folders = new ScriptonWshSpecialFolders(FileSystem);
            return (Index is System.Reflection.Missing) ? folders : (object)folders.Item(Index!); // Empty (null) is the index 0
        }

        private IHostFileSystemHostService FileSystem => _runtimeHost.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;

        /// <summary>
        /// Popup(Text, [SecondsToWait = 0], [Title = "Windows Script Host"], [Type = 0]) - a message box through the host's IHostMessageBoxHostService
        /// that closes itself after SecondsToWait (0: it waits for the user); returns the button (the values of MsgBox) or -1 if the time ran out
        /// (verified with cscript)
        /// </summary>
        [DispId(1001)]
        public int Popup(
            [In, MarshalAs(UnmanagedType.BStr)] string Text,
            [In, MarshalAs(UnmanagedType.Struct), Optional] object? SecondsToWait,
            [In, MarshalAs(UnmanagedType.Struct), Optional] object? Title,
            [In, MarshalAs(UnmanagedType.Struct), Optional] object? Type)
        {
            int seconds = (SecondsToWait is System.Reflection.Missing) ? 0 : Convert.ToInt32(SecondsToWait, CultureInfo.InvariantCulture);
            string title = (Title is System.Reflection.Missing) ? "Windows Script Host" : (Convert.ToString(Title, CultureInfo.CurrentCulture) ?? "");
            int type = (Type is System.Reflection.Missing) ? 0 : Convert.ToInt32(Type, CultureInfo.InvariantCulture);
            IHostMessageBoxHostService messageBox = _runtimeHost.TryGetRuntimeHostService<IHostMessageBoxHostService>() ?? throw new InvalidOperationException(
                $"WshShell.Popup: a message box requires the host to register an {nameof(IHostMessageBoxHostService)}");
            return (int)messageBox.ShowMessageBox(Text ?? "", (MessageBoxButtons)type, title, seconds);
        }

        /// <summary>
        /// SendKeys(String, [Wait = False]) - keystrokes to the active window through the host's IHostSendKeysHostService; a string with an invalid
        /// syntax ("{BAD}", "{", "(a" ..) is error 5 and nothing is sent, as WSH (verified with cscript)
        /// </summary>
        [DispId(3011)]
        public void SendKeys([In, MarshalAs(UnmanagedType.BStr)] string String, [In, MarshalAs(UnmanagedType.Struct), Optional] object? Wait)
        {
            IHostSendKeysHostService sendKeys = _runtimeHost.TryGetRuntimeHostService<IHostSendKeysHostService>() ?? throw new InvalidOperationException(
                $"WshShell.SendKeys: sending keystrokes requires the host to register an {nameof(IHostSendKeysHostService)}");
            try
            {
                sendKeys.SendKeys(String ?? "", !(Wait is System.Reflection.Missing) && (Wait != null) && ToBool(Wait));
            }
            catch (ArgumentException e)
            {
                throw new Skrypton.RuntimeSupport.Exceptions.InvalidProcedureCallOrArgumentException($"'WshShell.SendKeys' ({e.Message})", e);
            }
        }

        /// <summary>
        /// CreateShortcut(PathLink) - a WshShortcut for a ".lnk" or a WshURLShortcut for a ".url" (not case-sensitive; other names are 0x80020009
        /// "The shortcut pathname must end with .lnk or .url.", as WSH), on the host's IHostShortcutHostService; the file is loaded if it exists
        /// and written by Save. A relative path is relative to the current directory (CurrentDirectory; FullName is the full path).
        /// </summary>
        [DispId(1002)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object CreateShortcut([In, MarshalAs(UnmanagedType.BStr)] string PathLink)
        {
            string path = PathLink ?? "";
            string extension = System.IO.Path.GetExtension(path);
            bool isLink = extension.Equals(".lnk", StringComparison.OrdinalIgnoreCase);
            if (!isLink && !extension.Equals(".url", StringComparison.OrdinalIgnoreCase))
                throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80020009), "WshShell.CreateShortcut", "The shortcut pathname must end with .lnk or .url.");
            string fullName = System.IO.Path.GetFullPath(System.IO.Path.Combine(FileSystem.GetCurrentDirectory(), path));
            IHostShortcutHostService shortcuts = _runtimeHost.TryGetRuntimeHostService<IHostShortcutHostService>() ?? throw new InvalidOperationException(
                $"WshShell.CreateShortcut: shortcuts require the host to register an {nameof(IHostShortcutHostService)}");
            return isLink
                ? new ScriptonWshShortcut(fullName, shortcuts.OpenShellLink(fullName))
                : new ScriptonWshUrlShortcut(fullName, shortcuts.OpenUrlShortcut(fullName));
        }

        [DispId(1006)]
        public string ExpandEnvironmentStrings([In, MarshalAs(UnmanagedType.BStr)] string Src)
        {
            return _environment.ExpandEnvironmentStrings(Src ?? "");
        }

        /// <summary>
        /// Environment([Type]) - the variables of "PROCESS", "SYSTEM" (the default), "USER" or "VOLATILE" (issue #107), through the host's
        /// IHostEnvironmentVariablesHostService - or, if the host has registered only its own IHostEnvironmentHostService, read through that (a
        /// sandboxed environment stays sandboxed) - or the process environment
        /// </summary>
        [DispId(200)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object Environment([In, MarshalAs(UnmanagedType.Struct), Optional, DefaultParameterValue("SYSTEM")] object? Type)
        {
            string type = IsMissing(Type) ? "SYSTEM" : (Convert.ToString(Type, CultureInfo.InvariantCulture) ?? "").Trim().ToUpperInvariant();
            if ((type != "PROCESS") && (type != "SYSTEM") && (type != "USER") && (type != "VOLATILE"))
                throw new Skrypton.RuntimeSupport.Exceptions.InvalidProcedureCallOrArgumentException($"'WshShell.Environment' (unknown environment '{Type}')");
            IHostEnvironmentVariablesHostService variables = _runtimeHost.TryGetRuntimeHostService<IHostEnvironmentVariablesHostService>()
                ?? ((_runtimeHost.TryGetRuntimeHostService<IHostEnvironmentHostService>() is IHostEnvironmentHostService hostEnvironment)
                    ? new ExpandingEnvironmentVariablesHostService(hostEnvironment)
                    : DefaultHostEnvironmentVariablesHostService.Instance);
            return new ScriptonWshEnvironment(variables, type);
        }

        /// <summary>
        /// LogEvent(Type, Message, [Target]) - an event log entry (issue #116) through the host's IHostEventLogHostService (the Windows Application
        /// log with the source WSH; System.Diagnostics.Trace if the host has none). Type 0 (success), 1 (error), 2 (warning), 4 (information), 8
        /// (audit success) or 16 (audit failure), other types are error 5. Returns True.
        /// </summary>
        [DispId(3000)]
        public bool LogEvent([In, MarshalAs(UnmanagedType.Struct)] object Type, [In, MarshalAs(UnmanagedType.BStr)] string Message, [In, MarshalAs(UnmanagedType.BStr), Optional, DefaultParameterValue("")] string? Target)
        {
            int type = Convert.ToInt32(Type, CultureInfo.InvariantCulture);
            if ((type != 0) && (type != 1) && (type != 2) && (type != 4) && (type != 8) && (type != 16))
                throw new Skrypton.RuntimeSupport.Exceptions.InvalidProcedureCallOrArgumentException($"'WshShell.LogEvent' ({type} is not an event type)");
            IHostEventLogHostService eventLog = _runtimeHost.TryGetRuntimeHostService<IHostEventLogHostService>() ?? DefaultHostEventLogHostService.Instance;
            eventLog.LogEvent(type, Message ?? "", string.IsNullOrEmpty(Target) ? null : Target);
            return true;
        }

        private const string RegReadErrorSource = "WshShell.RegRead";

        /// <summary>
        /// RegRead(Name) - a registry value through the host's IHostRegistryHostService (issue #122), as Windows Script Host returns it: REG_SZ /
        /// REG_EXPAND_SZ a String (not expanded), REG_DWORD a Long, REG_MULTI_SZ an array of Strings and REG_BINARY an array of Bytes (both as
        /// Variant arrays), REG_QWORD is a Type mismatch; a Name that ends with "\" is the default value of the key ("" if it has none). The root
        /// is HKCU, HKLM, HKCR or the full name (also HKEY_USERS, HKEY_CURRENT_CONFIG), case-sensitive; other roots and missing keys and values
        /// raise the errors of WSH.
        /// </summary>
        [DispId(2000)]
        public object RegRead([In, MarshalAs(UnmanagedType.BStr)] string Name)
        {
            string name = Name ?? "";
            ParseRegistryName(name, RegReadErrorSource, out string root, out string subKey, out string valueName);
            IHostRegistryHostService registry = Registry("RegRead", "reading");
            HostRegistryValue? value = registry.ReadValue(root, subKey, valueName, out bool keyExists);
            if (!keyExists)
                throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070002), RegReadErrorSource, $"Invalid root in registry key \"{name}\".");
            if (value == null)
            {
                if (valueName.Length == 0)
                    return ""; // the default value of a key that has none
                throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070002), RegReadErrorSource, $"Unable to open registry key \"{name}\" for reading.");
            }
            switch (value.Kind)
            {
                case HostRegistryValueKind.DWord:
                    return Convert.ToInt32(value.Data, CultureInfo.InvariantCulture);
                case HostRegistryValueKind.MultiSz:
                    return ((string[])value.Data).Cast<object>().ToArray();
                case HostRegistryValueKind.Binary:
                    return ((byte[])value.Data).Cast<object>().ToArray();
                case HostRegistryValueKind.Sz:
                case HostRegistryValueKind.ExpandSz:
                    return Convert.ToString(value.Data, CultureInfo.InvariantCulture) ?? "";
                default:
                    throw new Skrypton.RuntimeSupport.TypeMismatchException($"'WshShell.RegRead' ({name} is a {value.Kind} value)");
            }
        }

        private const string RegWriteErrorSource = "WshShell.RegWrite";

        private const string RegDeleteErrorSource = "WshShell.RegDelete";

        /// <summary>
        /// RegWrite(Name, Value, [Type = "REG_SZ"]) - writes a value through the host's IHostRegistryHostService, as Windows Script Host (verified
        /// with cscript): the Type is "REG_SZ", "REG_EXPAND_SZ", "REG_DWORD" or "REG_BINARY" (case-sensitive, other types are error 5); REG_SZ /
        /// REG_EXPAND_SZ store the Value as a string (True is "-1", Null is a Type mismatch); REG_DWORD stores it as a Long (rounded to even, beyond
        /// a Long an Overflow, text that is not a number a Type mismatch); REG_BINARY stores the bytes of a Byte (1), an Integer (2) or a Long (4),
        /// other values are a Type mismatch. A Name that ends with "\" is the default value of the key; the key and its parents are created. The
        /// errors of WSH: a root that is not known 0x80070003, access denied 0x80070005 (both "Invalid root in registry key").
        /// </summary>
        [DispId(2001)]
        public void RegWrite(
            [In, MarshalAs(UnmanagedType.BStr)] string Name,
            [In, MarshalAs(UnmanagedType.Struct)] object? Value,
            [In, MarshalAs(UnmanagedType.Struct), Optional] object? Type)
        {
            string name = Name ?? "";
            string type = (Type is System.Reflection.Missing) ? "REG_SZ" : (Convert.ToString(Type, CultureInfo.InvariantCulture) ?? "");
            HostRegistryValue value;
            switch (type)
            {
                case "REG_SZ":
                    value = new HostRegistryValue(HostRegistryValueKind.Sz, ToRegistryString(Value));
                    break;
                case "REG_EXPAND_SZ":
                    value = new HostRegistryValue(HostRegistryValueKind.ExpandSz, ToRegistryString(Value));
                    break;
                case "REG_DWORD":
                    value = new HostRegistryValue(HostRegistryValueKind.DWord, ToRegistryDWord(Value));
                    break;
                case "REG_BINARY":
                    value = new HostRegistryValue(HostRegistryValueKind.Binary, ToRegistryBinary(Value));
                    break;
                default:
                    throw new Skrypton.RuntimeSupport.Exceptions.InvalidProcedureCallOrArgumentException($"'WshShell.RegWrite' ('{type}' is not a type that RegWrite writes)");
            }
            ParseRegistryName(name, RegWriteErrorSource, out string root, out string subKey, out string valueName);
            if (!Registry("RegWrite", "writing").WriteValue(root, subKey, valueName, value))
                throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070005), RegWriteErrorSource, $"Invalid root in registry key \"{name}\".");
        }

        /// <summary>
        /// RegDelete(Name) - deletes a value, or a key if the Name ends with "\", through the host's IHostRegistryHostService, as Windows Script Host
        /// (verified with cscript): a key that has subkeys is not deleted (0x80070005); a value or a key that does not exist is 0x80070002 ("Unable
        /// to remove registry key", "Invalid root in registry key" for a value of a key that does not exist); a root that is not known 0x80070003.
        /// </summary>
        [DispId(2002)]
        public void RegDelete([In, MarshalAs(UnmanagedType.BStr)] string Name)
        {
            string name = Name ?? "";
            ParseRegistryName(name, RegDeleteErrorSource, out string root, out string subKey, out string valueName);
            IHostRegistryHostService registry = Registry("RegDelete", "deleting from");
            HostRegistryDeleteResult result = (valueName.Length == 0) ? registry.DeleteKey(root, subKey) : registry.DeleteValue(root, subKey, valueName);
            switch (result)
            {
                case HostRegistryDeleteResult.Deleted:
                    return;
                case HostRegistryDeleteResult.KeyNotFound when valueName.Length != 0:
                    throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070002), RegDeleteErrorSource, $"Invalid root in registry key \"{name}\".");
                case HostRegistryDeleteResult.AccessDenied:
                    throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070005), RegDeleteErrorSource, $"Unable to remove registry key \"{name}\".");
                default:
                    throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070002), RegDeleteErrorSource, $"Unable to remove registry key \"{name}\".");
            }
        }

        private static string ToRegistryString(object? value)
        {
            // as the conversion of a VARIANT to a string (VariantChangeType): True is "-1", Empty is ""
            if (value is DBNull)
                throw new TypeMismatchException("'WshShell.RegWrite' (Null is not a string)");
            if (value is bool boolean)
                return boolean ? "-1" : "0";
            return Convert.ToString(value, CultureInfo.CurrentCulture) ?? "";
        }

        private static int ToRegistryDWord(object? value)
        {
            double number;
            if (value == null)
                number = 0; // Empty
            else if (value is bool boolean)
                number = boolean ? -1 : 0;
            else if ((value is string text) && double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out double parsed))
                number = parsed;
            else if ((value is IConvertible) && !(value is string) && !(value is DBNull) && !(value is DateTime))
                number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            else
                throw new TypeMismatchException($"'WshShell.RegWrite' ({value} is not a number for REG_DWORD)");
            number = Math.Round(number, MidpointRounding.ToEven);
            if ((number < int.MinValue) || (number > int.MaxValue))
                throw new Skrypton.RuntimeSupport.Exceptions.VBScriptOverflowException(number);
            return (int)number;
        }

        private static byte[] ToRegistryBinary(object? value)
        {
            // the bytes of the VARIANT: a Byte, an Integer or a Long (little-endian, as Windows stores them)
            switch (value)
            {
                case byte b:
                    return new[] { b };
                case short integer:
                    return new[] { (byte)integer, (byte)(integer >> 8) };
                case int number:
                    return new[] { (byte)number, (byte)(number >> 8), (byte)(number >> 16), (byte)(number >> 24) };
                default:
                    throw new TypeMismatchException("'WshShell.RegWrite' (REG_BINARY needs a Byte, an Integer or a Long)");
            }
        }

        /// <summary>
        /// The root (its full name), the key below it and the value name ("" for the default value of the key) of a registry name as WSH reads it
        /// </summary>
        private static void ParseRegistryName(string name, string errorSource, out string root, out string subKey, out string valueName)
        {
            int separator = name.IndexOf('\\');
            root = ((separator < 0) ? null : ToRegistryRoot(name.Substring(0, separator)))
                ?? throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070003), errorSource, $"Invalid root in registry key \"{name}\".");
            string path = name.Substring(separator + 1);
            int lastSeparator = path.LastIndexOf('\\');
            subKey = (lastSeparator < 0) ? "" : path.Substring(0, lastSeparator);
            valueName = (lastSeparator < 0) ? path : path.Substring(lastSeparator + 1);
        }

        private IHostRegistryHostService Registry(string member, string action)
        {
            return _runtimeHost.TryGetRuntimeHostService<IHostRegistryHostService>() ?? throw new InvalidOperationException(
                $"WshShell.{member}: {action} the registry requires the host to register an {nameof(IHostRegistryHostService)}");
        }

        private static string? ToRegistryRoot(string root)
        {
            // case-sensitive, as with Windows Script Host ("hklm" is an invalid root); HKU and HKCC are not abbreviations WSH knows
            switch (root)
            {
                case "HKCU":
                case "HKEY_CURRENT_USER":
                    return "HKEY_CURRENT_USER";
                case "HKLM":
                case "HKEY_LOCAL_MACHINE":
                    return "HKEY_LOCAL_MACHINE";
                case "HKCR":
                case "HKEY_CLASSES_ROOT":
                    return "HKEY_CLASSES_ROOT";
                case "HKEY_USERS":
                case "HKEY_CURRENT_CONFIG":
                    return root;
                default:
                    return null;
            }
        }

        private IHostProcessControlHostService ProcessControl(string member)
        {
            return _runtimeHost.TryGetRuntimeHostService<IHostProcessControlHostService>() ?? throw new InvalidOperationException(
                $"WshShell.{member}: starting or controlling processes requires the host to register an {nameof(IHostProcessControlHostService)}"
            );
        }

        private static bool IsMissing(object? value) => (value == null) || (value is System.Reflection.Missing);

        private static bool ToBool(object value)
        {
            if (value is bool boolean)
                return boolean;
            if (value is string text)
                return bool.TryParse(text, out bool parsed) ? parsed : (Convert.ToDouble(text, CultureInfo.InvariantCulture) != 0);
            return Convert.ToDouble(value, CultureInfo.InvariantCulture) != 0;
        }
    }

    /// <summary>
    /// The WshScriptExec returned by WshShell.Exec - of an application that runs (IHostRunningProcess: Status 0 until it exits, StdIn, the output
    /// read while it runs, Terminate) or that has already finished (HostProcessExecResult: Status 1); see ScriptonWScriptShell.Exec
    /// </summary>
    [SourceClassName("WshScriptExec")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonWshScriptExec : ScriptonIReflectOnClrType
    {
        private readonly HostProcessExecResult? _result;
        private readonly IHostRunningProcess? _process;
        private bool _terminated;

        public ScriptonWshScriptExec(HostProcessExecResult result) : base(typeof(ScriptonWshScriptExec))
        {
            _result = result ?? throw new ArgumentNullException(nameof(result));
            StdIn = ScriptonExecTextStream.ForWriting(System.IO.TextWriter.Null);
            StdOut = new ScriptonTextStream(result.StdOut);
            StdErr = new ScriptonTextStream(result.StdErr);
        }

        public ScriptonWshScriptExec(IHostRunningProcess process) : base(typeof(ScriptonWshScriptExec))
        {
            _process = process ?? throw new ArgumentNullException(nameof(process));
            StdIn = ScriptonExecTextStream.ForWriting(process.StandardInput, () => process.HasExited);
            StdOut = ScriptonExecTextStream.ForReading(process.StandardOutput);
            StdErr = ScriptonExecTextStream.ForReading(process.StandardError);
        }

        /// <summary>
        /// 0 (WshRunning) while the application runs, 1 (WshFinished) when it has ended
        /// </summary>
        [DispId(1)]
        public int Status => ((_process == null) || _process.HasExited) ? 1 : 0;

        /// <summary>
        /// The exit code once the application has ended (0 while it runs and after Terminate, as WSH)
        /// </summary>
        [DispId(2)]
        public int ExitCode => (_process == null) ? _result!.ExitCode : ((_terminated || !_process.HasExited) ? 0 : _process.ExitCode);

        [DispId(3)]
        public int ProcessID => _process?.ProcessId ?? _result!.ProcessId;

        /// <summary>
        /// The standard input of the application (a TextStream to write to)
        /// </summary>
        [DispId(7)]
        public object StdIn { get; }

        [DispId(4)]
        public object StdOut { get; }

        [DispId(5)]
        public object StdErr { get; }

        /// <summary>
        /// Ends the application (nothing if it has already ended)
        /// </summary>
        [DispId(6)]
        public void Terminate()
        {
            if ((_process == null) || _process.HasExited)
                return;
            _terminated = true;
            _process.Terminate();
        }
    }

    /// <summary>
    /// A read-only TextStream over captured text (WshScriptExec.StdOut / StdErr)
    /// </summary>
    [SourceClassName("TextStream")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonTextStream : ScriptonIReflectOnClrType
    {
        private readonly string _text;
        private int _position;

        public ScriptonTextStream(string text) : base(typeof(ScriptonTextStream))
        {
            _text = text ?? "";
        }

        [DispId(1)]
        public bool AtEndOfStream => _position >= _text.Length;

        [DispId(2)]
        public string ReadAll()
        {
            string rest = _text.Substring(_position);
            _position = _text.Length;
            return rest;
        }

        [DispId(3)]
        public string ReadLine()
        {
            if (AtEndOfStream)
                return "";
            int end = _text.IndexOf('\n', _position);
            string line;
            if (end < 0)
            {
                line = _text.Substring(_position);
                _position = _text.Length;
            }
            else
            {
                line = _text.Substring(_position, end - _position);
                _position = end + 1;
            }
            return line.TrimEnd('\r');
        }

        [DispId(4)]
        public string Read(int Characters)
        {
            int count = Math.Max(0, Math.Min(Characters, _text.Length - _position));
            string read = _text.Substring(_position, count);
            _position += count;
            return read;
        }
    }
}
