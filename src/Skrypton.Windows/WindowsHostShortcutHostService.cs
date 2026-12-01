using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// WshShell.CreateShortcut on the shell of Windows: a .lnk is the shell's ShellLink (IShellLinkW), a .url its InternetShortcut
    /// (IUniformResourceLocatorW) - as Windows Script Host, which uses the same objects (the target path is resolved by the shell: a relative path,
    /// environment variables; an Internet shortcut is written in the format of the shell)
    /// </summary>
    public sealed class WindowsHostShortcutHostService : IHostShortcutHostService
    {
        public IHostShellLink OpenShellLink(string fullName) => new ShellLinkFile(fullName);

        public IHostUrlShortcut OpenUrlShortcut(string fullName) => new UrlShortcutFile(fullName);

        private sealed class ShellLinkFile : IHostShellLink
        {
            private const int BufferSize = 32768;

            private readonly string _fullName;
            private readonly IShellLinkW _link;

            public ShellLinkFile(string fullName)
            {
                _fullName = fullName ?? throw new ArgumentNullException(nameof(fullName));
                _link = (IShellLinkW)new ShellLink();
                if (File.Exists(fullName))
                    ((IPersistFile)_link).Load(fullName, 0); // STGM_READ
            }

            public string Arguments
            {
                get => Read((buffer, size) => _link.GetArguments(buffer, size));
                set => _link.SetArguments(value);
            }

            public string Description
            {
                get => Read((buffer, size) => _link.GetDescription(buffer, size));
                set => _link.SetDescription(value);
            }

            public int Hotkey
            {
                get
                {
                    _link.GetHotkey(out short hotkey);
                    return hotkey & 0xFFFF;
                }
                set => _link.SetHotkey(unchecked((short)value));
            }

            public string IconPath => Read((buffer, size) => _link.GetIconLocation(buffer, size, out _));

            public int IconIndex
            {
                get
                {
                    var buffer = new char[BufferSize];
                    _link.GetIconLocation(buffer, buffer.Length, out int index);
                    return index;
                }
            }

            public void SetIconLocation(string path, int index) => _link.SetIconLocation(path, index);

            public void SetRelativePath(string path) => _link.SetRelativePath(path, 0);

            public string TargetPath
            {
                get => Read((buffer, size) => _link.GetPath(buffer, size, IntPtr.Zero, 0));
                set => _link.SetPath(value);
            }

            public int WindowStyle
            {
                get
                {
                    _link.GetShowCmd(out int showCommand);
                    return showCommand;
                }
                set => _link.SetShowCmd(value);
            }

            public string WorkingDirectory
            {
                get => Read((buffer, size) => _link.GetWorkingDirectory(buffer, size));
                set => _link.SetWorkingDirectory(value);
            }

            public void Save() => ((IPersistFile)_link).Save(_fullName, true);

            private static string Read(Action<char[], int> get)
            {
                var buffer = new char[BufferSize];
                get(buffer, buffer.Length);
                int end = Array.IndexOf(buffer, '\0');
                return new string(buffer, 0, (end < 0) ? buffer.Length : end);
            }
        }

        /// <summary>
        /// The InternetShortcut object is apartment-threaded (it has no proxy for another apartment): each operation creates one on a thread of
        /// its own in a single-threaded apartment; the URL is kept here between them
        /// </summary>
        private sealed class UrlShortcutFile : IHostUrlShortcut
        {
            private const int UrlGuessProtocol = 1; // IURL_SETURL_FL_GUESS_PROTOCOL
            private const int UrlInvalidSyntax = unchecked((int)0x80041001); // URL_E_INVALID_SYNTAX

            private readonly string _fullName;
            private string _url = "";

            public UrlShortcutFile(string fullName)
            {
                _fullName = fullName ?? throw new ArgumentNullException(nameof(fullName));
                if (File.Exists(fullName))
                {
                    _url = OnSingleThreadedApartment(() =>
                    {
                        var shortcut = (IUniformResourceLocatorW)new InternetShortcut();
                        ((IPersistFile)shortcut).Load(fullName, 0); // STGM_READ
                        return GetUrl(shortcut);
                    });
                }
            }

            public string TargetPath
            {
                get => _url;
                set => _url = OnSingleThreadedApartment(() =>
                {
                    var shortcut = (IUniformResourceLocatorW)new InternetShortcut();
                    SetUrl(shortcut, value);
                    return GetUrl(shortcut); // as the shell reads it (eg. a protocol it guessed)
                });
            }

            public void Save()
            {
                OnSingleThreadedApartment(() =>
                {
                    var shortcut = (IUniformResourceLocatorW)new InternetShortcut();
                    if (_url.Length != 0)
                        SetUrl(shortcut, _url);
                    ((IPersistFile)shortcut).Save(_fullName, true);
                    return true;
                });
            }

            private static void SetUrl(IUniformResourceLocatorW shortcut, string url)
            {
                int result = shortcut.SetURL(url, UrlGuessProtocol);
                if (result == UrlInvalidSyntax)
                    throw new FormatException($"Invalid syntax in URL: \"{url}\".");
                Marshal.ThrowExceptionForHR(result);
            }

            private static string GetUrl(IUniformResourceLocatorW shortcut)
            {
                shortcut.GetURL(out IntPtr url);
                if (url == IntPtr.Zero)
                    return "";
                try
                {
                    return Marshal.PtrToStringUni(url) ?? "";
                }
                finally
                {
                    Marshal.FreeCoTaskMem(url);
                }
            }

            private static T OnSingleThreadedApartment<T>(Func<T> operation)
            {
                T result = default!;
                System.Runtime.ExceptionServices.ExceptionDispatchInfo? failure = null;
                var thread = new System.Threading.Thread(() =>
                {
                    try
                    {
                        result = operation();
                    }
                    catch (Exception e)
                    {
                        failure = System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(e);
                    }
                });
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
                failure?.Throw();
                return result;
            }
        }

        [ComImport]
        [Guid("00021401-0000-0000-C000-000000000046")] // CLSID_ShellLink
        private class ShellLink
        {
        }

        [ComImport]
        [Guid("FBF23B40-E3F0-101B-8488-00AA003E56F8")] // CLSID_InternetShortcut
        private class InternetShortcut
        {
        }

        [ComImport]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        [Guid("000214F9-0000-0000-C000-000000000046")]
        private interface IShellLinkW
        {
            void GetPath([Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] char[] pszFile, int cch, IntPtr pfd, int fFlags);

            void GetIDList(out IntPtr ppidl);

            void SetIDList(IntPtr pidl);

            void GetDescription([Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] char[] pszName, int cch);

            void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string pszName);

            void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] char[] pszDir, int cch);

            void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string pszDir);

            void GetArguments([Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] char[] pszArgs, int cch);

            void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string pszArgs);

            void GetHotkey(out short pwHotkey);

            void SetHotkey(short wHotkey);

            void GetShowCmd(out int piShowCmd);

            void SetShowCmd(int iShowCmd);

            void GetIconLocation([Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] char[] pszIconPath, int cch, out int piIcon);

            void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string pszIconPath, int iIcon);

            void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string pszPathRel, int dwReserved);

            void Resolve(IntPtr hwnd, int fFlags);

            void SetPath([MarshalAs(UnmanagedType.LPWStr)] string pszFile);
        }

        [ComImport]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        [Guid("CABB0DA0-DA57-11CF-9974-0020AFD79762")]
        private interface IUniformResourceLocatorW
        {
            [PreserveSig]
            int SetURL([MarshalAs(UnmanagedType.LPWStr)] string pcszURL, int dwInFlags);

            void GetURL(out IntPtr ppszURL);

            void InvokeCommand(IntPtr purlici);
        }
    }
}
