using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in Shell.Application (IShellDispatch). NameSpace and its Folder / FolderItems / FolderItem objects are the folders and files of
    /// the host's IHostFileSystemHostService; ShellExecute goes through the host's IHostProcessControlHostService - opening files and URLs from a
    /// script is a decision for the host; the members that only the shell of the system has (the desktop, the services, the virtual folders) go
    /// through the host's IHostShellHostService. Both raise an error if the host has not registered one.
    /// </summary>
    [SourceClassName("IShellDispatch6")] // TypeName(CreateObject("Shell.Application")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonShellApplication : ScriptonIReflectOnClrType
    {
        public const string ProgId = "Shell.Application";

        private readonly IRuntimeHost _runtimeHost;

        public ScriptonShellApplication(IRuntimeHost runtimeHost) : base(typeof(ScriptonShellApplication))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        internal IHostFileSystemHostService FileSystem => _runtimeHost.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;

        internal IHostShellHostService? TryGetShell() => _runtimeHost.TryGetRuntimeHostService<IHostShellHostService>();

        internal IHostShellHostService Shell => TryGetShell() ?? throw new InvalidOperationException(
            $"Shell.Application: the shell of the system requires the host to register an {nameof(IHostShellHostService)}"
        );

        /// <summary>
        /// The Shell object itself
        /// </summary>
        [DispId(0x60020000)]
        public object Application => this;

        /// <summary>
        /// The Shell object itself
        /// </summary>
        [DispId(0x60020001)]
        public object Parent => this;

        /// <summary>
        /// NameSpace(vDir) - the Folder of a path, a FolderItem of a folder or a ShellSpecialFolderConstants value (the special folders of the file
        /// system: their path; the virtual ones, eg. 17 "This PC": the shell of the host). Nothing for a folder that does not exist; the path of
        /// a file is error 0x80004005, as Windows.
        /// </summary>
        [DispId(0x60020002)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object? NameSpace([In] object? vDir)
        {
            object? dir = Unwrap(vDir);
            if (dir is ScriptonShellFolderItem item)
                return item.IsFolder ? new ScriptonShellFolder(this, item.Path) : throw Unspecified();
            if (IsNumber(dir))
            {
                int csidl = Convert.ToInt32(dir, CultureInfo.InvariantCulture);
                string specialPath = Enum.IsDefined(typeof(Environment.SpecialFolder), csidl) ? FileSystem.GetSpecialFolderPath((Environment.SpecialFolder)csidl) : "";
                if ((specialPath.Length != 0) && FileSystem.DirectoryExists(specialPath))
                    return new ScriptonShellFolder(this, FileSystem.GetLongPath(specialPath));
                return (TryGetShell() is IHostShellHostService shell) ? shell.InvokeShell(nameof(NameSpace), new object?[] { csidl }) : null;
            }
            string path = Convert.ToString(dir, CultureInfo.InvariantCulture) ?? "";
            if (path.Length == 0)
                return null;
            if (path.StartsWith("::", StringComparison.Ordinal) || path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase))
                return Shell.InvokeShell(nameof(NameSpace), new object?[] { path });
            if (FileSystem.DirectoryExists(path))
                return new ScriptonShellFolder(this, FileSystem.GetLongPath(FolderPath(path)));
            if (FileSystem.FileExists(path))
                throw Unspecified();
            return null;
        }

        /// <summary>
        /// ShellExecute(File, [Arguments], [Directory], [Operation], [Show]) - fire and forget, as with Windows
        /// </summary>
        [DispId(0x60030001)]
        public void ShellExecute(
            [In, MarshalAs(UnmanagedType.BStr)] string File,
            [In, Optional, DefaultParameterValue("")] object? vArgs,
            [In, Optional, DefaultParameterValue("")] object? vDir,
            [In, Optional, DefaultParameterValue("")] object? vOperation,
            [In, Optional, DefaultParameterValue(1)] object? vShow)
        {
            if (string.IsNullOrWhiteSpace(File))
                throw new ArgumentException("Shell.ShellExecute: a file is required", nameof(File));

            IHostProcessControlHostService processControl = _runtimeHost.TryGetRuntimeHostService<IHostProcessControlHostService>() ?? throw new InvalidOperationException(
                $"Shell.ShellExecute: opening files and URLs requires the host to register an {nameof(IHostProcessControlHostService)}"
            );
            processControl.ShellExecute(File, ToText(vArgs), ToText(vDir), ToText(vOperation), IsMissing(vShow) ? 1 : Convert.ToInt32(vShow, CultureInfo.InvariantCulture));
        }

        // the members of the shell of the system (IHostShellHostService)

        [DispId(0x60020003)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object? BrowseForFolder([In] int Hwnd, [In, MarshalAs(UnmanagedType.BStr)] string Title, [In] int Options, [In, Optional] object? RootFolder) =>
            Invoke(nameof(BrowseForFolder), Hwnd, Title, Options, RootFolder);

        [DispId(0x60020004)]
        public object? Windows() => Invoke(nameof(Windows));

        [DispId(0x60020005)]
        public void Open([In] object? vDir) => Invoke(nameof(Open), PathOf(vDir));

        [DispId(0x60020006)]
        public void Explore([In] object? vDir) => Invoke(nameof(Explore), PathOf(vDir));

        [DispId(0x60020007)]
        public void MinimizeAll() => Invoke(nameof(MinimizeAll));

        [DispId(0x60020008)]
        public void UndoMinimizeALL() => Invoke(nameof(UndoMinimizeALL));

        [DispId(0x60020009)]
        public void FileRun() => Invoke(nameof(FileRun));

        [DispId(0x6002000a)]
        public void CascadeWindows() => Invoke(nameof(CascadeWindows));

        [DispId(0x6002000b)]
        public void TileVertically() => Invoke(nameof(TileVertically));

        [DispId(0x6002000c)]
        public void TileHorizontally() => Invoke(nameof(TileHorizontally));

        [DispId(0x6002000d)]
        public void ShutdownWindows() => Invoke(nameof(ShutdownWindows));

        [DispId(0x6002000e)]
        public void Suspend() => Invoke(nameof(Suspend));

        [DispId(0x6002000f)]
        public void EjectPC() => Invoke(nameof(EjectPC));

        [DispId(0x60020010)]
        public void SetTime() => Invoke(nameof(SetTime));

        [DispId(0x60020011)]
        public void TrayProperties() => Invoke(nameof(TrayProperties));

        [DispId(0x60020012)]
        public void Help() => Invoke(nameof(Help));

        [DispId(0x60020013)]
        public void FindFiles() => Invoke(nameof(FindFiles));

        [DispId(0x60020014)]
        public void FindComputer() => Invoke(nameof(FindComputer));

        [DispId(0x60020015)]
        public void RefreshMenu() => Invoke(nameof(RefreshMenu));

        [DispId(0x60020016)]
        public void ControlPanelItem([In, MarshalAs(UnmanagedType.BStr)] string bstrDir) => Invoke(nameof(ControlPanelItem), bstrDir);

        [DispId(0x60030000)]
        public int IsRestricted([In, MarshalAs(UnmanagedType.BStr)] string Group, [In, MarshalAs(UnmanagedType.BStr)] string Restriction) =>
            Convert.ToInt32(Invoke(nameof(IsRestricted), Group, Restriction) ?? 0, CultureInfo.InvariantCulture);

        [DispId(0x60030002)]
        public void FindPrinter([In, Optional] object? Name, [In, Optional] object? Location, [In, Optional] object? Model) => Invoke(nameof(FindPrinter), Name, Location, Model);

        [DispId(0x60030003)]
        public object? GetSystemInformation([In, MarshalAs(UnmanagedType.BStr)] string Name) => Invoke(nameof(GetSystemInformation), Name);

        [DispId(0x60030004)]
        public object? ServiceStart([In, MarshalAs(UnmanagedType.BStr)] string ServiceName, [In] object? Persistent) => Invoke(nameof(ServiceStart), ServiceName, Persistent);

        [DispId(0x60030005)]
        public object? ServiceStop([In, MarshalAs(UnmanagedType.BStr)] string ServiceName, [In] object? Persistent) => Invoke(nameof(ServiceStop), ServiceName, Persistent);

        [DispId(0x60030006)]
        public object? IsServiceRunning([In, MarshalAs(UnmanagedType.BStr)] string ServiceName) => Invoke(nameof(IsServiceRunning), ServiceName);

        [DispId(0x60030007)]
        public object? CanStartStopService([In, MarshalAs(UnmanagedType.BStr)] string ServiceName) => Invoke(nameof(CanStartStopService), ServiceName);

        [DispId(0x60030008)]
        public object? ShowBrowserBar([In, MarshalAs(UnmanagedType.BStr)] string bstrClsid, [In] object? bShow) => Invoke(nameof(ShowBrowserBar), bstrClsid, bShow);

        [DispId(0x60040000)]
        public void AddToRecent([In] object? varFile, [In, Optional] object? bstrCategory) => Invoke(nameof(AddToRecent), PathOf(varFile), bstrCategory);

        [DispId(0x60050000)]
        public void WindowsSecurity() => Invoke(nameof(WindowsSecurity));

        [DispId(0x60050001)]
        public void ToggleDesktop() => Invoke(nameof(ToggleDesktop));

        [DispId(0x60050002)]
        public object? ExplorerPolicy([In, MarshalAs(UnmanagedType.BStr)] string bstrPolicyName) => Invoke(nameof(ExplorerPolicy), bstrPolicyName);

        [DispId(0x60050003)]
        public bool GetSetting([In] int lSetting) => Convert.ToBoolean(Invoke(nameof(GetSetting), lSetting) ?? false, CultureInfo.InvariantCulture);

        [DispId(0x60070000)]
        public void SearchCommand() => Invoke(nameof(SearchCommand));

        [DispId(0x60060000)]
        public void WindowSwitcher() => Invoke(nameof(WindowSwitcher));

        /// <summary>
        /// Calls a member of the shell of the host with the arguments up to the last one that the script gave
        /// </summary>
        private object? Invoke(string member, params object?[] arguments)
        {
            int count = arguments.Length;
            while ((count > 0) && IsMissing(arguments[count - 1]))
                count--;
            return Shell.InvokeShell(member, arguments.Take(count).Select(Unwrap).ToArray());
        }

        // a FolderItem / Folder argument is its path for the shell of the host
        private static object? PathOf(object? value)
        {
            object? item = Unwrap(value);
            if (item is ScriptonShellFolderItem folderItem)
                return folderItem.Path;
            return (item is ScriptonShellFolder folder) ? folder.FolderPath : item;
        }

        /// <summary>
        /// The full path of a folder without a separator at the end (but "C:\" and "/")
        /// </summary>
        internal static string FolderPath(string path)
        {
            string full = System.IO.Path.GetFullPath(path);
            string root = System.IO.Path.GetPathRoot(full) ?? "";
            return (full.Length > root.Length) ? full.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar) : full;
        }

        /// <summary>
        /// Windows' error of the shell for a request it cannot do (0x80004005, no description)
        /// </summary>
        internal static Exceptions.CustomException Unspecified() => Exceptions.CustomException.AsGiven(unchecked((int)0x80004005), "", "");

        internal static object? Unwrap(object? value) => (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;

        internal static bool IsMissing(object? value) => (value == null) || (value is System.Reflection.Missing);

        private static bool IsNumber(object? value) =>
            (value is int) || (value is short) || (value is byte) || (value is long) || (value is double) || (value is float) || (value is decimal);

        private static string ToText(object? value) => IsMissing(value) ? "" : (Convert.ToString(value, CultureInfo.InvariantCulture) ?? "");
    }
}
