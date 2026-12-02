namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The members of the built-in Shell.Application that only the shell of the system has: the desktop (MinimizeAll, Windows, FileRun, ...), the
    /// services (IsServiceRunning, ServiceStart, ...), the virtual folders (NameSpace(17) "This PC", the recycle bin) and the context menu of a
    /// file (FolderItem.Verbs / InvokeVerb / GetLink). The folders and files of the file system are the core's own (through the host's
    /// IHostFileSystemHostService); these members raise an error if the host has not registered one (Skrypton.Windows:
    /// WindowsHostShellHostService, on the shell's Shell.Application).
    /// </summary>
    public interface IHostShellHostService
    {
        /// <summary>
        /// Call a member of the Shell object (IShellDispatch6) of the system with the arguments that the script gave (the omitted optional ones
        /// are left out) and return its result (Empty: null; an object of the shell as it is, eg. ShellWindows)
        /// </summary>
        object? InvokeShell(string member, object?[] arguments);

        /// <summary>
        /// Call a member of the shell's FolderItem of a file or a folder of the file system (Verbs, InvokeVerb, GetLink) and return its result
        /// </summary>
        object? InvokeFolderItem(string path, string member, object?[] arguments);

        /// <summary>
        /// The name of a file or a folder as the shell shows it (FolderItem.Name, Folder.Title; Windows: without the extension if Explorer hides
        /// it, "Local Disk (C:)") - null or "" for the name of the file system
        /// </summary>
        string? GetDisplayName(string path);
    }
}
