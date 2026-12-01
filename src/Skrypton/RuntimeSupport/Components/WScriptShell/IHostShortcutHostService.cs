namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The host service that WshShell.CreateShortcut opens shortcuts through - a shortcut (.lnk) is a file of the Windows shell, so CreateShortcut
    /// raises an error if the host has not registered one (Skrypton.Windows: WindowsHostShortcutHostService, on the shell's ShellLink and
    /// InternetShortcut objects)
    /// </summary>
    public interface IHostShortcutHostService
    {
        /// <summary>
        /// A shell link (.lnk) of the full path - loaded if the file exists, otherwise empty; it is written by Save
        /// </summary>
        IHostShellLink OpenShellLink(string fullName);

        /// <summary>
        /// An Internet shortcut (.url) of the full path - loaded if the file exists, otherwise empty; it is written by Save
        /// </summary>
        IHostUrlShortcut OpenUrlShortcut(string fullName);
    }

    /// <summary>
    /// A shell link as IShellLink holds it (the target path as the shell resolves it: a relative path, environment variables ..)
    /// </summary>
    public interface IHostShellLink
    {
        string Arguments { get; set; }

        string Description { get; set; }

        /// <summary>
        /// The virtual key in the low byte, the modifiers (HOTKEYF_SHIFT 1, HOTKEYF_CONTROL 2, HOTKEYF_ALT 4, HOTKEYF_EXT 8) in the high byte; 0 for none
        /// </summary>
        int Hotkey { get; set; }

        string IconPath { get; }

        int IconIndex { get; }

        void SetIconLocation(string path, int index);

        void SetRelativePath(string path);

        string TargetPath { get; set; }

        /// <summary>
        /// The show command of the window (1 normal, 3 maximized, 7 minimized ..)
        /// </summary>
        int WindowStyle { get; set; }

        string WorkingDirectory { get; set; }

        /// <summary>
        /// Writes the file; a folder that does not exist (or another error of the system) raises an exception with its HResult
        /// </summary>
        void Save();
    }

    /// <summary>
    /// An Internet shortcut
    /// </summary>
    public interface IHostUrlShortcut
    {
        /// <summary>
        /// The URL; setting a URL that the shell cannot read raises a FormatException
        /// </summary>
        string TargetPath { get; set; }

        void Save();
    }
}
