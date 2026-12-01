namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The host service that WshShell.SendKeys sends keystrokes through - sending keystrokes to the active window is a decision for the host, so
    /// SendKeys raises an error if the host has not registered one (Skrypton.Windows: WindowsHostSendKeysHostService, on
    /// System.Windows.Forms.SendKeys, which reads the syntax of WSH: "{ENTER}", "^c", "%{F4}", "+(ab)", "~", "{a 3}")
    /// </summary>
    public interface IHostSendKeysHostService
    {
        /// <summary>
        /// Sends the keystrokes (wait: until they are processed); a string with an invalid syntax raises an ArgumentException before any
        /// keystroke is sent
        /// </summary>
        void SendKeys(string keys, bool wait);
    }
}
