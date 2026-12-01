using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// WshShell.SendKeys on System.Windows.Forms.SendKeys (the same syntax as Windows Script Host); the keystrokes go to the active window.
    /// SendWait is used also when the script does not wait: a script host has no message loop that Send needs.
    /// </summary>
    public sealed class WindowsHostSendKeysHostService : IHostSendKeysHostService
    {
        public void SendKeys(string keys, bool wait)
        {
            System.Windows.Forms.SendKeys.SendWait(keys ?? "");
        }
    }
}
