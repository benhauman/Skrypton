using System;

namespace Skrypton.RuntimeSupport.Implementations
{
    public interface IHostMessageBoxHostService
    {
        MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string v2);

        /// <summary>
        /// WshShell.Popup: a message box that closes itself after secondsToWait (0 or less: it waits for the user) - TimedOut if the time ran out;
        /// buttons are all the flags of the Type of Popup (the buttons, the icon, the default button ..)
        /// </summary>
        MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string title, int secondsToWait);
    }
    public enum MessageBoxButtons // https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/msgbox-function
    {
        vbOkOnly = 0,
        //vbOKCancel = 1,
    }
    public enum MessageBoxResult // https://learn.microsoft.com/de-de/office/vba/language/reference/user-interface-help/msgbox-function
    {
        [Obsolete("do not use it.")]
        Unknown = 0,
        vbOK = 1,

        /// <summary>
        /// WshShell.Popup: the time ran out before the user chose a button
        /// </summary>
        TimedOut = -1,
    }
}