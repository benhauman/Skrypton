using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// WshShell.SpecialFolders - the paths of the special folders of the system, through the host's IHostFileSystemHostService. As WSH (verified
    /// with cscript): 18 items in a fixed order; Item(name) is not case-sensitive and is "" for a name it does not know (a String, not Empty as
    /// "VBScript in a Nutshell" writes); Item(index) rounds the number to even, Null / Empty / Nothing are 0, other indexes are Subscript out of
    /// range; For Each lists the paths.
    /// </summary>
    [SourceClassName("IWshCollection")] // TypeName(CreateObject("WScript.Shell").SpecialFolders) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Item")]
    internal sealed class ScriptonWshSpecialFolders : IEnumerable<string>
    {
        // the order of the items of WSH; the names that Item(name) knows (index 4 and 10 are both the desktop of the user)
        private static readonly (string? Name, Environment.SpecialFolder Folder)[] Folders =
        {
            ("AllUsersDesktop", Environment.SpecialFolder.CommonDesktopDirectory),
            ("AllUsersStartMenu", Environment.SpecialFolder.CommonStartMenu),
            ("AllUsersPrograms", Environment.SpecialFolder.CommonPrograms),
            ("AllUsersStartup", Environment.SpecialFolder.CommonStartup),
            ("Desktop", Environment.SpecialFolder.DesktopDirectory),
            ("AppData", Environment.SpecialFolder.ApplicationData),
            ("PrintHood", Environment.SpecialFolder.PrinterShortcuts),
            ("Templates", Environment.SpecialFolder.Templates),
            ("Fonts", Environment.SpecialFolder.Fonts),
            ("NetHood", Environment.SpecialFolder.NetworkShortcuts),
            (null, Environment.SpecialFolder.DesktopDirectory),
            ("StartMenu", Environment.SpecialFolder.StartMenu),
            ("SendTo", Environment.SpecialFolder.SendTo),
            ("Recent", Environment.SpecialFolder.Recent),
            ("Startup", Environment.SpecialFolder.Startup),
            ("Favorites", Environment.SpecialFolder.Favorites),
            ("MyDocuments", Environment.SpecialFolder.MyDocuments),
            ("Programs", Environment.SpecialFolder.Programs),
        };

        private readonly IReadOnlyList<string> _paths;

        public ScriptonWshSpecialFolders(IHostFileSystemHostService fileSystem)
        {
            if (fileSystem == null)
                throw new ArgumentNullException(nameof(fileSystem));
            _paths = Folders.Select(f => fileSystem.GetSpecialFolderPath(f.Folder) ?? "").ToList();
        }

        [DispId(0)]
        [IsDefault]
        public string Item([In] object Index)
        {
            if (Index is string name)
            {
                int position = Array.FindIndex(Folders, f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));
                return (position < 0) ? "" : _paths[position];
            }
            double number = 0; // Null, Empty, Nothing: 0
            if (Index is bool boolean)
                number = boolean ? -1 : 0; // True is -1 (Subscript out of range)
            else if ((Index is IConvertible convertible) && !(Index is DBNull))
                number = convertible.ToDouble(CultureInfo.InvariantCulture);
            double index = Math.Round(number, MidpointRounding.ToEven);
            if ((index < 0) || (index >= _paths.Count))
                throw new SubscriptOutOfRangeException($"'WshSpecialFolders' ({Index} is not an index of the collection)");
            return _paths[(int)index];
        }

        [DispId(1)]
        public int Count() => _paths.Count;

        [DispId(2)]
        public int length => _paths.Count;

        public IEnumerator<string> GetEnumerator() => _paths.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        [DispId(-4)] // DISPID_NEWENUM
        public IEnumerator _NewEnum() => GetEnumerator();
    }
}
