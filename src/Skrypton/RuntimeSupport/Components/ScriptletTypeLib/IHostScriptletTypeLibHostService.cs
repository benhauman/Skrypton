using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Generates type libraries from script components (.wsc) for the built-in Scriptlet.TypeLib's Write - Skrypton.Windows:
    /// WindowsHostScriptletTypeLibHostService, on the system's Scriptlet.TypeLib (scrobj.dll)
    /// </summary>
    public interface IHostScriptletTypeLibHostService
    {
        /// <summary>
        /// Writes the type library; returns 0 or the HRESULT of the failure (eg. 0x800C0005: a script component cannot be read)
        /// </summary>
        int Write(HostScriptletTypeLib typeLib);
    }

    /// <summary>
    /// The properties of a Scriptlet.TypeLib to write
    /// </summary>
    public sealed class HostScriptletTypeLib
    {
        public HostScriptletTypeLib(string path, string name, string doc, string libraryId, int majorVersion, int minorVersion, IReadOnlyList<string> urls)
        {
            Path = path ?? throw new ArgumentNullException(nameof(path));
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Doc = doc ?? throw new ArgumentNullException(nameof(doc));
            LibraryId = libraryId ?? throw new ArgumentNullException(nameof(libraryId));
            MajorVersion = majorVersion;
            MinorVersion = minorVersion;
            Urls = urls ?? throw new ArgumentNullException(nameof(urls));
        }

        public string Path { get; }

        public string Name { get; }

        public string Doc { get; }

        /// <summary>
        /// The GUID of the type library, "{...}" (38 characters)
        /// </summary>
        public string LibraryId { get; }

        public int MajorVersion { get; }

        public int MinorVersion { get; }

        /// <summary>
        /// The script components of AddURL
        /// </summary>
        public IReadOnlyList<string> Urls { get; }
    }
}
