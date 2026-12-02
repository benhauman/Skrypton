using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// Writes type libraries of script components with the system's Scriptlet.TypeLib (scrobj.dll, late bound) - the type library is the one that
    /// Windows writes
    /// </summary>
    public sealed class WindowsHostScriptletTypeLibHostService : IHostScriptletTypeLibHostService
    {
        public int Write(HostScriptletTypeLib typeLib)
        {
            if (typeLib == null)
                throw new ArgumentNullException(nameof(typeLib));
            Type type = Type.GetTypeFromProgID("Scriptlet.TypeLib")
                ?? throw new InvalidOperationException("Scriptlet.TypeLib: the script components (scrobj.dll) of Windows are not registered");
            object generator = Activator.CreateInstance(type) ?? throw new InvalidOperationException("Scriptlet.TypeLib could not be created");
            try
            {
                Set(generator, "Path", typeLib.Path);
                Set(generator, "Name", typeLib.Name);
                Set(generator, "Doc", typeLib.Doc);
                Set(generator, "GUID", typeLib.LibraryId);
                Set(generator, "MajorVersion", (ushort)typeLib.MajorVersion);
                Set(generator, "MinorVersion", (ushort)typeLib.MinorVersion);
                foreach (string url in typeLib.Urls)
                    Call(generator, "AddURL", url);
                Call(generator, "Write");
                return 0;
            }
            catch (TargetInvocationException e) when (e.InnerException != null)
            {
                return e.InnerException.HResult; // .NET turns some HRESULTs into other exceptions (0x800C0005: FileNotFoundException), they keep it
            }
            catch (COMException e)
            {
                return e.HResult;
            }
            finally
            {
                Marshal.ReleaseComObject(generator);
            }
        }

        private static void Set(object target, string name, object value) =>
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { value }, CultureInfo.InvariantCulture);

        private static void Call(object target, string name, params object[] arguments) =>
            target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, arguments, CultureInfo.InvariantCulture);
    }
}
