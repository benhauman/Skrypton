using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// The directory of Windows for GetObject("LDAP://...") (IHostDirectoryHostService): the ADsPath is bound with the ADSI of Windows (the
    /// moniker, as GetObject of VBScript does) and its IADs is called late bound. The errors keep the HRESULT of ADSI; those of a binding have
    /// no description (as cscript reports them), those of the property cache the description and the source "Active Directory".
    /// </summary>
    public sealed class WindowsHostDirectoryHostService : IHostDirectoryHostService
    {
        private const string Source = "Active Directory";
        private const int PropertyNotFound = unchecked((int)0x8000500D); // E_ADS_PROPERTY_NOT_FOUND

        public HostDirectoryObject Bind(string adsPath)
        {
            object ads;
            try
            {
                ads = Marshal.BindToMoniker(adsPath ?? "");
            }
            catch (COMException e)
            {
                throw new HostDirectoryException(e.HResult, "", ""); // as cscript: the HRESULT without a description
            }
            return Ads(() => Read(ads));
        }

        /// <summary>
        /// OpenDSObject of the namespace object (IADsOpenDSObject): the errors with their HRESULT and description (0x8007052E the user name
        /// or password is incorrect, source Active Directory), as ADSI
        /// </summary>
        public HostDirectoryObject OpenDSObject(HostDirectoryObject namespaceObject, string adsPath, string? userName, string? password, int flags)
        {
            object ns = Handle(namespaceObject);
            return Ads(() => Read(Call(ns, "OpenDSObject", adsPath ?? "", userName ?? "", password ?? "", flags)!));
        }

        private static HostDirectoryObject Read(object ads) => new HostDirectoryObject(
            Text(Get(ads, "Name")),
            Text(Get(ads, "Class")),
            Text(Get(ads, "ADsPath")),
            Text(Get(ads, "Parent")),
            Text(Get(ads, "GUID")),
            TrySchema(ads),
            ads);

        public IReadOnlyList<object?>? GetValues(HostDirectoryObject directoryObject, string name)
        {
            object ads = Handle(directoryObject);
            try
            {
                object? values = Call(ads, "GetEx", name);
                return (values is object?[] array) ? array : new[] { values };
            }
            catch (Exception e) when (HResultOf(e) == PropertyNotFound)
            {
                return null;
            }
            catch (Exception e) when (HResultOf(e) != 0)
            {
                throw Error(e);
            }
        }

        public void SetInfo(HostDirectoryObject directoryObject, IReadOnlyList<HostDirectoryChange> changes)
        {
            object ads = Handle(directoryObject);
            Ads(() =>
            {
                foreach (HostDirectoryChange change in changes ?? Array.Empty<HostDirectoryChange>())
                    Call(ads, "PutEx", change.Operation, change.Name, change.Values.ToArray());
                Call(ads, "SetInfo");
                return true;
            });
        }

        public void Refresh(HostDirectoryObject directoryObject)
        {
            object ads = Handle(directoryObject);
            Ads(() => Call(ads, "GetInfo"));
        }

        private static object Handle(HostDirectoryObject directoryObject) =>
            directoryObject?.Handle ?? throw new ArgumentException("The object was not bound by this directory", nameof(directoryObject));

        // an object without a schema class (RootDSE): 0x80005006
        private static string? TrySchema(object ads)
        {
            try
            {
                return Text(Get(ads, "Schema"));
            }
            catch (Exception e) when (HResultOf(e) != 0)
            {
                return null;
            }
        }

        private static string Text(object? value) => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";

        private static object? Get(object target, string name) => target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null, CultureInfo.InvariantCulture);

        private static object? Call(object target, string name, params object?[] arguments) =>
            target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, arguments, CultureInfo.InvariantCulture);

        private static int HResultOf(Exception e) => ((e as COMException) ?? (e.InnerException as COMException))?.HResult ?? 0;

        private static HostDirectoryException Error(Exception e)
        {
            COMException com = (e as COMException) ?? (COMException)e.InnerException!;
            string description = com.Message.TrimEnd();
            return new HostDirectoryException(com.HResult, (description.Length == 0) ? "" : description + "\r\n", Source); // the message of Windows with its line break, as ADSI
        }

        private static T Ads<T>(Func<T> call)
        {
            try
            {
                return call();
            }
            catch (Exception e) when (HResultOf(e) != 0)
            {
                throw Error(e);
            }
        }
    }
}
