using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The directory of the host for GetObject("LDAP://...") (ADSI): binds an ADsPath ("LDAP://RootDSE", "LDAP://server/RootDSE",
    /// "LDAP://CN=x,DC=y") and reads / writes the attributes of the object. Skrypton.Windows: WindowsHostDirectoryHostService, on the ADSI of
    /// Windows. The errors are HostDirectoryException with the HRESULT of ADSI (0x8007203A the server is not operational, 0x8007202B no such
    /// object, 0x8000500D the attribute is not in the cache, ..).
    /// </summary>
    public interface IHostDirectoryHostService
    {
        /// <summary>
        /// The object of the ADsPath (its Name, Class, ADsPath, Parent, GUID and Schema)
        /// </summary>
        HostDirectoryObject Bind(string adsPath);

        /// <summary>
        /// IADsOpenDSObject.OpenDSObject of a namespace object (GetObject("LDAP:")): the object of the ADsPath, bound with the credentials and
        /// the ADS_AUTHENTICATION_ENUM flags (1 ADS_SECURE_AUTHENTICATION, ..)
        /// </summary>
        HostDirectoryObject OpenDSObject(HostDirectoryObject namespaceObject, string adsPath, string? userName, string? password, int flags);

        /// <summary>
        /// The values of an attribute (null if the object does not have it)
        /// </summary>
        IReadOnlyList<object?>? GetValues(HostDirectoryObject directoryObject, string name);

        /// <summary>
        /// Writes the changes (Put / PutEx) to the directory (SetInfo)
        /// </summary>
        void SetInfo(HostDirectoryObject directoryObject, IReadOnlyList<HostDirectoryChange> changes);

        /// <summary>
        /// Reads the attributes from the directory again (GetInfo / GetInfoEx)
        /// </summary>
        void Refresh(HostDirectoryObject directoryObject);
    }

    /// <summary>
    /// An object of the directory: the properties of IADs and the object of the host (Handle, eg. the COM object of ADSI)
    /// </summary>
    public sealed class HostDirectoryObject
    {
        public HostDirectoryObject(string name, string className, string adsPath, string parent, string objectGuid, string? schema, object? handle)
        {
            Name = name ?? "";
            Class = className ?? "";
            AdsPath = adsPath ?? "";
            Parent = parent ?? "";
            ObjectGuid = objectGuid ?? "";
            Schema = schema;
            Handle = handle;
        }

        public string Name { get; }

        public string Class { get; }

        public string AdsPath { get; }

        public string Parent { get; }

        /// <summary>
        /// The GUID of the object as text ("{...}")
        /// </summary>
        public string ObjectGuid { get; }

        /// <summary>
        /// The ADsPath of the schema class; null if the object has none (RootDSE: 0x80005006, as ADSI)
        /// </summary>
        public string? Schema { get; }

        /// <summary>
        /// The object of the host service (not used by Skrypton)
        /// </summary>
        public object? Handle { get; }
    }

    /// <summary>
    /// A change of an attribute (IADs.Put / PutEx): ADS_PROPERTY_CLEAR 1, UPDATE 2, APPEND 3, DELETE 4
    /// </summary>
    public sealed class HostDirectoryChange
    {
        public HostDirectoryChange(int operation, string name, IReadOnlyList<object?> values)
        {
            Operation = operation;
            Name = name ?? "";
            Values = values ?? Array.Empty<object?>();
        }

        public int Operation { get; }

        public string Name { get; }

        public IReadOnlyList<object?> Values { get; }
    }

    /// <summary>
    /// An error of the directory with the HRESULT, the description and the source of ADSI
    /// </summary>
    [Serializable]
    public sealed class HostDirectoryException : Exception
    {
        public HostDirectoryException()
        {
        }

        public HostDirectoryException(string message) : base(message)
        {
        }

        public HostDirectoryException(string message, Exception innerException) : base(message, innerException)
        {
        }

        public HostDirectoryException(int hresult, string description, string source) : base(description)
        {
            HResult = hresult;
            Description = description ?? "";
            ErrorSource = source ?? "";
        }

        /// <summary>
        /// A copy (eg. from a script domain - issue #459): Description and ErrorSource are kept
        /// </summary>
        private HostDirectoryException(System.Runtime.Serialization.SerializationInfo info, System.Runtime.Serialization.StreamingContext context) : base(info, context)
        {
            Description = info.GetString(nameof(Description)) ?? "";
            ErrorSource = info.GetString(nameof(ErrorSource)) ?? "";
        }

        public override void GetObjectData(System.Runtime.Serialization.SerializationInfo info, System.Runtime.Serialization.StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(Description), Description);
            info.AddValue(nameof(ErrorSource), ErrorSource);
            base.GetObjectData(info, context);
        }

        public string Description { get; } = "";

        public string ErrorSource { get; } = "";
    }
}
