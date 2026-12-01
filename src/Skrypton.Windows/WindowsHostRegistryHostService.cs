using System;
using System.Linq;
using System.Security;
using Microsoft.Win32;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// WshShell.RegRead / RegWrite / RegDelete on the registry of Windows (issue #122): the values as stored (REG_EXPAND_SZ not expanded), as
    /// Windows Script Host reads and writes them
    /// </summary>
    public sealed class WindowsHostRegistryHostService : IHostRegistryHostService
    {
        public HostRegistryValue? ReadValue(string root, string subKey, string valueName, out bool keyExists)
        {
            RegistryKey baseKey = BaseKey(root);
            using RegistryKey? key = (subKey.Length == 0) ? baseKey : baseKey.OpenSubKey(subKey, writable: false);
            keyExists = key != null;
            if (key == null)
                return null;
            object? data = key.GetValue(valueName, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
            if (data == null)
                return null;
            HostRegistryValueKind kind = key.GetValueKind(valueName) switch
            {
                RegistryValueKind.String => HostRegistryValueKind.Sz,
                RegistryValueKind.ExpandString => HostRegistryValueKind.ExpandSz,
                RegistryValueKind.DWord => HostRegistryValueKind.DWord,
                RegistryValueKind.QWord => HostRegistryValueKind.QWord,
                RegistryValueKind.MultiString => HostRegistryValueKind.MultiSz,
                RegistryValueKind.Binary => HostRegistryValueKind.Binary,
                _ => HostRegistryValueKind.Other,
            };
            return new HostRegistryValue(kind, data);
        }

        public bool WriteValue(string root, string subKey, string valueName, HostRegistryValue value)
        {
            if (value == null)
                throw new ArgumentNullException(nameof(value));
            RegistryValueKind kind = value.Kind switch
            {
                HostRegistryValueKind.Sz => RegistryValueKind.String,
                HostRegistryValueKind.ExpandSz => RegistryValueKind.ExpandString,
                HostRegistryValueKind.DWord => RegistryValueKind.DWord,
                HostRegistryValueKind.Binary => RegistryValueKind.Binary,
                _ => throw new ArgumentException($"RegWrite does not write {value.Kind} values", nameof(value)),
            };
            try
            {
                RegistryKey baseKey = BaseKey(root);
                using RegistryKey key = (subKey.Length == 0) ? baseKey : baseKey.CreateSubKey(subKey, writable: true);
                key.SetValue(valueName, value.Data, kind);
                return true;
            }
            catch (Exception e) when ((e is UnauthorizedAccessException) || (e is SecurityException))
            {
                return false;
            }
        }

        public HostRegistryDeleteResult DeleteValue(string root, string subKey, string valueName)
        {
            try
            {
                RegistryKey baseKey = BaseKey(root);
                using RegistryKey? key = (subKey.Length == 0) ? baseKey : baseKey.OpenSubKey(subKey, writable: true);
                if (key == null)
                    return HostRegistryDeleteResult.KeyNotFound;
                if (!key.GetValueNames().Contains(valueName, StringComparer.OrdinalIgnoreCase))
                    return HostRegistryDeleteResult.ValueNotFound;
                key.DeleteValue(valueName);
                return HostRegistryDeleteResult.Deleted;
            }
            catch (Exception e) when ((e is UnauthorizedAccessException) || (e is SecurityException))
            {
                return HostRegistryDeleteResult.AccessDenied;
            }
        }

        public HostRegistryDeleteResult DeleteKey(string root, string subKey)
        {
            if (subKey.Length == 0)
                return HostRegistryDeleteResult.AccessDenied; // a root is not deleted
            try
            {
                RegistryKey baseKey = BaseKey(root);
                using (RegistryKey? key = baseKey.OpenSubKey(subKey, writable: false))
                {
                    if (key == null)
                        return HostRegistryDeleteResult.KeyNotFound;
                    if (key.SubKeyCount != 0)
                        return HostRegistryDeleteResult.AccessDenied; // as WSH: a key with subkeys is not deleted
                }
                baseKey.DeleteSubKey(subKey, throwOnMissingSubKey: false);
                return HostRegistryDeleteResult.Deleted;
            }
            catch (Exception e) when ((e is UnauthorizedAccessException) || (e is SecurityException))
            {
                return HostRegistryDeleteResult.AccessDenied;
            }
        }

        private static RegistryKey BaseKey(string root) => root switch
        {
            "HKEY_CURRENT_USER" => Registry.CurrentUser,
            "HKEY_LOCAL_MACHINE" => Registry.LocalMachine,
            "HKEY_CLASSES_ROOT" => Registry.ClassesRoot,
            "HKEY_USERS" => Registry.Users,
            "HKEY_CURRENT_CONFIG" => Registry.CurrentConfig,
            _ => throw new ArgumentException($"Unknown registry root '{root}'", nameof(root)),
        };
    }
}
