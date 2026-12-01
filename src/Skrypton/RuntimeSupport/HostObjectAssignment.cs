using System;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// A name added with AddObject is a named item of the host, not a variable: the script can not replace it. "ext = value" and "Set ext = value"
    /// are applied to the object itself - its default property - and the reference stays (issue #299, as MSScriptControl): a default property that
    /// needs arguments (Dictionary.Item(key)) is error 450, an object without one (FileSystemObject) error 438.
    /// </summary>
    internal static class HostObjectAssignment
    {
        private const int DispatchMemberNotFound = unchecked((int)0x80020003);
        private const int DispatchBadParameterCount = unchecked((int)0x8002000E);

        internal static void AssignToDefaultProperty(object hostObject, object? value)
        {
            if (hostObject == null)
                throw new ArgumentNullException(nameof(hostObject));

            if (Marshal.IsComObject(hostObject))
            {
                try
                {
                    hostObject.GetType().InvokeMember("[DISPID=0]", BindingFlags.SetProperty, null, hostObject, new[] { value }, System.Globalization.CultureInfo.InvariantCulture);
                    return;
                }
                catch (COMException e) when (e.HResult == DispatchBadParameterCount)
                {
                    throw Error(450);
                }
                catch (COMException e) when (e.HResult == DispatchMemberNotFound)
                {
                    throw Error(438);
                }
                catch (MissingMethodException)
                {
                    throw Error(438);
                }
            }

            Type type = hostObject.GetType();
            string? defaultMemberName = type.GetCustomAttribute<DefaultMemberAttribute>(inherit: true)?.MemberName;
            MemberInfo[] defaultMembers = type.GetMembers(BindingFlags.Public | BindingFlags.Instance)
                .Where(m => (m is PropertyInfo) || (m is MethodInfo method && !method.IsSpecialName))
                .Where(m => string.Equals(m.Name, defaultMemberName, StringComparison.Ordinal)
                    || (m.GetCustomAttribute<IsDefaultAttribute>() != null)
                    || (m.GetCustomAttribute<DispIdAttribute>()?.Value == 0))
                .ToArray();
            if (defaultMembers.Length == 0)
                throw Error(438);
            PropertyInfo? settable = defaultMembers.OfType<PropertyInfo>().FirstOrDefault(p => p.CanWrite && (p.GetIndexParameters().Length == 0));
            if (settable == null)
                throw Error(450);
            settable.SetValue(hostObject, value);
        }

        private static CustomException Error(int number) => new CustomException(number, VBScriptErrorInfo.RuntimeErrorSource, VBScriptErrorInfo.StandardDescription(number) ?? "");
    }
}
