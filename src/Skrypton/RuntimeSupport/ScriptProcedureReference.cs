using System;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// The value of "obj.Member = GetRef(..)" (Let) until SET knows the target: a property whose setter takes an IDispatch
    /// ([param: MarshalAs(UnmanagedType.IDispatch)], eg. MSXML's onreadystatechange) gets the procedure itself, any other target the value
    /// of the procedure (it is called) - as VBScript, which decides with the type information of the target
    /// </summary>
    internal sealed class ScriptProcedureReference
    {
        public ScriptProcedureReference(Delegate procedure)
        {
            Procedure = procedure ?? throw new ArgumentNullException(nameof(procedure));
        }

        public Delegate Procedure { get; }

        /// <summary>
        /// Does the property of the type take an IDispatch (its setter parameter is marshalled as IDispatch)?
        /// </summary>
        public static bool TakesDispatch(Type type, string member)
        {
            PropertyInfo? property = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .FirstOrDefault(p => string.Equals(p.Name, member, StringComparison.OrdinalIgnoreCase) && (p.SetMethod != null));
            ParameterInfo? value = property?.SetMethod?.GetParameters().LastOrDefault();
            return (value?.GetCustomAttribute<MarshalAsAttribute>()?.Value == UnmanagedType.IDispatch);
        }
    }
}
