using System;

namespace Skrypton.RuntimeSupport.Attributes
{
    /// <summary>
    /// The methods of a host class with this attribute receive Nothing as it is (a ScriptDispatchWrapper without an object), not as null - they can
    /// tell Nothing from Empty: WScript.Echo Nothing is error 13, as Windows Script Host (issue #288). Without it a host method receives null for both
    /// (issue #42)
    /// </summary>
    [AttributeUsage(AttributeTargets.Class)]
    public sealed class ReceivesNothingAttribute : Attribute
    {
    }
}
