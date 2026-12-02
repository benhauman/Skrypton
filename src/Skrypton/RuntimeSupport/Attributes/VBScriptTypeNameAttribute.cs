using System;

namespace Skrypton.RuntimeSupport.Attributes
{
    /// <summary>
    /// The result of TypeName for the objects of a host class (eg. "Object" for WScript.Arguments, as Windows Script Host). Unlike
    /// SourceClassName it changes nothing else: SourceClassName on a class outside Skrypton marks the code of a translated script.
    /// </summary>
    [AttributeUsage(AttributeTargets.Class)]
    public sealed class VBScriptTypeNameAttribute : Attribute
    {
        public VBScriptTypeNameAttribute(string name)
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
        }

        public string Name { get; }
    }
}
