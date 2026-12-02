using System;

namespace Skrypton.RuntimeSupport.Attributes
{
    /// <summary>
    /// Since C# doesn't support named index properties, where these exist in the VBScript source they are converted into methods for the get and/or set (depending
    /// upon which are present in the source) with this attribute. To avoid confusion (why does this from-property method have the attribute and this one not?),
    /// this attribute may be applied to all methods that are translated from VBScript properties. The getter and setter of this methods will have non-void
    /// and void return types, resp.
    /// </summary>
    [AttributeUsage(AttributeTargets.Method)]
    public sealed class TranslatedPropertyAttribute : Attribute
    {
        public TranslatedPropertyAttribute(string name)
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
        }

        /// <summary>
        /// This will never be null (but this is pretty much the only guarantee we can make due to VBScript's crazy variable name escaping support)
        /// </summary>
        public string Name { get; }

        /// <summary>
        /// The method is the Property Set of a property that also has a Property Let (its C# name ends with PropertySetSuffix): it is called when the
        /// value is an object, the Property Let when it is a value (issue #386)
        /// </summary>
        public bool IsPropertySet { get; set; }

        /// <summary>
        /// The end of the C# name of a Property Set whose property also has a Property Let
        /// </summary>
        public const string PropertySetSuffix = "_PropertySet";
    }
}
