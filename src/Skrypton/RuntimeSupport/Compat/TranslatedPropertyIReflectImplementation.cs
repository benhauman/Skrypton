using Skrypton.RuntimeSupport.Attributes;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

namespace Skrypton.RuntimeSupport.Compat
{
    /// <summary>
    /// C# doesn't support named indexed-properties so indexed VBScript properties will be represented by separate getter and setter methods (unless the property
    /// is read-only or write-only, in which case there will be only a getter or a setter). Generated classes that use these property representations will inherit
    /// from this which route requests from COM components that rquire the property access to the appropriate methods. These methods are identified by the presence
    /// of the TranslatedProperty attribute.
    /// </summary>
    [ComVisible(true)]
    public class TranslatedPropertyIReflectImplementation : BasicIReflectImplementation
    {
        private readonly IEnumerable<PropertyInfo> _representedPublicProperties;
        private readonly IEnumerable<PropertyInfo> _representedPrivateProperties;
        public TranslatedPropertyIReflectImplementation()
        {
            _representedPublicProperties = GetTranslatedPropertyRepresentations(this.GetType(), Accessibility.Public);
            _representedPrivateProperties = GetTranslatedPropertyRepresentations(this.GetType(), Accessibility.Private);
        }

        public override PropertyInfo[] GetProperties(BindingFlags bindingAttr)
        {
            PropertyInfo[] properties = base.GetProperties(bindingAttr);
            if (IsBindingRequestFor(bindingAttr, BindingFlags.Public | BindingFlags.Instance))
                properties = _representedPublicProperties.Concat(properties).ToArray();
            if (IsBindingRequestFor(bindingAttr, BindingFlags.NonPublic | BindingFlags.Instance))
                properties = _representedPrivateProperties.Concat(properties).ToArray();
            return properties;
        }

        public override PropertyInfo GetProperty(string name, BindingFlags bindingAttr, Binder binder, Type returnType, Type[] types, ParameterModifier[] modifiers)
        {
            // For our purposes, we should be able to get away with ignoring all of the possible binder options and return and parameter types since
            // the only valid, operationl code is supported for translation. So we'll assume that if a property is being called that the return type
            // and parameter types are matching those requested.
            return GetProperty(name, bindingAttr);
        }

        public override PropertyInfo GetProperty(string name, BindingFlags bindingAttr)
        {
            return TryToGetRepresentedProperty(name, bindingAttr) ?? base.GetProperty(name, bindingAttr);
        }

        public override object InvokeMember(string name, BindingFlags invokeAttr, Binder binder, object target, object[] args, ParameterModifier[] modifiers, CultureInfo culture, string[] namedParameters)
        {
            // See notes in GetProperty method above whose signature includes binder, args, modifiers, etc. as to why we are ignoring them here
            PropertyInfo? representedProperty = TryToGetRepresentedProperty(name, invokeAttr);
            if (representedProperty != null)
            {
                MethodInfo method;
                if (IsBindingRequestFor(invokeAttr, BindingFlags.GetProperty))
                    method = representedProperty.GetGetMethod();
                else if ((representedProperty is TranslatedPropertyInfo translated) && (translated.PropertySetMethod != null) && (args != null) && (args.Length > 0) && IsObject(args[args.Length - 1]))
                    method = translated.PropertySetMethod; // Set o.P = obj of a property with a Property Let and a Property Set (issue #386)
                else
                    method = representedProperty.GetSetMethod();
                return method.Invoke(target, args);
            }
            return base.InvokeMember(name, invokeAttr, binder, target, args, modifiers, culture, namedParameters);
        }

        private PropertyInfo? TryToGetRepresentedProperty(string name, BindingFlags bindingAttr)
        {
            StringComparison stringComparison = IsBindingRequestFor(bindingAttr, BindingFlags.IgnoreCase)
                ? StringComparison.OrdinalIgnoreCase
                : StringComparison.Ordinal;
            // The default member (a call without a name: o(1, 2)) is the Default Property (its getter or setter has IsDefault) - issue #248
            if (string.IsNullOrEmpty(name) || (name == "[DISPID=0]"))
                return _representedPublicProperties.FirstOrDefault(p => IsDefaultProperty(p) && IsAccessibleFor(p, bindingAttr));

            PropertyInfo representedProperty = _representedPublicProperties.FirstOrDefault(p => p.Name.Equals(name, stringComparison));
            if (representedProperty == null)
            {
                if (IsBindingRequestFor(bindingAttr, BindingFlags.NonPublic))
                    representedProperty = _representedPrivateProperties.FirstOrDefault(p => p.Name.Equals(name, stringComparison));
                if (representedProperty == null)
                    return null;
            }

            if (IsBindingRequestFor(bindingAttr, BindingFlags.GetProperty) && !representedProperty.CanRead)
                return null;
            if (IsBindingRequestFor(bindingAttr, BindingFlags.PutDispProperty) && !representedProperty.CanWrite)
                return null;
            if (IsBindingRequestFor(bindingAttr, BindingFlags.PutRefDispProperty))
                return null;

            return representedProperty;
        }

        private static bool IsObject(object? value) => (value != null) && !(value is string) && !(value is ValueType) && !(value is DBNull);

        private static bool IsDefaultProperty(PropertyInfo property)
        {
            return (property.GetGetMethod()?.GetCustomAttribute<IsDefaultAttribute>() != null) || (property.GetSetMethod()?.GetCustomAttribute<IsDefaultAttribute>() != null);
        }

        private static bool IsAccessibleFor(PropertyInfo property, BindingFlags bindingAttr)
        {
            if (IsBindingRequestFor(bindingAttr, BindingFlags.GetProperty))
                return property.CanRead;
            if (IsBindingRequestFor(bindingAttr, BindingFlags.PutDispProperty) || IsBindingRequestFor(bindingAttr, BindingFlags.SetProperty))
                return property.CanWrite;
            return true;
        }

        private static bool IsBindingRequestFor(BindingFlags value, BindingFlags valueToSearchFor)
        {
            return (value & valueToSearchFor) == valueToSearchFor;
        }

        private static PropertyInfo[] GetTranslatedPropertyRepresentations(Type type, Accessibility accessibility)
        {
            if (type == null)
                throw new ArgumentNullException(nameof(type));

            BindingFlags bindingFlags = BindingFlags.InvokeMethod | BindingFlags.Instance;
            if (accessibility == Accessibility.Public)
                bindingFlags = bindingFlags | BindingFlags.Public;
            else if (accessibility == Accessibility.Private)
                bindingFlags = bindingFlags | BindingFlags.NonPublic;
            else
                throw new ArgumentOutOfRangeException(nameof(accessibility));

            var propertyTranslatedMethodGroups = type.GetMethods(bindingFlags)
                .Select(m => new { Method = m, TranslatedPropertyAttribute = GetTranslatedPropertyAttributeIfAny(m) })
                .Where(m => m.TranslatedPropertyAttribute != null)
                .ToArray();
            // the Property Set of a property that also has a Property Let is called for an object (issue #386)
            var propertySetMethods = propertyTranslatedMethodGroups
                .Where(m => m.TranslatedPropertyAttribute.IsPropertySet)
                .ToDictionary(m => m.TranslatedPropertyAttribute.Name, m => m.Method, StringComparer.OrdinalIgnoreCase);
            var methodGroups = propertyTranslatedMethodGroups
                .Where(m => !m.TranslatedPropertyAttribute.IsPropertySet)
                .GroupBy(m => m.TranslatedPropertyAttribute.Name);
            List<PropertyInfo> representedProperties = new List<PropertyInfo>();
            foreach (var methodGroup in methodGroups)
            {
                if (methodGroup.Count() > 2)
                    throw new ArgumentException("There may not be more than two methods with the same name specified by a TranslatedProperty attribute (" + methodGroup.First().TranslatedPropertyAttribute.Name + ")");
                var getters = methodGroup.Where(m => m.Method.ReturnType != typeof(void)).ToArray();
                if (getters.Length > 1)
                    throw new ArgumentException("There may not be more than two methods with the same name specified by a TranslatedProperty attribute (" + methodGroup.First().TranslatedPropertyAttribute.Name + ") that have a non-void return type (the getters)");
                var setters = methodGroup.Where(m => m.Method.ReturnType == typeof(void)).ToArray();
                if (setters.Length > 1)
                    throw new ArgumentException("There may not be more than two methods with the same name specified by a TranslatedProperty attribute (" + methodGroup.First().TranslatedPropertyAttribute.Name + ") that have a void return type (the setters)");
                MethodInfo? getterMethod = (getters.Length != 0 ? getters.Single().Method : null);
                MethodInfo? setterMethod = (setters.Length != 0 ? setters.Single().Method : null);
                representedProperties.Add(
                    new TranslatedPropertyInfo(
                        methodGroup.Key,
                        type,
                        getterMethod,
                        setterMethod
                    )
                    {
                        PropertySetMethod = propertySetMethods.TryGetValue(methodGroup.Key, out MethodInfo? propertySet) ? propertySet : null
                    }
                );
            }
            return representedProperties.ToArray();
        }

        private enum Accessibility
        {
            Public,
            Private
        }

        private static TranslatedPropertyAttribute GetTranslatedPropertyAttributeIfAny(MethodInfo method)
        {
            if (method == null)
                throw new ArgumentNullException(nameof(method));

            TranslatedPropertyAttribute[] translatedPropertyAttributes = method.GetCustomAttributes(typeof(TranslatedPropertyAttribute), true).Cast<TranslatedPropertyAttribute>().ToArray();
            if (translatedPropertyAttributes.Length > 1)
                throw new ArgumentException("Method " + method.Name + " has multiple TranslatedProperty attributes - invalid");
            return translatedPropertyAttributes.SingleOrDefault();
        }

        [ComVisible(true)]
        private sealed class TranslatedPropertyInfo : PropertyInfo
        {
            private readonly string _name;
            private readonly Type _owningType;
            private readonly MethodInfo? _getter;
            private readonly MethodInfo? _setter;

            /// <summary>
            /// The Property Set of a property that also has a Property Let (null otherwise)
            /// </summary>
            public MethodInfo? PropertySetMethod { get; set; }
            public TranslatedPropertyInfo(string name, Type owningType, MethodInfo? getter, MethodInfo? setter)
            {
                if ((getter == null) && (setter == null))
                    throw new ArgumentException("At least one of getter and setter must be non-null");

                ParameterInfo[]? setterParameters;
                if (setter == null)
                {
                    setterParameters = null;
                }
                else
                {
                    setterParameters = setter.GetParameters();
                    if (setterParameters.Length == 0)
                        throw new ArgumentException("The setter (if non-null) must have at least one parameter)");
                }
                if ((getter != null) && (getter.ReturnType == typeof(void)))
                    throw new ArgumentException("The getter (if non-null) must not have a return type of void");
                if ((getter != null) && (setter != null))
                {
                    ParameterInfo[] getterParameters = getter.GetParameters();
                    if (getterParameters.Length != (setterParameters!.Length - 1))
                        throw new ArgumentException("Where both getter and setter are non-null, the setter must have one more parameter than the gettter");

                    // Ensure setter's last parameter is the same type as the getter's return type
                    Type setterLastParameterType = setterParameters.Last().ParameterType;
                    if (setterLastParameterType.IsByRef)
                        setterLastParameterType = setterLastParameterType.GetElementType()!; // Use the element type in case the setter's parameter is passed by reference or pointer
                    if (setterLastParameterType != getter.ReturnType)
                        throw new ArgumentException("Where both getter and setter are non-null, the setter's last parameter's type must match the getter's return type");

                    for (int index = 0; index < getterParameters.Length; index++)
                    {
                        if (getterParameters[index].ParameterType != setterParameters[index].ParameterType)
                            throw new ArgumentException("Where both getter and setter are non-null, the parameter types must be consistent");
                    }
                }

                _name = name ?? throw new ArgumentNullException(nameof(name));
                _owningType = owningType ?? throw new ArgumentNullException(nameof(owningType));
                _getter = getter;
                _setter = setter;
            }

            public override PropertyAttributes Attributes { get { return PropertyAttributes.None; } }

            public override bool CanRead
            {
                get { return _getter != null; }
            }

            public override bool CanWrite
            {
                get { return _setter != null; }
            }

            public override MethodInfo[] GetAccessors(bool nonPublic)
            {
                if (_getter == null)
                {
                    return _setter == null ? [] : [_setter];
                }
                else
                {
                    return _setter == null ? [_getter] : [_getter, _setter];
                }
            }

            public override MethodInfo? GetGetMethod(bool nonPublic)
            {
                return _getter;
            }

            public override ParameterInfo[] GetIndexParameters()
            {
                if (_getter == null)
                    throw new InvalidOperationException("Read not possible.");
                return _getter.GetParameters();
            }

            public override MethodInfo? GetSetMethod(bool nonPublic)
            {
                return _setter;
            }

            public override object GetValue(object obj, BindingFlags invokeAttr, Binder binder, object[] index, CultureInfo culture)
            {
                return _getter!.Invoke(obj, invokeAttr | BindingFlags.InvokeMethod, binder, index, culture);
            }

            public override Type PropertyType
            {
                get
                {
                    if (_getter != null)
                        return _getter.ReturnType;
                    return _setter!.GetParameters().Last().ParameterType;
                }
            }

            public override void SetValue(object obj, object value, BindingFlags invokeAttr, Binder binder, object[] index, CultureInfo culture)
            {
                _setter!.Invoke(obj, invokeAttr | BindingFlags.InvokeMethod, binder, index.Concat(new[] { value }).ToArray(), culture);
            }

            public override Type DeclaringType
            {
                get { return _owningType; }
            }

            public override object[] GetCustomAttributes(Type attributeType, bool inherit)
            {
                return [];
            }

            public override object[] GetCustomAttributes(bool inherit)
            {
                return [];
            }

            public override bool IsDefined(Type attributeType, bool inherit)
            {
                return false;
            }

            public override string Name
            {
                get { return _name; }
            }

            public override Type ReflectedType
            {
                get { return _owningType; }
            }
        }
    }
}