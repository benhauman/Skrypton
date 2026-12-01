using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// The base of a translated VBScript class that has code of the run time (Execute / Eval - issue #256) in a method: its members by name and the
    /// scope of the calls of its methods. The translation registers the members (nameof) and creates the scope of a call (using) - the scope classes
    /// are internal, these protected factories create them.
    /// </summary>
    public abstract class ScriptClassBase
    {
        private readonly Dictionary<string, (Func<object?> GetValue, Action<object?> SetValue)> _members = new Dictionary<string, (Func<object?>, Action<object?>)>(StringComparer.OrdinalIgnoreCase);

        protected ScriptClassBase()
        {
        }

        /// <summary>
        /// A variable of the class (Dim / Private / Public) - the name is the name of the C# property (nameof)
        /// </summary>
        protected void RegisterClassMember(string memberName, Func<object?> getValue, Action<object?> setValue)
        {
            if (string.IsNullOrEmpty(memberName)) throw new ArgumentException("Value cannot be null or empty.", nameof(memberName));
            _members[memberName] = (getValue ?? throw new ArgumentNullException(nameof(getValue)), setValue ?? throw new ArgumentNullException(nameof(setValue)));
        }

        /// <summary>
        /// The scope of a call of a method that has code of the run time: its own frame (#226) must be the current one
        /// </summary>
        protected Scopes.IClassMethodScriptScope CreateClassMethodScope(GlobalReferencesBase globalScope, params Scopes.ScriptLocalVariable[] locals)
        {
            if (globalScope == null)
                throw new ArgumentNullException(nameof(globalScope));
            return new Scopes.ClassMethodScriptScope(new Scopes.ProcedureScriptScope(globalScope, globalScope.Environment, locals, this), this);
        }

        /// <summary>
        /// A local variable or a parameter of a method for its scope - the name is the name of the C# variable (nameof)
        /// </summary>
        protected static Scopes.ScriptLocalVariable Local(string name, Func<object?> getValue, Action<object?> setValue) => new Scopes.ScriptLocalVariable(name, getValue, setValue);

        internal bool HasMember(string memberName) => _members.ContainsKey(memberName);

        internal bool TryGetMember(string memberName, out object? value)
        {
            if (_members.TryGetValue(memberName, out var member))
            {
                value = member.GetValue();
                return true;
            }
            value = null;
            return false;
        }

        internal bool TrySetMember(string memberName, object? value)
        {
            if (!_members.TryGetValue(memberName, out var member))
                return false;
            member.SetValue(value);
            return true;
        }

        /// <summary>
        /// The names of the public methods of the class (Sub / Function / Property) - code of the run time calls them on Me
        /// </summary>
        internal string[] GetMethodNames()
        {
            return GetType().GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
                .Where(method => !method.IsSpecialName)
                .Select(method => method.Name)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }
    }
}
