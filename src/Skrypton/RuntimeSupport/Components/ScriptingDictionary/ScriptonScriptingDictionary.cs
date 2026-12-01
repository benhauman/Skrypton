using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// A managed implementation of the Windows script runtime's (scrrun.dll) Scripting.Dictionary, so that CreateObject("Scripting.Dictionary")
    /// works without COM (see issue #50). It follows scrrun's semantics:
    /// - keys are variants: numeric keys are compared by value (so 1 and CLng(1) are the same key) but a number and a string are different keys
    ///   (1 and "1"), Empty and object references (compared by reference) are valid keys
    /// - CompareMode 0 (binary), 1 (text), 2 (database), 3 or a locale ID applies to string keys and may only be changed while the dictionary is empty
    /// - Keys / Items / For Each are in insertion order and renaming a key with Key(old) = new keeps its position
    /// - reading a missing key with Item adds it (with the value Empty)
    /// </summary>
    [SourceClassName("Dictionary")] // TypeName(CreateObject("Scripting.Dictionary")) is "Dictionary"
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
#pragma warning disable CA1010 // Generic IEnumerable<T> - the shape mirrors the COM Scripting.Dictionary (For Each over the keys, as variants)
    internal sealed class ScriptonScriptingDictionary : ScriptonIReflectOnClrType, IScriptingDictionary, IEnumerable // IReflect as the other built-ins (issue #159); the DISPIDs are scrrun's
#pragma warning restore CA1010
    {
        public const string ProgId = "Scripting.Dictionary";

        private const string ErrorSource = "Microsoft VBScript runtime error";

        private readonly LinkedList<KeyValuePair<object?, object?>> _entries = new LinkedList<KeyValuePair<object?, object?>>();
        private Dictionary<VariantKey, LinkedListNode<KeyValuePair<object?, object?>>> _index;
        private int _compareMode;

        public ScriptonScriptingDictionary() : base(typeof(ScriptonScriptingDictionary))
        {
            _compareMode = 0;
            _index = new Dictionary<VariantKey, LinkedListNode<KeyValuePair<object?, object?>>>(new VariantKeyComparer(StringComparer.Ordinal));
        }

        /// <summary>
        /// 0 (vbBinaryCompare), 1 (vbTextCompare), 2 (vbDatabaseCompare), 3 or a locale ID (eg. 1031), as scrrun (verified with cscript): binary
        /// compares the characters; text and a locale ID compare as the locale (the user's for 1 and 3) without case ("ß" is "ss", "æ" is "ae");
        /// database compares without case character by character ("é" is "É", "ß" is not "ss"); other values (an LCID that does not exist, a
        /// negative value) are error 5. It may only be changed while the dictionary is empty (otherwise error 5, as scrrun).
        /// </summary>
        [DispId(9)]
        public int CompareMode
        {
            get => _compareMode;
            set
            {
                StringComparer strings = StringComparerOf(value)
                    ?? throw new InvalidProcedureCallOrArgumentException($"CompareMode must be 0 (binary), 1 (text), 2 (database) or a locale ID, not {value}");
                if (value == _compareMode)
                    return;
                if (_entries.Count != 0)
                    throw new InvalidProcedureCallOrArgumentException("CompareMode can not be changed when the dictionary contains items");
                _compareMode = value;
                _index = new Dictionary<VariantKey, LinkedListNode<KeyValuePair<object?, object?>>>(new VariantKeyComparer(strings));
            }
        }

        /// <summary>
        /// How string keys compare in a CompareMode (null: not a CompareMode)
        /// </summary>
        private static StringComparer? StringComparerOf(int compareMode)
        {
            const int LocaleUserDefault = 0x400; // LOCALE_USER_DEFAULT
            const int LocaleSystemDefault = 0x800; // LOCALE_SYSTEM_DEFAULT
            const int LocaleCustomUnspecified = 0x1000; // LOCALE_CUSTOM_UNSPECIFIED
            switch (compareMode)
            {
                case 0:
                    return StringComparer.Ordinal;
                case 2:
                    return StringComparer.OrdinalIgnoreCase;
                case 1:
                case 3:
                case LocaleUserDefault:
                case LocaleSystemDefault:
                case LocaleCustomUnspecified: // the locale of the user (the culture of the run)
                    return StringComparer.Create(CultureInfo.CurrentCulture, ignoreCase: true);
            }
            if ((compareMode < 0) || (compareMode > 0xFFFF))
                return null;
            try
            {
                return StringComparer.Create(CultureInfo.GetCultureInfo(compareMode), ignoreCase: true);
            }
            catch (CultureNotFoundException)
            {
                return null;
            }
        }

        [DispId(2)]
        public int Count => _entries.Count;

        [DispId(1)]
        public void Add(object? key, object? item)
        {
            VariantKey variantKey = new VariantKey(key);
            if (_index.ContainsKey(variantKey))
                throw new CustomException(457, ErrorSource, "This key is already associated with an element of this collection");
            _index.Add(variantKey, _entries.AddLast(new KeyValuePair<object?, object?>(key, item)));
        }

        [DispId(3)]
        public bool Exists(object? key) => _index.ContainsKey(new VariantKey(key));

        /// <summary>
        /// The default member, an indexed property (Item, as with scrrun): reading a key that does not exist adds it with the value Empty (as
        /// scrrun does); d(key) = value / d.Item(key) = value adds the key or replaces its value
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public object? this[object? key]
        {
            get
            {
                VariantKey variantKey = new VariantKey(key);
                if (_index.TryGetValue(variantKey, out LinkedListNode<KeyValuePair<object?, object?>>? node))
                    return node.Value.Value;
                _index.Add(variantKey, _entries.AddLast(new KeyValuePair<object?, object?>(key, null)));
                return null;
            }
            set
            {
                VariantKey variantKey = new VariantKey(key);
                if (_index.TryGetValue(variantKey, out LinkedListNode<KeyValuePair<object?, object?>>? node))
                    node.Value = new KeyValuePair<object?, object?>(node.Value.Key, value);
                else
                    _index.Add(variantKey, _entries.AddLast(new KeyValuePair<object?, object?>(key, value)));
            }
        }

        /// <summary>
        /// d.Key(oldKey) = newKey - renames a key, keeping its position and value
        /// </summary>
        [DispId(5)]
        public void Key(object? oldKey, object? newKey)
        {
            VariantKey oldVariantKey = new VariantKey(oldKey);
            if (!_index.TryGetValue(oldVariantKey, out LinkedListNode<KeyValuePair<object?, object?>>? node))
                throw new CustomException(32811, ErrorSource, "Element not found");
            VariantKey newVariantKey = new VariantKey(newKey);
            if (_index.ContainsKey(newVariantKey) && !_index.Comparer.Equals(oldVariantKey, newVariantKey))
                throw new CustomException(457, ErrorSource, "This key is already associated with an element of this collection");

            _index.Remove(oldVariantKey);
            node.Value = new KeyValuePair<object?, object?>(newKey, node.Value.Value);
            _index[newVariantKey] = node;
        }

        [DispId(7)]
        public void Remove(object? key)
        {
            VariantKey variantKey = new VariantKey(key);
            if (!_index.TryGetValue(variantKey, out LinkedListNode<KeyValuePair<object?, object?>>? node))
                throw new CustomException(32811, ErrorSource, "Element not found");
            _index.Remove(variantKey);
            _entries.Remove(node);
        }

        [DispId(8)]
        public void RemoveAll()
        {
            _index.Clear();
            _entries.Clear();
        }

        /// <summary>
        /// The keys, in insertion order
        /// </summary>
        [DispId(6)]
        public object?[] Keys()
        {
            var keys = new object?[_entries.Count];
            int index = 0;
            foreach (KeyValuePair<object?, object?> entry in _entries)
                keys[index++] = entry.Key;
            return keys;
        }

        /// <summary>
        /// The items, in insertion order
        /// </summary>
        [DispId(4)]
        public object?[] Items()
        {
            var items = new object?[_entries.Count];
            int index = 0;
            foreach (KeyValuePair<object?, object?> entry in _entries)
                items[index++] = entry.Value;
            return items;
        }

        /// <summary>
        /// For Each enumerates the keys in insertion order as they are when the loop reaches them: a key removed in the loop is not reached, a
        /// key added is (as scrrun, verified with cscript); if the key of the current pass is removed, the loop ends
        /// </summary>
        public IEnumerator GetEnumerator() => EnumerateKeys().GetEnumerator();

        private IEnumerable<object?> EnumerateKeys()
        {
            LinkedListNode<KeyValuePair<object?, object?>>? node = _entries.First;
            while (node != null)
            {
                yield return node.Value.Key;
                node = (node.List == null) ? null : node.Next;
            }
        }

        /// <summary>
        /// HashVal(Key) - the hash of a key that scrrun uses (not documented; verified with cscript): a string h = h * 17 + character (as an
        /// unsigned 32-bit number; the lower case of text compare), a number the bits of its Single value, both modulo 1201; Empty, Null, 0 and
        /// numbers beyond a Long 0; an array is error 5. An object hashes by its identity here (scrrun: by its address).
        /// </summary>
        [DispId(10)]
        public int HashVal(object? key)
        {
            const uint Buckets = 1201;
            object? value = new VariantKey(key).Value;
            if (value is string text)
            {
                if (_compareMode != 0)
                    text = text.ToLower(CultureInfo.CurrentCulture);
                uint hash = 0;
                foreach (char c in text)
                    hash = unchecked((hash * 17) + c);
                return (int)(hash % Buckets);
            }
            if ((value != null) && TryGetNumber(value, out double number))
            {
                if ((number > int.MaxValue) || (number < int.MinValue))
                    return 0;
                uint bits = BitConverter.ToUInt32(BitConverter.GetBytes((float)number), 0);
                return (int)(bits % Buckets);
            }
            if ((value == null) || (value is DBNull))
                return 0;
            return (int)((uint)System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(value) % Buckets);
        }

        [DispId(-4)] // DISPID_NEWENUM
#pragma warning disable CA1707 // The name is the COM member name
        public IEnumerator _NewEnum() => GetEnumerator();
#pragma warning restore CA1707

        private readonly struct VariantKey
        {
            public VariantKey(object? key)
            {
                // an array is not a key (error 5, as scrrun); Nothing is a ScriptDispatchWrapper around null - as a key it is the same as any
                // other Nothing
                if (key is Array)
                    throw new InvalidProcedureCallOrArgumentException("'Dictionary' (an array is not a key)");
                Value = (key is ScriptDispatchWrapper wrapper) ? (wrapper.WrappedObject ?? NothingKey) : key;
            }

            public object? Value { get; }
        }

        private static readonly object NothingKey = new object();

        /// <summary>
        /// The keys as scrrun compares them (verified with cscript): Empty is the same key as 0 / False and as "" (but 0 and "" are different
        /// keys); numbers, Booleans (True is -1) and Dates (their number) compare by value - a Currency rounded to 4 decimals, a Single with a
        /// Double as Singles (CSng(0.1) is the key 0.1); a number and a string are different keys; Null is only Null; objects compare by
        /// reference and Nothing is only Nothing
        /// </summary>
        private sealed class VariantKeyComparer : IEqualityComparer<VariantKey>
        {
            private readonly StringComparer _strings;

            public VariantKeyComparer(StringComparer strings)
            {
                _strings = strings;
            }

            public bool Equals(VariantKey x, VariantKey y)
            {
                object? a = x.Value;
                object? b = y.Value;
                if ((a == null) || (b == null))
                    return ((a == null) && (b == null)) || IsEmptyEquivalent(a ?? b!);
                if ((a is string sa) && (b is string sb))
                    return _strings.Equals(sa, sb);
                if (TryGetNumber(a, out double na) && TryGetNumber(b, out double nb))
                {
                    if ((a is decimal) || (b is decimal))
                        return RoundCurrency(na) == RoundCurrency(nb);
                    if (((a is float) && ((b is float) || (b is double))) || ((b is float) && (a is double)))
                        return (float)na == (float)nb;
                    return na == nb;
                }
                if (IsValueKey(a) || IsValueKey(b))
                    return false; // eg. a number and a string are different keys
                return ReferenceEquals(a, b); // object keys are compared by reference (DBNull.Value: Null is only Null)
            }

            public int GetHashCode(VariantKey obj)
            {
                // the keys that are equal hash the same: Empty, "", 0 and False hash to 0; numbers by their rounded value (a Currency or a Single
                // can be equal to a Double that is not exactly the same)
                object? value = obj.Value;
                if (value == null)
                    return 0;
                if (value is string s)
                    return (s.Length == 0) ? 0 : _strings.GetHashCode(s);
                if (TryGetNumber(value, out double number))
                    return Math.Round(number, MidpointRounding.ToEven).GetHashCode();
                return System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(value);
            }

            private static bool IsEmptyEquivalent(object value) => ((value is string s) && (s.Length == 0)) || (TryGetNumber(value, out double number) && (number == 0));

            private static decimal RoundCurrency(double value) => ((value > (double)decimal.MaxValue) || (value < (double)decimal.MinValue)) ? (decimal)Math.Sign(value) * decimal.MaxValue : Math.Round((decimal)value, 4, MidpointRounding.ToEven);

            private static bool IsValueKey(object value) => (value is string) || TryGetNumber(value, out _);
        }

        /// <summary>
        /// A number of a key: the numeric subtypes, a Boolean (True is -1) and a Date (its number)
        /// </summary>
        private static bool TryGetNumber(object value, out double number)
        {
            switch (value)
            {
                case byte _:
                case short _:
                case int _:
                case long _:
                case float _:
                case double _:
                case decimal _:
                    number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    return true;
                case bool boolean:
                    number = boolean ? -1 : 0;
                    return true;
                case DateTime date:
                    number = date.ToOADate();
                    return true;
                default:
                    number = 0;
                    return false;
            }
        }
    }

    /// <summary>
    /// The members of the built-in Scripting.Dictionary that a host uses (as IFileSystem for Scripting.FileSystemObject): the keys, whether a
    /// key exists and the value of a key (Item, read and write - reading a missing key adds it with the value Empty, as scrrun does)
    /// </summary>
#pragma warning disable CA1711 // The name is the one of the COM component (Scripting.Dictionary)
    public interface IScriptingDictionary
#pragma warning restore CA1711
    {
        /// <summary>
        /// The keys, in insertion order
        /// </summary>
        object?[] Keys();

        bool Exists(object? key);

        /// <summary>
        /// Item: the value of the key - setting it adds the key or replaces its value
        /// </summary>
        object? this[object? key] { get; set; }
    }
}
