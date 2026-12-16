using System;
using System.Collections.Generic;
using System.Globalization;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows
{
    /// <summary>
    /// Adds the values of an exception for its deputy (DeputyException) - see WindowsRuntimeHost.RegisterExceptionDataCollector (issue #459)
    /// </summary>
    public interface IExceptionDataCollector
    {
        /// <summary>
        /// A value of the exception, kept as a string (the invariant culture) - a value of the same name of a base class collector is replaced
        /// </summary>
        IExceptionDataCollector Add<T>(string name, T? value);
    }

    /// <summary>
    /// The exception data collectors of a WindowsRuntimeHost (issue #459) - one per type of exception: they run base class first, a value of a more
    /// derived type replaces the one of the same name; an exception of a collector is kept as the value Skrypton.CollectorError and never replaces the
    /// failure that is written
    /// </summary>
    internal sealed class WindowsHostExceptionDataHostService : IHostExceptionDataHostService
    {
        internal const string CollectorErrorName = "Skrypton.CollectorError";

        private readonly Dictionary<Type, Func<Exception, IExceptionDataCollector, IExceptionDataCollector>> _collectors = new Dictionary<Type, Func<Exception, IExceptionDataCollector, IExceptionDataCollector>>();

        internal void Add(Type exceptionType, Func<Exception, IExceptionDataCollector, IExceptionDataCollector> collect)
        {
            if (_collectors.ContainsKey(exceptionType))
                throw new ArgumentException($"A collector for {exceptionType.FullName} is registered already - one collector per type", nameof(exceptionType));
            _collectors.Add(exceptionType, collect);
        }

        public IReadOnlyList<KeyValuePair<string, string?>> Collect(Exception exception)
        {
            if (exception == null) throw new ArgumentNullException(nameof(exception));
            Values values = new Values();
            List<Type> hierarchy = new List<Type>();
            for (Type? type = exception.GetType(); (type != null) && (type != typeof(object)); type = type.BaseType)
                hierarchy.Insert(0, type);
            foreach (Type type in hierarchy)
            {
                if (!_collectors.TryGetValue(type, out Func<Exception, IExceptionDataCollector, IExceptionDataCollector>? collect))
                    continue;
                try
                {
                    _ = collect(exception, values);
                }
                catch (Exception e) when (!(e is OutOfMemoryException)) // the failure that is written stays the failure
                {
                    values.Add(CollectorErrorName, e.GetType().FullName + ": " + e.Message);
                }
            }
            return values.Pairs;
        }

        private sealed class Values : IExceptionDataCollector
        {
            public List<KeyValuePair<string, string?>> Pairs { get; } = new List<KeyValuePair<string, string?>>();

            public IExceptionDataCollector Add<T>(string name, T? value)
            {
                if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
                string? text = (value == null) ? null : Convert.ToString(value, CultureInfo.InvariantCulture);
                int index = Pairs.FindIndex(pair => pair.Key == name);
                if (index >= 0)
                    Pairs.RemoveAt(index);
                Pairs.Add(new KeyValuePair<string, string?>(name, text));
                return this;
            }
        }
    }
}
