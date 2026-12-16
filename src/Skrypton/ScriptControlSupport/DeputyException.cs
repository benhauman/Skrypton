using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Runtime.Serialization;
using System.Text;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The deputy of an exception that can not cross from a script domain to the host (issue #459): a link of the exception chain whose type is not
    /// serializable, whose copy failed, or (on .NET) whose type belongs to the copy of Skrypton in the domain. It has what the original had - the
    /// message, HResult, Source, HelpLink, Data (the values as strings), the stack and the text of the original (its ToString) - and the values of its
    /// type (Values: the built-in ones of the well-known types and those of the collectors that the host registered for the type). The chain goes on
    /// below it: InnerException is the next link (a copy, the original instance or its deputy) and InnerExceptions the inner exceptions of an
    /// AggregateException or the loader exceptions of a ReflectionTypeLoadException.
    /// </summary>
    [Serializable]
    public sealed class DeputyException : Exception
    {
        private readonly string[] _valueNames;
        private readonly string?[] _values;
        private readonly Exception[] _innerExceptions;

        public DeputyException()
            : this("")
        {
        }

        public DeputyException(string message)
            : base(message)
        {
            OriginalTypeName = "";
            _valueNames = Array.Empty<string>();
            _values = Array.Empty<string?>();
            _innerExceptions = Array.Empty<Exception>();
        }

        public DeputyException(string message, Exception innerException)
            : base(message, innerException)
        {
            OriginalTypeName = "";
            _valueNames = Array.Empty<string>();
            _values = Array.Empty<string?>();
            _innerExceptions = Array.Empty<Exception>();
        }

        /// <summary>
        /// The deputy of an original exception - built by the script domains of the runtime host (Skrypton.Windows); the values in their order
        /// </summary>
        public DeputyException(string originalTypeName, string message, Exception? innerException, int hResult, string? source, string? helpLink, string? originalStackTrace, string? originalText, IEnumerable<KeyValuePair<string, string?>> values, IEnumerable<Exception> innerExceptions)
            : base(message, innerException)
        {
            if (values == null) throw new ArgumentNullException(nameof(values));
            if (innerExceptions == null) throw new ArgumentNullException(nameof(innerExceptions));
            OriginalTypeName = originalTypeName ?? "";
            HResult = hResult;
            Source = source;
            HelpLink = helpLink;
            OriginalStackTrace = originalStackTrace;
            OriginalText = originalText;
            KeyValuePair<string, string?>[] pairs = values.ToArray();
            _valueNames = pairs.Select(pair => pair.Key).ToArray();
            _values = pairs.Select(pair => pair.Value).ToArray();
            _innerExceptions = innerExceptions.ToArray();
        }

        private DeputyException(SerializationInfo info, StreamingContext context)
            : base(info, context)
        {
            OriginalTypeName = info.GetString(nameof(OriginalTypeName)) ?? "";
            OriginalStackTrace = info.GetString(nameof(OriginalStackTrace));
            OriginalText = info.GetString(nameof(OriginalText));
            _valueNames = (string[]?)info.GetValue(nameof(_valueNames), typeof(string[])) ?? Array.Empty<string>();
            _values = (string?[]?)info.GetValue(nameof(_values), typeof(string[])) ?? Array.Empty<string?>();
            _innerExceptions = (Exception[]?)info.GetValue(nameof(InnerExceptions), typeof(Exception[])) ?? Array.Empty<Exception>();
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(OriginalTypeName), OriginalTypeName);
            info.AddValue(nameof(OriginalStackTrace), OriginalStackTrace);
            info.AddValue(nameof(OriginalText), OriginalText);
            info.AddValue(nameof(_valueNames), _valueNames, typeof(string[]));
            info.AddValue(nameof(_values), _values, typeof(string[]));
            info.AddValue(nameof(InnerExceptions), _innerExceptions, typeof(Exception[]));
            base.GetObjectData(info, context);
        }

        /// <summary>
        /// The full name of the type of the original exception (eg. Dibix.DatabaseAccessException)
        /// </summary>
        public string OriginalTypeName { get; }

        /// <summary>
        /// The stack of the original exception (null if it had none)
        /// </summary>
        public string? OriginalStackTrace { get; }

        /// <summary>
        /// The text of the original exception (its ToString) - with what a ToString of its type adds
        /// </summary>
        public string? OriginalText { get; }

        /// <summary>
        /// The values of the type of the original (eg. ParamName, ErrorCode, SqlErrorNumber) as strings, in the order they were collected
        /// </summary>
        public IReadOnlyDictionary<string, string?> Values
        {
            get
            {
                Dictionary<string, string?> values = new Dictionary<string, string?>(StringComparer.Ordinal);
                for (int index = 0; index < _valueNames.Length; index++)
                    values[_valueNames[index]] = _values[index];
                return new ReadOnlyDictionary<string, string?>(values);
            }
        }

        /// <summary>
        /// The inner exceptions of an AggregateException, the loader exceptions of a ReflectionTypeLoadException - empty for the other types
        /// </summary>
        public IReadOnlyList<Exception> InnerExceptions => _innerExceptions;

        /// <summary>
        /// The original type and message, the values, the inner exceptions and the stack of the original - as Exception.ToString, so that a log that writes
        /// ToString gets the whole chain
        /// </summary>
        public override string ToString()
        {
            StringBuilder text = new StringBuilder(OriginalTypeName.Length > 0 ? OriginalTypeName : GetType().FullName);
            if (Message.Length > 0)
                text.Append(": ").Append(Message);
            for (int index = 0; index < _valueNames.Length; index++)
                text.AppendLine().Append("   ").Append(_valueNames[index]).Append(" = ").Append(_values[index]);
            for (int index = 0; index < _innerExceptions.Length; index++)
                text.AppendLine().Append(" ---> (Inner Exception #").Append(index).Append(") ").Append(_innerExceptions[index]).AppendLine().Append("<---");
            if (InnerException != null)
                text.Append(" ---> ").Append(InnerException).AppendLine().Append("   --- End of inner exception stack trace ---");
            if (!string.IsNullOrEmpty(OriginalStackTrace))
                text.AppendLine().Append(OriginalStackTrace);
            return text.ToString();
        }
    }
}
