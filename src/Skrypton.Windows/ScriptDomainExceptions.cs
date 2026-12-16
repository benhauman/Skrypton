using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;
#if NETFRAMEWORK
using System.Runtime.ExceptionServices;
using System.Runtime.Serialization.Formatters.Binary;
#else
using System.Runtime.Loader;
#endif

namespace Skrypton.Windows
{
    /// <summary>
    /// The exception chain of a failure from a script domain to the host (issue #459). Write runs in the script domain, Read in the host
    /// (IHostScriptDomainHostService.ReadFailure).
    /// .NET Framework: the chain is serialized twice - mixed (a link that can be serialized is a copy, one that can not is its deputy, DeputyException,
    /// with the values of the collectors of the runtime host) and with deputies only; the host reads the mixed one, or the other if it can not. A link
    /// that a host object threw (it crossed into the domain from the host) is a reference: the host puts the original instance in its place, which
    /// it kept during the run (EnterRun, AppDomain.FirstChanceException) - or the deputy if it has none.
    /// .NET: the domain is a collectible AssemblyLoadContext in the same process - a link crosses as the instance itself, unless its type (or one of
    /// its inner links) belongs to the copy of Skrypton in the domain: then it crosses as the values of its deputy, which the host builds with its own
    /// DeputyException, so that nothing keeps the domain loaded.
    /// </summary>
    internal static class ScriptDomainExceptions
    {
        /// <summary>
        /// Whether a link can become a deputy with the values of the collectors: on the .NET Framework; on .NET the links cross as the instances
        /// themselves (a deputy only for the types of the copy of Skrypton in the domain, without collectors)
        /// </summary>
        internal static bool HasDeputies
        {
            get
            {
#if NETFRAMEWORK
                return true;
#else
                return false;
#endif
            }
        }

        /// <summary>
        /// Whether an exception of the type crosses as a copy (it is serializable) - on .NET nothing is serialized
        /// </summary>
        internal static bool IsSerializable(Type type)
        {
#if NETFRAMEWORK
            return type.IsSerializable;
#else
            _ = type;
            return false;
#endif
        }

        /// <summary>
        /// The chain of the exception as it crosses to the host - runtimeHost has the collectors (null for a failure without an engine)
        /// </summary>
        internal static object Write(IRuntimeHost? runtimeHost, Exception exception)
        {
#if NETFRAMEWORK
            IHostExceptionDataHostService? collectors = runtimeHost?.TryGetRuntimeHostService<IHostExceptionDataHostService>();
            byte[]? mixed;
            try
            {
                mixed = Serialize(exception, new ChainSurrogateSelector(allDeputies: false, collectors));
            }
            catch (SerializationException)
            {
                mixed = null; // a link that is marked serializable but is not: the deputies only
            }
            return new object?[] { mixed, Serialize(exception, new ChainSurrogateSelector(allDeputies: true, collectors)) };
#else
            _ = runtimeHost;
            return Link(exception);
#endif
        }

        /// <summary>
        /// The exception of a chain that Write wrote in the domain
        /// </summary>
        internal static Exception Read(object failure)
        {
#if NETFRAMEWORK
            object?[] chains = (object?[])failure;
            if (chains[0] is byte[] mixed)
            {
                try
                {
                    return Deserialize(mixed);
                }
                catch (Exception e) when ((e is SerializationException) || (e is FileNotFoundException) || (e is FileLoadException) || (e is TypeLoadException))
                {
                    // a type of the chain that the host can not load: the deputies only
                }
            }
            return Deserialize((byte[])chains[1]!);
#else
            return ReadLink(failure);
#endif
        }

        /// <summary>
        /// The values of a deputy: those of the well-known types (no reflection), then those of the collectors of the runtime host
        /// </summary>
        private static List<KeyValuePair<string, string?>> ValuesOf(Exception exception, IHostExceptionDataHostService? collectors)
        {
            List<KeyValuePair<string, string?>> values = new List<KeyValuePair<string, string?>>();
            void Add(string name, object? value) => values.Add(new KeyValuePair<string, string?>(name, (value == null) ? null : Convert.ToString(value, CultureInfo.InvariantCulture)));
            if (exception is ArgumentException argument)
                Add(nameof(ArgumentException.ParamName), argument.ParamName);
            if (exception is ObjectDisposedException disposed)
                Add(nameof(ObjectDisposedException.ObjectName), disposed.ObjectName);
            if (exception is ExternalException external) // COMException, DbException, Win32Exception, SEHException
                Add(nameof(ExternalException.ErrorCode), external.ErrorCode);
            if (exception is Win32Exception win32)
                Add(nameof(Win32Exception.NativeErrorCode), win32.NativeErrorCode);
            if (exception is FileNotFoundException fileNotFound)
            {
                Add(nameof(FileNotFoundException.FileName), fileNotFound.FileName);
                Add(nameof(FileNotFoundException.FusionLog), fileNotFound.FusionLog);
            }
            if (exception is FileLoadException fileLoad)
            {
                Add(nameof(FileLoadException.FileName), fileLoad.FileName);
                Add(nameof(FileLoadException.FusionLog), fileLoad.FusionLog);
            }
            if (exception is TypeLoadException typeLoad)
                Add(nameof(TypeLoadException.TypeName), typeLoad.TypeName);
            if (exception is SpecificVBScriptException vbscript)
            {
                Add(nameof(SpecificVBScriptException.ErrorNumber), vbscript.ErrorNumber);
                Add(nameof(SpecificVBScriptException.BasicDescription), vbscript.BasicDescription);
                Add(nameof(SpecificVBScriptException.HostTarget), vbscript.HostTarget);
            }
            if (exception is CustomException custom)
            {
                Add(nameof(CustomException.ErrSource), custom.ErrSource);
                Add(nameof(CustomException.ErrDescription), custom.ErrDescription);
            }
            if (exception is ScriptAbortedException aborted)
                Add(nameof(ScriptAbortedException.TimedOut), aborted.TimedOut);
            if (exception is ScriptQuitException quit)
                Add(nameof(ScriptQuitException.ExitCode), quit.ExitCode);
            if (collectors != null)
            {
                foreach (KeyValuePair<string, string?> collected in collectors.Collect(exception))
                {
                    values.RemoveAll(value => value.Key == collected.Key);
                    values.Add(collected);
                }
            }
            return values;
        }

        /// <summary>
        /// The inner exceptions of an AggregateException, the loader exceptions of a ReflectionTypeLoadException
        /// </summary>
        private static Exception[] InnerExceptionsOf(Exception exception) => exception switch
        {
            AggregateException aggregate => aggregate.InnerExceptions.ToArray(),
            ReflectionTypeLoadException typeLoad => typeLoad.LoaderExceptions.Where(loader => loader != null).Select(loader => loader!).ToArray(),
            _ => Array.Empty<Exception>(),
        };

        /// <summary>
        /// The text of the original (its ToString) - a ToString that fails gives the failure
        /// </summary>
        private static string TextOf(Exception exception)
        {
            try
            {
                return exception.ToString();
            }
            catch (Exception e) when (!(e is OutOfMemoryException))
            {
                return exception.GetType().FullName + ": " + exception.Message + " (ToString failed: " + e.Message + ")";
            }
        }

        /// <summary>
        /// The Data of the original as strings - without the key of the host objects' exceptions
        /// </summary>
        private static IEnumerable<KeyValuePair<string, string?>> DataOf(Exception exception)
        {
            foreach (DictionaryEntry entry in exception.Data)
            {
                string key = Convert.ToString(entry.Key, CultureInfo.InvariantCulture) ?? "";
                if (key != HostExceptionKey)
                    yield return new KeyValuePair<string, string?>(key, (entry.Value == null) ? null : Convert.ToString(entry.Value, CultureInfo.InvariantCulture));
            }
        }

        /// <summary>
        /// The key in Data of an exception that a host object threw during a run (EnterRun): its id in the run
        /// </summary>
        private const string HostExceptionKey = "Skrypton.HostException";

#if NETFRAMEWORK
        private static byte[] Serialize(Exception exception, ISurrogateSelector selector)
        {
            using MemoryStream stream = new MemoryStream();
            new BinaryFormatter { SurrogateSelector = selector }.Serialize(stream, exception);
            return stream.ToArray();
        }

        private static Exception Deserialize(byte[] chain)
        {
            using MemoryStream stream = new MemoryStream(chain);
            return (Exception)new BinaryFormatter().Deserialize(stream);
        }

        /// <summary>
        /// The deputy of a link of the chain: the next link and the inner exceptions are the originals - the serialization writes each of them again
        /// (a copy, a deputy or a reference)
        /// </summary>
        private static DeputyException DeputyOf(Exception exception, IHostExceptionDataHostService? collectors)
        {
            DeputyException deputy = new DeputyException(exception.GetType().FullName ?? "", exception.Message, exception.InnerException, exception.HResult, exception.Source, exception.HelpLink, exception.StackTrace, TextOf(exception), ValuesOf(exception, collectors), InnerExceptionsOf(exception));
            foreach (KeyValuePair<string, string?> entry in DataOf(exception))
                deputy.Data[entry.Key] = entry.Value;
            return deputy;
        }

        /// <summary>
        /// Every exception of the chain goes through the surrogate (DeputyException itself as it is)
        /// </summary>
        private sealed class ChainSurrogateSelector : ISurrogateSelector
        {
            private readonly ChainSurrogate _surrogate;

            public ChainSurrogateSelector(bool allDeputies, IHostExceptionDataHostService? collectors)
            {
                _surrogate = new ChainSurrogate(allDeputies, collectors);
            }

            public void ChainSelector(ISurrogateSelector selector) => throw new NotSupportedException();

            public ISurrogateSelector? GetNextSelector() => null;

            public ISerializationSurrogate? GetSurrogate(Type type, StreamingContext context, out ISurrogateSelector selector)
            {
                selector = this;
                return (typeof(Exception).IsAssignableFrom(type) && (type != typeof(DeputyException))) ? _surrogate : null;
            }
        }

        /// <summary>
        /// A link of the chain: a host object's exception as a reference (HostExceptionReference), with its deputy as the fallback; one that is not
        /// serializable (or every one, allDeputies) as its deputy; the others as they serialize themselves
        /// </summary>
        private sealed class ChainSurrogate : ISerializationSurrogate
        {
            private readonly bool _allDeputies;
            private readonly IHostExceptionDataHostService? _collectors;

            public ChainSurrogate(bool allDeputies, IHostExceptionDataHostService? collectors)
            {
                _allDeputies = allDeputies;
                _collectors = collectors;
            }

            public void GetObjectData(object obj, SerializationInfo info, StreamingContext context)
            {
                Exception exception = (Exception)obj;
                string? id = (exception.Data[HostExceptionKey] as string) ?? (IsTheRemotingFailureOfAHostException(exception) ? HostRun.LastNotSerializableId : null);
                if (id != null)
                {
                    info.SetType(typeof(HostExceptionReference));
                    info.AddValue(HostExceptionReference.IdName, id);
                    info.AddValue(HostExceptionReference.FallbackName, DeputyOf(exception, _collectors), typeof(DeputyException));
                }
                else if (_allDeputies || !obj.GetType().IsSerializable)
                {
                    info.SetType(typeof(DeputyException));
                    DeputyOf(exception, _collectors).GetObjectData(info, context);
                }
                else
                {
                    exception.GetObjectData(info, context); // as without the surrogate
                }
            }

            public object SetObjectData(object obj, SerializationInfo info, StreamingContext context, ISurrogateSelector selector) => throw new NotSupportedException();

            /// <summary>
            /// The SerializationException that the script got for a host object's exception that the remoting could not send into the domain (it is not
            /// serializable): Skrypton marked it as thrown by a host object, and it is not a host exception with an id
            /// </summary>
            private static bool IsTheRemotingFailureOfAHostException(Exception exception) =>
                (exception is SerializationException) && exception.Data.Contains(ThrownByHostObjectKey);
        }

        /// <summary>
        /// The key in Data of an exception that the call of a member of a host object threw (Skrypton's VBScriptErrorInfo.MarkAsThrownByHostObject)
        /// </summary>
        private const string ThrownByHostObjectKey = "Skrypton.ThrownByHostObject";

        /// <summary>
        /// A host object's exception in the chain: the host reads it as the original instance that it kept during the run, or as the deputy
        /// </summary>
        [Serializable]
        private sealed class HostExceptionReference : ISerializable, IObjectReference
        {
            internal const string IdName = "Id";
            internal const string FallbackName = "Fallback";

            private readonly string _id;
            private readonly Exception? _fallback;

            private HostExceptionReference(SerializationInfo info, StreamingContext context)
            {
                _id = info.GetString(IdName) ?? "";
                _fallback = (Exception?)info.GetValue(FallbackName, typeof(DeputyException));
            }

            public object GetRealObject(StreamingContext context) => HostRun.Find(_id) ?? _fallback ?? new DeputyException("A host object's exception that the host does not have any more");

            public void GetObjectData(SerializationInfo info, StreamingContext context) => throw new NotSupportedException(); // written by ChainSurrogate
        }

        /// <summary>
        /// A run of an engine on this thread (IHostScriptDomainHostService.EnterRun): the exceptions thrown in the host's domain on this thread meanwhile
        /// get an id in Data - a copy that crosses into the script domain carries it - and are kept by it. An exception that is not serializable can
        /// not cross: the script gets a SerializationException of the remoting instead, which the domain writes as a reference to the last such
        /// exception of the run (LastNotSerializableId). Runs nest (a host object that starts another run); each run keeps its own exceptions and drops
        /// them when it ends.
        /// </summary>
        internal sealed class HostRun : IDisposable
        {
            /// <summary>
            /// The id of the last exception of the innermost run that is not serializable
            /// </summary>
            internal const string LastNotSerializableId = "";

            [ThreadStatic]
            private static List<HostRun>? _runs;

            private static readonly object SubscribeLock = new object();
            private static bool _subscribed;

            private readonly Dictionary<string, Exception> _exceptions = new Dictionary<string, Exception>(StringComparer.Ordinal);

            private HostRun()
            {
            }

            internal static IDisposable Enter()
            {
                lock (SubscribeLock)
                {
                    if (!_subscribed)
                    {
                        AppDomain.CurrentDomain.FirstChanceException += OnFirstChanceException;
                        _subscribed = true;
                    }
                }
                HostRun run = new HostRun();
                (_runs ??= new List<HostRun>()).Add(run);
                return run;
            }

            /// <summary>
            /// The original of an id, in the runs of this thread (the innermost first)
            /// </summary>
            internal static Exception? Find(string id)
            {
                List<HostRun>? runs = _runs;
                for (int index = (runs?.Count ?? 0) - 1; index >= 0; index--)
                {
                    if (runs![index]._exceptions.TryGetValue(id, out Exception? original))
                        return original;
                }
                return null;
            }

            private static void OnFirstChanceException(object? sender, FirstChanceExceptionEventArgs e)
            {
                List<HostRun>? runs = _runs;
                if ((runs == null) || (runs.Count == 0))
                    return;
                try
                {
                    runs[runs.Count - 1].Record(e.Exception);
                }
                catch (Exception failure) when (!(failure is OutOfMemoryException))
                {
                    // the exception goes on as it is - it is only not found as an original
                }
            }

            private void Record(Exception exception)
            {
                if (!exception.GetType().IsSerializable)
                {
                    _exceptions[LastNotSerializableId] = exception; // it can not carry an id into the domain
                    return;
                }
                if (!(exception.Data[HostExceptionKey] is string id))
                {
                    id = Guid.NewGuid().ToString("N");
                    exception.Data[HostExceptionKey] = id;
                }
                _exceptions[id] = exception;
            }

            public void Dispose()
            {
                _ = _runs?.Remove(this);
                _exceptions.Clear();
            }
        }
#else
        /// <summary>
        /// A link: the instance itself if neither its type nor one of its inner links belongs to a collectible context (the copy of Skrypton in the
        /// domain), else the values of its deputy
        /// </summary>
        private static object Link(Exception exception)
        {
            if (!BelongsToTheDomain(exception))
                return exception;
            return new object?[]
            {
                exception.GetType().FullName,
                exception.Message,
                exception.HResult,
                exception.Source,
                exception.HelpLink,
                exception.StackTrace,
                TextOf(exception),
                ValuesOf(exception, null).Select(pair => new[] { pair.Key, pair.Value }).ToArray(),
                DataOf(exception).Select(pair => new[] { pair.Key, pair.Value }).ToArray(),
                (exception.InnerException == null) ? null : Link(exception.InnerException),
                InnerExceptionsOf(exception).Select(Link).ToArray(),
            };
        }

        private static bool BelongsToTheDomain(Exception exception) =>
            (AssemblyLoadContext.GetLoadContext(exception.GetType().Assembly)?.IsCollectible == true)
            || ((exception.InnerException != null) && BelongsToTheDomain(exception.InnerException))
            || InnerExceptionsOf(exception).Any(BelongsToTheDomain);

        private static Exception ReadLink(object link)
        {
            if (link is Exception instance)
                return instance;
            object?[] values = (object?[])link;
            DeputyException deputy = new DeputyException(
                (string?)values[0] ?? "",
                (string?)values[1] ?? "",
                (values[9] == null) ? null : ReadLink(values[9]!),
                (int)values[2]!,
                (string?)values[3],
                (string?)values[4],
                (string?)values[5],
                (string?)values[6],
                ((string?[][])values[7]!).Select(pair => new KeyValuePair<string, string?>(pair[0]!, pair[1])),
                ((object[])values[10]!).Select(ReadLink));
            foreach (string?[] entry in (string?[][])values[8]!)
                deputy.Data[entry[0]!] = entry[1];
            return deputy;
        }
#endif
    }
}
