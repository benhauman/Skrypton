using System;
using System.Linq;
using System.Reflection;
using System.Threading;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// A built-in object that raises events to the procedures of a script (an event sink of WScript.CreateObject(ProgID, Prefix)): it calls
    /// raise(EventName, Arguments) for each event; the arguments are those of the event of the COM object
    /// </summary>
    internal interface IScriptEventSource
    {
        void ConnectEvents(Action<string, object?[]> raise);

        /// <summary>
        /// Can WScript.ConnectObject find the events of the object (the COM object has IProvideClassInfo)? Windows' ADODB objects cannot be
        /// connected so (0x80020009), only by WScript.CreateObject(ProgID, Prefix).
        /// </summary>
        bool ProvidesClassInfo { get; }
    }

    /// <summary>
    /// The events of built-in objects to the procedures of the running script, as WScript.CreateObject(ProgID, Prefix) of Windows Script Host: an
    /// event "MoveComplete" calls the script's Sub Prefix_MoveComplete (Prefix + the name of the event) if the script has one; ByRef arguments
    /// are written back. The script is the one that runs on this flow (its global object registers itself).
    /// </summary>
    public static class ScriptEvents
    {
        // weak: the flow must not keep the script (its collectible assembly) alive after the run
        private static readonly AsyncLocal<WeakReference<GlobalReferencesBase>?> CurrentScript = new AsyncLocal<WeakReference<GlobalReferencesBase>?>();

        private static GlobalReferencesBase? Current => ((CurrentScript.Value != null) && CurrentScript.Value.TryGetTarget(out GlobalReferencesBase? script)) ? script : null;

        /// <summary>
        /// The global object of a script that starts to run (the one of the first script of the flow while it runs: the global objects of the
        /// code of Execute are not the script)
        /// </summary>
        internal static void ScriptStarts(GlobalReferencesBase script)
        {
            if ((Current == null) || Current.IsDisposed)
                CurrentScript.Value = new WeakReference<GlobalReferencesBase>(script);
        }

        internal static void ScriptEnds(GlobalReferencesBase script)
        {
            if (ReferenceEquals(Current, script))
                CurrentScript.Value = null;
        }

        /// <summary>
        /// Connects the events of the object to the procedures Prefix + event name of the running script; False if the object raises no
        /// events (WScript.CreateObject then raises 0x80020009 "Could not connect object.", as Windows Script Host)
        /// </summary>
        public static bool Connect(object source, string prefix)
        {
            object? target = (source is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : source;
            if (!(target is IScriptEventSource events))
                return false;
            GlobalReferencesBase script = Current ?? throw new InvalidOperationException("ScriptEvents.Connect: no script runs on this thread");
            string eventPrefix = prefix ?? "";
            events.ConnectEvents((name, arguments) => Call(script, eventPrefix + name, arguments));
            return true;
        }

        /// <summary>
        /// WScript.ConnectObject(Object, Prefix) - as Connect for an object whose events WSH can find (IScriptEventSource.ProvidesClassInfo); as
        /// Windows Script Host: Nothing is error 5, a value that is not an object 13, another object 0x80020009 "Could not connect object."
        /// </summary>
        public static void ConnectObject(object? obj, string prefix)
        {
            object target = ObjectArgument(obj, "WScript.ConnectObject", nothing: () => new InvalidProcedureCallOrArgumentException("'WScript.ConnectObject'"));
            if (!(target is IScriptEventSource events) || !events.ProvidesClassInfo || !Connect(target, prefix))
                throw CouldNotConnect();
        }

        /// <summary>
        /// WScript.DisconnectObject(Object) - its events no longer call the procedures of the script (nothing for an object that is not
        /// connected); as Windows Script Host: Nothing is 0x80004003 (E_POINTER), a value that is not an object 13
        /// </summary>
        public static void DisconnectObject(object? obj)
        {
            object target = ObjectArgument(obj, "WScript.DisconnectObject", nothing: () => CustomException.AsGiven(unchecked((int)0x80004003), "", ""));
            if (target is IScriptEventSource events)
                events.ConnectEvents((name, arguments) => { });
        }

        private static object ObjectArgument(object? obj, string member, Func<Exception> nothing)
        {
            // Nothing reaches a .NET method as null (or a ScriptDispatchWrapper of null)
            if (obj is ScriptDispatchWrapper wrapper)
                return wrapper.WrappedObject ?? throw nothing();
            if (obj == null)
                throw nothing();
            if (obj.GetType().IsPrimitive || (obj is string) || (obj is decimal) || (obj is DateTime) || (obj is DBNull) || (obj is Array))
                throw new TypeMismatchException("'" + member + "'");
            return obj;
        }

        /// <summary>
        /// Calls the Sub of the script with the name (if it has one - events without a procedure are not raised); the ByRef arguments are
        /// written back into the arguments
        /// </summary>
        private static void Call(GlobalReferencesBase script, string name, object?[] arguments)
        {
            MethodInfo? procedure = script.GetType()
                .GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
                .FirstOrDefault(m => !m.IsSpecialName && string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase));
            if (procedure == null)
                return;
            int count = procedure.GetParameters().Length;
            object?[] values = Enumerable.Range(0, count).Select(i => (i < arguments.Length) ? arguments[i] : null).ToArray();
            try
            {
                procedure.Invoke(script, values);
            }
            catch (TargetInvocationException e) when (e.InnerException != null)
            {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(e.InnerException).Throw();
            }
            for (int i = 0; (i < count) && (i < arguments.Length); i++)
                arguments[i] = values[i];
        }

        /// <summary>
        /// The error of WScript.CreateObject(ProgID, Prefix) for an object without events (as Windows Script Host)
        /// </summary>
        public static Exception CouldNotConnect() => CustomException.AsGiven(unchecked((int)0x80020009), "WScript.CreateObject", "Could not connect object.");
    }
}
