using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.LegacyParser
{
    /// <summary>
    /// The errors of the script that the parser and the translator record and go on after (issue #422 T3c): an error that leaves a structure to go on
    /// with (Set without "=", two values next to each other, a redefined name) is recorded while CompileCode collects the errors, so that one
    /// translation finds them all - without translating the script again with the line of the error blanked (which made a Sub line blank and its End
    /// Sub an error of its own). Without a collection (any other translation) the error is raised as before.
    /// </summary>
    internal static class RecoverableCompilationErrors
    {
        private const string RecoverableDataKey = "Skrypton.RecoverableError";
        private const string FurtherErrorsDataKey = "Skrypton.FurtherCompilationErrors";

        [ThreadStatic]
        private static List<Exception>? _collected;

        /// <summary>
        /// Collect the recoverable errors of the translations on this thread until the result is disposed
        /// </summary>
        internal static IDisposable Collect(out List<Exception> collected)
        {
            collected = new List<Exception>();
            return new Scope(collected);
        }

        /// <summary>
        /// No collection until the result is disposed (a translation that tries whether code translates must see its errors raised)
        /// </summary>
        internal static IDisposable Suspend() => new Scope(null);

        /// <summary>
        /// Record the error if errors are collected (it is then marked as recoverable) - false: raise it
        /// </summary>
        internal static bool TryRecord(Exception error)
        {
            if (_collected == null)
                return false;
            error.Data[RecoverableDataKey] = true;
            _collected.Add(error);
            return true;
        }

        internal static bool IsRecoverable(Exception error) => error.Data[RecoverableDataKey] is true;

        /// <summary>
        /// The error to raise for a translation that recorded errors (and maybe failed with fatal): the first recorded one, with the others attached
        /// </summary>
        internal static Exception WithFurtherErrors(IReadOnlyList<Exception> recorded, Exception? fatal)
        {
            Exception first = recorded[0];
            first.Data[FurtherErrorsDataKey] = recorded.Skip(1).Concat((fatal == null) ? Array.Empty<Exception>() : new[] { fatal }).ToArray();
            return first;
        }

        /// <summary>
        /// The error and the further errors attached to it
        /// </summary>
        internal static IEnumerable<Exception> AllOf(Exception error) =>
            new[] { error }.Concat((error.Data[FurtherErrorsDataKey] as Exception[]) ?? Array.Empty<Exception>());

        private sealed class Scope : IDisposable
        {
            private readonly List<Exception>? _previous;

            public Scope(List<Exception>? collected)
            {
                _previous = _collected;
                _collected = collected;
            }

            public void Dispose() => _collected = _previous;
        }
    }
}
