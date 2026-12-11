using System;
using System.Collections.Generic;
using System.Linq;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;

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

        [ThreadStatic]
        private static HashSet<IToken>? _valuesWithAnOperatorBefore;

        /// <summary>
        /// Collect the recoverable errors of the translations on this thread until the result is disposed
        /// </summary>
        internal static IDisposable Collect(out List<Exception> collected)
        {
            collected = new List<Exception>();
            return new Scope(collected, new HashSet<IToken>());
        }

        /// <summary>
        /// No collection until the result is disposed (a translation that tries whether code translates must see its errors raised)
        /// </summary>
        internal static IDisposable Suspend() => new Scope(null, null);

        /// <summary>
        /// The second of two values next to each other, after its error was recorded: the statement is translated with an operator before it ("x = 1
        /// 2" as "x = 1 &amp; 2"), so that it does not fail again later with a message of the translator (issue #422 F20) - only while errors are
        /// collected
        /// </summary>
        internal static void AssumeAnOperatorBefore(IToken value) => _valuesWithAnOperatorBefore?.Add(value);

        /// <summary>
        /// The tokens of a statement with the operators assumed before values (AssumeAnOperatorBefore) - the tokens if there are none
        /// </summary>
        internal static IReadOnlyCollection<IToken> WithTheAssumedOperators(IReadOnlyCollection<IToken> tokens)
        {
            HashSet<IToken>? values = _valuesWithAnOperatorBefore;
            if ((values == null) || (values.Count == 0) || !tokens.Any(values.Contains))
                return tokens;
            List<IToken> withOperators = new List<IToken>(tokens.Count + 1);
            foreach (IToken token in tokens)
            {
                if (values.Contains(token))
                    withOperators.Add(new OperatorToken("&".ToUpperX(), token.LineIndex));
                withOperators.Add(token);
            }
            return withOperators;
        }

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
            private readonly HashSet<IToken>? _previousValues;

            public Scope(List<Exception>? collected, HashSet<IToken>? valuesWithAnOperatorBefore)
            {
                _previous = _collected;
                _previousValues = _valuesWithAnOperatorBefore;
                _collected = collected;
                _valuesWithAnOperatorBefore = valuesWithAnOperatorBefore;
            }

            public void Dispose()
            {
                _collected = _previous;
                _valuesWithAnOperatorBefore = _previousValues;
            }
        }
    }
}
