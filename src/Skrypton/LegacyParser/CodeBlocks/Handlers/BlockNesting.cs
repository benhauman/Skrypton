using System;
using Skrypton.LegacyParser.Tokens;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    /// <summary>
    /// The blocks that the parser is in on this thread (issue #422): a Sub / Function / Property in a procedure and a Class in a procedure or in a
    /// class are "Syntax error" at their first token, as VBScript - they were a message of the translation ("Not enabled support for SubBlock")
    /// </summary>
    internal static class BlockNesting
    {
        [ThreadStatic]
        private static int _procedures;

        [ThreadStatic]
        private static int _classes;

        /// <summary>
        /// A procedure starts at the token: an error if it is in a procedure; the result ends it (dispose)
        /// </summary>
        internal static IDisposable EnterProcedure(IToken start)
        {
            if (_procedures > 0)
                throw StatementHandler.ErrorAt(StatementHandler.SyntaxError, start, null);
            _procedures++;
            return new Scope(() => _procedures--);
        }

        /// <summary>
        /// A class starts at the token: an error if it is in a procedure or in a class; the result ends it (dispose)
        /// </summary>
        internal static IDisposable EnterClass(IToken start)
        {
            if ((_procedures > 0) || (_classes > 0))
                throw StatementHandler.ErrorAt(StatementHandler.SyntaxError, start, null);
            _classes++;
            return new Scope(() => _classes--);
        }

        private sealed class Scope : IDisposable
        {
            private Action? _end;

            internal Scope(Action end)
            {
                _end = end;
            }

            public void Dispose()
            {
                _end?.Invoke();
                _end = null;
            }
        }
    }
}
