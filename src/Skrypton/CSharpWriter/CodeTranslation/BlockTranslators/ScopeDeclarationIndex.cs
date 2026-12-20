using Skrypton.CSharpWriter.CodeTranslation.Extensions;
using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.CompilerServices;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    /// <summary>
    /// The variables (Dim, Private, Public, ReDim) and the constants of a scope, and its procedures and classes, by their name - a Dim or a Const looked
    /// at all the blocks of its scope before it for a declaration of its names ("Name redefined"), quadratic in the size of a scope (issue #464). The
    /// blocks of a parsed scope do not change, so the index is built once for a scope and a name rewriter.
    /// </summary>
    internal sealed class ScopeDeclarationIndex
    {
        private static readonly ConditionalWeakTable<IHaveNestedContent, Holder> Indexes = new ConditionalWeakTable<IHaveNestedContent, Holder>();

        private readonly VBScriptNameRewriter _nameRewriter;
        private readonly object _sync = new object();
        private readonly Dictionary<ICodeBlock, int> _positions = new Dictionary<ICodeBlock, int>();
        private readonly Declarations _variables = new Declarations();
        private readonly Declarations _constants = new Declarations();
        private readonly Dictionary<string, NameToken> _procedureAndClassNames = new Dictionary<string, NameToken>(StringComparer.OrdinalIgnoreCase); // not the name rewriter (issue #288)

        private ScopeDeclarationIndex(IHaveNestedContent scope, VBScriptNameRewriter nameRewriter)
        {
            _nameRewriter = nameRewriter;
            IReadOnlyList<ICodeBlock> blocks = scope.GetAllNestedBlocksInScope();
            for (int position = 0; position < blocks.Count; position++)
            {
                ICodeBlock block = blocks[position];
                if (!_positions.ContainsKey(block))
                    _positions.Add(block, position);
                if (block is BaseDimStatement dim)
                {
                    foreach (DimVariable variable in dim.Variables)
                        _variables.Add(position, variable.Name);
                }
                else if (block is ConstStatement constStatement)
                {
                    foreach (ConstStatement.ConstValueInitialisation value in constStatement.Values)
                        _constants.Add(position, value.Name);
                }
                NameToken? procedureOrClassName = (block as AbstractFunctionBlock)?.Name ?? (block as ClassBlock)?.Name;
                if ((procedureOrClassName != null) && !_procedureAndClassNames.ContainsKey(procedureOrClassName.Content))
                    _procedureAndClassNames.Add(procedureOrClassName.Content, procedureOrClassName);
            }
        }

        internal static ScopeDeclarationIndex Of(IHaveNestedContent scope, VBScriptNameRewriter nameRewriter)
        {
            if (scope == null)
                throw new ArgumentNullException(nameof(scope));
            if (nameRewriter == null)
                throw new ArgumentNullException(nameof(nameRewriter));

            Holder holder = Indexes.GetValue(scope, _ => new Holder());
            lock (holder)
            {
                ScopeDeclarationIndex? index = holder.Index;
                if ((index == null) || (index._nameRewriter != nameRewriter))
                    holder.Index = index = new ScopeDeclarationIndex(scope, nameRewriter);
                return index;
            }
        }

        /// <summary>
        /// The first variable, else the first constant, declared in the scope before the block with one of the names (as all the variables and then all
        /// the constants before the block were compared with the names in their order) - null if there is none. The names are given to the name rewriter
        /// in the order of before and only as far as needed: it keeps the casing of the first name of a kind that it is asked for.
        /// </summary>
        internal NameToken? FirstDeclarationBefore(ICodeBlock block, IEnumerable<NameToken> names)
        {
            int position = _positions.TryGetValue(block, out int found) ? found : int.MaxValue;
            lock (_sync)
            {
                Declarations? firstOf = (_variables.CountBefore(position) > 0) ? _variables : (_constants.CountBefore(position) > 0) ? _constants : null;
                if (firstOf == null)
                    return null; // nothing to compare with
                // the first declaration is compared with each name in turn, as before
                NameToken first = firstOf.Name(0);
                List<string> keys = new List<string>();
                foreach (NameToken name in names)
                {
                    string key = _nameRewriter.GetMemberAccessTokenName(name);
                    keys.Add(key);
                    if (key == firstOf.Key(0, _nameRewriter))
                        return first;
                }
                return _variables.FirstBefore(position, keys, _nameRewriter) ?? _constants.FirstBefore(position, keys, _nameRewriter);
            }
        }

        /// <summary>
        /// The first Sub, Function, Property or Class of the scope with the name (case-insensitive) - null if there is none
        /// </summary>
        internal NameToken? ProcedureOrClassNamed(string name) => _procedureAndClassNames.TryGetValue(name, out NameToken? found) ? found : null;

        private sealed class Declarations
        {
            private readonly List<(int Position, NameToken Name)> _inOrder = new List<(int Position, NameToken Name)>();
            private readonly Dictionary<string, int> _first = new Dictionary<string, int>(StringComparer.Ordinal);
            private readonly List<string> _keys = new List<string>();

            internal void Add(int position, NameToken name) => _inOrder.Add((position, name));

            internal NameToken Name(int index) => _inOrder[index].Name;

            /// <summary>
            /// The number of declarations before the position (they are in the order of their positions)
            /// </summary>
            internal int CountBefore(int position)
            {
                int low = 0;
                int high = _inOrder.Count;
                while (low < high)
                {
                    int middle = low + ((high - low) / 2);
                    if (_inOrder[middle].Position < position)
                        low = middle + 1;
                    else
                        high = middle;
                }
                return low;
            }

            /// <summary>
            /// The name of the declaration for the rewriter - the declarations are given to the rewriter in their order, up to this one
            /// </summary>
            internal string Key(int index, VBScriptNameRewriter nameRewriter)
            {
                while (_keys.Count <= index)
                {
                    string key = nameRewriter.GetMemberAccessTokenName(_inOrder[_keys.Count].Name);
                    if (!_first.ContainsKey(key))
                        _first.Add(key, _keys.Count);
                    _keys.Add(key);
                }
                return _keys[index];
            }

            internal NameToken? FirstBefore(int position, IReadOnlyCollection<string> keys, VBScriptNameRewriter nameRewriter)
            {
                int count = CountBefore(position);
                // the declarations given to the rewriter already: the first one with one of the names
                int first = int.MaxValue;
                foreach (string key in keys)
                {
                    if (_first.TryGetValue(key, out int index) && (index < count) && (index < first))
                        first = index;
                }
                if (first != int.MaxValue)
                    return _inOrder[first].Name;
                // the others in their order, until one has one of the names
                for (int index = _keys.Count; index < count; index++)
                {
                    if (keys.Contains(Key(index, nameRewriter)))
                        return _inOrder[index].Name;
                }
                return null;
            }
        }

        private sealed class Holder
        {
            internal ScopeDeclarationIndex? Index { get; set; }
        }
    }
}
