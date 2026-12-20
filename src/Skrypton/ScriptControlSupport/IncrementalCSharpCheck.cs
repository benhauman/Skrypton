#nullable enable
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;
using Microsoft.CodeAnalysis.Text;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The check of the C# programs of a verification session, without an assembly (issue #464 O4): each procedure of the script (a method of the
    /// class of the global references) and each class of the script is a syntax tree of its own, the rest of the program is one more. While the
    /// declarations of the program stay the same, a tree that is not changed keeps its diagnostics and only the changed trees are bound again. The
    /// errors are raised as by RoslynScriptControl.CompileCSharpProgram, at the line of the whole C# program. (The diagnostics of a body depend
    /// only on the declarations; the warnings of an unused private field would depend on the bodies of the other trees, but the only private
    /// fields of a translated program are the references to the run time, the global references and the environment, which its constructors read)
    /// </summary>
    internal sealed class IncrementalCSharpCheck
    {
        private const string ProgramName = "Verification";

        private readonly object _sync = new object();
        private readonly Dictionary<string, Piece> _pieces = new Dictionary<string, Piece>(StringComparer.Ordinal); // by the text of a tree
        private CSharpCompilation? _compilation;
        private string? _declarations;
        private Diagnostic[] _programDiagnostics = Array.Empty<Diagnostic>(); // the diagnostics without a tree

        internal void Check(ScriptControlConfiguration config, string csCode)
        {
            lock (_sync)
            {
                SyntaxTree whole = CSharpSyntaxTree.ParseText(csCode);
                List<(string Text, Func<int, int> CsLineOf)>? parts = Split(whole);
                if ((parts == null) || (parts.Select(p => p.Text).Distinct(StringComparer.Ordinal).Count() != parts.Count))
                {
                    CheckWhole(config, whole);
                    return;
                }

                var pieces = parts.Select(p => (Piece: PieceOf(p.Text), p.CsLineOf)).ToArray();
                if (pieces.Any(p => p.Piece.Tree.GetDiagnostics().Any()))
                {
                    CheckWhole(config, whole); // a cut that is not at the boundary of a member: the program as it is
                    return;
                }

                SyntaxTree[] trees = pieces.Select(p => p.Piece.Tree).ToArray();
                var current = new HashSet<SyntaxTree>(trees);
                foreach (string gone in _pieces.Where(p => !current.Contains(p.Value.Tree)).Select(p => p.Key).ToArray())
                    _pieces.Remove(gone);
                if (_compilation == null)
                {
                    _compilation = RoslynScriptControl.CreateCompilation(config, ProgramName, trees, config.NoWarn);
                }
                else
                {
                    var before = new HashSet<SyntaxTree>(_compilation.SyntaxTrees);
                    _compilation = _compilation.RemoveSyntaxTrees(before.Where(t => !current.Contains(t))).AddSyntaxTrees(trees.Where(t => !before.Contains(t)));
                }

                string declarations = string.Join("\n", pieces.Select(p => p.Piece.Declarations).OrderBy(d => d, StringComparer.Ordinal));
                if (!string.Equals(declarations, _declarations, StringComparison.Ordinal))
                {
                    // other declarations: every tree is bound again, in one pass
                    Diagnostic[] all = _compilation.GetDiagnostics().ToArray();
                    foreach (var piece in pieces)
                        piece.Piece.Diagnostics = all.Where(d => d.Location.SourceTree == piece.Piece.Tree).ToArray();
                    _programDiagnostics = all.Where(d => d.Location.SourceTree == null).ToArray();
                    _declarations = declarations;
                }
                else
                {
                    foreach (var piece in pieces.Where(p => p.Piece.Diagnostics == null))
                    {
                        piece.Piece.Diagnostics = _compilation.GetSemanticModel(piece.Piece.Tree).GetDiagnostics().ToArray();
                    }
                }
                var csLineOfTree = pieces.ToDictionary(p => p.Piece.Tree, p => p.CsLineOf);
                Diagnostic[] diagnostics = _programDiagnostics.Concat(pieces.SelectMany(p => p.Piece.Diagnostics!)).ToArray();
                int CsLineOf(Diagnostic d) => (d.Location.SourceTree != null) && csLineOfTree.TryGetValue(d.Location.SourceTree, out Func<int, int>? of) ? of(d.Location.GetLineSpan().StartLinePosition.Line) : 0;
                Diagnostic[] ordered = diagnostics.OrderBy(CsLineOf).ThenBy(d => d.Location.GetLineSpan().StartLinePosition.Character).ToArray();
                if (ordered.Any(d => d.Severity == DiagnosticSeverity.Error))
                    throw RoslynScriptControl.CompilationFailed(ordered, CsLineOf);
            }
        }

        /// <summary>
        /// Forget the trees, the compilation and the diagnostics (the memory of a session that ends - issue #464 F47)
        /// </summary>
        internal void Clear()
        {
            lock (_sync)
                Forget();
        }

        private void Forget()
        {
            _pieces.Clear();
            _compilation = null;
            _declarations = null;
            _programDiagnostics = Array.Empty<Diagnostic>();
        }

        private void CheckWhole(ScriptControlConfiguration config, SyntaxTree whole)
        {
            Forget();
            Diagnostic[] diagnostics = RoslynScriptControl.CreateCompilation(config, ProgramName, new[] { whole }, config.NoWarn).GetDiagnostics().ToArray();
            if (diagnostics.Any(d => d.Severity == DiagnosticSeverity.Error))
                throw RoslynScriptControl.CompilationFailed(diagnostics);
        }

        private Piece PieceOf(string text)
        {
            if (!_pieces.TryGetValue(text, out Piece? piece))
            {
                piece = new Piece(CSharpSyntaxTree.ParseText(text));
                _pieces.Add(text, piece);
            }
            return piece;
        }

        /// <summary>
        /// The trees of a translated program, each with the 1-based line of the whole program of its 0-based lines - null when the program is not
        /// a translated program without syntax errors
        /// </summary>
        private static List<(string Text, Func<int, int> CsLineOf)>? Split(SyntaxTree whole)
        {
            if (!(whole.GetRoot() is CompilationUnitSyntax unit) || whole.GetDiagnostics().Any() || (unit.Members.Count != 1) || !(unit.Members[0] is NamespaceDeclarationSyntax ns))
                return null;
            ClassDeclarationSyntax? globals = ns.Members.OfType<ClassDeclarationSyntax>().SingleOrDefault(c => BaseNameOf(c).StartsWith("GlobalReferencesBaseT", StringComparison.Ordinal));
            if (globals == null)
                return null;
            SourceText text = whole.GetText();
            string header = string.Join(" ", unit.Usings.Select(u => u.ToString())) + " namespace " + ns.Name + " {";
            var parts = new List<(string Text, Func<int, int> CsLineOf)>();
            var cuts = new List<(int First, int Last)>();

            void Cut(MemberDeclarationSyntax member, string open, string close)
            {
                FileLinePositionSpan span = member.GetLocation().GetLineSpan();
                int first = span.StartLinePosition.Line;
                int last = span.EndLinePosition.Line;
                string body = text.ToString(TextSpan.FromBounds(text.Lines[first].Start, text.Lines[last].End));
                parts.Add((header + open + "\r\n" + body + "\r\n" + close, line => first + Math.Max(1, Math.Min(line, last - first + 1))));
                cuts.Add((first, last));
            }

            foreach (MethodDeclarationSyntax procedure in globals.Members.OfType<MethodDeclarationSyntax>())
                Cut(procedure, " public sealed partial class " + globals.Identifier.Text + " {", "} }");
            foreach (ClassDeclarationSyntax scriptClass in ns.Members.OfType<ClassDeclarationSyntax>().Where(c => BaseNameOf(c).Length == 0))
                Cut(scriptClass, "", "}");

            // the rest: the cut lines removed, the class of the global references partial
            var changes = cuts.Select(c => new TextChange(TextSpan.FromBounds(text.Lines[c.First].Start, text.Lines[c.Last].EndIncludingLineBreak), ""))
                .Concat(new[] { new TextChange(new TextSpan(globals.Keyword.SpanStart, 0), "partial ") })
                .OrderBy(c => c.Span.Start)
                .ToArray();
            (int First, int Last)[] sortedCuts = cuts.OrderBy(c => c.First).ToArray();
            parts.Insert(0, (text.WithChanges(changes).ToString(), line =>
            {
                int original = line;
                foreach ((int First, int Last) cut in sortedCuts)
                {
                    if (cut.First <= original)
                        original += cut.Last - cut.First + 1;
                }
                return original + 1;
            }));
            return parts;
        }

        private static string BaseNameOf(ClassDeclarationSyntax c) => (c.BaseList == null) ? "" : c.BaseList.Types.First().ToString();

        /// <summary>
        /// The declarations of a tree: its types and their members without the bodies (what the other trees can see of it)
        /// </summary>
        private static string DeclarationsOf(SyntaxNode root)
        {
            var declarations = new StringBuilder();
            foreach (SyntaxToken token in root.DescendantTokens(node => !(node is BlockSyntax) && !(node is ArrowExpressionClauseSyntax) && !(node is ConstructorInitializerSyntax)))
                declarations.Append(token.Text).Append(' ');
            return declarations.ToString();
        }

        /// <summary>
        /// A tree of the program, its declarations and its diagnostics of the last check that bound it
        /// </summary>
        private sealed class Piece
        {
            public Piece(SyntaxTree tree)
            {
                Tree = tree;
                Declarations = DeclarationsOf(tree.GetRoot());
            }

            public SyntaxTree Tree { get; }

            public string Declarations { get; }

            public Diagnostic[]? Diagnostics { get; set; }
        }
    }
}
