using Skrypton.LegacyParser.CodeBlocks;
using Skrypton.LegacyParser.CodeBlocks.Basic;
using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    internal static class IHaveNestedContentExtensions
    {
        /// <summary>
        /// The IHaveNestedContent property AllExecutableBlocks will return executable blocks that are directly contained within a code block and, in the case
        /// of an if or a while block, any executable blocks in conditions. If a full recursive scan of executable blocks is required then this method may be
        /// used.
        /// </summary>
        public static IReadOnlyList<ICodeBlock> GetAllNestedBlocks(this IHaveNestedContent nestedContentBlock)
        {
            if (nestedContentBlock == null)
                throw new ArgumentNullException(nameof(nestedContentBlock));

            // the translation asks for the blocks of a scope for each of its statements: they are collected once (a parsed block does not change) - the
            // walk for each statement was quadratic in the size of the scope (issue #464)
            return AllNestedBlocks.GetValue(nestedContentBlock, block => Collect(block, inScope: false));
        }

        /// <summary>
        /// As GetAllNestedBlocks, but without the content of nested scopes (Sub / Function / Property / Class blocks are returned, the blocks within
        /// them are not) - the declarations of a scope are the ones in these blocks (issue #130: a Dim in a Sub is not a redefinition of a global
        /// Dim further down)
        /// </summary>
        public static IReadOnlyList<ICodeBlock> GetAllNestedBlocksInScope(this IHaveNestedContent nestedContentBlock)
        {
            if (nestedContentBlock == null)
                throw new ArgumentNullException(nameof(nestedContentBlock));

            return AllNestedBlocksInScope.GetValue(nestedContentBlock, block => Collect(block, inScope: true));
        }

        /// <summary>
        /// Whether the block is one of GetAllNestedBlocks of the nested content block (issue #464: a set, not a walk of the scope for each statement)
        /// </summary>
        public static bool IsNestedBlock(this IHaveNestedContent nestedContentBlock, ICodeBlock codeBlock)
        {
            if (nestedContentBlock == null)
                throw new ArgumentNullException(nameof(nestedContentBlock));

            return AllNestedBlockSet.GetValue(nestedContentBlock, block => new HashSet<ICodeBlock>(block.GetAllNestedBlocks())).Contains(codeBlock);
        }

        private static readonly ConditionalWeakTable<IHaveNestedContent, IReadOnlyList<ICodeBlock>> AllNestedBlocks = new ConditionalWeakTable<IHaveNestedContent, IReadOnlyList<ICodeBlock>>();
        private static readonly ConditionalWeakTable<IHaveNestedContent, IReadOnlyList<ICodeBlock>> AllNestedBlocksInScope = new ConditionalWeakTable<IHaveNestedContent, IReadOnlyList<ICodeBlock>>();
        private static readonly ConditionalWeakTable<IHaveNestedContent, HashSet<ICodeBlock>> AllNestedBlockSet = new ConditionalWeakTable<IHaveNestedContent, HashSet<ICodeBlock>>();

        private static System.Collections.ObjectModel.ReadOnlyCollection<ICodeBlock> Collect(IHaveNestedContent nestedContentBlock, bool inScope)
        {
            List<ICodeBlock> blocks = new List<ICodeBlock>();
            Collect(nestedContentBlock, inScope, blocks);
            return blocks.AsReadOnly();
        }

        private static void Collect(IHaveNestedContent nestedContentBlock, bool inScope, List<ICodeBlock> blocks)
        {
            foreach (ICodeBlock codeBlock in nestedContentBlock.AllExecutableBlocks)
            {
                blocks.Add(codeBlock);
                if ((codeBlock is IHaveNestedContent doubleNestedContentBlock) && !(inScope && (codeBlock is IDefineScope)))
                    Collect(doubleNestedContentBlock, inScope, blocks);
            }
        }

        /// <summary>
        /// Does the content within the specified block (that contains nested content) contain a loop with a mismatched EXIT statement (eg. does it contain
        /// a FOR loop with an EXIT DO that does not have a DO loop between the FOR and the EXIT DO) - if so, then the EXIT statment will require multiple
        /// break statements in the translated C# code (one to exit its mismatched containing loop and then another to exit the loop that it targets).
        /// </summary>
        public static bool ContainsLoopThatContainsMismatchedExitThatMustBeHandledAtThisLevel(this IHaveNestedContent nestedContentBlock)
        {
            if (nestedContentBlock == null)
                throw new ArgumentNullException(nameof(nestedContentBlock));

            foreach (ICodeBlock codeBlock in nestedContentBlock.AllExecutableBlocks)
            {
                // If a ForBlock or DoBlock is reached then pass off handling to ContainsMismatchedExitThatMustBeHandledAtThisLevel, specifying an expected
                // exit type consistent with the loop
                if (codeBlock is ForBlock forBlock)
                {
                    if (ContainsMismatchedExitThatMustBeHandledAtThisLevel(forBlock, expectedExitType: ExitStatement.ExitableStatementType.For))
                    {
                        return true;
                    }
                }
                else if (codeBlock is ForEachBlock forEachBlock)
                {
                    if (ContainsMismatchedExitThatMustBeHandledAtThisLevel(forEachBlock, expectedExitType: ExitStatement.ExitableStatementType.For))
                    {
                        return true;
                    }
                }
                else if (codeBlock is DoBlock doBlock)
                {
                    if (ContainsMismatchedExitThatMustBeHandledAtThisLevel(doBlock, expectedExitType: ExitStatement.ExitableStatementType.Do))
                    {
                        return true;
                    }
                }
                else if (codeBlock is ILoopOverNestedContent)
                {
                    // Sanity checking - if there's another looping construct then this method won't be dealing with it properly!
                    throw new ArgumentException("Unexpected ILoopOverNestedContent type: " + codeBlock.GetType());
                }
                else if (codeBlock is IHaveNestedContent doubleNestedContentBlock)
                {
                    if (ContainsLoopThatContainsMismatchedExitThatMustBeHandledAtThisLevel(doubleNestedContentBlock))
                    {
                        return true;
                    }
                }
                else
                {
                    // try next one
                }
            }
            return false;
        }

        private static bool ContainsMismatchedExitThatMustBeHandledAtThisLevel(IHaveNestedContent nestedContentBlock, ExitStatement.ExitableStatementType expectedExitType)
        {
            if (nestedContentBlock == null)
                throw new ArgumentNullException(nameof(nestedContentBlock));
            if (!Enum.IsDefined(typeof(ExitStatement.ExitableStatementType), expectedExitType))
                throw new ArgumentOutOfRangeException(nameof(expectedExitType));

            foreach (var codeBlock in nestedContentBlock.AllExecutableBlocks)
            {
                // If a ForBlock or DoBlock is reached then there can't be a mismatched exit statement that must be handled here - either the For/DoBlock
                // will contain no exit statement or it will contain a mistmatched exit that it must handle itself or it will contain a non-mismatched
                // exit (all of these scenarios indicate that there is no mismatched exit at this level
                if (codeBlock is ILoopOverNestedContent)
                    continue;

                var exitStatement = codeBlock as ExitStatement;
                if (exitStatement != null)
                {
                    if (exitStatement.StatementType != expectedExitType)
                        return true;
                    continue;
                }

                var doubleNestedContentBlock = codeBlock as IHaveNestedContent;
                if (doubleNestedContentBlock != null)
                {
                    if (ContainsMismatchedExitThatMustBeHandledAtThisLevel(doubleNestedContentBlock, expectedExitType))
                        return true;
                }
            }
            return false;
        }
    }
}
