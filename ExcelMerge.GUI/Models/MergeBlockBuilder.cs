using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelMerge.GUI.Models
{
    /// <summary>How the current sheet is split into SVN merge blocks.</summary>
    public enum MergeBlockMode
    {
        Row,
        Column,
        WholeSheet,
    }

    /// <summary>A contiguous run of changed rows/columns, or the whole sheet.</summary>
    public sealed class MergeBlock
    {
        public MergeBlockMode Mode { get; private set; }
        public int Start { get; private set; }
        public int End { get; private set; }
        public IList<int> Indices { get; private set; }

        public MergeBlock(MergeBlockMode mode, int start, int end, IEnumerable<int> indices)
        {
            Mode = mode;
            Start = start;
            End = end;
            Indices = indices == null ? new List<int>() : new List<int>(indices);
        }

        public bool IsWholeSheet
        {
            get { return Mode == MergeBlockMode.WholeSheet; }
        }

        public bool Contains(int index)
        {
            return Indices.Contains(index);
        }
    }

    /// <summary>Mode + the still-unresolved blocks for the current sheet.</summary>
    public sealed class MergeBlockPlan
    {
        public MergeBlockMode Mode { get; private set; }
        public IList<MergeBlock> Blocks { get; private set; }

        public MergeBlockPlan(MergeBlockMode mode, IEnumerable<MergeBlock> blocks)
        {
            Mode = mode;
            Blocks = blocks == null ? new List<MergeBlock>() : new List<MergeBlock>(blocks);
        }

        public bool IsEmpty
        {
            get { return Blocks.Count == 0; }
        }
    }

    /// <summary>
    /// Builds SVN-style merge blocks. Mode is decided from the raw diff structure
    /// (stable while the user resolves blocks); block visibility uses the effective
    /// status so already-resolved blocks disappear.
    ///
    /// Rules:
    ///   no structural column                          -> row blocks
    ///   structural column, no row structure/other diff -> column blocks
    ///   structural column plus any other change        -> one whole-sheet block
    /// </summary>
    public static class MergeBlockBuilder
    {
        public static MergeBlockPlan Build(
            ExcelSheetDiff diff,
            MergeOverlay overlay,
            MergeSession session,
            ExcelDiffDirection direction)
        {
            if (diff == null)
                return null;

            var mode = DecideMode(diff);

            List<MergeBlock> blocks;
            switch (mode)
            {
                case MergeBlockMode.Column:
                    blocks = BuildColumnBlocks(diff, overlay, session, direction);
                    break;

                case MergeBlockMode.WholeSheet:
                    blocks = IsWholeSheetResolved(session, direction)
                        ? new List<MergeBlock>()
                        : new List<MergeBlock>
                        {
                            new MergeBlock(MergeBlockMode.WholeSheet, -1, -1, null)
                        };
                    break;

                default:
                    blocks = BuildRowBlocks(diff, overlay, session, direction);
                    break;
            }

            return new MergeBlockPlan(mode, blocks);
        }

        private static MergeBlockMode DecideMode(ExcelSheetDiff diff)
        {
            if (!HasStructuralColumn(diff))
                return MergeBlockMode.Row;

            var hasRowStructure = diff.Rows.Values.Any(r => r.IsAdded() || r.IsRemoved());
            var hasOtherChange = HasOtherChange(diff);

            return !hasRowStructure && !hasOtherChange
                ? MergeBlockMode.Column
                : MergeBlockMode.WholeSheet;
        }

        private static bool HasStructuralColumn(ExcelSheetDiff diff)
        {
            return diff.ColumnStatusMap != null &&
                   diff.ColumnStatusMap.Values.Any(s => s != ExcelColumnStatus.None);
        }

        private static bool IsStructuralColumn(ExcelSheetDiff diff, int column)
        {
            ExcelColumnStatus status;
            return diff.ColumnStatusMap != null &&
                   diff.ColumnStatusMap.TryGetValue(column, out status) &&
                   status != ExcelColumnStatus.None;
        }

        private static bool HasOtherChange(ExcelSheetDiff diff)
        {
            foreach (var row in diff.Rows.Values)
            {
                foreach (var cell in row.Cells.Values)
                {
                    if (cell.Status == ExcelCellStatus.None)
                        continue;

                    if (IsStructuralColumn(diff, cell.ColumnIndex))
                        continue;

                    return true;
                }
            }

            return false;
        }

        private static List<MergeBlock> BuildRowBlocks(
            ExcelSheetDiff diff, MergeOverlay overlay, MergeSession session, ExcelDiffDirection direction)
        {
            var blocks = new List<MergeBlock>();
            var indices = new List<int>();

            foreach (var row in diff.Rows.Values)
            {
                if (IsRowChanged(row, overlay, session, direction))
                {
                    indices.Add(row.Index);
                    continue;
                }

                FlushRowBlock(blocks, indices);
            }

            FlushRowBlock(blocks, indices);
            return blocks;
        }

        private static void FlushRowBlock(List<MergeBlock> blocks, List<int> indices)
        {
            if (indices.Count == 0)
                return;

            blocks.Add(new MergeBlock(
                MergeBlockMode.Row, indices[0], indices[indices.Count - 1], indices));
            indices.Clear();
        }

        private static bool IsRowChanged(
            ExcelRowDiff row, MergeOverlay overlay, MergeSession session, ExcelDiffDirection direction)
        {
            if (row.IsAdded() || row.IsRemoved())
                return !IsRowStructureResolved(row.Index, session, direction);

            foreach (var cell in row.Cells.Values)
            {
                if (GetEffectiveStatus(overlay, cell) != ExcelCellStatus.None)
                    return true;
            }

            return false;
        }

        private static List<MergeBlock> BuildColumnBlocks(
            ExcelSheetDiff diff, MergeOverlay overlay, MergeSession session, ExcelDiffDirection direction)
        {
            var blocks = new List<MergeBlock>();
            var indices = new List<int>();
            var count = GetAlignedColumnCount(diff);

            for (var column = 0; column < count; column++)
            {
                if (IsColumnChanged(diff, column, overlay, session, direction))
                {
                    indices.Add(column);
                    continue;
                }

                FlushColumnBlock(blocks, indices);
            }

            FlushColumnBlock(blocks, indices);
            return blocks;
        }

        private static void FlushColumnBlock(List<MergeBlock> blocks, List<int> indices)
        {
            if (indices.Count == 0)
                return;

            blocks.Add(new MergeBlock(
                MergeBlockMode.Column, indices[0], indices[indices.Count - 1], indices));
            indices.Clear();
        }

        private static bool IsColumnChanged(
            ExcelSheetDiff diff, int column, MergeOverlay overlay, MergeSession session,
            ExcelDiffDirection direction)
        {
            if (IsStructuralColumn(diff, column))
                return !IsColumnStructureResolved(column, session, direction);

            foreach (var row in diff.Rows.Values)
            {
                ExcelCellDiff cell;
                if (row.Cells.TryGetValue(column, out cell) &&
                    GetEffectiveStatus(overlay, cell) != ExcelCellStatus.None)
                    return true;
            }

            return false;
        }

        private static ExcelCellStatus GetEffectiveStatus(MergeOverlay overlay, ExcelCellDiff cell)
        {
            return overlay == null ? cell.Status : overlay.GetEffectiveStatus(cell);
        }

        private static int GetAlignedColumnCount(ExcelSheetDiff diff)
        {
            var count = 0;
            foreach (var row in diff.Rows.Values)
                count = Math.Max(count, row.Cells.Count);

            if (diff.ColumnStatusMap != null)
                count = Math.Max(count, diff.ColumnStatusMap.Count);

            return count;
        }

        private static bool IsRowStructureResolved(
            int rowIndex, MergeSession session, ExcelDiffDirection direction)
        {
            if (session == null)
                return false;

            return HasPendingApply(session, direction, MergeApplyScope.Rows, rowIndex) ||
                   HasPendingApply(session, direction, MergeApplyScope.Full, -1);
        }

        private static bool IsColumnStructureResolved(
            int column, MergeSession session, ExcelDiffDirection direction)
        {
            if (session == null)
                return false;

            return HasPendingApply(session, direction, MergeApplyScope.Columns, column) ||
                   HasPendingApply(session, direction, MergeApplyScope.Full, -1);
        }

        private static bool IsWholeSheetResolved(MergeSession session, ExcelDiffDirection direction)
        {
            return session != null &&
                   session.PendingApplies.Any(a =>
                       a.Direction == direction && a.Scope == MergeApplyScope.Full);
        }

        private static bool HasPendingApply(
            MergeSession session, ExcelDiffDirection direction, MergeApplyScope scope, int index)
        {
            foreach (var apply in session.PendingApplies)
            {
                if (apply.Direction != direction || apply.Scope != scope)
                    continue;

                if (scope == MergeApplyScope.Full || apply.Indices.Contains(index))
                    return true;
            }

            return false;
        }
    }
}
