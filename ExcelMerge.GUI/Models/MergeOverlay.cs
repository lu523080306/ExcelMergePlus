using System;
using System.Collections.Generic;

namespace ExcelMerge.GUI.Models
{
    /// <summary>
    /// 把一次会话的 MergeSession 绑定到当前对比的那一对文件/Sheet 上。
    /// 两个 DiffGridModel 共享同一个 overlay，因此任一侧的 patch 都会让
    /// 左右两侧同时显示为“已解决”。
    /// </summary>
    public sealed class MergeOverlay
    {
        private readonly MergeSession session;
        private readonly string srcPath;
        private readonly string srcSheet;
        private readonly string dstPath;
        private readonly string dstSheet;

        public MergeSession Session
        {
            get { return session; }
        }

        public MergeOverlay(
            MergeSession session,
            string srcPath,
            string srcSheet,
            string dstPath,
            string dstSheet)
        {
            this.session = session;
            this.srcPath = srcPath ?? string.Empty;
            this.srcSheet = srcSheet ?? string.Empty;
            this.dstPath = dstPath ?? string.Empty;
            this.dstSheet = dstSheet ?? string.Empty;
        }

        /// <summary>任一侧存在 patch 即视为该 diff 格已被解决。</summary>
        public bool TryGetPatch(ExcelCellDiff cellDiff, out CellPatch patch)
        {
            patch = null;
            // 已保存基线也要参与显示；HasChanges 只表示“待保存”。
            if (session == null || !session.HasDisplayPatches || cellDiff == null)
                return false;

            CellKey key;
            if (TryCreateKey(cellDiff.SrcCell, srcPath, srcSheet, out key) &&
                session.TryGetPatch(key, out patch))
                return true;

            if (TryCreateKey(cellDiff.DstCell, dstPath, dstSheet, out key) &&
                session.TryGetPatch(key, out patch))
                return true;

            return false;
        }

        /// <summary>按对齐格视图查询 patch（等值格没有 patch，不构造 Key）。</summary>
        public bool TryGetPatch(ExcelCellView view, out CellPatch patch)
        {
            patch = null;
            if (session == null || !session.HasDisplayPatches || !view.IsValid)
                return false;

            // 等值格不会产生 patch；差异格/结构行才需要查会话。
            if (view.Status == ExcelCellStatus.None &&
                view.SrcCell == null && view.DstCell == null)
                return false;

            CellKey key;
            if (view.SrcHasOriginal &&
                session.TryGetPatch(new CellKey(srcPath, srcSheet, view.SrcOriginalRow, view.SrcOriginalColumn), out patch))
                return true;

            if (view.DstHasOriginal &&
                session.TryGetPatch(new CellKey(dstPath, dstSheet, view.DstOriginalRow, view.DstOriginalColumn), out patch))
                return true;

            // 兼容手工构造的视图（没有原始坐标，只有 cell 对象）。
            if (TryCreateKey(view.SrcCell, srcPath, srcSheet, out key) &&
                session.TryGetPatch(key, out patch))
                return true;

            if (TryCreateKey(view.DstCell, dstPath, dstSheet, out key) &&
                session.TryGetPatch(key, out patch))
                return true;

            return false;
        }

        /// <summary>按对齐格视图取合并后状态；无 patch 时返回原始视图状态。</summary>
        public ExcelCellStatus GetEffectiveStatus(ExcelCellView view)
        {
            CellPatch patch;
            return TryGetPatch(view, out patch) ? patch.Status : view.Status;
        }

        /// <summary>合并后的显示状态；没有 patch 时保持原始 diff 状态。</summary>
        public ExcelCellStatus GetEffectiveStatus(ExcelCellDiff cellDiff)
        {
            CellPatch patch;
            return TryGetPatch(cellDiff, out patch) ? patch.Status : cellDiff.Status;
        }

        /// <summary>合并后的显示值；没有 patch 时返回原始侧值。</summary>
        public string GetEffectiveValue(ExcelCellDiff cellDiff, bool source)
        {
            CellPatch patch;
            if (TryGetPatch(cellDiff, out patch))
                return patch.Value;

            return source ? cellDiff.SrcCell.Value : cellDiff.DstCell.Value;
        }

        /// <summary>按合并方向生成“目标格”的写回 Key。</summary>
        public CellKey CreateTargetKey(ExcelCellDiff cellDiff, ExcelDiffDirection direction)
        {
            var srcToDst = direction == ExcelDiffDirection.SrcToDst;
            var target = srcToDst ? cellDiff.DstCell : cellDiff.SrcCell;
            var path = srcToDst ? dstPath : srcPath;
            var sheet = srcToDst ? dstSheet : srcSheet;

            return new CellKey(path, sheet, target.OriginalRowIndex, target.OriginalColumnIndex);
        }

        /// <summary>按合并方向取“来源格”的当前有效值（若来源侧已被反向合并，取 patch 值）。</summary>
        public string GetSourceValue(ExcelCellDiff cellDiff, ExcelDiffDirection direction)
        {
            return GetEffectiveValue(cellDiff, direction == ExcelDiffDirection.SrcToDst);
        }

        /// <summary>
        /// 唯一的值 patch 生成入口：只关心“这组 diff 单元格要不要合并”，
        /// 不关心它们来自格子、行、列、全量还是未来的新操作。
        /// 只处理 Modified 且两侧都有真实坐标的格子；结构格由 CreatePreviewPatches 负责。
        /// </summary>
        public List<CellPatch> CreateValuePatches(
            IEnumerable<ExcelCellDiff> cells, ExcelDiffDirection direction)
        {
            var patches = new List<CellPatch>();
            if (cells == null)
                return patches;

            var seen = new HashSet<CellKey>();
            foreach (var cell in cells)
            {
                if (cell == null)
                    continue;

                if (GetEffectiveStatus(cell) != ExcelCellStatus.Modified)
                    continue;

                var srcToDst = direction == ExcelDiffDirection.SrcToDst;
                var target = srcToDst ? cell.DstCell : cell.SrcCell;
                if (target == null || target.IsSynthetic)
                    continue;

                var key = CreateTargetKey(cell, direction);
                if (!seen.Add(key))
                    continue;

                patches.Add(new CellPatch(
                    key,
                    GetSourceValue(cell, direction),
                    ExcelCellStatus.None,
                    PatchKind.Value,
                    cell.RowIndex,
                    cell.ColumnIndex,
                    cell.Status,
                    direction: direction));
            }

            return patches;
        }

        /// <summary>
        /// 格子级合并：Modified 走普通值 patch；Added/Removed 且目标行存在时，
        /// 生成“只落这一个格”的 patch（不清空/插入整行）。结构列由调用方路由为整列同步。
        /// </summary>
        public List<CellPatch> CreateCellLevelPatches(
            IEnumerable<ExcelCellDiff> cells, ExcelDiffDirection direction, ExcelSheetDiff diff)
        {
            var patches = new List<CellPatch>();
            if (cells == null)
                return patches;

            var seen = new HashSet<CellKey>();
            var srcToDst = direction == ExcelDiffDirection.SrcToDst;

            foreach (var cell in cells)
            {
                if (cell == null)
                    continue;

                var status = GetEffectiveStatus(cell);
                if (status == ExcelCellStatus.None)
                    continue;

                if (status == ExcelCellStatus.Modified)
                {
                    var target = srcToDst ? cell.DstCell : cell.SrcCell;
                    if (target == null || target.IsSynthetic)
                        continue;

                    var key = CreateTargetKey(cell, direction);
                    if (!seen.Add(key))
                        continue;

                    patches.Add(new CellPatch(
                        key,
                        GetSourceValue(cell, direction),
                        ExcelCellStatus.None,
                        PatchKind.Value,
                        cell.RowIndex,
                        cell.ColumnIndex,
                        cell.Status,
                        direction: direction));
                    continue;
                }

                // 有结构列时，单格写入的物理列仍可推导；推不出来（该列在目标不存在）则跳过。
                if (diff == null)
                    continue;

                var targetColumn = GetTargetPhysicalColumn(diff, srcToDst, cell.ColumnIndex);
                if (targetColumn < 0)
                    continue;

                ExcelRowDiff row;
                if (!diff.Rows.TryGetValue(cell.RowIndex, out row))
                    continue;

                var displayKey = CreateDisplayKey(cell);
                if (displayKey == null || !seen.Add(displayKey))
                    continue;

                int targetRow;
                string value;
                bool insertRow;

                if (status == ExcelCellStatus.Added)
                {
                    // Added = 只在目标侧存在
                    if (srcToDst)
                    {
                        targetRow = cell.DstCell.OriginalRowIndex;
                        value = string.Empty; // 来源侧没有 → 清掉目标单格
                        insertRow = false;
                    }
                    else
                    {
                        value = cell.DstCell.Value;
                        if (row.ExistsInSrc)
                        {
                            targetRow = row.SrcRowIndex.Value;
                            insertRow = false;
                        }
                        else
                        {
                            targetRow = -1; // 目标行不存在，保存时按锚点插入一行
                            insertRow = true;
                        }
                    }
                }
                else // Removed = 只在来源侧存在
                {
                    if (srcToDst)
                    {
                        value = cell.SrcCell.Value;
                        if (row.ExistsInDst)
                        {
                            targetRow = row.DstRowIndex.Value;
                            insertRow = false;
                        }
                        else
                        {
                            targetRow = -1;
                            insertRow = true;
                        }
                    }
                    else
                    {
                        targetRow = cell.SrcCell.OriginalRowIndex;
                        value = string.Empty; // 来源侧没有 → 清掉目标单格
                        insertRow = false;
                    }
                }

                patches.Add(new CellPatch(
                    displayKey,
                    value,
                    ExcelCellStatus.None,
                    PatchKind.Value,
                    cell.RowIndex,
                    cell.ColumnIndex,
                    cell.Status,
                    targetRow,
                    targetColumn,
                    insertRow,
                    direction));
            }

            return patches;
        }

        private static bool HasColumnStructure(ExcelSheetDiff diff)
        {
            if (diff == null || diff.ColumnStatusMap == null)
                return false;

            foreach (var status in diff.ColumnStatusMap.Values)
            {
                if (status != ExcelColumnStatus.None)
                    return true;
            }

            return false;
        }

        /// <summary>对齐列 → 目标文件的物理列；目标不存在该列返回 -1。</summary>
        private static int GetTargetPhysicalColumn(ExcelSheetDiff diff, bool srcToDst, int alignedColumn)
        {
            if (diff == null || diff.ColumnStatusMap == null)
                return alignedColumn;

            var physical = 0;
            for (var c = 0; c <= alignedColumn; c++)
            {
                ExcelColumnStatus status;
                if (!diff.ColumnStatusMap.TryGetValue(c, out status))
                    status = ExcelColumnStatus.None;

                var targetOnly = srcToDst
                    ? status == ExcelColumnStatus.Inserted
                    : status == ExcelColumnStatus.Deleted;

                if (status == ExcelColumnStatus.None || targetOnly)
                    physical++;
            }

            return physical - 1;
        }

        /// <summary>
        /// 结构同步的预览 patch：覆盖选中范围内所有非等值格（含 Added/Removed），
        /// 只用于界面显示，不参与写盘。这样保存前差异就会从网格上消失。
        /// </summary>
        public List<CellPatch> CreatePreviewPatches(
            IEnumerable<ExcelCellDiff> cells, ExcelDiffDirection direction)
        {
            var patches = new List<CellPatch>();
            if (cells == null)
                return patches;

            var seen = new HashSet<CellKey>();
            foreach (var cell in cells)
            {
                if (cell == null)
                    continue;

                if (GetEffectiveStatus(cell) == ExcelCellStatus.None)
                    continue;

                var key = CreateDisplayKey(cell);
                if (key == null || !seen.Add(key))
                    continue;

                patches.Add(new CellPatch(
                    key,
                    GetMergedValue(cell, direction),
                    ExcelCellStatus.None,
                    PatchKind.Value,
                    cell.RowIndex,
                    cell.ColumnIndex,
                    cell.Status,
                    direction: direction));
            }

            return patches;
        }

        private string GetMergedValue(ExcelCellDiff cell, ExcelDiffDirection direction)
        {
            var srcToDst = direction == ExcelDiffDirection.SrcToDst;
            switch (cell.Status)
            {
                case ExcelCellStatus.Modified:
                    return srcToDst ? cell.SrcCell.Value : cell.DstCell.Value;

                // Added = 只在目标侧存在：src→dst 时目标应删除该格；dst→src 时来源取目标值。
                case ExcelCellStatus.Added:
                    return srcToDst ? string.Empty : cell.DstCell.Value;

                // Removed = 只在来源侧存在：src→dst 时目标应写入来源值；dst→src 时来源应删除。
                case ExcelCellStatus.Removed:
                    return srcToDst ? cell.SrcCell.Value : string.Empty;

                default:
                    return srcToDst ? cell.SrcCell.Value : cell.DstCell.Value;
            }
        }

        /// <summary>预览 Key 取任一真实侧；结构格只有一侧有真实坐标。</summary>
        private CellKey CreateDisplayKey(ExcelCellDiff cell)
        {
            if (cell.SrcCell != null && !cell.SrcCell.IsSynthetic)
                return new CellKey(srcPath, srcSheet, cell.SrcCell.OriginalRowIndex, cell.SrcCell.OriginalColumnIndex);

            if (cell.DstCell != null && !cell.DstCell.IsSynthetic)
                return new CellKey(dstPath, dstSheet, cell.DstCell.OriginalRowIndex, cell.DstCell.OriginalColumnIndex);

            return null;
        }

        private static bool TryCreateKey(ExcelCell cell, string path, string sheet, out CellKey key)
        {
            key = null;
            if (cell == null || cell.IsSynthetic)
                return false;

            key = new CellKey(path, sheet, cell.OriginalRowIndex, cell.OriginalColumnIndex);
            return true;
        }
    }
}