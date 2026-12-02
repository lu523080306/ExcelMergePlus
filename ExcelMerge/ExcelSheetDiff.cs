using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace ExcelMerge
{
    /// <summary>
    /// 单个对齐格的值视图（值类型）。差异格直接带出 SrcCell/DstCell；
    /// 等值格/结构行只带值文本与物理坐标，避免读取模型为每格创建对象。
    /// </summary>
    public struct ExcelCellView
    {
        public readonly ExcelCellStatus Status;
        public readonly string SrcText;
        public readonly string DstText;
        public readonly bool SrcExists;
        public readonly bool DstExists;
        public readonly bool SrcSynthetic;
        public readonly bool DstSynthetic;
        public readonly ExcelCell SrcCell;
        public readonly ExcelCell DstCell;
        public readonly int SrcOriginalRow;
        public readonly int SrcOriginalColumn;
        public readonly int DstOriginalRow;
        public readonly int DstOriginalColumn;
        public readonly bool IsValid;

        internal ExcelCellView(
            ExcelCellStatus status,
            string srcText, string dstText,
            bool srcExists, bool dstExists,
            bool srcSynthetic, bool dstSynthetic,
            ExcelCell srcCell, ExcelCell dstCell,
            int srcOriginalRow, int srcOriginalColumn,
            int dstOriginalRow, int dstOriginalColumn,
            bool isValid)
        {
            Status = status;
            SrcText = srcText;
            DstText = dstText;
            SrcExists = srcExists;
            DstExists = dstExists;
            SrcSynthetic = srcSynthetic;
            DstSynthetic = dstSynthetic;
            SrcCell = srcCell;
            DstCell = dstCell;
            SrcOriginalRow = srcOriginalRow;
            SrcOriginalColumn = srcOriginalColumn;
            DstOriginalRow = dstOriginalRow;
            DstOriginalColumn = dstOriginalColumn;
            IsValid = isValid;
        }

        internal static ExcelCellView FromCells(ExcelCellStatus status, ExcelCell srcCell, ExcelCell dstCell)
        {
            var srcExists = srcCell != null && !srcCell.IsSynthetic;
            var dstExists = dstCell != null && !dstCell.IsSynthetic;

            return new ExcelCellView(
                status,
                srcCell == null ? string.Empty : srcCell.Value,
                dstCell == null ? string.Empty : dstCell.Value,
                srcExists, dstExists,
                srcCell != null && srcCell.IsSynthetic,
                dstCell != null && dstCell.IsSynthetic,
                srcCell, dstCell,
                srcExists ? srcCell.OriginalRowIndex : -1,
                srcExists ? srcCell.OriginalColumnIndex : -1,
                dstExists ? dstCell.OriginalRowIndex : -1,
                dstExists ? dstCell.OriginalColumnIndex : -1,
                true);
        }

        public string SrcValue { get { return SrcText ?? string.Empty; } }
        public string DstValue { get { return DstText ?? string.Empty; } }

        /// <summary>该侧是否有可定位的物理坐标（非合成、且列槽存在）。</summary>
        public bool SrcHasOriginal { get { return SrcExists && !SrcSynthetic && SrcOriginalRow >= 0; } }
        public bool DstHasOriginal { get { return DstExists && !DstSynthetic && DstOriginalRow >= 0; } }
    }

    /// <summary>
    /// O3/O2-D：对齐行号连续（0..N-1），用数组式容器替代 SortedDictionary，
    /// 去掉每个行差异的树节点/哈希开销，同时保持旧的 TryGetValue/索引器/Keys/Values 形状。
    /// </summary>
    public sealed class ExcelRowDiffCollection : IEnumerable<KeyValuePair<int, ExcelRowDiff>>
    {
        private readonly List<ExcelRowDiff> items = new List<ExcelRowDiff>();

        public int Count { get { return items.Count; } }

        public bool TryGetValue(int key, out ExcelRowDiff row)
        {
            if (key >= 0 && key < items.Count && items[key] != null)
            {
                row = items[key];
                return true;
            }

            row = null;
            return false;
        }

        public ExcelRowDiff this[int key]
        {
            get
            {
                ExcelRowDiff row;
                if (!TryGetValue(key, out row))
                    throw new KeyNotFoundException("row index not found: " + key);

                return row;
            }
        }

        public bool ContainsKey(int key)
        {
            return key >= 0 && key < items.Count && items[key] != null;
        }

        public IEnumerable<int> Keys
        {
            get
            {
                for (var i = 0; i < items.Count; i++)
                {
                    if (items[i] != null)
                        yield return i;
                }
            }
        }

        public IEnumerable<ExcelRowDiff> Values
        {
            get
            {
                for (var i = 0; i < items.Count; i++)
                {
                    if (items[i] != null)
                        yield return items[i];
                }
            }
        }

        public void Add(int key, ExcelRowDiff row)
        {
            if (key < 0)
                throw new ArgumentOutOfRangeException("key");
            if (row == null)
                throw new ArgumentNullException("row");

            while (items.Count <= key)
                items.Add(null);

            if (items[key] != null)
                throw new ArgumentException("duplicate row index: " + key);

            items[key] = row;
        }

        public IEnumerator<KeyValuePair<int, ExcelRowDiff>> GetEnumerator()
        {
            for (var i = 0; i < items.Count; i++)
            {
                if (items[i] != null)
                    yield return new KeyValuePair<int, ExcelRowDiff>(i, items[i]);
            }
        }

        IEnumerator IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }
    }

    public class ExcelSheetDiff
    {
        public ExcelSheet SrcSheet { get; set; }
        public ExcelSheet DstSheet { get; set; }
        public ExcelRowDiffCollection Rows { get; private set; }

        /// <summary>对齐列 → 列状态（None/Inserted/Deleted），V2 结构级应用需要。</summary>
        public Dictionary<int, ExcelColumnStatus> ColumnStatusMap { get; set; }

        /// <summary>
        /// 对齐列数。O2 阶段 A 起由列对齐结果显式记录，不再从每行 Cells.Count 推导；
        /// 手工构造且未设置布局的 ExcelSheetDiff 回退到旧的 Cells.Count 口径。
        /// </summary>
        public int AlignedColumnCount
        {
            get
            {
                return explicitAlignedColumnCount >= 0
                    ? explicitAlignedColumnCount
                    : ComputeAlignedColumnCountFromCells();
            }
        }

        /// <summary>是否已显式记录列布局（真实 diff 结果均为 true）。</summary>
        public bool HasExplicitColumnLayout { get { return explicitAlignedColumnCount >= 0; } }

        /// <summary>
        /// 对齐列 → 源侧原始行中的格索引；结构列（仅目标侧存在）为 -1。
        /// 供 O2 稀疏模型按需从 SrcRow 的值列表取值。
        /// </summary>
        public int[] SrcCellIndexByAlignedColumn { get; private set; }

        /// <summary>
        /// 对齐列 → 目标侧原始行中的格索引；结构列（仅源侧存在）为 -1。
        /// 供 O2 稀疏模型按需从 DstRow 的值列表取值。
        /// </summary>
        public int[] DstCellIndexByAlignedColumn { get; private set; }

        private int explicitAlignedColumnCount = -1;

        private bool? hasAnyChanges;
        /// <summary>该 sheet 对是否存在任何差异（供 sheet 状态下拉着色使用）。</summary>
        public bool HasAnyChanges
        {
            get
            {
                if (!hasAnyChanges.HasValue)
                    hasAnyChanges = CreateSummary().HasDiff;

                return hasAnyChanges.Value;
            }
        }

        public ExcelSheetDiff()
        {
            Rows = new ExcelRowDiffCollection();
        }

        private int nextRowIndex = -1;

        /// <summary>
        /// 固化列布局：记录对齐列数与「对齐列 → 原始格索引」映射。
        /// 结构列在缺失侧记为 -1（源侧看 Inserted、目标侧看 Deleted），与 ShiftRowsForColumnStructure 的补位口径一致。
        /// </summary>
        internal void SetColumnLayout(Dictionary<int, ExcelColumnStatus> columnStatusMap)
        {
            if (columnStatusMap == null)
            {
                explicitAlignedColumnCount = 0;
                SrcCellIndexByAlignedColumn = new int[0];
                DstCellIndexByAlignedColumn = new int[0];
                return;
            }

            explicitAlignedColumnCount = columnStatusMap.Count;
            SrcCellIndexByAlignedColumn = BuildCellIndexMap(columnStatusMap, ExcelColumnStatus.Inserted);
            DstCellIndexByAlignedColumn = BuildCellIndexMap(columnStatusMap, ExcelColumnStatus.Deleted);
        }

        private static int[] BuildCellIndexMap(
            Dictionary<int, ExcelColumnStatus> columnStatusMap, ExcelColumnStatus missingOnThisSide)
        {
            var result = new int[columnStatusMap.Count];
            var cellIndex = 0;
            for (var aligned = 0; aligned < result.Length; aligned++)
            {
                ExcelColumnStatus status;
                var hasStatus = columnStatusMap.TryGetValue(aligned, out status);
                if (hasStatus && status == missingOnThisSide)
                {
                    result[aligned] = -1;
                }
                else
                {
                    result[aligned] = cellIndex++;
                }
            }

            return result;
        }

        /// <summary>兼容手工构造的 ExcelSheetDiff：没有显式布局时沿用旧的 Cells.Count 口径。</summary>
        private int ComputeAlignedColumnCountFromCells()
        {
            var count = 0;
            foreach (var row in Rows.Values)
                count = Math.Max(count, row.Cells.Count);

            return count;
        }

        /// <summary>
        /// 取对齐格的值视图：先查稀疏差异集合；未命中表示等值格或结构行，按列映射从原始行读取（不分配）。
        /// 手工构造且未设置列布局的 diff 没有按需读取能力，未命中时返回 IsValid=false。
        /// </summary>
        public ExcelCellView GetCellView(ExcelRowDiff rowDiff, int column)
        {
            if (rowDiff == null)
                return default(ExcelCellView);

            ExcelCellDiff changed;
            if (rowDiff.Cells.TryGetValue(column, out changed))
                return ExcelCellView.FromCells(changed.Status, changed.SrcCell, changed.DstCell);

            if (!HasExplicitColumnLayout || column < 0 || column >= explicitAlignedColumnCount)
                return default(ExcelCellView);

            string srcText, dstText;
            int srcRow, srcColumn, dstRow, dstColumn;
            bool srcExists, dstExists;

            // 阶段 C：结构行不建格，按行状态返回整行视图。
            if (rowDiff.IsAdded())
            {
                TryReadValue(rowDiff.DstRow, DstCellIndexByAlignedColumn, column,
                    out dstText, out dstRow, out dstColumn, out dstExists);

                return new ExcelCellView(
                    ExcelCellStatus.Added,
                    null, dstText,
                    false, dstExists,
                    true, !dstExists,
                    null, null,
                    -1, -1, dstRow, dstColumn,
                    true);
            }

            if (rowDiff.IsRemoved())
            {
                TryReadValue(rowDiff.SrcRow, SrcCellIndexByAlignedColumn, column,
                    out srcText, out srcRow, out srcColumn, out srcExists);

                return new ExcelCellView(
                    ExcelCellStatus.Removed,
                    srcText, null,
                    srcExists, false,
                    !srcExists, true,
                    null, null,
                    srcRow, srcColumn, -1, -1,
                    true);
            }

            TryReadValue(rowDiff.SrcRow, SrcCellIndexByAlignedColumn, column,
                out srcText, out srcRow, out srcColumn, out srcExists);
            TryReadValue(rowDiff.DstRow, DstCellIndexByAlignedColumn, column,
                out dstText, out dstRow, out dstColumn, out dstExists);

            return new ExcelCellView(
                ExcelCellStatus.None,
                srcText, dstText,
                srcExists, dstExists,
                false, false,
                null, null,
                srcRow, srcColumn, dstRow, dstColumn,
                true);
        }

        /// <summary>
        /// 枚举一行的差异格。普通行返回稀疏集合；结构行按对齐列临时构造 ExcelCellDiff
        /// （缺失侧用共享合成格），供合并/预览等一次性消费，不常驻读取模型。
        /// </summary>
        public IEnumerable<ExcelCellDiff> EnumerateCellDiffs(ExcelRowDiff rowDiff)
        {
            if (rowDiff == null)
                yield break;

            var structural = rowDiff.IsAdded() || rowDiff.IsRemoved();
            if (!structural)
            {
                foreach (var pair in rowDiff.Cells)
                    yield return pair.Value;

                yield break;
            }

            if (!HasExplicitColumnLayout)
                yield break;

            for (var column = 0; column < explicitAlignedColumnCount; column++)
            {
                var view = GetCellView(rowDiff, column);
                if (!view.IsValid)
                    continue;

                // 空值格没有可同步的内容；只为结构行真实存在的非空值创建一次性 cell。
                if (view.Status == ExcelCellStatus.Added)
                {
                    if (string.IsNullOrEmpty(view.DstText))
                        continue;

                    yield return new ExcelCellDiff(
                        column, rowDiff.Index,
                        ExcelCell.EmptySynthetic,
                        new ExcelCell(view.DstText, view.DstOriginalColumn, view.DstOriginalRow),
                        view.Status);
                }
                else if (view.Status == ExcelCellStatus.Removed)
                {
                    if (string.IsNullOrEmpty(view.SrcText))
                        continue;

                    yield return new ExcelCellDiff(
                        column, rowDiff.Index,
                        new ExcelCell(view.SrcText, view.SrcOriginalColumn, view.SrcOriginalRow),
                        ExcelCell.EmptySynthetic,
                        view.Status);
                }
            }
        }

        /// <summary>按对齐列读取原始行的值/物理坐标；列槽不存在时 exists=false。</summary>
        private static bool TryReadValue(
            ExcelRow row, int[] cellIndexMap, int column,
            out string text, out int originalRow, out int originalColumn, out bool exists)
        {
            text = null;
            originalRow = -1;
            originalColumn = -1;
            exists = false;

            if (row == null || cellIndexMap == null || column < 0 || column >= cellIndexMap.Length)
                return false;

            var cellIndex = cellIndexMap[column];
            if (cellIndex < 0)
                return false;

            originalRow = row.OriginalRowIndex;
            originalColumn = row.GetPhysicalColumn(cellIndex);
            exists = row.HasSlot(cellIndex);
            if (exists)
                text = row.GetValue(cellIndex);

            return true;
        }

        public ExcelRowDiff CreateRow()
        {
            // 行号只增不减：键保持连续 0..N-1，数组式容器可直接用 Count。
            if (nextRowIndex < 0)
                nextRowIndex = Rows.Count;

            var row = new ExcelRowDiff(nextRowIndex++);
            Rows.Add(row.Index, row);

            return row;
        }

        /// <summary>创建对齐行并记录两侧真实物理行（任一侧可为 null）。</summary>
        public ExcelRowDiff CreateRow(ExcelRow srcRow, ExcelRow dstRow)
        {
            var row = CreateRow();
            row.SetRows(srcRow, dstRow);

            return row;
        }

        public ExcelSheetDiffSummary CreateSummary()
        {
            var addedRowCount = 0;
            var removedRowCount = 0;
            var modifiedRowCount = 0;
            var modifiedCellCount = 0;
            foreach (var row in Rows)
            {
                if (row.Value.IsAdded())
                    addedRowCount++;
                else if (row.Value.IsRemoved())
                    removedRowCount++;
                else if (row.Value.IsModified())
                    modifiedRowCount++;

                modifiedCellCount += row.Value.ModifiedCellCount;
            }

            return new ExcelSheetDiffSummary
            {
                AddedRowCount = addedRowCount,
                RemovedRowCount = removedRowCount,
                ModifiedRowCount = modifiedRowCount,
                ModifiedCellCount = modifiedCellCount,
            };
        }

        public override string ToString()
        {
            return $"{SrcSheet?.Name} {DstSheet?.Name}";
        }
    }
}
