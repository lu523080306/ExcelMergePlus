using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace ExcelMerge
{
    /// <summary>
    /// 单个对齐格的值视图（值类型，避免按需读取时分配 ExcelCellDiff）。
    /// 命中稀疏差异集合时直接带出 SrcCell/DstCell；等值格按列映射从原始行读取。
    /// </summary>
    public struct ExcelCellView
    {
        public readonly ExcelCellStatus Status;
        public readonly ExcelCell SrcCell;
        public readonly ExcelCell DstCell;
        public readonly bool IsValid;

        internal ExcelCellView(ExcelCellStatus status, ExcelCell srcCell, ExcelCell dstCell, bool isValid)
        {
            Status = status;
            SrcCell = srcCell;
            DstCell = dstCell;
            IsValid = isValid;
        }

        public string SrcValue { get { return SrcCell == null ? string.Empty : SrcCell.Value; } }
        public string DstValue { get { return DstCell == null ? string.Empty : DstCell.Value; } }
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
        /// 供 O2 稀疏模型按需从 SrcRow.Cells 取值。
        /// </summary>
        public int[] SrcCellIndexByAlignedColumn { get; private set; }

        /// <summary>
        /// 对齐列 → 目标侧原始行中的格索引；结构列（仅源侧存在）为 -1。
        /// 供 O2 稀疏模型按需从 DstRow.Cells 取值。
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
                return new ExcelCellView(changed.Status, changed.SrcCell, changed.DstCell, true);

            if (!HasExplicitColumnLayout || column < 0 || column >= explicitAlignedColumnCount)
                return default(ExcelCellView);

            // 阶段 C：结构行不建格，按行状态返回整行视图；缺失侧用共享空合成格补位，
            // 与旧稠密模型“每侧都有 cell（合成或真实）”的形状保持一致。
            if (rowDiff.IsAdded())
            {
                return new ExcelCellView(
                    ExcelCellStatus.Added,
                    ExcelCell.EmptySynthetic,
                    GetOriginalCell(rowDiff.DstRow, DstCellIndexByAlignedColumn, column, ExcelCell.EmptySynthetic),
                    true);
            }

            if (rowDiff.IsRemoved())
            {
                return new ExcelCellView(
                    ExcelCellStatus.Removed,
                    GetOriginalCell(rowDiff.SrcRow, SrcCellIndexByAlignedColumn, column, ExcelCell.EmptySynthetic),
                    ExcelCell.EmptySynthetic,
                    true);
            }

            return new ExcelCellView(
                ExcelCellStatus.None,
                GetOriginalCell(rowDiff.SrcRow, SrcCellIndexByAlignedColumn, column, null),
                GetOriginalCell(rowDiff.DstRow, DstCellIndexByAlignedColumn, column, null),
                true);
        }

        /// <summary>
        /// 枚举一行的差异格。普通行返回稀疏集合；结构行按对齐列临时构造 ExcelCellDiff
        /// （合成格补齐缺失侧），供合并/预览等一次性消费，不常驻模型。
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

                yield return new ExcelCellDiff(
                    column, rowDiff.Index, view.SrcCell, view.DstCell, view.Status);
            }
        }

        private static ExcelCell GetOriginalCell(
            ExcelRow row, int[] cellIndexMap, int column, ExcelCell fallback)
        {
            if (row == null || cellIndexMap == null || column < 0 || column >= cellIndexMap.Length)
                return fallback;

            var cellIndex = cellIndexMap[column];
            if (cellIndex < 0 || cellIndex >= row.Cells.Count)
                return fallback;

            return row.Cells[cellIndex];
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
