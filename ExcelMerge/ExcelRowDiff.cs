using System.Linq;
using System.Collections.Generic;

namespace ExcelMerge
{
    public class ExcelRowDiff
    {
        public int Index { get; private set; }
        /// <summary>
        /// 差异格集合：O2 阶段 B 起只存 Status != None 的格（等值格不建对象，
        /// 按需通过 ExcelSheetDiff.GetCellView 从原始行读取）。
        /// </summary>
        public SortedDictionary<int, ExcelCellDiff> Cells { get; private set; }

        // 状态 != None 的格子数：IsModified / ModifiedCellCount 用 O(1)，
        // 避免汇总、显示开窗、小地图每次重扫整行。所有格子都经 CreateCell 加入。
        private int nonNoneCellCount;

        // 结构行（Added/Removed）的格数。阶段 C 起这类行不再逐格建 ExcelCellDiff，
        // 但摘要的“差异格数”和“行是否有差异”仍要与此前口径一致。
        private int structuralCellCount;

        /// <summary>源文件侧的物理行号；该侧不存在此行时为 null。</summary>
        public int? SrcRowIndex { get; private set; }

        /// <summary>目标文件侧的物理行号；该侧不存在此行时为 null。</summary>
        public int? DstRowIndex { get; private set; }

        /// <summary>源侧原始行（未做列结构平移）；该侧不存在此行时为 null。供 O2 稀疏模型按需读取。</summary>
        public ExcelRow SrcRow { get; private set; }

        /// <summary>目标侧原始行（未做列结构平移）；该侧不存在此行时为 null。供 O2 稀疏模型按需读取。</summary>
        public ExcelRow DstRow { get; private set; }

        public bool ExistsInSrc { get { return SrcRowIndex.HasValue; } }
        public bool ExistsInDst { get { return DstRowIndex.HasValue; } }

        public ExcelRowDiff(int index)
        {
            Index = index;
            Cells = new SortedDictionary<int, ExcelCellDiff>();
        }

        /// <summary>记录该对齐行在两侧的真实物理行号与原始行引用（由 DiffCells 根据对齐结果设置）。</summary>
        internal void SetRows(ExcelRow srcRow, ExcelRow dstRow)
        {
            SrcRow = srcRow;
            DstRow = dstRow;
            SrcRowIndex = srcRow != null ? (int?)srcRow.OriginalRowIndex : null;
            DstRowIndex = dstRow != null ? (int?)dstRow.OriginalRowIndex : null;
        }

        public ExcelCellDiff CreateCell(ExcelCell src, ExcelCell dst, int columnIndex, ExcelCellStatus status)
        {
            var cell = new ExcelCellDiff(columnIndex, Index, src, dst, status);
            Cells.Add(cell.ColumnIndex, cell);

            if (status != ExcelCellStatus.None)
                nonNoneCellCount++;

            return cell;
        }

        /// <summary>阶段 C：结构行不建格，仅记录该行原本会贡献的格数（用于摘要计数）。</summary>
        internal void MarkStructuralRow(int cellCount)
        {
            structuralCellCount = cellCount;
        }

        /// <summary>结构行原本的格数（非结构行为 0）；供按需枚举/快照使用。</summary>
        public int StructuralCellCount
        {
            get { return structuralCellCount; }
        }

        public bool IsModified()
        {
            return nonNoneCellCount > 0 || structuralCellCount > 0;
        }

        /// <summary>该行只存在于 dst（目标侧）。空行也按真实存在性判断，不再依赖格子状态。</summary>
        public bool IsAdded()
        {
            if (SrcRowIndex.HasValue || DstRowIndex.HasValue)
                return DstRowIndex.HasValue && !SrcRowIndex.HasValue;

            // 兼容未设置物理行号的手工构造场景
            return Cells.Count > 0 && Cells.All(c => c.Value.Status == ExcelCellStatus.Added);
        }

        /// <summary>该行只存在于 src。空行也按真实存在性判断，不再依赖格子状态。</summary>
        public bool IsRemoved()
        {
            if (SrcRowIndex.HasValue || DstRowIndex.HasValue)
                return SrcRowIndex.HasValue && !DstRowIndex.HasValue;

            // 兼容未设置物理行号的手工构造场景
            return Cells.Count > 0 && Cells.All(c => c.Value.Status == ExcelCellStatus.Removed);
        }

        public int ModifiedCellCount
        {
            get { return nonNoneCellCount + structuralCellCount; }
        }


        // TODO: Add row status field and implemnt UpdateStaus method.
    }
}
