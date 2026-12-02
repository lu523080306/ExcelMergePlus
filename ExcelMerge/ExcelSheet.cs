using System;
using System.Collections.Generic;
using System.Linq;
using NPOI.SS.UserModel;
using NetDiff;
using SKCore.Collection;

namespace ExcelMerge
{
    public class ExcelSheet
    {
        public string Name { get; set; }
        public SortedDictionary<int, ExcelRow> Rows { get; private set; }

        public ExcelSheet()
        {
            Rows = new SortedDictionary<int, ExcelRow>();
        }

        public static ExcelSheet Create(ISheet srcSheet, ExcelSheetReadConfig config)
        {
            var rows = ExcelReader.Read(srcSheet);

            return CreateSheet(rows, config);
        }

        public static ExcelSheet CreateFromCsv(string path, ExcelSheetReadConfig config)
        {
            var rows = CsvReader.Read(path);

            return CreateSheet(rows, config);
        }

        public static ExcelSheet CreateFromTsv(string path, ExcelSheetReadConfig config)
        {
            var rows = TsvReader.Read(path);

            return CreateSheet(rows, config);
        }

        private static ExcelSheet CreateSheet(IEnumerable<ExcelRow> rows, ExcelSheetReadConfig config)
        {
            var sheet = CreateSheet(rows);

            if (config.TrimFirstBlankRows)
                sheet.TrimFirstBlankRows();

            if (config.TrimFirstBlankColumns)
                sheet.TrimFirstBlankColumns();

            if (config.TrimLastBlankRows)
                sheet.TrimLastBlankRows();

            if (config.TrimLastBlankColumns)
                sheet.TrimLastBlankColumns();

            return sheet;
        }

        /// <summary>供流式读取器使用：从已构造的 ExcelRow 序列生成工作表并应用读取配置。</summary>
        internal static ExcelSheet CreateFromRows(IEnumerable<ExcelRow> rows, ExcelSheetReadConfig config)
        {
            return CreateSheet(rows, config);
        }

        public void TrimFirstBlankRows()
        {
            if (!Rows.Values.TakeWhile(r => r.IsBlank()).Any())
                return;

            var rows = new SortedDictionary<int, ExcelRow>();
            var index = 0;
            foreach (var row in Rows.SkipWhile(r => r.Value.IsBlank()))
            {
                rows.Add(index, row.Value.CloneWithIndex(index));
                index++;
            }

            Rows = rows;
        }

        public void TrimFirstBlankColumns()
        {
            // 逐次移除第 0 列：用原始索引升序调用 RemoveColumn 会在第一次删除后错位。
            var blankCount = CreateColumns().TakeWhile(c => c.IsBlank()).Count();
            for (var i = 0; i < blankCount; i++)
                RemoveColumn(0);
        }

        public void TrimLastBlankRows()
        {
            if (!Rows.Values.Reverse().TakeWhile(r => r.IsBlank()).Any())
                return;

            var rows = new SortedDictionary<int, ExcelRow>();
            var index = 0;
            foreach (var row in Rows.Reverse().SkipWhile(r => r.Value.IsBlank()).Reverse())
            {
                rows.Add(index, row.Value.CloneWithIndex(index));
                index++;
            }

            Rows = rows;
        }

        public void TrimLastBlankColumns()
        {
            var columns = CreateColumns();
            var indices = columns.Select((v, i) => new { v, i }).Reverse().TakeWhile(c => c.v.IsBlank()).Select(c => c.i);

            foreach (var i in indices)
                RemoveColumn(i);
        }

        public void RemoveColumn(int column)
        {
            foreach (var row in Rows)
            {
                if (row.Value.CellCount > column)
                    row.Value.RemoveColumn(column);
            }
        }

        private static ExcelSheet CreateSheet(IEnumerable<ExcelRow> rows)
        {
            var sheet = new ExcelSheet();
            foreach (var row in rows)
            {
                sheet.Rows.Add(row.Index, row);
            }

            return sheet;
        }

        public static ExcelSheetDiff Diff(ExcelSheet src, ExcelSheet dst, ExcelSheetDiffConfig config)
        {
            var srcColumns = src.CreateColumns();
            var dstColumns = dst.CreateColumns();
            var columnStatusMap = CreateColumnStatusMap(srcColumns, dstColumns, config);

            var option = new DiffOption<ExcelRow>();
            option.EqualityComparer =
                new RowComparer(
                    new HashSet<int>(columnStatusMap.Where(i => i.Value != ExcelColumnStatus.None).Select(i => i.Key)),
                    config.IgnoreCase,
                    config.IgnoreWhitespace);

            // 不再原地改写 ExcelSheet.Rows：构建列对齐后的行副本。
            // 这样同一份已读取的 Sheet 可以安全复用于多次 diff（切换 Sheet 缓存）。
            var srcRows = ShiftRowsForColumnStructure(
                src.Rows.Values, columnStatusMap, ExcelColumnStatus.Inserted);
            var dstRows = ShiftRowsForColumnStructure(
                dst.Rows.Values, columnStatusMap, ExcelColumnStatus.Deleted);

            var r = DiffUtil.Diff(srcRows, dstRows, option);
            r = DiffUtil.Order(r, DiffOrderType.LazyDeleteFirst);
            var resultArray = DiffUtil.OptimizeCaseDeletedFirst(r).ToArray();

            var sheetDiff = new ExcelSheetDiff();
            sheetDiff.SrcSheet = src;
            sheetDiff.DstSheet = dst;
            sheetDiff.ColumnStatusMap = columnStatusMap;
            sheetDiff.SetColumnLayout(columnStatusMap);
            DiffCells(resultArray, sheetDiff, columnStatusMap, config);

            return sheetDiff;
        }

        /// <summary>
        /// 取列平移前的原始行：对齐副本只改了 Cells，Index 与原始行一致。
        /// 找不到时回退到传入行，保持手工构造/异常输入下的旧行为。
        /// </summary>
        private static ExcelRow ResolveOriginalRow(ExcelSheet sheet, ExcelRow alignedRow)
        {
            if (alignedRow == null)
                return null;

            if (sheet != null)
            {
                ExcelRow original;
                if (sheet.Rows.TryGetValue(alignedRow.Index, out original))
                    return original;
            }

            return alignedRow;
        }

        /// <summary>
        /// 按列结构把行内值对齐到统一列序：结构列/行宽不足的列标记为“不存在”，空值仍是“存在但为空”。
        /// 返回新的 ExcelRow 副本，不修改传入的 Sheet。
        /// </summary>
        private static List<ExcelRow> ShiftRowsForColumnStructure(
            IEnumerable<ExcelRow> rows,
            Dictionary<int, ExcelColumnStatus> columnStatusMap,
            ExcelColumnStatus shiftStatus)
        {
            var result = new List<ExcelRow>();
            var alignedCount = columnStatusMap.Count;

            foreach (var row in rows)
            {
                var shifted = new List<string>(alignedCount);
                var slots = new bool[alignedCount];
                var sourceIndex = 0;

                for (var index = 0; index < alignedCount; index++)
                {
                    ExcelColumnStatus status;
                    if (columnStatusMap.TryGetValue(index, out status) && status == shiftStatus)
                    {
                        shifted.Add(null);
                        slots[index] = false;
                        continue;
                    }

                    var hasSlot = sourceIndex < row.CellCount;
                    shifted.Add(hasSlot ? row.GetValue(sourceIndex) : null);
                    slots[index] = hasSlot;
                    sourceIndex++;
                }

                // 对齐副本同样裁掉尾部不存在的列：旧模型的对齐列表长度就是“最后一个存在的列 + 1”，
                // 保留尾部 false 槽位只会让行比较按对齐宽度全量扫描。
                var last = slots.Length - 1;
                while (last >= 0 && !slots[last])
                    last--;

                if (last < slots.Length - 1)
                {
                    shifted.RemoveRange(last + 1, slots.Length - last - 1);
                    Array.Resize(ref slots, last + 1);
                }

                var hasMissingSlot = false;
                for (var i = 0; i < slots.Length; i++)
                {
                    if (!slots[i])
                    {
                        hasMissingSlot = true;
                        break;
                    }
                }

                result.Add(ExcelRow.FromAlignedValues(
                    row.Index, row.OriginalRowIndex, shifted, hasMissingSlot ? slots : null));
            }

            return result;
        }

        private static Dictionary<int, ExcelColumnStatus> CreateColumnStatusMap(
            IEnumerable<ExcelColumn> srcColumns, IEnumerable<ExcelColumn> dstColumns, ExcelSheetDiffConfig config)
        {
            var option = new DiffOption<ExcelColumn>();

            if (config.SrcHeaderIndex >= 0)
            {
                option.EqualityComparer = new HeaderComparer(config.IgnoreCase, config.IgnoreWhitespace);
                foreach (var sc in srcColumns)
                    sc.HeaderIndex = config.SrcHeaderIndex;
            }

            if (config.DstHeaderIndex >= 0)
            {
                foreach (var dc in dstColumns)
                    dc.HeaderIndex = config.DstHeaderIndex;
            }

            var results = DiffUtil.Diff(srcColumns, dstColumns, option);
            results = DiffUtil.Order(results, DiffOrderType.LazyDeleteFirst);
            results = DiffUtil.OptimizeCaseDeletedFirst(results);
            var ret = new Dictionary<int, ExcelColumnStatus>();
            var columnIndex = 0;
            foreach (var result in results)
            {
                var status = ExcelColumnStatus.None;
                if (result.Status == DiffStatus.Deleted)
                    status = ExcelColumnStatus.Deleted;
                else if (result.Status == DiffStatus.Inserted)
                    status = ExcelColumnStatus.Inserted;

                ret.Add(columnIndex, status);
                columnIndex++;
            }

            return ret;
        }

        private IEnumerable<ExcelColumn> CreateColumns()
        {
            if (!Rows.Any())
                return Enumerable.Empty<ExcelColumn>();

            var columnCount = Rows.Max(r => r.Value.CellCount);
            var columns = new ExcelColumn[columnCount];
            foreach (var row in Rows)
            {
                // 行比最大列数短时补 null，保证列内下标与行号一致（HeaderIndex 依赖该口径）。
                for (var columnIndex = 0; columnIndex < columnCount; columnIndex++)
                {
                    if (columns[columnIndex] == null)
                        columns[columnIndex] = new ExcelColumn();

                    columns[columnIndex].Values.Add(
                        row.Value.HasSlot(columnIndex) ? row.Value.GetValue(columnIndex) : null);
                }
            }

            return columns.AsEnumerable();
        }

        private static void DiffCells(
            IEnumerable<DiffResult<ExcelRow>> results, ExcelSheetDiff sheetDiff,
            Dictionary<int, ExcelColumnStatus> columnStatusMap, ExcelSheetDiffConfig config)
        {
            foreach (var result in results)
            {
                switch (result.Status)
                {
                    case DiffStatus.Equal:
                        DiffCellsCaseEqual(result, sheetDiff, columnStatusMap, config);
                        break;
                    case DiffStatus.Modified:
                        DiffCellsCaseEqual(result, sheetDiff, columnStatusMap, config);
                        break;
                    case DiffStatus.Deleted:
                        DiffCellsCaseDeleted(result, sheetDiff, columnStatusMap);
                        break;
                    case DiffStatus.Inserted:
                        DiffCellsCaseInserted(result, sheetDiff, columnStatusMap);
                        break;
                }
            }
        }

        private static void DiffCellsCaseEqual(
            DiffResult<ExcelRow> result, ExcelSheetDiff sheetDiff,
            Dictionary<int, ExcelColumnStatus> columnStatusMap, ExcelSheetDiffConfig config)
        {
            var srcOriginal = ResolveOriginalRow(sheetDiff.SrcSheet, result.Obj1);
            var dstOriginal = ResolveOriginalRow(sheetDiff.DstSheet, result.Obj2);
            var row = sheetDiff.CreateRow(srcOriginal, dstOriginal);

            for (var columnIndex = 0; columnIndex < columnStatusMap.Count; columnIndex++)
            {
                var srcHasSlot = result.Obj1.HasSlot(columnIndex);
                var dstHasSlot = result.Obj2.HasSlot(columnIndex);
                if (!srcHasSlot && !dstHasSlot)
                    continue;

                var srcValue = srcHasSlot ? result.Obj1.GetValue(columnIndex) : null;
                var dstValue = dstHasSlot ? result.Obj2.GetValue(columnIndex) : null;

                ExcelCellStatus status;
                if (srcHasSlot && dstHasSlot)
                {
                    status = ValueComparison.AreEqual(
                        srcValue ?? string.Empty,
                        dstValue ?? string.Empty,
                        config.IgnoreCase,
                        config.IgnoreWhitespace)
                        ? ExcelCellStatus.None
                        : ExcelCellStatus.Modified;
                }
                else if (srcHasSlot)
                {
                    // 目标行没有这一列：与旧模型“源侧有空格、目标侧缺格”的口径一致，记为 Removed。
                    status = ExcelCellStatus.Removed;
                }
                else
                {
                    status = ExcelCellStatus.Added;
                }

                ExcelColumnStatus columnStatus;
                var hasColumnStatus = columnStatusMap.TryGetValue(columnIndex, out columnStatus);
                if (hasColumnStatus && columnStatus == ExcelColumnStatus.Deleted)
                    status = ExcelCellStatus.Removed;
                else if (hasColumnStatus && columnStatus == ExcelColumnStatus.Inserted)
                    status = ExcelCellStatus.Added;

                // 结构列的空值格没有可同步的内容；不建 diff，避免把空值写到不相关的列。
                if (status == ExcelCellStatus.Added &&
                    hasColumnStatus && columnStatus == ExcelColumnStatus.Inserted && dstValue == null)
                    continue;
                if (status == ExcelCellStatus.Removed &&
                    hasColumnStatus && columnStatus == ExcelColumnStatus.Deleted && srcValue == null)
                    continue;

                // O2 阶段 B：等值格不建 ExcelCellDiff；按需读取走 ExcelSheetDiff.GetCellView。
                if (status == ExcelCellStatus.None)
                    continue;

                // 值模型：只有差异格才创建 ExcelCell（稀疏），等值行/等值格不产生对象。
                var srcColumn = srcHasSlot
                    ? GetPhysicalColumn(srcOriginal, sheetDiff.SrcCellIndexByAlignedColumn, columnIndex)
                    : -1;
                var dstColumn = dstHasSlot
                    ? GetPhysicalColumn(dstOriginal, sheetDiff.DstCellIndexByAlignedColumn, columnIndex)
                    : -1;

                var srcCell = srcHasSlot
                    ? new ExcelCell(srcValue ?? string.Empty, srcColumn,
                        srcOriginal != null ? srcOriginal.OriginalRowIndex : result.Obj1.OriginalRowIndex)
                    : new ExcelCell(string.Empty,
                        dstColumn >= 0 ? dstColumn : columnIndex,
                        result.Obj1 != null ? result.Obj1.OriginalRowIndex : 0,
                        true);

                var dstCell = dstHasSlot
                    ? new ExcelCell(dstValue ?? string.Empty, dstColumn,
                        dstOriginal != null ? dstOriginal.OriginalRowIndex : result.Obj2.OriginalRowIndex)
                    : new ExcelCell(string.Empty,
                        srcColumn >= 0 ? srcColumn : columnIndex,
                        result.Obj2 != null ? result.Obj2.OriginalRowIndex : 0,
                        true);

                row.CreateCell(srcCell, dstCell, columnIndex, status);
            }
        }

        /// <summary>对齐列 → 该侧原始行的物理列；映射缺失时退回对齐列号。</summary>
        private static int GetPhysicalColumn(ExcelRow originalRow, int[] cellIndexMap, int alignedColumn)
        {
            var cellIndex = cellIndexMap != null && alignedColumn < cellIndexMap.Length
                ? cellIndexMap[alignedColumn]
                : alignedColumn;

            if (cellIndex < 0)
                return alignedColumn;

            return originalRow != null ? originalRow.GetPhysicalColumn(cellIndex) : cellIndex;
        }

        private static void DiffCellsCaseDeleted(
            DiffResult<ExcelRow> result, ExcelSheetDiff sheetDiff, Dictionary<int, ExcelColumnStatus> columnStatusMap)
        {
            var row = sheetDiff.CreateRow(ResolveOriginalRow(sheetDiff.SrcSheet, result.Obj1), null);

            // O2 阶段 C：结构行不再逐格建 ExcelCellDiff，只记格数；按需读取走 GetCellView。
            row.MarkStructuralRow(result.Obj1.CellCount);
        }

        private static void DiffCellsCaseInserted(
            DiffResult<ExcelRow> result, ExcelSheetDiff sheetDiff, Dictionary<int, ExcelColumnStatus> columnStatusMap)
        {
            var row = sheetDiff.CreateRow(null, ResolveOriginalRow(sheetDiff.DstSheet, result.Obj2));

            // O2 阶段 C：结构行不再逐格建 ExcelCellDiff，只记格数；按需读取走 GetCellView。
            row.MarkStructuralRow(result.Obj2.CellCount);
        }
    }
}
