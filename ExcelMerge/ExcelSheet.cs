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
            var rows = new SortedDictionary<int, ExcelRow>();
            var index = 0;
            foreach (var row in Rows.SkipWhile(r => r.Value.IsBlank()))
            {
                rows.Add(index, new ExcelRow(index, row.Value.OriginalRowIndex, row.Value.Cells));
                index++;
            }

            Rows = rows;
        }

        public void TrimFirstBlankColumns()
        {
            var columns = CreateColumns();
            var indices = columns.Select((v, i) => new { v, i }).TakeWhile(c => c.v.IsBlank()).Select(c => c.i);

            foreach (var i in indices)
                RemoveColumn(i);
        }

        public void TrimLastBlankRows()
        {
            var rows = new SortedDictionary<int, ExcelRow>();
            var index = 0;
            foreach (var row in Rows.Reverse().SkipWhile(r => r.Value.IsBlank()).Reverse())
            {
                rows.Add(index, new ExcelRow(index, row.Value.OriginalRowIndex, row.Value.Cells));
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
                if (row.Value.Cells.Count > column)
                    row.Value.Cells.RemoveAt(column);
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
        /// 按列结构把行内的格子对齐到统一列序：需要补位的一侧插入合成空格。
        /// 返回新的 ExcelRow 副本，不修改传入的 Sheet。
        /// </summary>
        private static List<ExcelRow> ShiftRowsForColumnStructure(
            IEnumerable<ExcelRow> rows,
            Dictionary<int, ExcelColumnStatus> columnStatusMap,
            ExcelColumnStatus shiftStatus)
        {
            var result = new List<ExcelRow>();

            foreach (var row in rows)
            {
                var shifted = new List<ExcelCell>(row.Cells.Count);
                var sourceIndex = 0;

                for (var index = 0; sourceIndex < row.Cells.Count; index++)
                {
                    ExcelColumnStatus status;
                    if (columnStatusMap.TryGetValue(index, out status) && status == shiftStatus)
                        shifted.Add(ExcelCell.EmptySynthetic);
                    else
                        shifted.Add(row.Cells[sourceIndex++]);
                }

                result.Add(ExcelRow.FromOwnedCells(row.Index, row.OriginalRowIndex, shifted));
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

            var columnCount = Rows.Max(r => r.Value.Cells.Count);
            var columns = new ExcelColumn[columnCount];
            foreach (var row in Rows)
            {
                var columnIndex = 0;
                foreach (var cell in row.Value.Cells)
                {
                    if (columns[columnIndex] == null)
                        columns[columnIndex] = new ExcelColumn();

                    columns[columnIndex].Cells.Add(cell);
                    columnIndex++;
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

        private static IEnumerable<Tuple<ExcelCell, ExcelCell>> EqualizeColumnCount(
            IEnumerable<ExcelCell> srcCells, IEnumerable<ExcelCell> dstCells, Dictionary<int, ExcelColumnStatus> columnStausMap)
        {
            var srcQueue = new Queue<ExcelCell>(srcCells);
            var dstQueue = new Queue<ExcelCell>(dstCells);
            foreach (var status in columnStausMap)
            {
                ExcelCell src = null;
                ExcelCell dst = null;

                if (srcQueue.Any()) src = srcQueue.Dequeue();
                if (dstQueue.Any()) dst = dstQueue.Dequeue();

                yield return Tuple.Create(src, dst);
            }
        }

        private static void DiffCellsCaseEqual(
            DiffResult<ExcelRow> result, ExcelSheetDiff sheetDiff,
            Dictionary<int, ExcelColumnStatus> columnStatusMap, ExcelSheetDiffConfig config)
        {
            var row = sheetDiff.CreateRow(
                ResolveOriginalRow(sheetDiff.SrcSheet, result.Obj1),
                ResolveOriginalRow(sheetDiff.DstSheet, result.Obj2));

            var equalizedCells = EqualizeColumnCount(result.Obj1.Cells, result.Obj2.Cells, columnStatusMap);
            var columnIndex = 0;
            foreach (var pair in equalizedCells)
            {
                var srcCell = pair.Item1;
                var dstCell = pair.Item2;

                if (srcCell != null && dstCell != null)
                {
                    var status = ValueComparison.AreEqual(srcCell.Value, dstCell.Value, config.IgnoreCase, config.IgnoreWhitespace) ? ExcelCellStatus.None : ExcelCellStatus.Modified;
                    if (columnStatusMap[columnIndex] == ExcelColumnStatus.Deleted)
                        status = ExcelCellStatus.Removed;
                    else if (columnStatusMap[columnIndex] == ExcelColumnStatus.Inserted)
                        status = ExcelCellStatus.Added;

                    // O2 阶段 B：等值格不建 ExcelCellDiff；按需读取走 ExcelSheetDiff.GetCellView。
                    if (status != ExcelCellStatus.None)
                        row.CreateCell(srcCell, dstCell, columnIndex, status);
                }
                else if (srcCell != null && dstCell == null)
                {
                    dstCell = new ExcelCell(string.Empty, srcCell.OriginalColumnIndex, result.Obj2.OriginalRowIndex, true);
                    row.CreateCell(srcCell, dstCell, columnIndex, ExcelCellStatus.Removed);
                }
                else if (srcCell == null && dstCell != null)
                {
                    srcCell = new ExcelCell(string.Empty, dstCell.OriginalColumnIndex, result.Obj1.OriginalRowIndex, true);
                    row.CreateCell(srcCell, dstCell, columnIndex, ExcelCellStatus.Added);
                }
                // 两侧都缺格：旧模型建的是 None 合成格，阶段 B 不再建（GetCellView 返回空值 None）。

                columnIndex++;
            }
        }

        private static void DiffCellsCaseDeleted(
            DiffResult<ExcelRow> result, ExcelSheetDiff sheetDiff, Dictionary<int, ExcelColumnStatus> columnStatusMap)
        {
            var row = sheetDiff.CreateRow(ResolveOriginalRow(sheetDiff.SrcSheet, result.Obj1), null);

            // O2 阶段 C：结构行不再逐格建 ExcelCellDiff，只记格数；按需读取走 GetCellView。
            row.MarkStructuralRow(result.Obj1.Cells.Count);
        }

        private static void DiffCellsCaseInserted(
            DiffResult<ExcelRow> result, ExcelSheetDiff sheetDiff, Dictionary<int, ExcelColumnStatus> columnStatusMap)
        {
            var row = sheetDiff.CreateRow(null, ResolveOriginalRow(sheetDiff.DstSheet, result.Obj2));

            // O2 阶段 C：结构行不再逐格建 ExcelCellDiff，只记格数；按需读取走 GetCellView。
            row.MarkStructuralRow(result.Obj2.Cells.Count);
        }
    }
}
