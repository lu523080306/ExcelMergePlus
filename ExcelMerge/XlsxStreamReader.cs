using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using ExcelDataReader;
using ICSharpCode.SharpZipLib.Zip;

namespace ExcelMerge
{
    /// <summary>
    /// xlsx 值级流式读取：
    ///   - ExcelDataReader 负责单元格值（数字/字符串/日期/布尔/公式缓存值）；
    ///   - SharpZipLib + XmlReader 只解析行/列“形状”（显式单元格引用），
    ///     用于把 ExcelDataReader 的“最大列数”裁回 NPOI 的“本行最后一格”语义，
    ///     避免短行被补齐后改变 diff 结果。
    /// </summary>
    internal static class XlsxStreamReader
    {
        public static ExcelSheet ReadSheet(string path, string sheetName, ExcelSheetReadConfig config)
        {
            var shape = ReadShape(path, sheetName);
            var rows = ReadValues(path, sheetName, shape);

            return ExcelSheet.CreateFromRows(rows, config);
        }

        private sealed class SheetShape
        {
            public int MaxRow = -1;
            public readonly Dictionary<int, int> CellCounts = new Dictionary<int, int>();
            // 公式格但没有 <v> 缓存：NPOI 默认读成 0，ExcelDataReader 返回 null。
            public readonly HashSet<long> UncachedFormulaCells = new HashSet<long>();
        }

        private static long MakeCellKey(int row, int column)
        {
            return ((long)row << 32) | (uint)column;
        }

        private static SheetShape ReadShape(string path, string sheetName)
        {
            var entryPath = XlsxPackage.ResolveSheetEntryPath(path, sheetName);
            var shape = new SheetShape();

            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipFile(fs))
            {
                var entry = XlsxPackage.FindEntry(zip, entryPath);
                if (entry == null)
                    throw new InvalidDataException("找不到工作表 XML: " + entryPath);

                using (var stream = zip.GetInputStream(entry))
                using (var reader = XmlReader.Create(
                    stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit }))
                {
                    var nextRow = 1;
                    var currentRow = -1;
                    var nextColumn = 0;
                    var currentColumn = -1;
                    var cellHasFormula = false;
                    var cellHasValue = false;

                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.EndElement)
                        {
                            if (reader.LocalName == "c")
                            {
                                if (currentRow >= 0 && currentColumn >= 0 &&
                                    cellHasFormula && !cellHasValue)
                                    shape.UncachedFormulaCells.Add(MakeCellKey(currentRow, currentColumn));

                                currentColumn = -1;
                                cellHasFormula = false;
                                cellHasValue = false;
                            }

                            continue;
                        }

                        if (reader.NodeType != XmlNodeType.Element)
                            continue;

                        if (reader.LocalName == "row")
                        {
                            var rowAttr = reader.GetAttribute("r");
                            int rowNumber;
                            if (!int.TryParse(rowAttr, out rowNumber) || rowNumber <= 0)
                                rowNumber = nextRow;

                            nextRow = rowNumber + 1;
                            currentRow = rowNumber - 1;
                            nextColumn = 0;

                            if (currentRow > shape.MaxRow)
                                shape.MaxRow = currentRow;
                            if (!shape.CellCounts.ContainsKey(currentRow))
                                shape.CellCounts[currentRow] = 0;
                        }
                        else if (reader.LocalName == "c" && currentRow >= 0)
                        {
                            var cellRef = reader.GetAttribute("r");
                            var column = string.IsNullOrEmpty(cellRef) ? nextColumn : XlsxPackage.ColumnFromRef(cellRef);
                            if (column < 0)
                                column = nextColumn;

                            nextColumn = column + 1;
                            currentColumn = column;
                            cellHasFormula = false;
                            cellHasValue = false;

                            int count;
                            shape.CellCounts.TryGetValue(currentRow, out count);
                            if (column + 1 > count)
                                shape.CellCounts[currentRow] = column + 1;
                        }
                        else if (reader.LocalName == "f" && currentColumn >= 0)
                        {
                            cellHasFormula = true;
                        }
                        else if (reader.LocalName == "v" && currentColumn >= 0)
                        {
                            cellHasValue = true;
                        }
                    }
                }
            }

            return shape;
        }

        private static List<ExcelRow> ReadValues(string path, string sheetName, SheetShape shape)
        {
            var rowCells = new Dictionary<int, List<string>>();
            var maxRow = shape.MaxRow;
            var pool = new StringPool();

            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = ExcelReaderFactory.CreateOpenXmlReader(fs))
            {
                var found = false;
                do
                {
                    if (string.Equals(reader.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        found = true;
                        break;
                    }
                }
                while (reader.NextResult());

                if (!found)
                    throw new InvalidDataException("找不到工作表: " + sheetName);

                while (reader.Read())
                {
                    var physicalRow = reader.Depth;
                    if (physicalRow > maxRow)
                        maxRow = physicalRow;

                    int cellCount;
                    if (!shape.CellCounts.TryGetValue(physicalRow, out cellCount))
                    {
                        // 形状解析缺失时保底：只要有非空值，就按当前 FieldCount 取。
                        cellCount = 0;
                        for (var c = 0; c < reader.FieldCount; c++)
                        {
                            if (reader.GetValue(c) != null)
                            {
                                cellCount = reader.FieldCount;
                                break;
                            }
                        }
                    }

                    // 值模型：只保存 string，空值保留 null，不再为每格创建 ExcelCell。
                    var cells = new List<string>(cellCount);
                    for (var c = 0; c < cellCount; c++)
                    {
                        var value = c < reader.FieldCount ? reader.GetValue(c) : null;
                        var text = pool.Intern(ToText(value));

                        // NPOI 对“公式但无缓存值”的数值结果默认读成 0；ExcelDataReader 返回 null。
                        if (string.IsNullOrEmpty(text) &&
                            shape.UncachedFormulaCells.Contains(MakeCellKey(physicalRow, c)))
                            text = "0";

                        cells.Add(string.IsNullOrEmpty(text) ? null : text);
                    }

                    rowCells[physicalRow] = cells;
                }
            }

            var rows = new List<ExcelRow>();
            for (var r = 0; r <= maxRow; r++)
            {
                List<string> cells;
                if (!rowCells.TryGetValue(r, out cells))
                    cells = new List<string>();

                rows.Add(ExcelRow.FromValues(r, r, cells));
            }

            return rows;
        }

        private static string ToText(object value)
        {
            if (value == null || value is DBNull)
                return string.Empty;

            return value.ToString();
        }
    }
}