using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using ICSharpCode.SharpZipLib.Zip;

namespace ExcelMerge
{
    /// <summary>
    /// 行列结构 + 值级的定向写回：在内存中解析目标 sheet 的 sheetData，
    /// 做行插入/删除、列插入/删除与单元格值写入，最后只重写目标 sheet 的 XML 条目，
    /// 其余 zip 条目原样复用（不整本重写，SVN diff 只体现目标 sheet）。
    ///
    /// 仅接管"纯数据表"：探测到合并单元格/公式/条件格式/数据验证/图表/表格/超链接等
    /// 引用型结构时由 ExcelWriteTarget.Create 回退 NPOI。
    /// 列增删只搬移单元格 r 引用（不搬列宽/样式），语义与 NpoiWriteTarget 的列搬移一致。
    /// </summary>
    internal sealed class XlsxSheetXmlTarget : ExcelWriteTarget
    {
        private readonly string path;
        private readonly string entryPath;
        private readonly XDocument document;
        private readonly XElement sheetData;
        private readonly XNamespace ns = XlsxPackage.SpreadsheetNamespace;

        // key = 0-based 物理行号（即 <row r> - 1），保持与 NpoiWriteTarget 的活坐标语义一致。
        private readonly SortedDictionary<int, XElement> rows = new SortedDictionary<int, XElement>();

        public XlsxSheetXmlTarget(string path, string sheetName)
        {
            this.path = path;
            entryPath = XlsxPackage.ResolveSheetEntryPath(path, sheetName);

            // 读取并解析目标 sheet XML。
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var zip = new ZipFile(fs))
            {
                var entry = XlsxPackage.FindEntry(zip, entryPath);
                if (entry == null)
                    throw new InvalidDataException("找不到工作表 XML: " + entryPath);

                using (var stream = zip.GetInputStream(entry))
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    document = XDocument.Parse(reader.ReadToEnd(), LoadOptions.PreserveWhitespace);
                }
            }

            sheetData = document.Descendants()
                .FirstOrDefault(e => e.Name.LocalName == "sheetData");
            if (sheetData == null)
                throw new InvalidDataException("工作表缺少 sheetData");

            foreach (var row in sheetData.Elements().Where(e => e.Name.LocalName == "row").ToList())
            {
                var index = RowIndex(row, rows.Count == 0 ? 0 : rows.Keys.Max() + 1);
                rows[index] = row;
                row.Attribute("r")?.SetValue((index + 1).ToString(CultureInfo.InvariantCulture));
            }
        }

        public override int RowCount
        {
            get { return rows.Count == 0 ? 0 : rows.Keys.Max() + 1; }
        }

        public override string GetCellValue(int row, int column)
        {
            XElement rowElement;
            if (!rows.TryGetValue(row, out rowElement))
                return string.Empty;

            var cell = FindCell(rowElement, column);
            return cell == null ? string.Empty : XlsxValueWriter.ReadCellText(cell);
        }

        public override void SetCellValue(int row, int column, string value)
        {
            XElement rowElement;
            if (!rows.TryGetValue(row, out rowElement))
            {
                if (string.IsNullOrEmpty(value))
                    return;
                rowElement = CreateRow(row);
            }

            var cell = FindCell(rowElement, column);

            if (string.IsNullOrEmpty(value))
            {
                if (cell != null)
                    cell.Remove();
                return;
            }

            if (cell == null)
            {
                cell = new XElement(ns + "c", new XAttribute("r", XlsxPackage.ToCellReference(row, column)));
                InsertCellInOrder(rowElement, column, cell);
            }

            XlsxValueWriter.WriteCellValue(cell, value);
        }

        public override void InsertRow(int rowIndex, IReadOnlyList<string> values)
        {
            ShiftRows(rowIndex, 1);
            var rowElement = CreateRow(rowIndex);

            for (var i = 0; i < values.Count; i++)
            {
                if (string.IsNullOrEmpty(values[i]))
                    continue;

                var cell = new XElement(ns + "c", new XAttribute("r", XlsxPackage.ToCellReference(rowIndex, i)));
                XlsxValueWriter.WriteCellValue(cell, values[i]);
                rowElement.Add(cell);
            }
        }

        public override void DeleteRow(int rowIndex)
        {
            XElement removed;
            if (rows.TryGetValue(rowIndex, out removed))
            {
                removed.Remove();
                rows.Remove(rowIndex);
            }

            ShiftRows(rowIndex + 1, -1);
        }

        public override void InsertColumn(int columnIndex)
        {
            if (columnIndex < 0)
                throw new ArgumentOutOfRangeException("columnIndex");

            // 插入空列：列号 >= columnIndex 的单元格整体右移，原位置留空给调用方写值。
            foreach (var pair in rows.ToList())
                ShiftRowCells(pair.Key, pair.Value, columnIndex, 1);
        }

        public override void DeleteColumn(int columnIndex)
        {
            if (columnIndex < 0)
                throw new ArgumentOutOfRangeException("columnIndex");

            // 删除该列并把右侧单元格整体左移；与 NpoiWriteTarget 的逐格搬移语义一致。
            foreach (var pair in rows.ToList())
                ShiftRowCells(pair.Key, pair.Value, columnIndex, -1);
        }

        /// <summary>
        /// 搬移一行内的单元格列引用：delta=+1 把列号 >= fromColumn 的格右移一格；
        /// delta=-1 删除 fromColumn 列并把列号 > fromColumn 的格左移一格。
        /// 只改 &lt;c r&gt; 引用，不搬样式/列宽（与 NPOI 路径一致）。
        /// </summary>
        private void ShiftRowCells(int rowIndex, XElement rowElement, int fromColumn, int delta)
        {
            var cells = rowElement.Elements().Where(e => e.Name.LocalName == "c").ToList();
            if (cells.Count == 0)
                return;

            var nextColumn = 0;
            foreach (var cell in cells)
            {
                var reference = (string)cell.Attribute("r");
                var column = string.IsNullOrEmpty(reference) ? nextColumn : XlsxPackage.ColumnFromRef(reference);
                if (column < 0)
                    column = nextColumn;
                nextColumn = column + 1;

                if (delta > 0)
                {
                    var newColumn = column >= fromColumn ? column + 1 : column;
                    if (newColumn != column || string.IsNullOrEmpty(reference))
                        SetCellColumn(cell, rowIndex, newColumn);
                    continue;
                }

                if (column == fromColumn)
                {
                    cell.Remove();
                    continue;
                }

                var shifted = column > fromColumn ? column - 1 : column;
                if (shifted != column || string.IsNullOrEmpty(reference))
                    SetCellColumn(cell, rowIndex, shifted);
            }

            // 列布局已变化：行级 spans 提示不再准确，交给 Excel 按实际格子重算。
            var spans = rowElement.Attribute("spans");
            if (spans != null)
                spans.Remove();
        }

        private static void SetCellColumn(XElement cell, int rowIndex, int column)
        {
            cell.SetAttributeValue("r", XlsxPackage.ToCellReference(rowIndex, column));
        }

        public override void Save()
        {
            RebuildSheetData();
            UpdateDimension();

            var tmp = path + ".emtmp";
            try
            {
                File.Copy(path, tmp, true);

                byte[] xmlBytes;
                using (var output = new MemoryStream())
                {
                    var settings = new XmlWriterSettings
                    {
                        Encoding = new UTF8Encoding(false),
                        OmitXmlDeclaration = false,
                        Indent = false,
                        CloseOutput = false,
                    };
                    using (var writer = XmlWriter.Create(output, settings))
                        document.Save(writer);
                    xmlBytes = output.ToArray();
                }

                // 复用值级写回：只替换目标条目；内容相同则不动文件。
                if (XlsxValueWriter.ReplaceSheetEntry(tmp, entryPath, xmlBytes))
                    XlsxValueWriter.ReplaceFile(tmp, path);
            }
            finally
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
        }

        private static int RowIndex(XElement row, int fallback)
        {
            var attribute = (string)row.Attribute("r");
            int rowNumber;
            if (!string.IsNullOrEmpty(attribute) &&
                int.TryParse(attribute, NumberStyles.Integer, CultureInfo.InvariantCulture, out rowNumber) &&
                rowNumber > 0)
            {
                return rowNumber - 1;
            }

            return fallback;
        }

        /// <summary>把 key >= from 的行整体上下移动 delta（delta=+1 下移 / -1 上移）。</summary>
        private void ShiftRows(int from, int delta)
        {
            var affected = rows.Keys.Where(k => k >= from).OrderBy(k => k).ToList();
            if (delta > 0)
                affected.Reverse(); // 从大到小移动，避免键覆盖

            foreach (var key in affected)
            {
                var element = rows[key];
                var newKey = key + delta;
                rows.Remove(key);
                rows[newKey] = element;
                element.Attribute("r")?.SetValue((newKey + 1).ToString(CultureInfo.InvariantCulture));
            }
        }

        private XElement CreateRow(int rowIndex)
        {
            var row = new XElement(ns + "row", new XAttribute("r", (rowIndex + 1).ToString(CultureInfo.InvariantCulture)));
            rows[rowIndex] = row;
            return row;
        }

        /// <summary>按 key 顺序重建 sheetData 的行序列，并把每行 r 统一写为 key+1。</summary>
        private void RebuildSheetData()
        {
            var ordered = rows.OrderBy(p => p.Key).ToList();
            sheetData.Elements().Where(e => e.Name.LocalName == "row").Remove();
            foreach (var pair in ordered)
            {
                pair.Value.SetAttributeValue("r", (pair.Key + 1).ToString(CultureInfo.InvariantCulture));
                sheetData.Add(pair.Value);
            }
        }

        private XElement FindCell(XElement row, int column)
        {
            var nextColumn = 0;
            foreach (var cell in row.Elements().Where(e => e.Name.LocalName == "c"))
            {
                var reference = (string)cell.Attribute("r");
                var cellColumn = string.IsNullOrEmpty(reference) ? nextColumn : XlsxPackage.ColumnFromRef(reference);
                if (cellColumn < 0)
                    cellColumn = nextColumn;
                nextColumn = cellColumn + 1;

                if (cellColumn == column)
                    return cell;
            }

            return null;
        }

        private void InsertCellInOrder(XElement row, int column, XElement newCell)
        {
            var nextColumn = 0;
            foreach (var cell in row.Elements().Where(e => e.Name.LocalName == "c").ToList())
            {
                var reference = (string)cell.Attribute("r");
                var existing = string.IsNullOrEmpty(reference) ? nextColumn : XlsxPackage.ColumnFromRef(reference);
                if (existing < 0)
                    existing = nextColumn;
                nextColumn = existing + 1;

                if (existing > column)
                {
                    cell.AddBeforeSelf(newCell);
                    return;
                }
            }

            row.Add(newCell);
        }

        private void UpdateDimension()
        {
            var dimension = document.Descendants().FirstOrDefault(e => e.Name.LocalName == "dimension");
            if (dimension == null || rows.Count == 0)
                return;

            var maxRow = rows.Keys.Max() + 1;
            var maxColumn = -1;
            foreach (var row in rows.Values)
            {
                foreach (var cell in row.Elements().Where(e => e.Name.LocalName == "c"))
                {
                    var reference = (string)cell.Attribute("r");
                    if (!string.IsNullOrEmpty(reference))
                        maxColumn = Math.Max(maxColumn, XlsxPackage.ColumnFromRef(reference));
                }
            }

            if (maxColumn < 0)
                maxColumn = 0;

            dimension.SetAttributeValue("ref", "A1:" + XlsxPackage.ToCellReference(maxRow - 1, maxColumn));
        }

        /// <summary>
        /// 探测目标 sheet 是否为可安全做 XML 结构编辑的「纯数据表」。
        /// 含合并单元格/公式/条件格式/数据验证/图表/表格/超链接等引用型结构时返回 false（回退 NPOI）。
        /// </summary>
        internal static bool CanUseXml(string path, string sheetName)
        {
            var extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension != ".xlsx" && extension != ".xlsm" &&
                extension != ".xltx" && extension != ".xltm")
            {
                return false;
            }

            try
            {
                var entryPath = XlsxPackage.ResolveSheetEntryPath(path, sheetName);
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var zip = new ZipFile(fs))
                {
                    var entry = XlsxPackage.FindEntry(zip, entryPath);
                    if (entry == null)
                        return false;

                    using (var stream = zip.GetInputStream(entry))
                    using (var reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        var document = XDocument.Parse(reader.ReadToEnd());
                        foreach (var element in document.Descendants())
                        {
                            switch (element.Name.LocalName)
                            {
                                case "mergeCells":
                                case "conditionalFormatting":
                                case "dataValidations":
                                case "autoFilter":
                                case "hyperlinks":
                                case "drawing":
                                case "legacyDrawing":
                                case "tableParts":
                                case "oleObjects":
                                case "f": // 单元格/共享/数组公式
                                    return false;
                            }
                        }

                        return true;
                    }
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
