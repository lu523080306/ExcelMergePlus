using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using ICSharpCode.SharpZipLib.Zip;

namespace ExcelMerge
{
    /// <summary>
    /// 值级保存的定向写回：只重写目标 sheet 的 XML，不解析其余 Sheet，
    /// 避免 NPOI 全量打开并重新序列化整个工作簿。
    ///
    /// 只在 xlsx/xlsm 且目标行都存在时生效；任何不支持的结构（缺行、解析失败、
    /// 非 xlsx）都返回 Handled=false，由调用方安全回退到 NPOI。
    /// 公式格不会被覆盖（SkippedFormulaCellCount 计数）。
    /// </summary>
    internal static class XlsxValueWriter
    {
        public sealed class Result
        {
            public bool Handled;
            public int SkippedFormulaCellCount;
        }

        public static Result TryApply(string path, string sheetName, ICollection<CellChange> changes)
        {
            var result = new Result();
            var extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension != ".xlsx" && extension != ".xlsm" &&
                extension != ".xltx" && extension != ".xltm")
            {
                return result;
            }

            if (changes == null || changes.Count == 0)
            {
                result.Handled = true;
                return result;
            }

            var tmp = path + ".emtmp";
            try
            {
                var patchesByRow = new Dictionary<int, Dictionary<int, CellChange>>();
                foreach (var change in changes)
                {
                    if (change == null || change.Row < 0 || change.Column < 0)
                        return result;

                    Dictionary<int, CellChange> rowPatches;
                    if (!patchesByRow.TryGetValue(change.Row, out rowPatches))
                    {
                        rowPatches = new Dictionary<int, CellChange>();
                        patchesByRow[change.Row] = rowPatches;
                    }

                    rowPatches[change.Column] = change;
                }

                var entryPath = XlsxPackage.ResolveSheetEntryPath(path, sheetName);

                File.Copy(path, tmp, true);

                int skipped;
                HashSet<int> seenRows;
                var newXml = BuildSheetXml(tmp, entryPath, patchesByRow, out seenRows, out skipped);
                if (newXml == null)
                    return result;

                // 需要写入的行必须已经存在；缺行交给 NPOI（它负责创建/插入行）。
                foreach (var row in patchesByRow.Keys)
                {
                    if (!seenRows.Contains(row))
                        return result;
                }

                // Sheet XML 与包内原文逐字节相同 → 这次“改动”实际没落到任何格子。
                // 此时不动目标文件（连 mtime 都不变），SVN 等按字节比较的版本控制自然也不报“已修改”。
                if (ReplaceSheetEntry(tmp, entryPath, newXml))
                    ReplaceFile(tmp, path);

                result.Handled = true;
                result.SkippedFormulaCellCount = skipped;
                return result;
            }
            catch (Exception ex)
            {
                // 原文件仍在 → 安全回退 NPOI；原文件已丢失 → 抛出并指出备份位置，避免静默丢数据。
                if (!File.Exists(path))
                {
                    throw new IOException(
                        "写回失败且原文件已丢失，备份位于：" + path + ".embak", ex);
                }

                return result;
            }
            finally
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
        }

        private static byte[] BuildSheetXml(
            string zipPath,
            string entryPath,
            Dictionary<int, Dictionary<int, CellChange>> patchesByRow,
            out HashSet<int> seenRows,
            out int skipped)
        {
            seenRows = new HashSet<int>();
            skipped = 0;

            using (var fs = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var zip = new ZipFile(fs))
            {
                var entry = XlsxPackage.FindEntry(zip, entryPath);
                if (entry == null)
                    return null;

                using (var input = zip.GetInputStream(entry))
                using (var reader = XmlReader.Create(input, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    IgnoreComments = false,
                    IgnoreWhitespace = false,
                }))
                {
                    var output = new MemoryStream();
                    using (var writer = XmlWriter.Create(output, new XmlWriterSettings
                    {
                        Encoding = new UTF8Encoding(false),
                        OmitXmlDeclaration = false,
                        Indent = false,
                        CloseOutput = false,
                    }))
                    {
                        RewriteSheet(reader, writer, patchesByRow, seenRows, ref skipped);
                    }

                    return output.ToArray();
                }
            }
        }

        private static void RewriteSheet(
            XmlReader reader,
            XmlWriter writer,
            Dictionary<int, Dictionary<int, CellChange>> patchesByRow,
            HashSet<int> seenRows,
            ref int skipped)
        {
            var nextRow = 1;
            var positioned = false;
            var depth = 0;

            while (true)
            {
                if (!positioned && !reader.Read())
                    break;

                positioned = false;

                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                        if (IsSheetRow(reader))
                        {
                            var rowAttribute = reader.GetAttribute("r");
                            int rowNumber;
                            if (!int.TryParse(
                                    rowAttribute, NumberStyles.Integer, CultureInfo.InvariantCulture, out rowNumber) ||
                                rowNumber <= 0)
                            {
                                rowNumber = nextRow;
                            }

                            nextRow = rowNumber + 1;
                            var rowIndex = rowNumber - 1;

                            Dictionary<int, CellChange> rowPatches;
                            var rowElement = (XElement)XNode.ReadFrom(reader);
                            if (patchesByRow.TryGetValue(rowIndex, out rowPatches))
                            {
                                seenRows.Add(rowIndex);
                                ApplyRowPatches(rowElement, rowIndex, rowPatches, ref skipped);
                            }

                            rowElement.WriteTo(writer);
                            positioned = true; // ReadFrom 已经把 reader 推到下一节点
                            break;
                        }

                        writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                        CopyAttributes(reader, writer);
                        if (reader.IsEmptyElement)
                            writer.WriteEndElement();
                        else
                            depth++;
                        break;

                    case XmlNodeType.EndElement:
                        depth--;
                        writer.WriteEndElement();
                        break;

                    case XmlNodeType.Text:
                    case XmlNodeType.CDATA:
                        // 根元素之外的文本节点若直接写会在文档级报错；只在元素内写。
                        if (depth > 0)
                            writer.WriteString(reader.Value);
                        break;

                    case XmlNodeType.SignificantWhitespace:
                    case XmlNodeType.Whitespace:
                        // 忽略格式化空白：Indent=false 写出时无需保留，且根元素外的空白不能写。
                        break;

                    case XmlNodeType.Comment:
                        writer.WriteComment(reader.Value);
                        break;

                    case XmlNodeType.ProcessingInstruction:
                        writer.WriteProcessingInstruction(reader.Name, reader.Value);
                        break;
                }
            }
        }

        private static bool IsSheetRow(XmlReader reader)
        {
            return reader.LocalName == "row" &&
                   string.Equals(
                       reader.NamespaceURI, XlsxPackage.SpreadsheetNamespace, StringComparison.Ordinal);
        }

        private static void CopyAttributes(XmlReader reader, XmlWriter writer)
        {
            if (!reader.HasAttributes)
                return;

            while (reader.MoveToNextAttribute())
            {
                // 包括 xmlns 声明：mc:Ignorable 之类的属性依赖这些前缀声明，
                // XmlWriter 会识别并与 WriteStartElement 自动声明的命名空间合并。
                writer.WriteAttributeString(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
            }

            reader.MoveToElement();
        }

        private static void ApplyRowPatches(
            XElement row,
            int rowIndex,
            Dictionary<int, CellChange> patches,
            ref int skipped)
        {
            var pending = new Dictionary<int, CellChange>(patches);
            var nextColumn = 0;

            foreach (var cell in row.Elements().ToList())
            {
                if (cell.Name.LocalName != "c")
                    continue;

                var reference = (string)cell.Attribute("r");
                var column = string.IsNullOrEmpty(reference) ? nextColumn : XlsxPackage.ColumnFromRef(reference);
                if (column < 0)
                    column = nextColumn;
                nextColumn = column + 1;

                CellChange change;
                if (!pending.TryGetValue(column, out change))
                    continue;

                pending.Remove(column);

                // 公式格：保留公式本身，不写入来源值。
                if (cell.Elements().Any(e => e.Name.LocalName == "f"))
                {
                    skipped++;
                    continue;
                }

                if (string.IsNullOrEmpty(change.Value))
                {
                    // 写空 = 与来源对齐“无此格”，删除物理单元格。
                    cell.Remove();
                    continue;
                }

                WriteCellValue(cell, change.Value);
            }

            foreach (var pair in pending.OrderBy(p => p.Key))
            {
                if (string.IsNullOrEmpty(pair.Value.Value))
                    continue; // 目标没有该格、来源也是空 → 无需创建

                var cell = new XElement(
                    XName.Get("c", XlsxPackage.SpreadsheetNamespace),
                    new XAttribute("r", XlsxPackage.ToCellReference(rowIndex, pair.Key)));

                WriteCellValue(cell, pair.Value.Value);
                InsertCellInOrder(row, pair.Key, cell);
            }
        }

        internal static void WriteCellValue(XElement cell, string value)
        {
            var oldType = (string)cell.Attribute("t");
            var typeAttribute = cell.Attribute("t");
            if (typeAttribute != null)
                typeAttribute.Remove();

            cell.Nodes().Remove();

            double number;
            if ((string.IsNullOrEmpty(oldType) || oldType == "n") &&
                double.TryParse(value, NumberStyles.Float, CultureInfo.CurrentCulture, out number))
            {
                cell.Add(new XElement(
                    XName.Get("v", XlsxPackage.SpreadsheetNamespace),
                    number.ToString("R", CultureInfo.InvariantCulture)));
                return;
            }

            bool boolean;
            if (oldType == "b" && bool.TryParse(value, out boolean))
            {
                cell.SetAttributeValue("t", "b");
                cell.Add(new XElement(
                    XName.Get("v", XlsxPackage.SpreadsheetNamespace),
                    boolean ? "1" : "0"));
                return;
            }

            cell.SetAttributeValue("t", "inlineStr");

            var text = new XElement(XName.Get("t", XlsxPackage.SpreadsheetNamespace), value);
            if (value.Length > 0 &&
                (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1])))
            {
                text.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            }

            cell.Add(new XElement(XName.Get("is", XlsxPackage.SpreadsheetNamespace), text));
        }

        internal static string ReadCellText(XElement cell)
        {
            var ns = cell.Name.Namespace;
            var inline = cell.Element(ns + "is");
            if (inline != null)
                return inline.Value;

            var value = cell.Element(ns + "v");
            return value == null ? string.Empty : value.Value;
        }

        internal static void InsertCellInOrder(XElement row, int column, XElement newCell)
        {
            var nextColumn = 0;

            foreach (var cell in row.Elements().ToList())
            {
                if (cell.Name.LocalName != "c")
                    continue;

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

            // 行尾还有 extLst 时必须插在它前面。
            var extLst = row.Elements().FirstOrDefault(e => e.Name.LocalName == "extLst");
            if (extLst != null)
                extLst.AddBeforeSelf(newCell);
            else
                row.Add(newCell);
        }

        /// <returns>true 表示条目已被替换；false 表示内容逐字节相同、未做任何写入。</returns>
        internal static bool ReplaceSheetEntry(string zipPath, string entryPath, byte[] xmlBytes)
        {
            DateTime? originalTime = null;

            // 先只读比较：内容与原条目逐字节相同 → 不动文件（保持字节不变）。
            using (var fs = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                var entry = FindEntry(zip, entryPath);
                if (entry == null)
                    throw new InvalidDataException("找不到工作表 XML: " + entryPath);

                if (ContentEquals(entry, xmlBytes))
                    return false;

                originalTime = entry.LastWriteTime.DateTime;
            }

            // 用 .NET ZipArchive 的 Update 模式替换单个条目：未修改的条目保留其原始压缩数据，
            // 其它 sheet / 部件字节不变。老版 SharpZipLib 的 Update 在“同名条目替换”时会丢条目，故不用。
            using (var fs = new FileStream(zipPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Update))
            {
                var entry = FindEntry(zip, entryPath);
                if (entry == null)
                    throw new InvalidDataException("找不到工作表 XML: " + entryPath);

                entry.Delete();
                var newEntry = zip.CreateEntry(entryPath, CompressionLevel.Optimal);
                if (originalTime.HasValue)
                    newEntry.LastWriteTime = originalTime.Value;

                using (var stream = newEntry.Open())
                    stream.Write(xmlBytes, 0, xmlBytes.Length);
            }

            return true;
        }

        private static ZipArchiveEntry FindEntry(ZipArchive zip, string entryPath)
        {
            var entry = zip.GetEntry(entryPath);
            if (entry != null)
                return entry;

            foreach (var item in zip.Entries)
            {
                if (string.Equals(item.FullName, entryPath, StringComparison.OrdinalIgnoreCase))
                    return item;
            }

            return null;
        }

        private static bool ContentEquals(ZipArchiveEntry entry, byte[] bytes)
        {
            if (entry.Length != bytes.Length)
                return false;

            using (var stream = entry.Open())
            {
                var buffer = new byte[8192];
                var offset = 0;
                int read;
                while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    for (var i = 0; i < read; i++)
                    {
                        if (buffer[i] != bytes[offset + i])
                            return false;
                    }

                    offset += read;
                }

                return offset == bytes.Length;
            }
        }

        /// <summary>替换失败时尽量从备份恢复，避免原文件丢失。</summary>
        internal static void ReplaceFile(string source, string destination)
        {
            var backup = destination + ".embak";
            File.Copy(destination, backup, true);

            try
            {
                File.Delete(destination);
                File.Move(source, destination);
            }
            catch
            {
                try
                {
                    if (!File.Exists(destination))
                        File.Move(backup, destination);
                }
                catch
                {
                }

                throw;
            }
            finally
            {
                try
                {
                    // 只有原文件确实存在时才删备份；否则保留 .embak 供手工恢复。
                    if (File.Exists(destination) && File.Exists(backup))
                        File.Delete(backup);
                }
                catch
                {
                }
            }
        }
    }
}