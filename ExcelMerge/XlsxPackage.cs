using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using ICSharpCode.SharpZipLib.Zip;

namespace ExcelMerge
{
    /// <summary>xlsx 包的公共定位逻辑：Sheet 名 → sheet XML 条目、列引用解析。</summary>
    internal static class XlsxPackage
    {
        public const string SpreadsheetNamespace =
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        public static string ResolveSheetEntryPath(string path, string sheetName)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipFile(fs))
            {
                var workbookEntry = FindEntry(zip, "xl/workbook.xml");
                if (workbookEntry == null)
                    throw new InvalidDataException("找不到 xl/workbook.xml");

                string relationshipId = null;
                using (var stream = zip.GetInputStream(workbookEntry))
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    var document = XDocument.Parse(reader.ReadToEnd());
                    var sheets = document.Descendants()
                        .FirstOrDefault(e => e.Name.LocalName == "sheets");
                    if (sheets == null)
                        throw new InvalidDataException("workbook.xml 缺少 sheets");

                    foreach (var sheet in sheets.Elements().Where(e => e.Name.LocalName == "sheet"))
                    {
                        var name = (string)sheet.Attribute("name");
                        if (!string.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase))
                            continue;

                        relationshipId = sheet.Attributes()
                            .Where(a => a.Name.LocalName == "id")
                            .Select(a => a.Value)
                            .FirstOrDefault();
                        break;
                    }
                }

                if (string.IsNullOrEmpty(relationshipId))
                    throw new InvalidDataException("找不到工作表关系: " + sheetName);

                var relsEntry = FindEntry(zip, "xl/_rels/workbook.xml.rels");
                if (relsEntry == null)
                    throw new InvalidDataException("找不到 xl/_rels/workbook.xml.rels");

                string target = null;
                using (var stream = zip.GetInputStream(relsEntry))
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    var document = XDocument.Parse(reader.ReadToEnd());
                    foreach (var rel in document.Descendants()
                        .Where(e => e.Name.LocalName == "Relationship"))
                    {
                        var id = (string)rel.Attribute("Id");
                        if (!string.Equals(id, relationshipId, StringComparison.Ordinal))
                            continue;

                        target = (string)rel.Attribute("Target");
                        break;
                    }
                }

                if (string.IsNullOrEmpty(target))
                    throw new InvalidDataException("找不到工作表路径: " + relationshipId);

                return ResolveZipPath("xl/", target);
            }
        }

        public static string ResolveZipPath(string baseDir, string target)
        {
            target = target.Replace('\\', '/');
            if (target.StartsWith("/"))
                return target.TrimStart('/');

            var parts = (baseDir + target).Split('/');
            var stack = new System.Collections.Generic.List<string>();
            foreach (var part in parts)
            {
                if (part.Length == 0 || part == ".")
                    continue;

                if (part == "..")
                {
                    if (stack.Count > 0)
                        stack.RemoveAt(stack.Count - 1);
                }
                else
                {
                    stack.Add(part);
                }
            }

            return string.Join("/", stack);
        }

        public static ZipEntry FindEntry(ZipFile zip, string entryPath)
        {
            var entry = zip.GetEntry(entryPath);
            if (entry != null)
                return entry;

            foreach (ZipEntry item in zip)
            {
                if (string.Equals(item.Name, entryPath, StringComparison.OrdinalIgnoreCase))
                    return item;
            }

            return null;
        }

        /// <summary>单元格引用里的列字母 → 0-based 列号；失败返回 -1。</summary>
        public static int ColumnFromRef(string reference)
        {
            if (string.IsNullOrEmpty(reference))
                return -1;

            var column = 0;
            var any = false;
            foreach (var ch in reference)
            {
                if (ch >= 'A' && ch <= 'Z')
                {
                    column = column * 26 + (ch - 'A' + 1);
                    any = true;
                }
                else if (ch >= 'a' && ch <= 'z')
                {
                    column = column * 26 + (ch - 'a' + 1);
                    any = true;
                }
                else
                {
                    break;
                }
            }

            return any ? column - 1 : -1;
        }

        /// <summary>0-based 行/列 → "D3" 形式引用。</summary>
        public static string ToCellReference(int row, int column)
        {
            return ColumnToLetters(column) + (row + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        public static string ColumnToLetters(int column)
        {
            var index = column + 1;
            var result = string.Empty;
            while (index > 0)
            {
                var rem = (index - 1) % 26;
                result = (char)('A' + rem) + result;
                index = (index - 1) / 26;
            }

            return result;
        }
    }
}