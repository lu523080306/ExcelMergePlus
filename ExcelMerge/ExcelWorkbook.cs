using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using ICSharpCode.SharpZipLib.Zip;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace ExcelMerge
{
    public class ExcelWorkbook
    {
        public Dictionary<string, ExcelSheet> Sheets { get; private set; }

        public ExcelWorkbook()
        {
            Sheets = new Dictionary<string, ExcelSheet>();
        }

        public static ExcelWorkbook Create(string path, ExcelSheetReadConfig config)
        {
            var extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension == ".csv")
                return CreateFromCsv(path, config);

            if (extension == ".tsv")
                return CreateFromTsv(path, config);

            // 只读打开：NPOI 默认 READ_WRITE，关闭时会把整个包重压缩写回，害得“只是打开”也会改字节。
            var srcWb = WorkbookFileOpener.OpenReadOnly(path);
            var wb = new ExcelWorkbook();
            try
            {
                for (int i = 0; i < srcWb.NumberOfSheets; i++)
                {
                    var srcSheet = srcWb.GetSheetAt(i);
                    var sheet = ExcelSheet.Create(srcSheet, config);
                    sheet.Name = srcSheet.SheetName;
                    wb.Sheets.Add(srcSheet.SheetName, sheet);
                }
            }
            finally
            {
                // 释放 NPOI 底层文件句柄，否则对同一文件"读后再写"(apply)会报文件被占用
                ReleaseFileHandle(srcWb);
            }

            return wb;
        }

        /// <summary>
        /// 只读取指定 Sheet。xlsx/xlsm 优先走 ExcelDataReader 流式读取，不构造 NPOI DOM；
        /// 读取失败或 .xls 时回退到完整 NPOI 读取。
        /// </summary>
        public static ExcelSheet CreateSheetStreaming(
            string path, string sheetName, ExcelSheetReadConfig config)
        {
            bool usedStreaming;
            return CreateSheetStreaming(path, sheetName, config, out usedStreaming);
        }

        public static ExcelSheet CreateSheetStreaming(
            string path, string sheetName, ExcelSheetReadConfig config, out bool usedStreaming)
        {
            usedStreaming = false;
            var extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension == ".xlsx" || extension == ".xlsm" ||
                extension == ".xltx" || extension == ".xltm")
            {
                try
                {
                    var sheet = XlsxStreamReader.ReadSheet(path, sheetName, config);
                    usedStreaming = true;
                    return sheet;
                }
                catch
                {
                    // 非标准 xlsx / 加密包 / 形状解析失败 → 回退 NPOI
                }
            }

            var wb = Create(path, config);
            ExcelSheet fallback;
            if (wb.Sheets.TryGetValue(sheetName, out fallback))
                return fallback;

            throw new ArgumentException("找不到工作表: " + sheetName);
        }

        public static IEnumerable<string> GetSheetNames(string path)
        {
            var extension = Path.GetExtension(path).ToLowerInvariant();

            if (extension == ".csv" || extension == ".tsv")
                return new[] { Path.GetFileName(path) };

            // xlsx/xlsm：只读 xl/workbook.xml，不构造 NPOI DOM。
            // 这样打开文件后拿 Sheet 名不会先把整个工作簿完整读一遍。
            if (extension == ".xlsx" || extension == ".xlsm" || extension == ".xltx" || extension == ".xltm")
            {
                try
                {
                    var names = ReadXlsxSheetNames(path);
                    if (names.Count > 0)
                        return names;
                }
                catch
                {
                    // 非标准压缩包/加密包 → 回退到 NPOI
                }
            }

            // .xls 或非标准 xlsx：保持原来的 NPOI 读取方式。
            var fallback = new List<string>();
            var wb = WorkbookFileOpener.OpenReadOnly(path);
            try
            {
                for (int i = 0; i < wb.NumberOfSheets; i++)
                    fallback.Add(wb.GetSheetAt(i).SheetName);
            }
            finally
            {
                ReleaseFileHandle(wb);
            }

            return fallback;
        }

        /// <summary>
        /// 轻量读取 xlsx 的 Sheet 名：只解压 xl/workbook.xml 并解析 &lt;sheets&gt;/&lt;sheet name=...&gt;。
        /// 不创建 NPOI 工作簿，也不读取任何单元格数据。
        /// </summary>
        private static List<string> ReadXlsxSheetNames(string path)
        {
            var names = new List<string>();

            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipFile(fs))
            {
                ZipEntry entry = zip.GetEntry("xl/workbook.xml");
                if (entry == null)
                {
                    foreach (ZipEntry item in zip)
                    {
                        if (string.Equals(item.Name, "xl/workbook.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            entry = item;
                            break;
                        }
                    }
                }

                if (entry == null)
                    return names;

                using (var stream = zip.GetInputStream(entry))
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    var document = XDocument.Parse(reader.ReadToEnd());

                    // 兼容 transitional/strict 两套命名空间：按 LocalName 找 sheets/sheet。
                    var sheets = document.Descendants()
                        .FirstOrDefault(e => e.Name.LocalName == "sheets");
                    if (sheets == null)
                        return names;

                    foreach (var sheet in sheets.Elements().Where(e => e.Name.LocalName == "sheet"))
                    {
                        var name = (string)sheet.Attribute("name");
                        if (!string.IsNullOrEmpty(name))
                            names.Add(name);
                    }
                }
            }

            return names;
        }

        private static void ReleaseFileHandle(IWorkbook wb)
        {
            var xssf = wb as XSSFWorkbook;
            if (xssf == null)
                return;

            try { xssf.Package.Close(); } catch { }
        }

        private static ExcelWorkbook CreateFromCsv(string path, ExcelSheetReadConfig config)
        {
            var wb = new ExcelWorkbook();
            var sheet = ExcelSheet.CreateFromCsv(path, config);
            sheet.Name = Path.GetFileName(path);
            wb.Sheets.Add(Path.GetFileName(path), sheet);

            return wb;
        }

        private static ExcelWorkbook CreateFromTsv(string path, ExcelSheetReadConfig config)
        {
            var wb = new ExcelWorkbook();
            var sheet = ExcelSheet.CreateFromTsv(path, config);
            sheet.Name = Path.GetFileName(path);
            wb.Sheets.Add(Path.GetFileName(path), sheet);

            return wb;
        }
    }
}
