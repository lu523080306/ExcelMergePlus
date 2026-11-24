using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using ExcelMerge;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

/// <summary>
/// P4：值级保存的定向 XML 写回。
///   - 字符串/数字/布尔/新格/删格都写对；公式格不覆盖并计数；
///   - 缺行时回退 NPOI；
///   - 大表（NpcL）定向写回的耗时对照。
/// 用法：XlsxDirectWriteProbe.exe [bigFile] [sheetName]
/// </summary>
internal static class XlsxDirectWriteProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static string CreateSmallWorkbook()
    {
        var path = Path.Combine(Path.GetTempPath(), "em_direct_" + Guid.NewGuid().ToString("N") + ".xlsx");
        var wb = new XSSFWorkbook();
        try
        {
            var sheet = wb.CreateSheet("Sheet1");
            var row = sheet.CreateRow(0);
            row.CreateCell(0).SetCellValue("old");
            row.CreateCell(1).SetCellValue(123);
            row.CreateCell(2).SetCellValue(true);
            row.CreateCell(3).SetCellFormula("1+1");

            using (var fs = File.Create(path))
                wb.Write(fs);
        }
        finally
        {
            try { wb.Package.Close(); } catch { }
        }

        return path;
    }

    private static string ReadEntry(string path, string entryName)
    {
        using (var fs = File.OpenRead(path))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Read))
        {
            var entry = zip.GetEntry(entryName);
            if (entry == null)
                return null;

            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                return reader.ReadToEnd();
        }
    }

    private static void Main(string[] args)
    {
        Console.WriteLine("== 小文件：类型/公式/新格/删格 ==");
        var path = CreateSmallWorkbook();
        try
        {
            var applier = new ExcelDiffApplier();
            var result = applier.ApplyExplicit(path, "Sheet1", new List<CellChange>
            {
                new CellChange(0, 0, "new"),        // 共享字符串 → inlineStr
                new CellChange(0, 1, "456"),        // 数字格 → 数字
                new CellChange(0, 2, "false"),      // 布尔格 → 布尔
                new CellChange(0, 3, "9"),          // 公式格 → 跳过
                new CellChange(0, 4, "added"),      // 原本不存在的格 → 新建
            });

            Check("写入成功", result.IsSuccess, result.Message);
            Check("跳过 1 个公式格", result.SkippedFormulaCellCount == 1,
                "skipped=" + result.SkippedFormulaCellCount);
            Check("已应用 4 格", result.AppliedCellCount == 4, "applied=" + result.AppliedCellCount);

            var xml = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Check("sheet XML 出现 inlineStr（证明走定向写回）",
                xml != null && xml.IndexOf("inlineStr", StringComparison.Ordinal) >= 0);
            Check("公式节点仍在",
                xml != null && xml.IndexOf("<f>1+1</f>", StringComparison.Ordinal) >= 0 ||
                (xml != null && xml.IndexOf("<f>1+1", StringComparison.Ordinal) >= 0));

            {
                var wb = WorkbookFactory.Create(path);
                try
                {
                    var sheet = wb.GetSheet("Sheet1");
                    var row = sheet.GetRow(0);
                    Check("A1=字符串 new", row.GetCell(0).CellType == CellType.String &&
                        row.GetCell(0).StringCellValue == "new", row.GetCell(0).ToString());
                    Check("B1=数字 456", row.GetCell(1).CellType == CellType.Numeric &&
                        Math.Abs(row.GetCell(1).NumericCellValue - 456) < 1e-9);
                    Check("C1=布尔 false", row.GetCell(2).CellType == CellType.Boolean &&
                        !row.GetCell(2).BooleanCellValue);
                    Check("D1=公式保持", row.GetCell(3).CellType == CellType.Formula &&
                        row.GetCell(3).CellFormula == "1+1", row.GetCell(3).CellType.ToString());
                    Check("E1=新格 added", row.GetCell(4) != null &&
                        row.GetCell(4).StringCellValue == "added");
                }
                finally
                {
                    var xssf = wb as XSSFWorkbook;
                    if (xssf != null) { try { xssf.Package.Close(); } catch { } }
                }
            }

            // 写空 → 删除物理格
            var clear = applier.ApplyExplicit(path, "Sheet1", new List<CellChange>
            {
                new CellChange(0, 0, string.Empty),
            });
            Check("清空格成功", clear.IsSuccess, clear.Message);
            {
                var wb = WorkbookFactory.Create(path);
                try
                {
                    var row = wb.GetSheet("Sheet1").GetRow(0);
                    Check("A1 物理格已移除", row.GetCell(0) == null);
                }
                finally
                {
                    var xssf = wb as XSSFWorkbook;
                    if (xssf != null) { try { xssf.Package.Close(); } catch { } }
                }
            }

            // 缺行 → 回退 NPOI（NPOI 会建行）
            var missingRow = applier.ApplyExplicit(path, "Sheet1", new List<CellChange>
            {
                new CellChange(5, 0, "row5"),
            });
            Check("缺行回退仍成功", missingRow.IsSuccess, missingRow.Message);
            {
                var wb = WorkbookFactory.Create(path);
                try
                {
                    var row = wb.GetSheet("Sheet1").GetRow(5);
                    Check("第 6 行被创建并写入", row != null && row.GetCell(0) != null &&
                        row.GetCell(0).StringCellValue == "row5");
                }
                finally
                {
                    var xssf = wb as XSSFWorkbook;
                    if (xssf != null) { try { xssf.Package.Close(); } catch { } }
                }
            }

            bool usedStreaming;
            var sheetObj = ExcelWorkbook.CreateSheetStreaming(
                path, "Sheet1", new ExcelSheetReadConfig(), out usedStreaming);
            Check("流式重读 B1=456", sheetObj.Rows[0].Cells[1].Value == "456" ||
                sheetObj.Rows[0].Cells[1].Value == "456", sheetObj.Rows[0].Cells[1].Value);
        }
        finally
        {
            try { File.Delete(path); } catch { }
        }

        Console.WriteLine("== .xls：回退 NPOI 路径的公式保护 ==");
        var xlsPath = Path.Combine(Path.GetTempPath(), "em_direct_" + Guid.NewGuid().ToString("N") + ".xls");
        try
        {
            var hwb = new HSSFWorkbook();
            var hsheet = hwb.CreateSheet("Sheet1");
            var hrow = hsheet.CreateRow(0);
            hrow.CreateCell(0).SetCellFormula("1+1");
            using (var fs = File.Create(xlsPath))
                hwb.Write(fs);

            var xlsResult = new ExcelDiffApplier().ApplyExplicit(
                xlsPath, "Sheet1", new List<CellChange> { new CellChange(0, 0, string.Empty) });

            Check("xls 写空公式格被跳过", xlsResult.IsSuccess && xlsResult.SkippedFormulaCellCount == 1,
                xlsResult.Message);

            var hwb2 = WorkbookFactory.Create(xlsPath);
            Check("xls 公式仍保留", hwb2.GetSheet("Sheet1").GetRow(0).GetCell(0).CellType == CellType.Formula);
        }
        finally
        {
            try { File.Delete(xlsPath); } catch { }
        }

        if (args.Length >= 2)
        {
            Console.WriteLine("== 大文件：定向写回耗时 ==");
            var src = args[0];
            var sheetName = args[1];
            var tmp = Path.Combine(Path.GetTempPath(), "em_direct_big_" + Guid.NewGuid().ToString("N") + ".xlsx");
            File.Copy(src, tmp, true);
            try
            {
                var namesBefore = ExcelWorkbook.GetSheetNames(src).ToList();

                var changes = new List<CellChange>();
                for (var r = 0; r < 100; r++)
                    for (var c = 0; c < 5; c++)
                        changes.Add(new CellChange(r, c, "probe"));

                var sw = Stopwatch.StartNew();
                var result = new ExcelDiffApplier().ApplyExplicit(tmp, sheetName, changes);
                sw.Stop();

                Console.WriteLine("ApplyExplicit(" + changes.Count + " 格) = " +
                                  sw.ElapsedMilliseconds + " ms  success=" + result.IsSuccess +
                                  " applied=" + result.AppliedCellCount +
                                  " skippedFormula=" + result.SkippedFormulaCellCount);

                bool usedStreaming;
                var sheetObj = ExcelWorkbook.CreateSheetStreaming(
                    tmp, sheetName, new ExcelSheetReadConfig(), out usedStreaming);
                Check("大表写回后仍可流式读取", sheetObj != null && sheetObj.Rows.Count > 0);

                var namesAfter = ExcelWorkbook.GetSheetNames(tmp).ToList();
                Check("其它 Sheet 名保持", namesBefore.SequenceEqual(namesAfter),
                    string.Join(",", namesAfter));

                var otherName = namesAfter.FirstOrDefault(n =>
                    !string.Equals(n, sheetName, StringComparison.OrdinalIgnoreCase));
                if (otherName != null)
                {
                    var otherSheet = ExcelWorkbook.CreateSheetStreaming(
                        tmp, otherName, new ExcelSheetReadConfig(), out usedStreaming);
                    Check("其它 Sheet 可读", otherSheet != null && otherSheet.Rows.Count > 0,
                        otherName + " rows=" + (otherSheet == null ? -1 : otherSheet.Rows.Count));
                }
            }
            finally
            {
                try { File.Delete(tmp); } catch { }
            }
        }

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}