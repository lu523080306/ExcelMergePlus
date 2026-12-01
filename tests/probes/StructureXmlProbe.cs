using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelMerge;
using ICSharpCode.SharpZipLib.Zip;
using NPOI.SS.UserModel;

// 验证行结构+值定向写回（XlsxSheetXmlTarget）：
//  - 纯数据表被 Create 接管为 XML target；
//  - 行插入/删除/改值后重读结果正确；
//  - 只替换目标 sheet 条目，其它 sheet 条目字节不变；
//  - 含公式的复杂表回退 NPOI。
internal static class StructureXmlProbe
{
    private static int failures;

    private static void Check(string name, bool ok)
    {
        Console.WriteLine((ok ? "  [OK] " : "  [FAIL] ") + name);
        if (!ok)
            failures++;
    }

    private static void BuildTarget(string path)
    {
        var wb = new NPOI.XSSF.UserModel.XSSFWorkbook();
        var data = wb.CreateSheet("Data");
        var r0 = data.CreateRow(0);
        r0.CreateCell(0).SetCellValue("A");
        r0.CreateCell(1).SetCellValue("B");
        var r1 = data.CreateRow(1);
        r1.CreateCell(0).SetCellValue("C");
        r1.CreateCell(1).SetCellValue("D");

        var other = wb.CreateSheet("Other");
        other.CreateRow(0).CreateCell(0).SetCellValue("O");

        using (var fs = new FileStream(path, FileMode.Create))
            wb.Write(fs);
    }

    private static void BuildComplex(string path)
    {
        var wb = new NPOI.XSSF.UserModel.XSSFWorkbook();
        var data = wb.CreateSheet("Data");
        data.CreateRow(0).CreateCell(0).SetCellFormula("1+1");
        using (var fs = new FileStream(path, FileMode.Create))
            wb.Write(fs);
    }

    private static List<string> ReadWithNpoi(string path, string sheetName)
    {
        var result = new List<string>();
        var wb = WorkbookFactory.Create(path);
        try
        {
            var sheet = wb.GetSheet(sheetName);
            for (var r = 0; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null)
                {
                    result.Add(string.Empty);
                    continue;
                }

                var values = new List<string>();
                for (var c = 0; c < row.LastCellNum; c++)
                    values.Add(ExcelUtility.GetCellStringValue(row.GetCell(c)));

                result.Add(string.Join("|", values.ToArray()));
            }
        }
        finally
        {
            ExcelUtility.ReleaseWorkbook(wb);
        }

        return result;
    }

    private static byte[] ReadEntry(string path, string entryPath)
    {
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var zip = new ZipFile(fs))
        {
            var entry = zip.GetEntry(entryPath);
            if (entry == null)
                return null;

            using (var stream = zip.GetInputStream(entry))
            using (var ms = new MemoryStream())
            {
                stream.CopyTo(ms);
                return ms.ToArray();
            }
        }
    }

    private static string TargetType(string path, string sheetName)
    {
        using (var target = ExcelWriteTarget.Create(path, sheetName, true))
            return target.GetType().Name;
    }

    private static void Main()
    {
        var dir = Path.Combine(Path.GetTempPath(), "em_struct_probe_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var path = Path.Combine(dir, "target.xlsx");
            BuildTarget(path);
            var otherBefore = ReadEntry(path, "xl/worksheets/sheet2.xml");

            Check("纯数据表选用 XML target", TargetType(path, "Data") == "XlsxSheetXmlTarget");

            using (var target = ExcelWriteTarget.Create(path, "Data", true))
            {
                target.SetCellValue(0, 0, "A2");           // A1: A -> A2
                target.InsertRow(1, new[] { "X", "Y" });    // 行2 插入；原 (C,D) 下移
                target.DeleteRow(2);                        // 删除原 (C,D)
                target.Save();
            }

            var rows = ReadWithNpoi(path, "Data");
            Check("重读行数=2", rows.Count == 2);
            Check("行1=A2,B", rows.Count > 0 && rows[0] == "A2|B");
            Check("行2=X,Y", rows.Count > 1 && rows[1] == "X|Y");

            var otherAfter = ReadEntry(path, "xl/worksheets/sheet2.xml");
            Check("其它 sheet 条目字节不变", otherBefore != null && otherAfter != null && otherBefore.SequenceEqual(otherAfter));

            // 列增删：插入空列写入、删除左侧列，仍只替换目标 sheet 条目。
            var columnPath = Path.Combine(dir, "columns.xlsx");
            BuildTarget(columnPath);
            var otherColumnBefore = ReadEntry(columnPath, "xl/worksheets/sheet2.xml");

            Check("含列增删的纯数据表仍选 XML target", TargetType(columnPath, "Data") == "XlsxSheetXmlTarget");

            using (var target = ExcelWriteTarget.Create(columnPath, "Data", true))
            {
                target.InsertColumn(1);          // A|B -> A|_|B，C|D -> C|_|D
                target.SetCellValue(0, 1, "N");   // 新列第 1 行写 N
                target.SetCellValue(1, 1, "M");   // 新列第 2 行写 M
                target.DeleteColumn(0);          // 删掉左侧 A/C -> N|B，M|D
                target.Save();
            }

            var columnRows = ReadWithNpoi(columnPath, "Data");
            Check("列增删后行数=2", columnRows.Count == 2);
            Check("列增删后行1=N,B", columnRows.Count > 0 && columnRows[0] == "N|B");
            Check("列增删后行2=M,D", columnRows.Count > 1 && columnRows[1] == "M|D");

            var otherColumnAfter = ReadEntry(columnPath, "xl/worksheets/sheet2.xml");
            Check("列操作后其它 sheet 条目字节不变",
                otherColumnBefore != null && otherColumnAfter != null &&
                otherColumnBefore.SequenceEqual(otherColumnAfter));

            var complexPath = Path.Combine(dir, "complex.xlsx");
            BuildComplex(complexPath);
            Check("含公式表回退 NPOI", TargetType(complexPath, "Data") == "NpoiWriteTarget");
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }

        Console.WriteLine(failures == 0 ? "ALL PASS" : ("FAILURES=" + failures));
        Environment.Exit(failures == 0 ? 0 : 1);
    }
}
