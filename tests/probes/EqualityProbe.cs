using System;
using System.Collections.Generic;
using ExcelMerge;
using NPOI.XSSF.UserModel;

/// <summary>
/// O18/C5：哈希相同后再逐值比较。
/// .NET 字符串已知碰撞 "Aa" / "BB"，用它构造“行哈希相同、内容不同”的用例。
/// </summary>
internal static class EqualityProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static ExcelCell Cell(string value, int column, int row)
    {
        return new ExcelCell(value, column, row);
    }

    /// <summary>用固定随机种子找一对哈希相同的不同字符串（生日碰撞，几十万次内必中）。</summary>
    private static Tuple<string, string> FindCollision()
    {
        var random = new Random(20261124);
        var seen = new Dictionary<int, string>();
        for (var i = 0; i < 300000; i++)
        {
            var chars = new char[8];
            for (var c = 0; c < chars.Length; c++)
                chars[c] = (char)('a' + random.Next(26));

            var value = new string(chars);
            var hash = value.GetHashCode();
            string other;
            if (seen.TryGetValue(hash, out other) && !string.Equals(other, value, StringComparison.Ordinal))
                return Tuple.Create(other, value);

            seen[hash] = value;
        }

        return null;
    }

    [STAThread]
    private static void Main()
    {
        Console.WriteLine("== 字符串碰撞前提 ==");
        var collision = FindCollision();
        Check("找到哈希相同的两个不同字符串", collision != null);
        if (collision == null)
        {
            Console.WriteLine("FAILS=" + (fails + 1));
            Environment.Exit(1);
        }

        var valueA = collision.Item1;
        var valueB = collision.Item2;
        Check("字符串哈希相同",
            valueA.GetHashCode() == valueB.GetHashCode(),
            "\"" + valueA + "\"=" + valueA.GetHashCode() + " \"" + valueB + "\"=" + valueB.GetHashCode());
        Check("字符串本身不同", !string.Equals(valueA, valueB, StringComparison.Ordinal));

        Console.WriteLine("== ExcelRow ==");
        var rowA = new ExcelRow(0, 0, new[] { Cell(valueA, 0, 0) });
        var rowB = new ExcelRow(0, 0, new[] { Cell(valueB, 0, 0) });
        var rowA2 = new ExcelRow(0, 0, new[] { Cell(valueA, 0, 0) });

        Check("行哈希相同", rowA.GetHashCode() == rowB.GetHashCode(),
            rowA.GetHashCode() + " / " + rowB.GetHashCode());
        Check("内容不同 → 行不相等", !rowA.Equals(rowB));
        Check("内容相同 → 行相等", rowA.Equals(rowA2));
        Check("列数不同 → 行不相等",
            !rowA.Equals(new ExcelRow(0, 0, new[] { Cell(valueA, 0, 0), Cell("x", 1, 0) })));

        Console.WriteLine("== ExcelColumn ==");
        var colA = new ExcelColumn(new[] { Cell(valueA, 0, 0) });
        var colB = new ExcelColumn(new[] { Cell(valueB, 0, 0) });
        Check("列哈希相同", colA.GetHashCode() == colB.GetHashCode());
        Check("内容不同 → 列不相等", !colA.Equals(colB));
        Check("内容相同 → 列相等",
            colA.Equals(new ExcelColumn(new[] { Cell(valueA, 0, 0) })));

        Console.WriteLine("== 端到端：diff 必须识别碰撞值 ==");
        var srcSheet = BuildSheet(valueA);
        var dstSheet = BuildSheet(valueB);
        var diff = ExcelSheet.Diff(srcSheet, dstSheet, new ExcelSheetDiffConfig
        {
            SrcHeaderIndex = -1,
            DstHeaderIndex = -1,
        });
        var summary = diff.CreateSummary();
        Check("1 行被识别为 Modified", summary.ModifiedRowCount == 1,
            "modifiedRow=" + summary.ModifiedRowCount);
        Check("HasDiff=true", summary.HasDiff);

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }

    private static ExcelSheet BuildSheet(string value)
    {
        var wb = new XSSFWorkbook();
        var sheet = wb.CreateSheet("S");
        var row = sheet.CreateRow(0);
        row.CreateCell(0).SetCellValue(value);

        return ExcelSheet.Create(sheet, new ExcelSheetReadConfig());
    }
}