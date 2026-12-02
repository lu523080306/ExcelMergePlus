using System;
using System.Linq;
using System.Text;
using ExcelMerge;

/// <summary>
/// O1 前置：ExcelSheet.Diff 不再原地改写源 Sheet，同一份已解析数据可重复 diff。
/// 用法：SheetReuseProbe.exe src.xlsx dst.xlsx
/// </summary>
internal static class SheetReuseProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static string SheetSignature(ExcelSheet sheet)
    {
        var sb = new StringBuilder();
        foreach (var pair in sheet.Rows)
        {
            sb.Append(pair.Key).Append(':').Append(pair.Value.OriginalRowIndex).Append(':');
            for (var i = 0; i < pair.Value.CellCount; i++)
                sb.Append(pair.Value.GetValue(i) ?? string.Empty).Append('|');
            sb.Append('\n');
        }

        return sb.ToString();
    }

    private static string DiffSignature(ExcelSheetDiff diff)
    {
        var sb = new StringBuilder();
        foreach (var pair in diff.Rows)
        {
            sb.Append(pair.Key).Append(':');
            foreach (var cell in pair.Value.Cells)
                sb.Append((int)cell.Value.Status).Append(',');
            sb.Append(';');
        }

        return sb.ToString();
    }

    private static void Main(string[] args)
    {
        var pathA = args[0];
        var pathB = args[1];
        var config = new ExcelSheetReadConfig();

        var nameA = ExcelWorkbook.GetSheetNames(pathA).First();
        var nameB = ExcelWorkbook.GetSheetNames(pathB).First();

        bool usedStreaming;
        var sheetA = ExcelWorkbook.CreateSheetStreaming(pathA, nameA, config, out usedStreaming);
        var sheetB = ExcelWorkbook.CreateSheetStreaming(pathB, nameB, config, out usedStreaming);

        var sigA = SheetSignature(sheetA);
        var sigB = SheetSignature(sheetB);

        var diff1 = ExcelSheet.Diff(sheetA, sheetB, new ExcelSheetDiffConfig());
        var summary1 = diff1.CreateSummary();
        var diffSig1 = DiffSignature(diff1);

        Check("第一次 diff 未改写源 Sheet", SheetSignature(sheetA) == sigA);
        Check("第一次 diff 未改写目标 Sheet", SheetSignature(sheetB) == sigB);

        var diff2 = ExcelSheet.Diff(sheetA, sheetB, new ExcelSheetDiffConfig());
        var summary2 = diff2.CreateSummary();
        var diffSig2 = DiffSignature(diff2);

        Check("第二次 diff 未改写源 Sheet", SheetSignature(sheetA) == sigA);
        Check("第二次 diff 未改写目标 Sheet", SheetSignature(sheetB) == sigB);
        Check("两次 diff 结果完全一致", diffSig1 == diffSig2);
        Check("两次汇总一致",
            summary1.ModifiedCellCount == summary2.ModifiedCellCount &&
            summary1.ModifiedRowCount == summary2.ModifiedRowCount &&
            summary1.AddedRowCount == summary2.AddedRowCount &&
            summary1.RemovedRowCount == summary2.RemovedRowCount,
            "modCell " + summary1.ModifiedCellCount + "/" + summary2.ModifiedCellCount +
            " modRow " + summary1.ModifiedRowCount + "/" + summary2.ModifiedRowCount);

        Console.WriteLine("  rows=" + sheetA.Rows.Count + "/" + sheetB.Rows.Count +
                          " diffRows=" + diff1.Rows.Count +
                          " modCell=" + summary1.ModifiedCellCount);
        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}