using System;
using ExcelMerge;

/// <summary>
/// O19/C4：ModifiedRowCount 只统计“两侧都存在且有值差异”的行；
/// 新增/删除行单独计数，不再同时计入修改行。
/// </summary>
internal static class SummaryProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static ExcelCell SyntheticCell(int column, int row)
    {
        return new ExcelCell(string.Empty, column, row, true);
    }

    [STAThread]
    private static void Main()
    {
        var diff = new ExcelSheetDiff();
        var index = 0;

        // 3 个“右侧新增行”
        for (var i = 0; i < 3; i++)
        {
            var dst = new ExcelRow(index, index, new[] { new ExcelCell("add" + i, 0, index) });
            var row = diff.CreateRow(null, dst);
            row.CreateCell(SyntheticCell(0, index), new ExcelCell(dst.GetValue(0), 0, index), 0, ExcelCellStatus.Added);
            index++;
        }

        // 2 个“两侧都存在、值不同”的修改行
        for (var i = 0; i < 2; i++)
        {
            var src = new ExcelRow(index, index, new[] { new ExcelCell("old" + i, 0, index) });
            var dst = new ExcelRow(index, index, new[] { new ExcelCell("new" + i, 0, index) });
            var row = diff.CreateRow(src, dst);
            row.CreateCell(new ExcelCell(src.GetValue(0), 0, index), new ExcelCell(dst.GetValue(0), 0, index), 0, ExcelCellStatus.Modified);
            index++;
        }

        // 1 个“两侧都存在，但差异来自结构列（Added 格）”的行：仍应算修改行
        {
            var src = new ExcelRow(index, index, new[] { new ExcelCell("same", 0, index) });
            var dst = new ExcelRow(index, index, new[]
            {
                new ExcelCell("same", 0, index),
                new ExcelCell("newcol", 1, index),
            });
            var row = diff.CreateRow(src, dst);
            row.CreateCell(new ExcelCell(src.GetValue(0), 0, index), new ExcelCell(dst.GetValue(0), 0, index), 0, ExcelCellStatus.None);
            row.CreateCell(SyntheticCell(1, index), new ExcelCell(dst.GetValue(1), 1, index), 1, ExcelCellStatus.Added);
            index++;
        }

        var summary = diff.CreateSummary();

        Check("新增行 = 3", summary.AddedRowCount == 3, "actual=" + summary.AddedRowCount);
        Check("删除行 = 0", summary.RemovedRowCount == 0, "actual=" + summary.RemovedRowCount);
        Check("修改行 = 3（2 个值修改 + 1 个结构列行）",
            summary.ModifiedRowCount == 3, "actual=" + summary.ModifiedRowCount);
        Check("HasDiff=true", summary.HasDiff);

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}