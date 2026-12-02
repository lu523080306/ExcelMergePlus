using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using ExcelMerge;
using ExcelMerge.GUI.Models;

internal static class SparseReadProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok)
            fails++;
    }

    private static string Value(ExcelRow row, int column)
    {
        return row == null ? null : row.GetValue(column);
    }

    private static void Main()
    {
        var dir = Path.Combine(Path.GetTempPath(), "em_sparse_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var a = Path.Combine(dir, "a.csv");
            var b = Path.Combine(dir, "b.csv");
            File.WriteAllText(a, "id,status,name\n1,active,dup\n2,,dup", new UTF8Encoding(false));
            File.WriteAllText(b, "id,status,name\n1,active,dup\n2,inactive,dup", new UTF8Encoding(false));

            var config = new ExcelSheetReadConfig();
            var src = ExcelSheet.CreateFromCsv(a, config);
            var dst = ExcelSheet.CreateFromCsv(b, config);

            Check("CSV 空字段不建值", src.Rows[2].GetValue(1) == null);
            Check("CSV 逻辑列数保持不变", src.Rows[2].CellCount == 3,
                "count=" + src.Rows[2].CellCount);
            Check("空字段读取为空值", Value(src.Rows[2], 1) == null);
            var pooled1 = src.Rows[1].GetValue(2);
            var pooled2 = src.Rows[2].GetValue(2);
            Check("重复字符串被池化",
                ReferenceEquals(pooled1, pooled2),
                "v1='" + pooled1 + "' v2='" + pooled2 +
                "' same=" + ReferenceEquals(pooled1, pooled2));

            var diff = ExcelSheet.Diff(src, dst, new ExcelSheetDiffConfig());
            var row = diff.Rows[2];
            var cells = diff.EnumerateCellDiffs(row).ToList();
            Check("空值 → 有值 仍判 Modified",
                row.IsModified() && cells.Count(c => c.Status == ExcelCellStatus.Modified) == 1,
                "modified=" + cells.Count(c => c.Status == ExcelCellStatus.Modified) +
                " added=" + cells.Count(c => c.Status == ExcelCellStatus.Added) +
                " removed=" + cells.Count(c => c.Status == ExcelCellStatus.Removed));

            var session = new MergeSession();
            var overlay = new MergeOverlay(session, a, "a", b, "b");
            var patches = overlay.CreateValuePatches(cells, ExcelDiffDirection.DstToSrc);
            var patch = patches.FirstOrDefault(p => p.OriginalStatus == ExcelCellStatus.Modified);
            Check("空目标格可生成值 patch", patch != null);
            if (patch != null)
            {
                Check("patch 目标行正确", patch.Key.OriginalRow == 2, "row=" + patch.Key.OriginalRow);
                Check("patch 目标列正确", patch.Key.OriginalColumn == 1, "column=" + patch.Key.OriginalColumn);
                Check("patch 值为来源值", patch.Value == "inactive", "value=" + patch.Value);
            }

            var forward = overlay.CreateValuePatches(cells, ExcelDiffDirection.SrcToDst)
                .FirstOrDefault(p => p.OriginalStatus == ExcelCellStatus.Modified);
            Check("空目标格（目标侧）可生成值 patch", forward != null);
            if (forward != null)
            {
                Check("前向 patch 目标文件", forward.Key.TargetFile == b, forward.Key.TargetFile);
                Check("前向 patch 目标行", forward.Key.OriginalRow == 2, "row=" + forward.Key.OriginalRow);
                Check("前向 patch 目标列", forward.Key.OriginalColumn == 1, "column=" + forward.Key.OriginalColumn);
                Check("前向 patch 值为空", forward.Value == string.Empty, "value='" + forward.Value + "'");
            }

            var trimmed = Path.Combine(dir, "trim.csv");
            File.WriteAllText(trimmed, ",x,c\n,b,", new UTF8Encoding(false));
            var trimConfig = new ExcelSheetReadConfig { TrimFirstBlankColumns = true };
            var trimSheet = ExcelSheet.CreateFromCsv(trimmed, trimConfig);
            Check("裁剪首空列后逻辑列数", trimSheet.Rows[1].CellCount == 2,
                "count=" + trimSheet.Rows[1].CellCount);
            Check("裁剪后空列物理列映射", trimSheet.Rows[1].GetPhysicalColumn(1) == 2,
                "physical=" + trimSheet.Rows[1].GetPhysicalColumn(1));
            Check("裁剪后空值仍为空", trimSheet.Rows[1].GetValue(1) == null);
            Check("裁剪后真实值物理列", trimSheet.Rows[0].GetValue(0) == "x" &&
                trimSheet.Rows[0].GetPhysicalColumn(0) == 1);

            var trimTwo = Path.Combine(dir, "trim2.csv");
            File.WriteAllText(trimTwo, ",,x\n,,b", new UTF8Encoding(false));
            var trimTwoSheet = ExcelSheet.CreateFromCsv(trimTwo, new ExcelSheetReadConfig { TrimFirstBlankColumns = true });
            Check("连续两个首空列只删两次", trimTwoSheet.Rows[0].CellCount == 1,
                "count=" + trimTwoSheet.Rows[0].CellCount);
            Check("连续裁剪后物理列映射", trimTwoSheet.Rows[0].GetPhysicalColumn(0) == 2,
                "physical=" + trimTwoSheet.Rows[0].GetPhysicalColumn(0));
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}
