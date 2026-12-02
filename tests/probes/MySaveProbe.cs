using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelMerge;

internal static class MySaveProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name + (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static string Cell(ExcelSheet sheet, int row, int col)
    {
        ExcelRow r;
        if (!sheet.Rows.TryGetValue(row, out r))
            return "<no-row>";
        if (col >= r.CellCount)
            return "<no-col>";

        return r.GetValue(col) ?? string.Empty;
    }

    private static string DstValue(ExcelSheetDiff diff, int row, int col)
        {
            ExcelRowDiff rowDiff;
            if (!diff.Rows.TryGetValue(row, out rowDiff))
                return null;

            // 阶段 C：结构行不再存格，统一走按需视图读取。
            var view = diff.GetCellView(rowDiff, col);
            return view.IsValid ? view.DstValue : null;
        }

        private static void Main(string[] args)
    {
        var src = args[0];
        var dst = args[1];
        var tmpDir = Path.Combine(Path.GetTempPath(), "emsave_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var target = Path.Combine(tmpDir, "myL_copy.xlsx");
        File.Copy(src, target);

        var srcWb = ExcelWorkbook.Create(src, new ExcelSheetReadConfig());
        var dstWb = ExcelWorkbook.Create(dst, new ExcelSheetReadConfig());
        var diff = ExcelSheet.Diff(
            srcWb.Sheets.Values.First(),
            dstWb.Sheets.Values.First(),
            new ExcelSheetDiffConfig());

        var d3 = DstValue(diff, 2, 3);
        var c5 = DstValue(diff, 4, 2);
        var d6 = DstValue(diff, 5, 3);
        var eValues = new List<string>();
        for (var i = 0; i < 6; i++)
            eValues.Add(DstValue(diff, i, 4));

        Check("夹具含 D3/C5/D6 与 E1-E6", d3 != null && c5 != null && d6 != null && eValues.All(v => v != null),
            "d3=" + d3 + " c5=" + c5 + " d6=" + d6 + " e=" + string.Join(",", eValues));

        // 模拟 GUI：D3/C5/D6 先入 MergeSession，E 列再入 PendingApply，保存时按方向合并。
        var session = new MergeSession();
        session.Apply(new[]
        {
            new CellPatch(
                new CellKey(target, "Sheet1", 2, 3), d3, ExcelCellStatus.None,
                PatchKind.Value, 2, 3, ExcelCellStatus.Added,
                2, 3, false, ExcelDiffDirection.DstToSrc),
            new CellPatch(
                new CellKey(target, "Sheet1", -1, 2), c5, ExcelCellStatus.None,
                PatchKind.Value, 4, 2, ExcelCellStatus.Added,
                -1, 2, true, ExcelDiffDirection.DstToSrc),
            new CellPatch(
                new CellKey(target, "Sheet1", -1, 3), d6, ExcelCellStatus.None,
                PatchKind.Value, 5, 3, ExcelCellStatus.Added,
                -1, 3, true, ExcelDiffDirection.DstToSrc),
        }, "cells");

        session.QueueApply(new PendingApply(
            MergeApplyScope.Columns,
            ExcelDiffDirection.DstToSrc,
            new[] { 4 },
            target,
            "Sheet1",
            "E列",
            diff));

        var applies = session.PendingApplies.ToList();
        var columnDirections = new HashSet<ExcelDiffDirection>(
            applies.Where(a => a.Scope == MergeApplyScope.Columns).Select(a => a.Direction));
        var standalone = session.Patches.Where(p => !columnDirections.Contains(p.Direction)).ToList();
        var changes = session.Patches
            .Where(p => p.Direction == applies[0].Direction)
            .Select(p => new CellOnlyChange(p.DiffRowIndex, p.DiffColumnIndex, p.Value))
            .ToList();

        Check("列同步目标没有 standalone patch", standalone.Count == 0, "count=" + standalone.Count);
        Check("按方向拿到 3 个单格 patch", changes.Count == 3, "count=" + changes.Count);

        var applier = new ExcelDiffApplier();
        var result = applier.ApplyColumns(
            diff, target, "Sheet1", ExcelDiffDirection.DstToSrc, new[] { 4 }, changes);

        Console.WriteLine(result.Message);
        Check("ApplyColumns 成功", result.IsSuccess, result.Message);

        var after = ExcelWorkbook.Create(target, new ExcelSheetReadConfig());
        var sheet = after.Sheets.Values.First();

        Check("D3=" + d3, Cell(sheet, 2, 3) == d3, "actual=" + Cell(sheet, 2, 3));
        Check("C5=" + c5, Cell(sheet, 4, 2) == c5, "actual=" + Cell(sheet, 4, 2));
        Check("D6=" + d6, Cell(sheet, 5, 3) == d6, "actual=" + Cell(sheet, 5, 3));
        for (var i = 0; i < 6; i++)
            Check("E" + (i + 1) + "=" + eValues[i], Cell(sheet, i, 4) == eValues[i],
                "actual=" + Cell(sheet, i, 4));
        Check("行数=6（无重复插入）", sheet.Rows.Count == 6, "actual=" + sheet.Rows.Count);
        Check("C5 同行其他列不被整行带过来：A5 为空", string.IsNullOrEmpty(Cell(sheet, 4, 0)),
            "actual=" + Cell(sheet, 4, 0));
        Check("D6 同行 A6 为空", string.IsNullOrEmpty(Cell(sheet, 5, 0)),
            "actual=" + Cell(sheet, 5, 0));

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}