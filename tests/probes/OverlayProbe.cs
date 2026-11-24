using System;
using System.Collections;
using System.Linq;
using System.Reflection;
using ExcelMerge;
using ExcelMerge.GUI;
using ExcelMerge.GUI.Models;
using FastWpfGrid;

internal static class OverlayProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name + (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    [STAThread]
    private static void Main()
    {
        // DiffGridModel 构造时会订阅 App.Instance.OnSettingUpdated，需要有 Application.Current。
        var app = new App();
        typeof(App).GetProperty("Setting").SetValue(
            app, ExcelMerge.GUI.Settings.ApplicationSetting.Load(), null);

        var diff = new ExcelSheetDiff();
        var row = diff.CreateRow();
        var src = new ExcelCell("old-src", 0, 5);
        var dst = new ExcelCell("old-dst", 0, 7);
        row.CreateCell(src, dst, 0, ExcelCellStatus.Modified);

        var addedRow = diff.CreateRow();
        var addedSrc = new ExcelCell(string.Empty, 0, 0, true);
        var addedDst = new ExcelCell("added-dst", 0, 9);
        addedRow.CreateCell(addedSrc, addedDst, 0, ExcelCellStatus.Added);

        var session = new MergeSession();
        var overlay = new MergeOverlay(session, @"C:\T\src.xlsx", "S1", @"C:\T\dst.xlsx", "S1");

        var previews = overlay.CreatePreviewPatches(
            new[] { row.Cells[0], addedRow.Cells[0] },
            ExcelDiffDirection.SrcToDst);
        Check("结构预览覆盖 Modified+Added", previews.Count == 2, "count=" + previews.Count);
        Check("Modified 预览取来源值", previews.Any(p => p.Value == "old-src"));
        Check("Added 预览在 src→dst 时取空值", previews.Any(p => p.Value == string.Empty));

        var addedCell = addedRow.Cells[0];
        var addedToDst = overlay.CreateCellLevelPatches(
            new[] { addedCell }, ExcelDiffDirection.SrcToDst, diff);
        Check("Added 单格 src→dst 只清目标格",
            addedToDst.Count == 1 &&
            addedToDst[0].Value == string.Empty &&
            !addedToDst[0].InsertRowIfMissing,
            "count=" + addedToDst.Count);

        var addedToSrc = overlay.CreateCellLevelPatches(
            new[] { addedCell }, ExcelDiffDirection.DstToSrc, diff);
        Check("Added 单格 dst→src 目标行缺失时插入单格行",
            addedToSrc.Count == 1 &&
            addedToSrc[0].Value == "added-dst" &&
            addedToSrc[0].InsertRowIfMissing,
            "count=" + addedToSrc.Count);
        var srcModel = new DiffGridModel(diff, DiffType.Source, overlay);
        var dstModel = new DiffGridModel(diff, DiffType.Dest, overlay);

        Check("patch 前 dst 显示原值", dstModel.GetCellText(0, 0, false) == "old-dst");
        Check("patch 前行是修改行", dstModel.IsModifiedRow(0, false));

        var key = new CellKey(@"C:\T\dst.xlsx", "S1", 7, 0);
        session.Apply(new[]
        {
            new CellPatch(
                key,
                "merged",
                ExcelCellStatus.None,
                PatchKind.Value,
                0,
                0,
                ExcelCellStatus.Modified)
        }, "test");

        Check("patch 后 dst 显示合并值", dstModel.GetCellText(0, 0, false) == "merged",
            "actual=" + dstModel.GetCellText(0, 0, false));
        Check("patch 后 src 也显示合并值", srcModel.GetCellText(0, 0, false) == "merged",
            "actual=" + srcModel.GetCellText(0, 0, false));
        Check("patch 后行不再算修改", !dstModel.IsModifiedRow(0, false));

        var renderCell = dstModel.GetCell(new FastGridControl(), 0, 0, false);
        Check("渲染路径 GetCell 读取到合并值",
            renderCell != null && renderCell.GetBlock(0) != null && renderCell.GetBlock(0).TextData == "merged",
            "actual=" + (renderCell == null || renderCell.GetBlock(0) == null ? "<null>" : renderCell.GetBlock(0).TextData));

        session.Undo();
        Check("撤销后 dst 回到原值", dstModel.GetCellText(0, 0, false) == "old-dst");
        Check("撤销后行恢复修改", dstModel.IsModifiedRow(0, false));

        session.Apply(new[]
        {
            new CellPatch(
                key, "merged", ExcelCellStatus.None, PatchKind.Value,
                0, 0, ExcelCellStatus.Modified)
        }, "save");
        session.MarkSaved();
        Check("MarkSaved 后仍显示合并值",
            dstModel.GetCellText(0, 0, false) == "merged" &&
            srcModel.GetCellText(0, 0, false) == "merged");
        Check("MarkSaved 后行不再算修改", !dstModel.IsModifiedRow(0, false));
        Check("MarkSaved 后无待保存", !session.HasChanges);
        session.Clear();

        // 验证局部刷新确实登记到了 FastGridControl 的失效列表。
        var grid = new FastGridControl();
        grid.Model = dstModel;
        dstModel.InvalidateDiffCell(0, 0);
        dstModel.InvalidateDiffRow(0);
        var invalidationType = typeof(FastGridControl);
        var cells = invalidationType.GetField("_invalidatedCells", BindingFlags.NonPublic | BindingFlags.Instance)
            .GetValue(grid) as IList;
        var rows = invalidationType.GetField("_invalidatedRows", BindingFlags.NonPublic | BindingFlags.Instance)
            .GetValue(grid) as IList;
        Check("InvalidateDiffCell 登记到 real 单元格", cells != null && cells.Contains(Tuple.Create(0, 0)),
            "count=" + (cells == null ? -1 : cells.Count));
        Check("InvalidateDiffRow 登记到 real 行", rows != null && rows.Contains(0),
            "count=" + (rows == null ? -1 : rows.Count));

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}