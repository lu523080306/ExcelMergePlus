using System;
using System.Collections.Generic;
using System.Linq;
using ExcelMerge;
using ExcelMerge.GUI.Models;

/// <summary>
/// SVN block-merge foundation: mode detection + block enumeration + resolution.
/// Pure logic only (no WPF controls), so it can run headless.
/// </summary>
internal static class MergeBlockProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static ExcelCell Cell(string value, int row, int column)
    {
        return new ExcelCell(value, column, row);
    }

    private static ExcelCell Synth(int row, int column)
    {
        return new ExcelCell(string.Empty, column, row, true);
    }

    private static MergeOverlay Overlay(MergeSession session)
    {
        return new MergeOverlay(
            session,
            @"C:\T\src.xlsx", "S",
            @"C:\T\dst.xlsx", "S");
    }

    private static ExcelSheetDiff RowDiff(params ExcelCellStatus[] statuses)
    {
        var diff = new ExcelSheetDiff();
        for (var i = 0; i < statuses.Length; i++)
        {
            var row = diff.CreateRow();
            switch (statuses[i])
            {
                case ExcelCellStatus.None:
                    row.CreateCell(Cell("same", i, 0), Cell("same", i, 0), 0, ExcelCellStatus.None);
                    break;
                case ExcelCellStatus.Modified:
                    row.CreateCell(Cell("old", i, 0), Cell("new", i, 0), 0, ExcelCellStatus.Modified);
                    break;
                case ExcelCellStatus.Added:
                    row.CreateCell(Synth(i, 0), Cell("add", i, 0), 0, ExcelCellStatus.Added);
                    break;
                case ExcelCellStatus.Removed:
                    row.CreateCell(Cell("rem", i, 0), Synth(i, 0), 0, ExcelCellStatus.Removed);
                    break;
            }
        }

        return diff;
    }

    private static ExcelSheetDiff ColumnDiff(bool withOtherChange, bool withRowStructure)
    {
        var diff = new ExcelSheetDiff();
        diff.ColumnStatusMap = new Dictionary<int, ExcelColumnStatus>
        {
            { 0, ExcelColumnStatus.None },
            { 1, ExcelColumnStatus.Inserted },
            { 2, ExcelColumnStatus.None },
            { 3, ExcelColumnStatus.Deleted },
            { 4, ExcelColumnStatus.None },
        };

        for (var i = 0; i < 3; i++)
        {
            var row = diff.CreateRow();
            var col0 = i == 0 && withOtherChange
                ? ExcelCellStatus.Modified
                : ExcelCellStatus.None;
            row.CreateCell(Cell("a", i, 0), Cell(col0 == ExcelCellStatus.Modified ? "a2" : "a", i, 0), 0, col0);
            row.CreateCell(Synth(i, 1), Cell("ins", i, 1), 1, ExcelCellStatus.Added);
            row.CreateCell(Cell("b", i, 2), Cell("b", i, 2), 2, ExcelCellStatus.None);
            row.CreateCell(Cell("del", i, 3), Synth(i, 3), 3, ExcelCellStatus.Removed);
            row.CreateCell(Cell("c", i, 4), Cell("c", i, 4), 4, ExcelCellStatus.None);
        }

        if (withRowStructure)
        {
            var added = diff.CreateRow();
            added.CreateCell(Synth(3, 0), Cell("add", 3, 0), 0, ExcelCellStatus.Added);
        }

        return diff;
    }

    private static string Describe(MergeBlockPlan plan)
    {
        if (plan == null)
            return "<null>";

        return plan.Mode + ":" +
               string.Join("|", plan.Blocks.Select(b => string.Join(",", b.Indices)));
    }

    private static void CheckPolicies()
    {
        Check("policy: rev temp name",
            MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\xxx.xlsx-rev405746.svn000.tmp.xlsx"));
        Check("policy: plain temp name",
            MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\xxx.xlsx.svn000.tmp.xlsx"));
        Check("policy: case insensitive",
            MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\XXX.XLSX-REV405746.SVN000.TMP.XLSX"));
        Check("policy: BASE revision temp name (actual TortoiseSVN %base)",
            MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\xxx.xlsx-revBASE.svn00d.tmp.xlsx"));
        Check("policy: hex svn counter",
            MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\xxx.xlsx-rev405746.svn00b.tmp.xlsx"));
        Check("policy: HEAD revision temp name",
            MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\xxx.xlsx-revHEAD.svn001.tmp.xlsx"));
        Check("policy: normal file",
            !MergeTargetPolicy.IsSvnTemporaryCopy(@"C:\Work\xxx.xlsx"));
        Check("policy: normal file inside temp is not SVN",
            !MergeTargetPolicy.IsSvnTemporaryCopy(
                @"C:\Users\x\AppData\Local\Temp\xxx.xlsx"));
        Check("policy: rev without svn marker is not SVN",
            !MergeTargetPolicy.IsSvnTemporaryCopy(@"C:\Work\xxx.xlsx-rev405746.tmp.xlsx"));
        Check("policy: empty path", !MergeTargetPolicy.IsSvnTemporaryCopy(string.Empty));
    }

    private static void CheckRowMode()
    {
        var diff = RowDiff(
            ExcelCellStatus.None,
            ExcelCellStatus.Modified,
            ExcelCellStatus.Modified,
            ExcelCellStatus.None,
            ExcelCellStatus.None,
            ExcelCellStatus.Modified,
            ExcelCellStatus.None);

        var plan = MergeBlockBuilder.Build(diff, null, null, ExcelDiffDirection.SrcToDst);
        Check("row mode: mode", plan != null && plan.Mode == MergeBlockMode.Row, Describe(plan));
        Check("row mode: two blocks", plan != null && plan.Blocks.Count == 2, Describe(plan));
        Check("row mode: first block rows 1-2",
            plan != null && plan.Blocks.Count > 0 &&
            plan.Blocks[0].Indices.SequenceEqual(new[] { 1, 2 }), Describe(plan));
        Check("row mode: second block row 5",
            plan != null && plan.Blocks.Count > 1 &&
            plan.Blocks[1].Indices.SequenceEqual(new[] { 5 }), Describe(plan));

        var session = new MergeSession();
        var overlay = Overlay(session);
        var cell = diff.Rows[1].Cells[0];
        var key = overlay.CreateTargetKey(cell, ExcelDiffDirection.SrcToDst);
        session.Apply(new[]
        {
            new CellPatch(
                key, "new", ExcelCellStatus.None, PatchKind.Value,
                1, 0, ExcelCellStatus.Modified)
        }, "resolve row 1");

        var resolved = MergeBlockBuilder.Build(diff, overlay, session, ExcelDiffDirection.SrcToDst);
        Check("row mode: resolved row disappears",
            resolved != null && resolved.Blocks.Count == 2 &&
            resolved.Blocks[0].Indices.SequenceEqual(new[] { 2 }) &&
            resolved.Blocks[1].Indices.SequenceEqual(new[] { 5 }), Describe(resolved));
    }

    private static void CheckStructuralRowResolution()
    {
        var diff = RowDiff(
            ExcelCellStatus.Added,
            ExcelCellStatus.Added,
            ExcelCellStatus.None,
            ExcelCellStatus.Added);

        var session = new MergeSession();
        var overlay = Overlay(session);
        var before = MergeBlockBuilder.Build(diff, overlay, session, ExcelDiffDirection.SrcToDst);
        Check("row structure: two blocks", before.Blocks.Count == 2, Describe(before));

        session.QueueApply(new PendingApply(
            MergeApplyScope.Rows,
            ExcelDiffDirection.SrcToDst,
            new[] { 0, 1 },
            @"C:\T\dst.xlsx", "S", "rows 0-1", diff));

        var after = MergeBlockBuilder.Build(diff, overlay, session, ExcelDiffDirection.SrcToDst);
        Check("row structure: resolved block disappears",
            after.Blocks.Count == 1 && after.Blocks[0].Indices.SequenceEqual(new[] { 3 }),
            Describe(after));

        var wrongDirection = MergeBlockBuilder.Build(diff, overlay, session, ExcelDiffDirection.DstToSrc);
        Check("row structure: other direction does not resolve",
            wrongDirection.Blocks.Count == 2, Describe(wrongDirection));
    }

    private static void CheckColumnMode()
    {
        var diff = ColumnDiff(false, false);
        var plan = MergeBlockBuilder.Build(diff, null, null, ExcelDiffDirection.SrcToDst);
        Check("column mode: mode", plan.Mode == MergeBlockMode.Column, Describe(plan));
        Check("column mode: two blocks", plan.Blocks.Count == 2, Describe(plan));
        Check("column mode: inserted column 1",
            plan.Blocks.Count > 0 && plan.Blocks[0].Indices.SequenceEqual(new[] { 1 }), Describe(plan));
        Check("column mode: deleted column 3",
            plan.Blocks.Count > 1 && plan.Blocks[1].Indices.SequenceEqual(new[] { 3 }), Describe(plan));

        var session = new MergeSession();
        var overlay = Overlay(session);
        session.QueueApply(new PendingApply(
            MergeApplyScope.Columns,
            ExcelDiffDirection.SrcToDst,
            new[] { 1 },
            @"C:\T\dst.xlsx", "S", "column 1", diff));

        var after = MergeBlockBuilder.Build(diff, overlay, session, ExcelDiffDirection.SrcToDst);
        Check("column mode: resolved column disappears",
            after.Blocks.Count == 1 && after.Blocks[0].Indices.SequenceEqual(new[] { 3 }),
            Describe(after));
    }

    private static void CheckWholeSheetMode()
    {
        var withOther = ColumnDiff(true, false);
        var plan = MergeBlockBuilder.Build(withOther, null, null, ExcelDiffDirection.SrcToDst);
        Check("column mode: structural column + value change stays column-addressable",
            plan.Mode == MergeBlockMode.Column && plan.Blocks.Count == 2 &&
            plan.Blocks[0].Indices.SequenceEqual(new[] { 0, 1 }), Describe(plan));

        var withRows = ColumnDiff(false, true);
        var rowPlan = MergeBlockBuilder.Build(withRows, null, null, ExcelDiffDirection.SrcToDst);
        Check("whole sheet: structural column + row structure",
            rowPlan.Mode == MergeBlockMode.WholeSheet && rowPlan.Blocks.Count == 1, Describe(rowPlan));

        var session = new MergeSession();
        var overlay = Overlay(session);
        var diff = ColumnDiff(true, false);
        var preview = overlay.CreatePreviewPatches(
            diff.Rows.Values.SelectMany(r => r.Cells.Values), ExcelDiffDirection.SrcToDst);
        session.QueueApply(new PendingApply(
            MergeApplyScope.Full,
            ExcelDiffDirection.SrcToDst,
            null,
            @"C:\T\dst.xlsx", "S", "full", diff, preview));

        var after = MergeBlockBuilder.Build(diff, overlay, session, ExcelDiffDirection.SrcToDst);
        Check("whole sheet: full apply resolves all column blocks",
            after.Mode == MergeBlockMode.Column && after.Blocks.Count == 0, Describe(after));
    }

    private static void Main()
    {
        CheckPolicies();
        CheckRowMode();
        CheckStructuralRowResolution();
        CheckColumnMode();
        CheckWholeSheetMode();

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}
