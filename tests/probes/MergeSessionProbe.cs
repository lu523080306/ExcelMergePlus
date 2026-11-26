using System;
using ExcelMerge;

internal static class MergeSessionProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name + (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok)
            fails++;
    }

    private static CellPatch Patch(CellKey key, string value)
    {
        return new CellPatch(
            key,
            value,
            ExcelCellStatus.None,
            PatchKind.Value,
            1,
            2,
            ExcelCellStatus.Modified);
    }

    private static void Main()
    {
        var key = new CellKey(@"C:\T\dst.xlsx", "Sheet1", 1, 2);
        var session = new MergeSession();
        CellPatch got;

        session.Apply(new[] { Patch(key, "1") }, "合并 A1");
        Check("apply 后 count=1", session.Count == 1);
        Check("apply 后值=1", session.TryGetPatch(key, out got) && got.Value == "1");

        var pendingTargets = session.GetPendingTargetFiles();
        Check("待保存目标只含 dst 文件",
            pendingTargets.Count == 1 && pendingTargets.Contains(@"C:\T\dst.xlsx"));

        session.Apply(new[] { Patch(key, "2") }, "再次合并 A1");
        Check("重复合并后值=2", session.TryGetPatch(key, out got) && got.Value == "2");

        var undo = session.Undo();
        Check("undo 返回命令", undo != null);
        Check("undo 恢复为 1", session.TryGetPatch(key, out got) && got.Value == "1");

        session.Undo();
        Check("再次 undo 后无 patch", session.Count == 0 && !session.TryGetPatch(key, out got));
        Check("空栈 undo 返回 null", session.Undo() == null);

        var redo = session.Redo();
        Check("redo 返回命令", redo != null);
        Check("redo 恢复为 1", session.TryGetPatch(key, out got) && got.Value == "1");

        session.Redo();
        Check("再次 redo 恢复为 2", session.TryGetPatch(key, out got) && got.Value == "2");
        Check("空栈 redo 返回 null", session.Redo() == null);

        session.Undo();
        session.Undo();
        Check("全部 undo 后可 redo", session.CanRedo);
        session.Apply(new[] { Patch(key, "3") }, "新合并");
        Check("新合并清空 redo", !session.CanRedo && session.Count == 1);

        var sameKey = new CellKey(@"c:\t\DST.XLSX", "SHEET1", 1, 2);
        Check("CellKey 文件/Sheet 不区分大小写",
            key.Equals(sameKey) && key.GetHashCode() == sameKey.GetHashCode());

        var otherKey = new CellKey(@"C:\T\dst.xlsx", "Sheet1", 1, 3);
        Check("不同列不相等", !key.Equals(otherKey));

        var apply = new PendingApply(
            MergeApplyScope.Rows,
            ExcelDiffDirection.SrcToDst,
            new[] { 1 },
            @"C:\T\dst.xlsx",
            "Sheet1",
            "同步 1 行",
            null);
        session.QueueApply(apply);
        Check("QueueApply 计入暂存", session.HasPendingApply && session.Count == 2 && session.CanUndo);

        session.Undo();
        Check("撤销移除结构待保存操作", !session.HasPendingApply && session.Count == 1);

        session.Redo();
        Check("重做恢复结构待保存操作", session.HasPendingApply && session.Count == 2);

        session.Undo();
        Check("再次撤销后回到纯值 patch", !session.HasPendingApply && session.Count == 1);

        var previewKey = new CellKey(@"C:\T\dst.xlsx", "Sheet1", 2, 2);
        var previewPatch = new CellPatch(
            previewKey, "preview", ExcelCellStatus.None, PatchKind.Value, 2, 2, ExcelCellStatus.Modified);
        var previewApply = new PendingApply(
            MergeApplyScope.Rows,
            ExcelDiffDirection.SrcToDst,
            new[] { 2 },
            @"C:\T\dst.xlsx",
            "Sheet1",
            "同步带预览的行",
            null,
            new[] { previewPatch });

        session.QueueApply(previewApply);
        Check("结构待保存操作可带预览 patch",
            session.TryGetPatch(previewKey, out got) && got.Value == "preview");

        session.Undo();
        Check("撤销结构操作后预览消失", !session.TryGetPatch(previewKey, out got));

        session.Redo();
        Check("重做结构操作后预览恢复",
            session.TryGetPatch(previewKey, out got) && got.Value == "preview");

        session.Undo();

        var savedKey = new CellKey(@"C:\T\dst.xlsx", "Sheet1", 3, 3);
        session.Apply(new[] { Patch(savedKey, "saved") }, "值保存前");
        session.MarkSaved();
        Check("MarkSaved 清空待保存/撤销",
            !session.HasChanges && !session.CanUndo && !session.CanRedo);
        Check("MarkSaved 保留显示基线",
            session.TryGetPatch(savedKey, out got) && got.Value == "saved");

        session.Apply(new[] { Patch(savedKey, "new") }, "保存后再次合并");
        Check("保存后再合并可撤销", session.CanUndo);
        session.Undo();
        Check("撤销回落到已保存值",
            session.TryGetPatch(savedKey, out got) && got.Value == "saved");

        session.Apply(new[]
        {
            Patch(new CellKey(@"C:\T\dst.xlsx", "Sheet1", 4, 4), "a"),
            Patch(new CellKey(@"C:\T\src.xlsx", "Sheet1", 4, 4), "b"),
        }, "两侧合并");
        var bothTargets = session.GetPendingTargetFiles();
        Check("待保存目标可同时包含两侧",
            bothTargets.Count == 2 &&
            bothTargets.Contains(@"C:\T\dst.xlsx") &&
            bothTargets.Contains(@"c:\t\SRC.xlsx"));
        session.Undo();

        session.Clear();
        Check("Clear 清空状态", session.Count == 0 && !session.CanUndo && !session.CanRedo && !session.HasChanges);

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}