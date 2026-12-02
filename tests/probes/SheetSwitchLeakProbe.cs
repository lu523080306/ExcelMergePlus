using System;
using System.Collections.Generic;
using ExcelMerge;
using ExcelMerge.GUI;
using ExcelMerge.GUI.Models;

internal static class SheetSwitchLeakProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok)
            fails++;
    }

    [STAThread]
    private static void Main()
    {
        var app = new App();
        typeof(App).GetProperty("Setting").SetValue(
            app, ExcelMerge.GUI.Settings.ApplicationSetting.Load(), null);

        var weakRefs = new List<WeakReference>();

        // 模拟切换 20 次 Sheet：每次创建一对模型，Detach 后必须可被 GC 回收。
        for (var i = 0; i < 20; i++)
        {
            var diff = BuildDiff();
            var overlay = new MergeOverlay(new MergeSession(), "src.xlsx", "S", "dst.xlsx", "S");
            var src = new DiffGridModel(diff, DiffType.Source, overlay);
            var dst = new DiffGridModel(diff, DiffType.Dest, overlay);

            weakRefs.Add(new WeakReference(src));
            weakRefs.Add(new WeakReference(dst));

            src.Detach();
            dst.Detach();
            src.Detach(); // 幂等
        }

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        var alive = 0;
        foreach (var reference in weakRefs)
        {
            if (reference.IsAlive)
                alive++;
        }

        Check("Detach 后旧模型可回收", alive == 0, "alive=" + alive + "/" + weakRefs.Count);

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }

    private static ExcelSheetDiff BuildDiff()
    {
        var diff = new ExcelSheetDiff();
        var row = diff.CreateRow();
        row.CreateCell(
            new ExcelCell("old", 0, 0),
            new ExcelCell("new", 0, 0),
            0,
            ExcelCellStatus.Modified);
        return diff;
    }
}
