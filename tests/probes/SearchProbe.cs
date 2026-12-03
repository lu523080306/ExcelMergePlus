using System;
using System.IO;
using System.Linq;
using System.Windows;
using ExcelMerge;
using ExcelMerge.GUI;
using ExcelMerge.GUI.Models;
using ExcelMerge.GUI.Settings;
using FastWpfGrid;

/// <summary>
/// O2 阶段 B 闸门：稀疏 diff 下，渲染取格、列头取值与搜索仍能读到等值格。
/// 用法：SearchProbe.exe [fixtures目录]
/// </summary>
internal static class SearchProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    [STAThread]
    private static void Main(string[] args)
    {
        var fixtureDir = args.Length > 0
            ? args[0]
            : Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\tests\fixtures"));
        var srcPath = Path.Combine(fixtureDir, "probe_myL.xlsx");
        var dstPath = Path.Combine(fixtureDir, "probe_myR.xlsx");

        if (!File.Exists(srcPath) || !File.Exists(dstPath))
        {
            Console.WriteLine("[ERROR] missing fixture: " + srcPath + " / " + dstPath);
            Environment.Exit(1);
            return;
        }

        var app = new App();
        typeof(App).GetProperty("Setting").SetValue(
            app, ApplicationSetting.Load(), null);

        var readConfig = new ExcelSheetReadConfig();
        var src = ExcelWorkbook.CreateSheetStreaming(srcPath, ExcelWorkbook.GetSheetNames(srcPath).First(), readConfig);
        var dst = ExcelWorkbook.CreateSheetStreaming(dstPath, ExcelWorkbook.GetSheetNames(dstPath).First(), readConfig);
        var diff = ExcelSheet.Diff(src, dst, new ExcelSheetDiffConfig());

        var hasDenseNone = diff.Rows.Values.Any(r => r.Cells.Values.Any(c => c.Status == ExcelCellStatus.None));
        Check("稀疏集合不含 None 格", !hasDenseNone);

        var model = new DiffGridModel(diff, DiffType.Source);

        // 找一个等值且有值的格（非结构行），它不再存在于 row.Cells 中。
        int equalRow = -1, equalCol = -1;
        string equalText = null;
        foreach (var pair in diff.Rows)
        {
            var row = pair.Value;
            if (row.IsAdded() || row.IsRemoved())
                continue;

            for (var column = 0; column < diff.AlignedColumnCount; column++)
            {
                var view = diff.GetCellView(row, column);
                if (view.Status == ExcelCellStatus.None && !string.IsNullOrEmpty(view.SrcValue))
                {
                    equalRow = row.Index;
                    equalCol = column;
                    equalText = view.SrcValue;
                    break;
                }
            }

            if (equalRow >= 0)
                break;
        }

        Check("找到等值且有值的格", equalRow >= 0, "row=" + equalRow + " col=" + equalCol);

        if (equalRow >= 0)
        {
            Check("等值格不在稀疏 Cells 中",
                !diff.Rows[equalRow].Cells.ContainsKey(equalCol));

            var rendered = model.GetCellText(equalRow, equalCol, true);
            Check("渲染能按需读到等值格文本", rendered == equalText,
                "[" + rendered + "] vs [" + equalText + "]");

            var header = model.GetColumnHeaderRawText(equalCol);
            Check("列头能按需读到等值行文本", !string.IsNullOrEmpty(header),
                "col=" + equalCol + " header=[" + header + "]");

            var found = model.GetNextMatchCell(
                new FastGridCellAddress(0, -1), equalText, true, true, false, false);
            Check("搜索能命中等值格", !found.IsEmpty &&
                model.GetCellText(found.Row.Value, found.Column.Value, true) == equalText,
                "found=" + FormatAddress(found));
        }

        // Modified 格仍应命中稀疏集合。
        ExcelCellDiff modified = null;
        foreach (var row in diff.Rows.Values)
        {
            modified = row.Cells.Values.FirstOrDefault(c => c.Status == ExcelCellStatus.Modified);
            if (modified != null)
                break;
        }

        Check("存在 Modified 格", modified != null);
        if (modified != null)
        {
            var text = modified.SrcCell.Value;
            var found = model.GetNextMatchCell(
                new FastGridCellAddress(0, -1), text, true, true, false, false);
            Check("搜索能命中 Modified 格", !found.IsEmpty,
                "text=[" + text + "] found=" + FormatAddress(found));
        }

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILED " + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }

    private static string FormatAddress(FastGridCellAddress address)
    {
        return address.IsEmpty
            ? "<empty>"
            : "(" + address.Row + "," + address.Column + ")";
    }
}
