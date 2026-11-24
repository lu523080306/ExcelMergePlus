using System;
using System.Collections;
using System.Collections.Generic;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Shapes;
using ExcelMerge;
using ExcelMerge.GUI;
using ExcelMerge.GUI.Models;
using FastWpfGrid;

/// <summary>
/// O5/O6：小地图只遍历差异行、行列定义复用；O7：大表显示窗口不重复构建。
/// </summary>
internal static class MiniMapProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    [STAThread]
    private static void Main()
    {
        var app = new App();
        typeof(App).GetProperty("Setting").SetValue(
            app, ExcelMerge.GUI.Settings.ApplicationSetting.Load(), null);

        // ---- 小 diff：1 修改行 + 1 新增行 + 1 等值行 ----
        var diff = new ExcelSheetDiff();
        var modified = diff.CreateRow(
            new ExcelRow(0, 0, new[] { new ExcelCell("a", 0, 0) }),
            new ExcelRow(0, 0, new[] { new ExcelCell("b", 0, 0) }));
        modified.CreateCell(
            new ExcelCell("a", 0, 0), new ExcelCell("b", 0, 0), 0, ExcelCellStatus.Modified);

        var added = diff.CreateRow(null, new ExcelRow(1, 1, new[] { new ExcelCell("c", 0, 1) }));
        added.CreateCell(
            new ExcelCell(string.Empty, 0, 1, true), new ExcelCell("c", 0, 1), 0, ExcelCellStatus.Added);

        var equal = diff.CreateRow(
            new ExcelRow(2, 2, new[] { new ExcelCell("x", 0, 2) }),
            new ExcelRow(2, 2, new[] { new ExcelCell("x", 0, 2) }));
        equal.CreateCell(
            new ExcelCell("x", 0, 2), new ExcelCell("x", 0, 2), 0, ExcelCellStatus.None);

        var session = new MergeSession();
        var overlay = new MergeOverlay(session, @"C:\T\a.xlsx", "S", @"C:\T\b.xlsx", "S");
        var model = new DiffGridModel(diff, DiffType.Source, overlay);
        var grid = new FastGridControl { Model = model };

        var gui = typeof(App).Assembly;
        var handlerType = gui.GetType("ExcelMerge.GUI.Views.DiffViewEventHandler", true);
        var handler = Activator.CreateInstance(
            handlerType, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
            null, new object[] { "src" }, null);

        var defMethod = handlerType.GetMethod(
            "UpdateLocationGridDefinisions", BindingFlags.NonPublic | BindingFlags.Instance);
        var mapMethod = handlerType.GetMethod(
            "CreateColorMap", BindingFlags.NonPublic | BindingFlags.Static);
        var colorMethod = handlerType.GetMethod(
            "UpdateLocationGridColors", BindingFlags.NonPublic | BindingFlags.Instance);

        var locationGrid = new Grid();
        defMethod.Invoke(handler, new object[] { locationGrid, new Size(220, 640), 3, 1 });
        Check("小地图行列定义 = 3×1",
            locationGrid.RowDefinitions.Count == 3 && locationGrid.ColumnDefinitions.Count == 1,
            locationGrid.RowDefinitions.Count + "x" + locationGrid.ColumnDefinitions.Count);

        var firstRowDefinition = locationGrid.RowDefinitions[0];
        defMethod.Invoke(handler, new object[] { locationGrid, new Size(500, 640), 3, 1 });
        Check("行列数不变时复用定义对象",
            ReferenceEquals(locationGrid.RowDefinitions[0], firstRowDefinition));

        var colorMap = mapMethod.Invoke(null, new object[] { grid });
        var colorMapCount = ((ICollection)colorMap).Count;
        Check("只生成差异行的颜色（2 行）", colorMapCount == 2, "count=" + colorMapCount);

        var viewport = new Rectangle();
        colorMethod.Invoke(handler, new object[] { locationGrid, colorMap, viewport });
        var rectangles = new List<Rectangle>();
        foreach (var child in locationGrid.Children)
        {
            var rectangle = child as Rectangle;
            if (rectangle != null)
                rectangles.Add(rectangle);
        }

        Check("小地图生成了颜色矩形", rectangles.Count > 0, "rects=" + rectangles.Count);
        var hasFill = rectangles.TrueForAll(r => r.Fill != null);
        Check("每个矩形都有颜色", hasFill);
        Check("等值行未生成矩形",
            rectangles.TrueForAll(r => Grid.GetRow(r) != 2));

        // 合并（模拟 DiffView 的 patch）后，小地图颜色必须随会话状态消失
        session.Apply(new[]
        {
            new CellPatch(
                new CellKey(@"C:\T\b.xlsx", "S", 0, 0),
                "b",
                ExcelCellStatus.None,
                PatchKind.Value,
                0,
                0,
                ExcelCellStatus.Modified)
        }, "probe");

        var colorMapAfterMerge = mapMethod.Invoke(null, new object[] { grid });
        var afterMergeCount = ((ICollection)colorMapAfterMerge).Count;
        Check("合并后已解决的差异行不再有颜色", afterMergeCount == 1, "count=" + afterMergeCount);

        session.Undo();
        var colorMapAfterUndo = mapMethod.Invoke(null, new object[] { grid });
        var afterUndoCount = ((ICollection)colorMapAfterUndo).Count;
        Check("撤销后差异行颜色恢复", afterUndoCount == 2, "count=" + afterUndoCount);

        // ---- 大表显示窗口：ShowEqualRows 不应重建同一窗口 ----
        var bigDiff = new ExcelSheetDiff();
        var rows = new List<ExcelRowDiff>(10001);
        for (var i = 0; i <= 10000; i++)
        {
            var status = i == 5000 ? ExcelCellStatus.Modified : ExcelCellStatus.None;
            var srcValue = "v" + i;
            var dstValue = i == 5000 ? "changed" : srcValue;
            var row = bigDiff.CreateRow(
                new ExcelRow(i, i, new[] { new ExcelCell(srcValue, 0, i) }),
                new ExcelRow(i, i, new[] { new ExcelCell(dstValue, 0, i) }));
            row.CreateCell(
                new ExcelCell(srcValue, 0, i), new ExcelCell(dstValue, 0, i), 0, status);
            rows.Add(row);
        }

        var bigSession = new MergeSession();
        var bigOverlay = new MergeOverlay(bigSession, @"C:\T\a.xlsx", "S", @"C:\T\b.xlsx", "S");
        var bigModel = new DiffGridModel(bigDiff, DiffType.Source, bigOverlay);
        var bigGrid = new FastGridControl { Model = bigModel };

        var hiddenBefore = bigModel.GetHiddenRows(bigGrid);
        var hiddenCountBefore = hiddenBefore.Count;
        Check("大表显示窗口隐藏了等值行", hiddenCountBefore > 9000, "hidden=" + hiddenCountBefore);

        bigModel.ShowEqualRows();
        var hiddenAfter = bigModel.GetHiddenRows(bigGrid);
        Check("ShowEqualRows 复用同一隐藏集合（不重建窗口）",
            ReferenceEquals(hiddenBefore, hiddenAfter),
            "before=" + hiddenCountBefore + " after=" + hiddenAfter.Count);

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}