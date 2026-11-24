using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using ExcelMerge;
using ExcelMerge.GUI;
using ExcelMerge.GUI.Models;
using FastWpfGrid;

/// <summary>
/// 大表打开耗时分段测量：读取 / diff / 汇总 / 模型构建（含显示开窗）/
/// 隐藏等价行 / 小地图（CreateColorMap + 行×列定义）。
/// 只测量数据与模型层，WPF 实际 measure/arrange 无法在无窗口环境下复现。
/// 用法：PerfProbe.exe src.xlsx dst.xlsx SheetName
/// </summary>
internal static class PerfProbe
{
    private static long startMem;
    private static int gen0Start;

    private static void Begin()
    {
        startMem = GC.GetTotalMemory(false);
        gen0Start = GC.CollectionCount(0);
    }

    private static void End(string name, Stopwatch sw)
    {
        sw.Stop();
        var mem = GC.GetTotalMemory(false) - startMem;
        var gen0 = GC.CollectionCount(0) - gen0Start;
        Console.WriteLine(
            string.Format("{0,-26} {1,8} ms  mem {2,10} KB  gen0 {3,6}",
                name,
                sw.ElapsedMilliseconds,
                mem / 1024,
                gen0));
    }

    [STAThread]
    private static void Main(string[] args)
    {
        if (args.Length < 3)
        {
            Console.WriteLine("usage: PerfProbe <src.xlsx> <dst.xlsx> <sheetName>");
            Environment.Exit(2);
        }

        // DiffGridModel 的 GetCell 会读 App.Instance.Setting。
        var app = new App();
        typeof(App).GetProperty("Setting").SetValue(
            app, ExcelMerge.GUI.Settings.ApplicationSetting.Load(), null);

        var srcPath = args[0];
        var dstPath = args[1];
        var sheetName = args[2];

        var config = new ExcelSheetReadConfig();
        var diffConfig = new ExcelSheetDiffConfig { SrcHeaderIndex = 0, DstHeaderIndex = 0 };

        ExcelSheet srcSheet, dstSheet;

        var sw = Stopwatch.StartNew();
        Begin();
        bool usedStreaming;
        srcSheet = ExcelWorkbook.CreateSheetStreaming(srcPath, sheetName, config, out usedStreaming);
        dstSheet = ExcelWorkbook.CreateSheetStreaming(dstPath, sheetName, config, out usedStreaming);
        End("read(stream)", sw);
        Console.WriteLine("  rows=" + srcSheet.Rows.Count + "/" + dstSheet.Rows.Count +
                          " usedStreaming=" + usedStreaming);

        sw = Stopwatch.StartNew();
        Begin();
        var diff = ExcelSheet.Diff(srcSheet, dstSheet, diffConfig);
        End("ExcelSheet.Diff", sw);

        sw = Stopwatch.StartNew();
        Begin();
        var summary = diff.CreateSummary();
        End("CreateSummary", sw);
        Console.WriteLine("  modifiedCell=" + summary.ModifiedCellCount +
                          " modifiedRow=" + summary.ModifiedRowCount +
                          " addedRow=" + summary.AddedRowCount +
                          " removedRow=" + summary.RemovedRowCount);

        var session = new MergeSession();
        var overlay = new MergeOverlay(session, srcPath, sheetName, dstPath, sheetName);

        sw = Stopwatch.StartNew();
        Begin();
        var srcModel = new DiffGridModel(diff, DiffType.Source, overlay);
        End("model(src) ctor", sw);

        sw = Stopwatch.StartNew();
        Begin();
        var dstModel = new DiffGridModel(diff, DiffType.Dest, overlay);
        End("model(dst) ctor", sw);

        sw = Stopwatch.StartNew();
        Begin();
        srcModel.ShowEqualRows();
        dstModel.ShowEqualRows();
        End("ShowEqualRows x2", sw);

        sw = Stopwatch.StartNew();
        Begin();
        srcModel.HideEqualRows();
        dstModel.HideEqualRows();
        End("HideEqualRows x2", sw);

        // 回到“显示全部（大表仍开窗）”，与 ExecuteDiff 结束时的状态一致。
        srcModel.ShowEqualRows();
        dstModel.ShowEqualRows();

        var srcGrid = new FastGridControl { Model = srcModel };
        var dstGrid = new FastGridControl { Model = dstModel };

        var handlerType = typeof(App).Assembly.GetType("ExcelMerge.GUI.Views.DiffViewEventHandler");
        var colorMapMethod = handlerType.GetMethod(
            "CreateColorMap", BindingFlags.NonPublic | BindingFlags.Static);
        var defMethod = handlerType.GetMethod(
            "UpdateLocationGridDefinisions", BindingFlags.NonPublic | BindingFlags.Instance);
        var handler = Activator.CreateInstance(handlerType, "perf");

        var srcVisible = srcModel.RowCount - srcModel.GetHiddenRows(srcGrid).Count;
        var dstVisible = dstModel.RowCount - dstModel.GetHiddenRows(dstGrid).Count;
        Console.WriteLine("  visibleRows(src/dst)=" + srcVisible + "/" + dstVisible +
                          " columns=" + srcModel.ColumnCount);

        sw = Stopwatch.StartNew();
        Begin();
        var colorMap = colorMapMethod.Invoke(null, new object[] { srcGrid });
        End("CreateColorMap(src)", sw);
        Console.WriteLine("  colorMapRows=" + ((System.Collections.ICollection)colorMap).Count);

        sw = Stopwatch.StartNew();
        Begin();
        colorMapMethod.Invoke(null, new object[] { dstGrid });
        End("CreateColorMap(dst)", sw);

        sw = Stopwatch.StartNew();
        Begin();
        var grid = new Grid();
        defMethod.Invoke(handler, new object[] { grid, new Size(220, 640), srcVisible, srcModel.ColumnCount });
        End("LocationGridDefs(src)", sw);
        Console.WriteLine("  rowDefs=" + grid.RowDefinitions.Count +
                          " colDefs=" + grid.ColumnDefinitions.Count);

        // 近似 SyncRowHeight：每个可见行按列数取一次单元格内容高度输入。
        sw = Stopwatch.StartNew();
        Begin();
        var cells = 0;
        for (var i = 0; i < srcVisible; i++)
        {
            for (var j = 0; j < srcModel.ColumnCount; j++)
            {
                var text = srcModel.GetCellText(i, j, true);
                cells++;
            }
        }
        End("CellText sweep (src)", sw);
        Console.WriteLine("  cells=" + cells);

        Console.WriteLine("---");
        Console.WriteLine("fileSizeMB=" + (new FileInfo(srcPath).Length / 1024.0 / 1024.0).ToString("0.0"));
    }
}