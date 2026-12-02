using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using ExcelMerge;

internal static class SparseReadBench
{
    private static void Main(string[] args)
    {
        var rows = args.Length > 0 ? int.Parse(args[0]) : 50000;
        var columns = args.Length > 1 ? int.Parse(args[1]) : 50;
        var filled = args.Length > 2 ? int.Parse(args[2]) : 5;
        var diffRows = args.Length > 3 ? int.Parse(args[3]) : 0;

        var path = Path.Combine(Path.GetTempPath(), "em_sparse_bench_" + Guid.NewGuid().ToString("N") + ".csv");
        var pathB = Path.Combine(Path.GetTempPath(), "em_sparse_bench_b_" + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            WriteCsv(path, rows, columns, filled, 0);

            var process = Process.GetCurrentProcess();
            var before = GC.GetTotalMemory(true);
            var peakBefore = process.PeakWorkingSet64;

            var sheet = ExcelSheet.CreateFromCsv(path, new ExcelSheetReadConfig());

            var after = GC.GetTotalMemory(true);
            process.Refresh();
            var peakAfter = process.PeakWorkingSet64;

            string diffSummary = string.Empty;
            if (diffRows > 0)
            {
                WriteCsv(pathB, rows, columns, filled, diffRows);
                var sheetB = ExcelSheet.CreateFromCsv(pathB, new ExcelSheetReadConfig());
                var diff = ExcelSheet.Diff(sheet, sheetB, new ExcelSheetDiffConfig());
                var summary = diff.CreateSummary();
                var diffHeap = GC.GetTotalMemory(true);
                process.Refresh();
                var peakDiff = process.PeakWorkingSet64;
                diffSummary = "diffHeapDelta=" + Mb(diffHeap - before) + " MB" + Environment.NewLine +
                              "peakAfterDiff=" + Mb(peakDiff) + " MB" + Environment.NewLine +
                              "diff=" + summary.ModifiedCellCount + " cells / " +
                              summary.ModifiedRowCount + " rows";

                GC.KeepAlive(diff);
                GC.KeepAlive(sheetB);
                after = diffHeap;
                peakAfter = peakDiff;
            }

            long nonEmpty = 0;
            long slots = 0;
            foreach (var pair in sheet.Rows)
            {
                slots += pair.Value.CellCount;
                for (var c = 0; c < pair.Value.CellCount; c++)
                {
                    if (pair.Value.GetValue(c) != null)
                        nonEmpty++;
                }
            }

            // 模拟旧读取模型：每个非空格都建 ExcelCell（值模型优化前每格一个对象）。
            var denseKeepAlive = new System.Collections.Generic.List<ExcelCell>();
            foreach (var pair in sheet.Rows)
            {
                var row = pair.Value;
                for (var c = 0; c < row.CellCount; c++)
                {
                    var value = row.GetValue(c);
                    if (value != null)
                        denseKeepAlive.Add(new ExcelCell(value, c, row.OriginalRowIndex));
                }
            }

            var denseMemory = GC.GetTotalMemory(true);
            process.Refresh();
            var peakDense = process.PeakWorkingSet64;

            Console.WriteLine("rows=" + rows + " cols=" + columns + " filled=" + filled +
                              (diffRows > 0 ? " diffRows=" + diffRows : string.Empty));
            Console.WriteLine("logicalSlots=" + slots + " nonEmptyCells=" + nonEmpty);
            Console.WriteLine("sparseHeapDelta=" + Mb(after - before) + " MB");
            Console.WriteLine("denseExtra=" + Mb(denseMemory - after) + " MB  (非空 ExcelCell 对象)");
            Console.WriteLine("peakBeforeRead=" + Mb(peakBefore) + " MB");
            Console.WriteLine("peakAfterRead=" + Mb(peakAfter) + " MB");
            Console.WriteLine("peakAfterDenseSim=" + Mb(peakDense) + " MB");
            if (diffSummary.Length > 0)
                Console.WriteLine(diffSummary);
            GC.KeepAlive(denseKeepAlive);
        }
        finally
        {
            try { File.Delete(path); } catch { }
            try { File.Delete(pathB); } catch { }
        }
    }

    private static void WriteCsv(string path, int rows, int columns, int filled, int mutateRows)
    {
        using (var sw = new StreamWriter(path, false, new UTF8Encoding(false)))
        {
            for (var r = 0; r < rows; r++)
            {
                var sb = new StringBuilder(columns * 8);
                for (var c = 0; c < columns; c++)
                {
                    if (c > 0)
                        sb.Append(',');
                    if (c < filled)
                    {
                        sb.Append("v").Append(r % 100);
                        if (r < mutateRows && c == 0)
                            sb.Append('d');
                    }
                }

                sw.Write(sb.ToString());
                sw.Write('\n');
            }
        }
    }

    private static long Mb(long bytes)
    {
        return bytes / (1024 * 1024);
    }
}
