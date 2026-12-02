using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using ExcelMerge;

internal static class ReadProfileProbe
{
    private static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("usage: ReadProfileProbe <file> [sheet]");
            Environment.Exit(1);
        }

        var path = args[0];
        var sheetName = args.Length > 1
            ? args[1]
            : ExcelWorkbook.GetSheetNames(path).First();

        var process = Process.GetCurrentProcess();
        var heapBefore = GC.GetTotalMemory(true);
        process.Refresh();
        var peakBefore = process.PeakWorkingSet64;

        bool usedStreaming;
        var sheet = ExcelWorkbook.CreateSheetStreaming(
            path, sheetName, new ExcelSheetReadConfig(), out usedStreaming);

        var heapAfter = GC.GetTotalMemory(true);
        process.Refresh();
        var peakAfter = process.PeakWorkingSet64;

        long slots = 0;
        long nonEmpty = 0;
        var unique = new HashSet<string>(StringComparer.Ordinal);
        foreach (var row in sheet.Rows.Values)
        {
            slots += row.CellCount;
            for (var c = 0; c < row.CellCount; c++)
            {
                var value = row.GetValue(c);
                if (value == null)
                    continue;

                nonEmpty++;
                unique.Add(value);
            }
        }

        var empty = slots - nonEmpty;
        Console.WriteLine("file=" + Path.GetFileName(path));
        Console.WriteLine("sheet=" + sheetName + " streaming=" + usedStreaming);
        Console.WriteLine("rows=" + sheet.Rows.Count + " slots=" + slots +
                          " nonEmpty=" + nonEmpty + " empty=" + empty +
                          " fill=" + Percent(nonEmpty, slots));
        Console.WriteLine("uniqueValues=" + unique.Count + " duplicateCells=" +
                          (nonEmpty - unique.Count) + " duplicate=" +
                          Percent(nonEmpty - unique.Count, nonEmpty));
        Console.WriteLine("managedHeapBefore=" + Mb(heapBefore) + " MB");
        Console.WriteLine("managedHeapAfter=" + Mb(heapAfter) + " MB");
        Console.WriteLine("managedHeapDelta=" + Mb(heapAfter - heapBefore) + " MB");
        Console.WriteLine("peakWorkingSetBefore=" + Mb(peakBefore) + " MB");
        Console.WriteLine("peakWorkingSetAfter=" + Mb(peakAfter) + " MB");
        Console.WriteLine("peakDelta=" + Mb(peakAfter - peakBefore) + " MB");
    }

    private static string Percent(long part, long total)
    {
        if (total <= 0)
            return "n/a";
        return (part * 100.0 / total).ToString("0.0") + "%";
    }

    private static long Mb(long bytes)
    {
        return bytes / (1024 * 1024);
    }
}
