using System;
using System.Diagnostics;
using ExcelMerge;

/// <summary>
/// 验证 ExcelSheetDiff.CreateRow() 的 O(N^2)：内部用 Rows.Keys.Last() 求下一个行号。
/// 用法：CreateRowProbe.exe [rows]
/// </summary>
internal static class CreateRowProbe
{
    private static void Main(string[] args)
    {
        var n = args.Length > 0 ? int.Parse(args[0]) : 48000;
        var thresholdMs = args.Length > 1 ? int.Parse(args[1]) : 0;

        long last = 0;
        foreach (var count in new[] { n / 4, n / 2, n })
        {
            var diff = new ExcelSheetDiff();
            var sw = Stopwatch.StartNew();
            for (var i = 0; i < count; i++)
                diff.CreateRow();

            sw.Stop();
            last = sw.ElapsedMilliseconds;
            Console.WriteLine("CreateRow x" + count + " = " + last + " ms");
        }

        if (thresholdMs > 0 && last > thresholdMs)
        {
            Console.WriteLine("FAIL: CreateRow x" + n + " = " + last + " ms > " + thresholdMs + " ms（疑似 O(N^2) 回归）");
            Environment.Exit(1);
        }
    }
}