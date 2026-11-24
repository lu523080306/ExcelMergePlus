using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelMerge;

internal static class ReaderEquivalenceProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        if (!ok || detail.Length > 0)
            Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name + (detail.Length == 0 ? "" : "  " + detail));
        if (!ok)
            fails++;
    }

    private static void Main(string[] args)
    {
        var config = new ExcelSheetReadConfig();

        foreach (var path in args)
        {
            Console.WriteLine("=== " + Path.GetFileName(path) + " ===");
            try
            {
                var npoiWb = ExcelWorkbook.Create(path, config);
                var npoiSheet = npoiWb.Sheets.Values.FirstOrDefault();
                if (npoiSheet == null)
                {
                    Check("NPOI 读取", false, "没有 sheet");
                    continue;
                }

                bool usedStreaming;
                var streamSheet = ExcelWorkbook.CreateSheetStreaming(
                    path, npoiSheet.Name, config, out usedStreaming);

                Check("使用流式读取", usedStreaming);
                Check("行数一致", npoiSheet.Rows.Count == streamSheet.Rows.Count,
                    "npoi=" + npoiSheet.Rows.Count + " stream=" + streamSheet.Rows.Count);

                var npoiRows = new List<ExcelRow>(npoiSheet.Rows.Values);
                var streamRows = new List<ExcelRow>(streamSheet.Rows.Values);
                var maxRows = Math.Min(npoiRows.Count, streamRows.Count);
                var cellCountDiffs = 0;
                var valueDiffs = 0;

                for (var r = 0; r < maxRows; r++)
                {
                    var npoiRow = npoiRows[r];
                    var streamRow = streamRows[r];

                    if (npoiRow.Cells.Count != streamRow.Cells.Count)
                    {
                        cellCountDiffs++;
                        if (cellCountDiffs <= 5)
                            Console.WriteLine("  row " + r + " cells npoi=" + npoiRow.Cells.Count +
                                " stream=" + streamRow.Cells.Count);
                    }

                    var maxCols = Math.Min(npoiRow.Cells.Count, streamRow.Cells.Count);
                    for (var c = 0; c < maxCols; c++)
                    {
                        if (npoiRow.Cells[c].Value != streamRow.Cells[c].Value)
                        {
                            valueDiffs++;
                            if (valueDiffs <= 5)
                                Console.WriteLine("  row " + r + " col " + c +
                                    " npoi='" + npoiRow.Cells[c].Value +
                                    "' stream='" + streamRow.Cells[c].Value + "'");
                        }
                    }

                    if (r >= 500)
                        break;
                }

                Check("前 " + Math.Min(maxRows, 501) + " 行列数一致", cellCountDiffs == 0,
                    "diffs=" + cellCountDiffs);
                Check("前 " + Math.Min(maxRows, 501) + " 行值一致", valueDiffs == 0,
                    "diffs=" + valueDiffs);
            }
            catch (Exception ex)
            {
                Check("读取异常", false, ex.GetType().Name + ": " + ex.Message);
            }
        }

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}