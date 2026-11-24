using System;
using System.Diagnostics;
using System.IO;
using ExcelMerge;
using NPOI.SS.UserModel;

internal static class StreamingBench
{
    private static void Main(string[] args)
    {
        var path = args[0];
        var sheetName = args[1];
        var config = new ExcelSheetReadConfig();

        var npoiWatch = Stopwatch.StartNew();
        var npoiWb = WorkbookFactory.Create(path);
        ExcelSheet npoiSheet;
        try
        {
            var index = npoiWb.GetSheetIndex(sheetName);
            npoiSheet = ExcelSheet.Create(npoiWb.GetSheetAt(index), config);
        }
        finally
        {
            var xssf = npoiWb as NPOI.XSSF.UserModel.XSSFWorkbook;
            if (xssf != null) { try { xssf.Package.Close(); } catch { } }
        }
        npoiWatch.Stop();

        var streamWatch = Stopwatch.StartNew();
        bool usedStreaming;
        var streamSheet = ExcelWorkbook.CreateSheetStreaming(path, sheetName, config, out usedStreaming);
        streamWatch.Stop();

        Console.WriteLine("sheet=" + sheetName);
        Console.WriteLine("npoi   = " + npoiWatch.ElapsedMilliseconds + " ms, rows=" + npoiSheet.Rows.Count);
        Console.WriteLine("stream = " + streamWatch.ElapsedMilliseconds + " ms, rows=" + streamSheet.Rows.Count +
            ", usedStreaming=" + usedStreaming);
        Console.WriteLine("fileSizeMB=" + (new FileInfo(path).Length / 1024.0 / 1024.0).ToString("0.0"));
    }
}