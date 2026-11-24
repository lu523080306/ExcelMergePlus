using System;
using System.Diagnostics;
using System.IO;
using NPOI.SS.UserModel;

/// <summary>
/// P4 基线：保存走的是 NPOI 全量打开 + 全量重写整个工作簿，测这两段耗时。
/// 用法：SaveBench.exe file.xlsx
/// </summary>
internal static class SaveBench
{
    private static void Main(string[] args)
    {
        var path = args[0];
        var tmp = Path.Combine(
            Path.GetTempPath(), "emsave_" + Guid.NewGuid().ToString("N") + Path.GetExtension(path));

        var sw = Stopwatch.StartNew();
        var wb = WorkbookFactory.Create(path);
        var openMs = sw.ElapsedMilliseconds;

        sw.Restart();
        using (var fs = File.Create(tmp))
            wb.Write(fs);
        var writeMs = sw.ElapsedMilliseconds;

        var xssf = wb as NPOI.XSSF.UserModel.XSSFWorkbook;
        if (xssf != null)
        {
            try { xssf.Package.Close(); } catch { }
        }

        Console.WriteLine("open  " + openMs + " ms");
        Console.WriteLine("write " + writeMs + " ms  outputMB=" +
                          (new FileInfo(tmp).Length / 1024.0 / 1024.0).ToString("0.0"));

        try { File.Delete(tmp); } catch { }
    }
}