using System;
using System.IO;
using ExcelMerge;
using NPOI.XSSF.UserModel;

internal static class FormulaProbe
{
    private static void Main()
    {
        var path = Path.Combine(Path.GetTempPath(), "em_formula_" + Guid.NewGuid().ToString("N") + ".xlsx");

        var wb = new XSSFWorkbook();
        var sheet = wb.CreateSheet("Sheet1");
        var row = sheet.CreateRow(0);
        row.CreateCell(0).SetCellFormula("1+1");

        using (var fs = File.Create(path))
            wb.Write(fs);

        try
        {
            var config = new ExcelSheetReadConfig();
            var npoi = ExcelWorkbook.Create(path, config).Sheets["Sheet1"];
            bool usedStreaming;
            var stream = ExcelWorkbook.CreateSheetStreaming(path, "Sheet1", config, out usedStreaming);

            var npoiValue = npoi.Rows[0].GetValue(0) ?? string.Empty;
            var streamValue = stream.Rows[0].GetValue(0) ?? string.Empty;

            Console.WriteLine("usedStreaming=" + usedStreaming);
            Console.WriteLine("npoi='" + npoiValue + "' stream='" + streamValue + "'");
            Console.WriteLine(npoiValue == streamValue ? "ALL PASS" : "FAIL");
            Environment.Exit(npoiValue == streamValue ? 0 : 1);
        }
        finally
        {
            try { File.Delete(path); } catch { }
        }
    }
}