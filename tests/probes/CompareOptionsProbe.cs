using System;
using System.Collections.Generic;
using ExcelMerge;

// 验证 ExcelSheetDiffConfig 的 IgnoreCase / IgnoreWhitespace 比较策略。
// 默认（false/false）必须保持严格的序数比较；开启后对应的假差异应消失。
internal static class CompareOptionsProbe
{
    private static int failures;

    private static ExcelSheet Make(params string[][] rows)
    {
        var sheet = new ExcelSheet();
        for (var r = 0; r < rows.Length; r++)
        {
            var cells = new List<ExcelCell>();
            for (var c = 0; c < rows[r].Length; c++)
                cells.Add(new ExcelCell(rows[r][c], c, r));
            sheet.Rows.Add(r, new ExcelRow(r, r, cells));
        }
        return sheet;
    }

    private static ExcelSheetDiffSummary Diff(ExcelSheet a, ExcelSheet b, bool ignoreCase, bool ignoreWhitespace)
    {
        var config = new ExcelSheetDiffConfig
        {
            IgnoreCase = ignoreCase,
            IgnoreWhitespace = ignoreWhitespace,
        };
        return ExcelSheet.Diff(a, b, config).CreateSummary();
    }

    private static void Check(string name, bool expected, bool actual)
    {
        var ok = expected == actual;
        Console.WriteLine((ok ? "  [OK] " : "  [FAIL] ") + name + " expected=" + expected + " actual=" + actual);
        if (!ok)
            failures++;
    }

    private static void Main()
    {
        Console.WriteLine("== compare options ==");

        var caseA = Make(new[] { "ABC", "x" });
        var caseB = Make(new[] { "abc", "x" });
        Check("default case-sensitive detects diff", true, Diff(caseA, caseB, false, false).HasDiff);
        Check("ignore case removes diff", false, Diff(caseA, caseB, true, false).HasDiff);

        var wsA = Make(new[] { " A " });
        var wsB = Make(new[] { "A" });
        Check("default whitespace detects diff", true, Diff(wsA, wsB, false, false).HasDiff);
        Check("ignore whitespace removes diff", false, Diff(wsA, wsB, false, true).HasDiff);

        var mixA = Make(new[] { " A " });
        var mixB = Make(new[] { "a" });
        Check("ignore case only still sees whitespace diff", true, Diff(mixA, mixB, true, false).HasDiff);
        Check("ignore case + whitespace removes diff", false, Diff(mixA, mixB, true, true).HasDiff);

        Console.WriteLine(failures == 0 ? "ALL PASS" : ("FAILURES=" + failures));
        Environment.Exit(failures == 0 ? 0 : 1);
    }
}
