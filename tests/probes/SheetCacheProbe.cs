using System;
using ExcelMerge;
using ExcelMerge.GUI.Models;

/// <summary>O1：SheetCache 的命中/失效/LRU 行为。</summary>
internal static class SheetCacheProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static ExcelSheet Sheet(string name)
    {
        return new ExcelSheet { Name = name };
    }

    private static void Main()
    {
        var t1 = new DateTime(2026, 11, 24, 10, 0, 0, DateTimeKind.Utc);
        var t2 = t1.AddMinutes(5);
        const string cfg = "0000";
        const string cfg2 = "1000";

        var cache = new SheetCache(2);
        var sheetA = Sheet("A");
        var sheetB = Sheet("B");
        var sheetC = Sheet("C");

        cache.Put(@"C:\x\a.xlsx", "S1", cfg, t1, sheetA);
        ExcelSheet hit;
        Check("相同路径/Sheet/配置/时间 → 命中",
            cache.TryGet(@"C:\x\a.xlsx", "S1", cfg, t1, out hit) && ReferenceEquals(hit, sheetA));

        Check("路径大小写不敏感",
            cache.TryGet(@"c:\X\A.XLSX", "s1", cfg, t1, out hit) && ReferenceEquals(hit, sheetA));

        Check("写入时间变化 → 不命中",
            !cache.TryGet(@"C:\x\a.xlsx", "S1", cfg, t2, out hit));
        Check("失效条目被淘汰", cache.Count == 0, "count=" + cache.Count);

        cache.Put(@"C:\x\a.xlsx", "S1", cfg, t1, sheetA);
        Check("读取配置变化 → 不命中",
            !cache.TryGet(@"C:\x\a.xlsx", "S1", cfg2, t1, out hit));

        // LRU：容量 2，访问 A 后加入 C，淘汰未被访问的 B
        cache.Clear();
        cache.Put(@"C:\x\a.xlsx", "S1", cfg, t1, sheetA);
        cache.Put(@"C:\x\b.xlsx", "S1", cfg, t1, sheetB);
        Check("访问 A 刷新使用时间",
            cache.TryGet(@"C:\x\a.xlsx", "S1", cfg, t1, out hit));
        cache.Put(@"C:\x\c.xlsx", "S1", cfg, t1, sheetC);

        Check("容量 2：A 保留", cache.TryGet(@"C:\x\a.xlsx", "S1", cfg, t1, out hit));
        Check("容量 2：B 被淘汰", !cache.TryGet(@"C:\x\b.xlsx", "S1", cfg, t1, out hit));
        Check("容量 2：C 保留", cache.TryGet(@"C:\x\c.xlsx", "S1", cfg, t1, out hit));

        cache.Clear();
        Check("Clear 后为空", cache.Count == 0, "count=" + cache.Count);

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}