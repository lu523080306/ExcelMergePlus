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

        // 一次对比占 2 条（源 + 目标）：容量 4 才能完整保留“当前对 + 上一对”。
        var pairCache = new SheetCache(4);
        pairCache.Put(@"C:\x\a.xlsx", "S1", cfg, t1, sheetA);
        pairCache.Put(@"C:\x\b.xlsx", "S1", cfg, t1, sheetB);
        pairCache.Put(@"C:\x\c.xlsx", "S1", cfg, t1, sheetC);
        pairCache.Put(@"C:\x\d.xlsx", "S1", cfg, t1, sheetA);

        Check("容量 4：上一对两侧都命中",
            pairCache.TryGet(@"C:\x\a.xlsx", "S1", cfg, t1, out hit) &&
            pairCache.TryGet(@"C:\x\b.xlsx", "S1", cfg, t1, out hit));
        Check("容量 4：当前对两侧都命中",
            pairCache.TryGet(@"C:\x\c.xlsx", "S1", cfg, t1, out hit) &&
            pairCache.TryGet(@"C:\x\d.xlsx", "S1", cfg, t1, out hit));

        // 容量 3 时第二对写入会挤掉第一对的一条，切回时必然重读一侧。
        var thrashCache = new SheetCache(3);
        thrashCache.Put(@"C:\x\a.xlsx", "S1", cfg, t1, sheetA);
        thrashCache.Put(@"C:\x\b.xlsx", "S1", cfg, t1, sheetB);
        thrashCache.Put(@"C:\x\c.xlsx", "S1", cfg, t1, sheetC);
        thrashCache.Put(@"C:\x\d.xlsx", "S1", cfg, t1, sheetA);
        Check("容量 3：第一对至少一侧被淘汰",
            !thrashCache.TryGet(@"C:\x\a.xlsx", "S1", cfg, t1, out hit) ||
            !thrashCache.TryGet(@"C:\x\b.xlsx", "S1", cfg, t1, out hit));

        // SheetDiffCache：切回上一个 Sheet 时复用已算好的 diff，不再弹“正在比较”。
        var diffCache = new SheetDiffCache(2);
        var readConfig = new ExcelSheetReadConfig();
        var diffConfig = new ExcelSheetDiffConfig { SrcHeaderIndex = 0, DstHeaderIndex = 0 };
        var diffKey = SheetDiffCache.CreateConfigKey(readConfig, diffConfig);
        var diffA = new ExcelSheetDiff();
        var diffB = new ExcelSheetDiff();
        var diffC = new ExcelSheetDiff();

        diffCache.Put("a", "S", "b", "S", diffKey, t1, t1, diffA);
        ExcelSheetDiff cachedDiff;
        Check("diff 缓存：相同对/配置/时间命中",
            diffCache.TryGet("a", "S", "b", "S", diffKey, t1, t1, out cachedDiff) &&
            ReferenceEquals(cachedDiff, diffA));

        var diffConfig2 = new ExcelSheetDiffConfig { SrcHeaderIndex = 0, DstHeaderIndex = 0, IgnoreCase = true };
        var diffKey2 = SheetDiffCache.CreateConfigKey(readConfig, diffConfig2);
        Check("diff 缓存：比较配置变化不命中",
            !diffCache.TryGet("a", "S", "b", "S", diffKey2, t1, t1, out cachedDiff));

        diffCache.Put("c", "S", "d", "S", diffKey, t2, t2, diffB);
        diffCache.Put("e", "S", "f", "S", diffKey, t2, t2, diffC);
        Check("diff 缓存：容量 2 淘汰最旧对",
            !diffCache.TryGet("a", "S", "b", "S", diffKey, t1, t1, out cachedDiff) &&
            diffCache.TryGet("e", "S", "f", "S", diffKey, t2, t2, out cachedDiff));

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}