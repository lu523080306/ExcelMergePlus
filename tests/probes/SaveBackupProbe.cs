using System;
using System.IO;
using ExcelMerge.GUI.Models;

/// <summary>P0-4：多目标保存的回滚点（备份/还原/清理/去重/占用失败）。</summary>
internal static class SaveBackupProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name +
                          (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static void Main()
    {
        var dir = Path.Combine(Path.GetTempPath(), "em_bakprobe_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);

        var fileA = Path.Combine(dir, "a.txt");
        var fileB = Path.Combine(dir, "b.txt");
        File.WriteAllText(fileA, "A");
        File.WriteAllText(fileB, "B");

        try
        {
            var set = new SaveBackupSet();
            string error;
            Check("备份创建成功", set.Create(new[] { fileA, fileB, fileA }, out error), error);
            Check("重复路径去重（Count=2）", set.Count == 2, "count=" + set.Count);

            // 模拟“第一个文件已写入、第二个失败”
            File.WriteAllText(fileA, "A-modified");
            File.WriteAllText(fileB, "B-modified");

            var errors = set.Restore();
            Check("回滚无错误", errors.Count == 0, string.Join("; ", errors));
            Check("A 已还原", File.ReadAllText(fileA) == "A", File.ReadAllText(fileA));
            Check("B 已还原", File.ReadAllText(fileB) == "B", File.ReadAllText(fileB));

            set.Delete();
            Check("删除备份后 Count=0", set.Count == 0);

            var missing = new SaveBackupSet();
            Check("不存在的目标被跳过",
                missing.Create(new[] { Path.Combine(dir, "missing.txt") }, out error) && missing.Count == 0);

            // 目标被独占占用 → 备份失败，且不留下半套备份
            using (var fs = new FileStream(fileA, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                var locked = new SaveBackupSet();
                var ok = locked.Create(new[] { fileA }, out error);
                Check("目标被独占占用 → 备份失败", !ok && !string.IsNullOrEmpty(error), error);
                Check("失败后 Count=0", locked.Count == 0, "count=" + locked.Count);
            }
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}