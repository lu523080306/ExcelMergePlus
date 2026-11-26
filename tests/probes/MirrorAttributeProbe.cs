using System;
using System.IO;
using ExcelMerge;

/// <summary>
/// 回归：内容等价时用对侧字节覆盖目标，必须保留目标自身的文件属性。
/// SVN 传给外部 diff 的历史副本是只读的，覆盖时不能把只读位带到工作副本上。
/// </summary>
internal static class MirrorAttributeProbe
{
    private static int fails;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name + (string.IsNullOrEmpty(detail) ? "" : "  " + detail));
        if (!ok) fails++;
    }

    private static void Main(string[] args)
    {
        var fixture = args[0];
        var dir = Path.Combine(Path.GetTempPath(), "emmirror_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);

        try
        {
            var target = Path.Combine(dir, "target.xlsx");
            var peer = Path.Combine(dir, "peer.xlsx");
            File.Copy(fixture, target);
            File.Copy(fixture, peer);

            // 模拟 SVN 历史副本：只读。
            File.SetAttributes(peer, File.GetAttributes(peer) | FileAttributes.ReadOnly);
            var targetAttributes = File.GetAttributes(target);

            string error;
            var mirrored = WorkbookFileMirror.TryMirrorIfEquivalent(target, peer, out error);

            Check("内容等价时执行了字节覆盖", mirrored, error ?? "");
            Check("目标仍可写（只读位未从对侧带过来）",
                (File.GetAttributes(target) & FileAttributes.ReadOnly) == 0,
                "attributes=" + File.GetAttributes(target));
            Check("目标属性与覆盖前一致",
                File.GetAttributes(target) == targetAttributes,
                "before=" + targetAttributes + " after=" + File.GetAttributes(target));
            Check("目标字节等于对侧",
                Convert.ToBase64String(File.ReadAllBytes(target)) ==
                Convert.ToBase64String(File.ReadAllBytes(peer)));

            // 内容不同时不应改动目标，更不应改属性。
            if (args.Length > 1)
            {
                var other = Path.Combine(dir, "other.xlsx");
                File.Copy(args[1], other);
                var beforeChange = File.GetAttributes(target);
                var different = WorkbookFileMirror.TryMirrorIfEquivalent(target, other, out error);
                Check("内容不同时不覆盖", !different, error ?? "");
                Check("内容不同时目标属性不变",
                    File.GetAttributes(target) == beforeChange,
                    "attributes=" + File.GetAttributes(target));
            }
        }
        finally
        {
            foreach (var file in Directory.GetFiles(dir))
            {
                try { File.SetAttributes(file, FileAttributes.Normal); } catch { }
            }
            try { Directory.Delete(dir, true); } catch { }
        }

        Console.WriteLine(fails == 0 ? "ALL PASS" : "FAILS=" + fails);
        Environment.Exit(fails == 0 ? 0 : 1);
    }
}
