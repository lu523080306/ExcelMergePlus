using System;
using System.Collections.Generic;
using ExcelMerge;

namespace ExcelMerge.GUI.Models
{
    /// <summary>
    /// 已计算 Sheet 对的差异结果缓存。SheetCache 只缓存“解析后的 Sheet”，
    /// 切回上一个 Sheet 时仍会重新执行 ExcelSheet.Diff（大表会弹“正在比较”）。
    /// 这里按「源/目标路径 + Sheet 名 + 读取配置 + 比较配置 + 文件写入时间」缓存 diff，
    /// 容量按“对”计，默认当前对 + 上一对。
    /// </summary>
    public sealed class SheetDiffCache
    {
        private sealed class Entry
        {
            public string SrcPath;
            public string SrcSheet;
            public string DstPath;
            public string DstSheet;
            public string ConfigKey;
            public DateTime SrcWriteTimeUtc;
            public DateTime DstWriteTimeUtc;
            public ExcelSheetDiff Diff;
            public long UsedAt;
        }

        private readonly object sync = new object();
        private readonly List<Entry> entries = new List<Entry>();
        private readonly int capacity;
        private long clock;

        public SheetDiffCache(int capacity = 2)
        {
            if (capacity < 1)
                throw new ArgumentOutOfRangeException("capacity");

            this.capacity = capacity;
        }

        public int Count
        {
            get
            {
                lock (sync)
                    return entries.Count;
            }
        }

        /// <summary>读取配置 + 比较策略的指纹；任一变化都不能复用旧 diff。</summary>
        public static string CreateConfigKey(
            ExcelSheetReadConfig readConfig, ExcelSheetDiffConfig diffConfig)
        {
            return string.Concat(
                SheetCache.CreateConfigKey(readConfig),
                "|",
                diffConfig.SrcHeaderIndex,
                ",",
                diffConfig.DstHeaderIndex,
                ",",
                diffConfig.IgnoreCase ? "1" : "0",
                ",",
                diffConfig.IgnoreWhitespace ? "1" : "0");
        }

        public bool TryGet(
            string srcPath, string srcSheet,
            string dstPath, string dstSheet,
            string configKey,
            DateTime srcWriteTimeUtc, DateTime dstWriteTimeUtc,
            out ExcelSheetDiff diff)
        {
            diff = null;
            if (string.IsNullOrEmpty(srcPath) || string.IsNullOrEmpty(srcSheet) ||
                string.IsNullOrEmpty(dstPath) || string.IsNullOrEmpty(dstSheet))
                return false;

            lock (sync)
            {
                for (var i = entries.Count - 1; i >= 0; i--)
                {
                    var entry = entries[i];
                    if (!Matches(entry, srcPath, srcSheet, dstPath, dstSheet))
                        continue;

                    if (!string.Equals(entry.ConfigKey, configKey, StringComparison.Ordinal) ||
                        entry.SrcWriteTimeUtc != srcWriteTimeUtc ||
                        entry.DstWriteTimeUtc != dstWriteTimeUtc)
                    {
                        // 文件内容或比较配置变了：旧结果不能再用。
                        entries.RemoveAt(i);
                        return false;
                    }

                    entry.UsedAt = ++clock;
                    diff = entry.Diff;
                    return true;
                }
            }

            return false;
        }

        public void Put(
            string srcPath, string srcSheet,
            string dstPath, string dstSheet,
            string configKey,
            DateTime srcWriteTimeUtc, DateTime dstWriteTimeUtc,
            ExcelSheetDiff diff)
        {
            if (diff == null ||
                string.IsNullOrEmpty(srcPath) || string.IsNullOrEmpty(srcSheet) ||
                string.IsNullOrEmpty(dstPath) || string.IsNullOrEmpty(dstSheet))
                return;

            lock (sync)
            {
                entries.RemoveAll(entry => Matches(entry, srcPath, srcSheet, dstPath, dstSheet));
                entries.Add(new Entry
                {
                    SrcPath = srcPath,
                    SrcSheet = srcSheet,
                    DstPath = dstPath,
                    DstSheet = dstSheet,
                    ConfigKey = configKey,
                    SrcWriteTimeUtc = srcWriteTimeUtc,
                    DstWriteTimeUtc = dstWriteTimeUtc,
                    Diff = diff,
                    UsedAt = ++clock,
                });

                while (entries.Count > capacity)
                {
                    var oldestIndex = 0;
                    for (var i = 1; i < entries.Count; i++)
                    {
                        if (entries[i].UsedAt < entries[oldestIndex].UsedAt)
                            oldestIndex = i;
                    }

                    entries.RemoveAt(oldestIndex);
                }
            }
        }

        public void Clear()
        {
            lock (sync)
                entries.Clear();
        }

        private static bool Matches(
            Entry entry,
            string srcPath, string srcSheet,
            string dstPath, string dstSheet)
        {
            return string.Equals(entry.SrcPath, srcPath, StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(entry.SrcSheet, srcSheet, StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(entry.DstPath, dstPath, StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(entry.DstSheet, dstSheet, StringComparison.OrdinalIgnoreCase);
        }
    }
}
