using System;
using System.Collections.Generic;
using ExcelMerge;

namespace ExcelMerge.GUI.Models
{
    /// <summary>
    /// 已解析 Sheet 的小型 LRU 缓存：切换 Sheet 时避免重复读取同一份文件。
    /// 命中条件是「路径 + Sheet 名 + 读取配置 + 文件写入时间」全部一致；
    /// 调用方在保存写盘后必须 Clear，因为磁盘内容已经变化。
    /// </summary>
    public sealed class SheetCache
    {
        private sealed class Entry
        {
            public string Path;
            public string SheetName;
            public string ConfigKey;
            public DateTime WriteTimeUtc;
            public ExcelSheet Sheet;
            public long UsedAt;
        }

        private readonly object sync = new object();
        private readonly List<Entry> entries = new List<Entry>();
        private readonly int capacity;
        private long clock;

        public SheetCache(int capacity = 4)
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

        /// <summary>读取配置的指纹：配置变化后旧缓存不能复用。</summary>
        public static string CreateConfigKey(ExcelSheetReadConfig config)
        {
            return string.Concat(
                config.TrimFirstBlankRows ? "1" : "0",
                config.TrimFirstBlankColumns ? "1" : "0",
                config.TrimLastBlankRows ? "1" : "0",
                config.TrimLastBlankColumns ? "1" : "0");
        }

        public bool TryGet(
            string path, string sheetName, string configKey, DateTime writeTimeUtc, out ExcelSheet sheet)
        {
            sheet = null;
            if (string.IsNullOrEmpty(path) || string.IsNullOrEmpty(sheetName))
                return false;

            lock (sync)
            {
                for (var i = entries.Count - 1; i >= 0; i--)
                {
                    var entry = entries[i];
                    if (!Matches(entry, path, sheetName))
                        continue;

                    if (!string.Equals(entry.ConfigKey, configKey, StringComparison.Ordinal) ||
                        entry.WriteTimeUtc != writeTimeUtc)
                    {
                        // 配置或文件内容变了：旧条目直接淘汰。
                        entries.RemoveAt(i);
                        return false;
                    }

                    entry.UsedAt = ++clock;
                    sheet = entry.Sheet;
                    return true;
                }
            }

            return false;
        }

        public void Put(
            string path, string sheetName, string configKey, DateTime writeTimeUtc, ExcelSheet sheet)
        {
            if (string.IsNullOrEmpty(path) || string.IsNullOrEmpty(sheetName) || sheet == null)
                return;

            lock (sync)
            {
                entries.RemoveAll(entry => Matches(entry, path, sheetName));
                entries.Add(new Entry
                {
                    Path = path,
                    SheetName = sheetName,
                    ConfigKey = configKey,
                    WriteTimeUtc = writeTimeUtc,
                    Sheet = sheet,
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

        private static bool Matches(Entry entry, string path, string sheetName)
        {
            return string.Equals(entry.Path, path, StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(entry.SheetName, sheetName, StringComparison.OrdinalIgnoreCase);
        }
    }
}