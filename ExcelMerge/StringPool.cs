using System;
using System.Collections.Generic;

namespace ExcelMerge
{
    /// <summary>
    /// 单次读取内的字符串去重池。配置表里枚举/状态/标签等重复值很多，
    /// 共享同一个 string 实例可省掉大量重复字符串；纯数字/唯一 ID 表命中率低，
    /// 因此池有硬上限，超过后不再收纳新值，避免反被字典拖垮内存。
    /// 池的生命周期只到本次读取结束，不跨文件、不跨会话。
    /// </summary>
    internal sealed class StringPool
    {
        private const int MaxEntries = 100000;
        private const int MaxLength = 128;

        private readonly Dictionary<string, string> values =
            new Dictionary<string, string>(StringComparer.Ordinal);

        public string Intern(string value)
        {
            if (string.IsNullOrEmpty(value))
                return value;

            string existing;
            if (values.TryGetValue(value, out existing))
                return existing;

            if (values.Count < MaxEntries && value.Length <= MaxLength)
                values[value] = value;

            return value;
        }
    }
}
