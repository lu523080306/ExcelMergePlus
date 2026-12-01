using System;

namespace ExcelMerge
{
    /// <summary>
    /// 单元格值比较策略：所有行/列/单元格等值判定统一走这里，
    /// 保证 Equals 与 GetHashCode 使用同一套规范化口径（否则哈希快速排除会误判）。
    /// 默认（IgnoreCase=false、IgnoreWhitespace=false）为严格的序数比较，与历史行为一致。
    /// </summary>
    public static class ValueComparison
    {
        public static string Normalize(string value, bool ignoreCase, bool ignoreWhitespace)
        {
            if (value == null)
                value = string.Empty;

            if (ignoreWhitespace)
                value = value.Trim();

            if (ignoreCase)
                value = value.ToLowerInvariant();

            return value;
        }

        public static bool AreEqual(string a, string b, bool ignoreCase, bool ignoreWhitespace)
        {
            return string.Equals(
                Normalize(a, ignoreCase, ignoreWhitespace),
                Normalize(b, ignoreCase, ignoreWhitespace),
                StringComparison.Ordinal);
        }

        public static int GetHashCode(string value, bool ignoreCase, bool ignoreWhitespace)
        {
            return Normalize(value, ignoreCase, ignoreWhitespace).GetHashCode();
        }
    }
}
