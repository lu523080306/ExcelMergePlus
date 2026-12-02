using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelMerge
{
    public class ExcelColumn : IEquatable<ExcelColumn>
    {
        /// <summary>按行顺序保存该列的值；null 表示该行该列为空或不存在。</summary>
        public List<string> Values { get; private set; }

        public int HeaderIndex { get; set; }

        public ExcelColumn()
        {
            Values = new List<string>();
        }

        public ExcelColumn(IEnumerable<string> values)
        {
            Values = values.ToList();
        }

        public override bool Equals(object obj)
        {
            return Equals(obj as ExcelColumn);
        }

        public override int GetHashCode()
        {
            var hash = 7;
            foreach (var value in Values)
            {
                hash = hash * 13 + (value == null ? 0 : value.GetHashCode());
            }

            return hash;
        }

        public bool Equals(ExcelColumn other)
        {
            if (ReferenceEquals(other, null))
                return false;

            if (ReferenceEquals(this, other))
                return true;

            // 先比哈希快速排除，再逐值比较，避免哈希碰撞被当成相等。
            if (GetHashCode() != other.GetHashCode())
                return false;

            if (Values.Count != other.Values.Count)
                return false;

            for (var i = 0; i < Values.Count; i++)
            {
                var left = Values[i] ?? string.Empty;
                var right = other.Values[i] ?? string.Empty;
                if (!string.Equals(left, right, StringComparison.Ordinal))
                    return false;
            }

            return true;
        }

        public bool IsBlank()
        {
            return Values.All(string.IsNullOrEmpty);
        }
    }

    internal class HeaderComparer : IEqualityComparer<ExcelColumn>
    {
        private readonly bool ignoreCase;
        private readonly bool ignoreWhitespace;

        public HeaderComparer(bool ignoreCase = false, bool ignoreWhitespace = false)
        {
            this.ignoreCase = ignoreCase;
            this.ignoreWhitespace = ignoreWhitespace;
        }

        public bool Equals(ExcelColumn x, ExcelColumn y)
        {
            var valueX = x.Values.ElementAtOrDefault(x.HeaderIndex) ?? string.Empty;
            var valueY = y.Values.ElementAtOrDefault(y.HeaderIndex) ?? string.Empty;

            return ValueComparison.AreEqual(valueX, valueY, ignoreCase, ignoreWhitespace);
        }

        public int GetHashCode(ExcelColumn obj)
        {
            var value = obj.Values.ElementAtOrDefault(obj.HeaderIndex) ?? string.Empty;
            return ValueComparison.GetHashCode(value, ignoreCase, ignoreWhitespace);
        }
    }
}
