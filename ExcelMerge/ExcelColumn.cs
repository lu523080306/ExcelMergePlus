using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelMerge
{
    public class ExcelColumn : IEquatable<ExcelColumn>
    {
        public List<ExcelCell> Cells { get; private set; }
        public int HeaderIndex { get; set; }

        public ExcelColumn()
        {
            Cells = new List<ExcelCell>();
        }

        public ExcelColumn(IEnumerable<ExcelCell> cells)
        {
            Cells = cells.ToList();
        }

        public override bool Equals(object obj)
        {
            var other = obj as ExcelColumn;

            return Equals(other);
        }

        public override int GetHashCode()
        {
            var hash = 7;
            foreach (var cell in Cells)
            {
                hash = hash * 13 + cell.Value.GetHashCode();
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

            if (Cells.Count != other.Cells.Count)
                return false;

            for (var i = 0; i < Cells.Count; i++)
            {
                if (!string.Equals(Cells[i].Value, other.Cells[i].Value, StringComparison.Ordinal))
                    return false;
            }

            return true;
        }

        public bool IsBlank()
        {
            return Cells.All(c => string.IsNullOrEmpty(c.Value));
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
            var valueX = x.Cells.ElementAtOrDefault(x.HeaderIndex)?.Value ?? string.Empty;
            var valueY = y.Cells.ElementAtOrDefault(y.HeaderIndex)?.Value ?? string.Empty;

            return ValueComparison.AreEqual(valueX, valueY, ignoreCase, ignoreWhitespace);
        }

        public int GetHashCode(ExcelColumn obj)
        {
            var value = obj.Cells.ElementAtOrDefault(obj.HeaderIndex)?.Value ?? string.Empty;
            return ValueComparison.GetHashCode(value, ignoreCase, ignoreWhitespace);
        }
    }
}
