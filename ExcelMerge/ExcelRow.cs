using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelMerge
{
    public class ExcelRow : IEquatable<ExcelRow>
    {
        public int Index { get; private set; }

        /// <summary>该行在原始文件中的物理行号（读取时跳过 null 行后仍保留真实位置）。</summary>
        public int OriginalRowIndex { get; private set; }

        public List<ExcelCell> Cells { get; private set; }

        public ExcelRow(int index, IEnumerable<ExcelCell> cells)
            : this(index, index, cells)
        {
        }

        public ExcelRow(int index, int originalRowIndex, IEnumerable<ExcelCell> cells)
        {
            Index = index;
            OriginalRowIndex = originalRowIndex;
            Cells = cells.ToList();
        }

        private ExcelRow(int index, int originalRowIndex, List<ExcelCell> cells, bool takeOwnership)
        {
            Index = index;
            OriginalRowIndex = originalRowIndex;
            Cells = takeOwnership ? cells : cells.ToList();
        }

        /// <summary>内部构造：直接接管调用方新建的列表，避免再拷贝一次。</summary>
        internal static ExcelRow FromOwnedCells(int index, int originalRowIndex, List<ExcelCell> cells)
        {
            return new ExcelRow(index, originalRowIndex, cells, true);
        }

        public override bool Equals(object obj)
        {
            var other = obj as ExcelRow;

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

        public bool Equals(ExcelRow other)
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

        public void UpdateCells(IEnumerable<ExcelCell> cells)
        {
            Cells = cells.ToList();
        }
    }

    internal class RowComparer : IEqualityComparer<ExcelRow>
    {
        public HashSet<int> IgnoreColumns { get; private set; }

        private readonly bool ignoreCase;
        private readonly bool ignoreWhitespace;

        public RowComparer(HashSet<int> ignoreColumns, bool ignoreCase = false, bool ignoreWhitespace = false)
        {
            IgnoreColumns = ignoreColumns;
            this.ignoreCase = ignoreCase;
            this.ignoreWhitespace = ignoreWhitespace;
        }

        public bool Equals(ExcelRow x, ExcelRow y)
        {
            if (ReferenceEquals(x, y))
                return true;

            if (ReferenceEquals(x, null) || ReferenceEquals(y, null))
                return false;

            // 哈希只做快速排除；相同后仍逐格比较，避免碰撞误判为“行相同”。
            if (GetHashCode(x) != GetHashCode(y))
                return false;

            var common = Math.Min(x.Cells.Count, y.Cells.Count);
            for (var i = 0; i < common; i++)
            {
                if (IgnoreColumns.Contains(i))
                    continue;

                if (!ValueComparison.AreEqual(x.Cells[i].Value, y.Cells[i].Value, ignoreCase, ignoreWhitespace))
                    return false;
            }

            // 多出来的尾巴格只有在被忽略的列上才允许存在，和 GetHashCode 的口径一致。
            for (var i = common; i < x.Cells.Count; i++)
            {
                if (!IgnoreColumns.Contains(i))
                    return false;
            }

            for (var i = common; i < y.Cells.Count; i++)
            {
                if (!IgnoreColumns.Contains(i))
                    return false;
            }

            return true;
        }

        public int GetHashCode(ExcelRow obj)
        {
            var hash = 7;
            var index = 0;
            foreach (var cell in obj.Cells)
            {
                // 只跳过被忽略的列；index 必须每格前进，否则遇到第一个忽略列后
                // 后面的格子会全部被跳过，哈希退化成前缀比较。
                if (!IgnoreColumns.Contains(index))
                    hash = hash * 13 + ValueComparison.GetHashCode(cell.Value, ignoreCase, ignoreWhitespace);

                index++;
            }

            return hash;
        }
    }
}
