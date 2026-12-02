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

        /// <summary>
        /// 值模型优化：读取层只保存「逻辑列 → 值字符串」（null 表示空），不再为每格创建 ExcelCell。
        /// 这样填充率高的表也只剩每行一个列表和每格一个 string 引用；ExcelCell 只用于差异格/合并层。
        /// </summary>
        private readonly List<string> values;

        /// <summary>
        /// 对齐副本的「逻辑列是否存在」标记：null 表示所有列都存在（普通读取行）。
        /// 列结构补位/行宽不足会产生不存在的列，行比较需要与「存在但为空」区分。
        /// </summary>
        private bool[] slotPresence;

        /// <summary>
        /// 逻辑列 → 原始物理列。裁剪前导空列后两者不再相等；未裁剪时为 null，按恒等映射处理。
        /// </summary>
        private int[] columnMap;

        public int CellCount { get { return values.Count; } }

        /// <summary>
        /// 行比较/哈希的有效列数：最后一个存在的列 + 1。对齐副本为了补结构列会拉满宽度，
        /// 但尾部缺失列不应参与逐格比较，否则行 diff 会退化成按对齐宽度全量扫描。
        /// </summary>
        internal int ComparisonCount { get; private set; }

        /// <summary>仅供同程序集的比较器直接访问，避免每格方法调用开销。</summary>
        internal List<string> RawValues { get { return values; } }

        /// <summary>对齐副本的列存在标记；null 表示所有逻辑列都存在。</summary>
        internal bool[] RawSlots { get { return slotPresence; } }

        private void UpdateComparisonCount()
        {
            if (slotPresence == null)
            {
                ComparisonCount = values.Count;
                return;
            }

            var count = values.Count;
            while (count > 0 && !slotPresence[count - 1])
                count--;
            ComparisonCount = count;
        }

        public ExcelRow(int index, IEnumerable<ExcelCell> cells)
            : this(index, index, cells)
        {
        }

        public ExcelRow(int index, int originalRowIndex, IEnumerable<ExcelCell> cells)
            : this(index, originalRowIndex, cells, null)
        {
        }

        /// <summary>兼容手工构造：把 ExcelCell 列表转成值列表；列坐标写入 columnMap。</summary>
        public ExcelRow(int index, int originalRowIndex, IEnumerable<ExcelCell> cells, int[] columnMap)
        {
            Index = index;
            OriginalRowIndex = originalRowIndex;

            var cellList = cells.ToList();
            values = cellList.Select(c => c == null ? null : c.Value).ToList();
            UpdateComparisonCount();

            if (columnMap != null)
            {
                this.columnMap = (int[])columnMap.Clone();
            }
            else
            {
                for (var i = 0; i < cellList.Count; i++)
                {
                    if (cellList[i] != null && cellList[i].OriginalColumnIndex != i)
                    {
                        this.columnMap = cellList.Select((c, n) =>
                            c == null ? n : c.OriginalColumnIndex).ToArray();
                        break;
                    }
                }
            }
        }

        private ExcelRow(int index, int originalRowIndex, List<string> values, bool[] slotPresence)
        {
            Index = index;
            OriginalRowIndex = originalRowIndex;
            this.values = values;
            this.slotPresence = slotPresence;
            UpdateComparisonCount();
        }

        /// <summary>从值列表构造普通读取行（所有逻辑列都存在）。</summary>
        internal static ExcelRow FromValues(int index, int originalRowIndex, List<string> values)
        {
            return new ExcelRow(index, originalRowIndex, values, null);
        }

        /// <summary>从值列表 + 列存在标记构造对齐副本。</summary>
        internal static ExcelRow FromAlignedValues(
            int index, int originalRowIndex, List<string> values, bool[] slotPresence)
        {
            return new ExcelRow(index, originalRowIndex, values, slotPresence);
        }

        /// <summary>逻辑列是否存在。普通读取行在 ColumnCount 范围内都视为存在。</summary>
        public bool HasSlot(int logicalColumnIndex)
        {
            if (logicalColumnIndex < 0 || logicalColumnIndex >= values.Count)
                return false;

            return slotPresence == null || slotPresence[logicalColumnIndex];
        }

        /// <summary>逻辑列的值；空值或列不存在返回 null。</summary>
        public string GetValue(int logicalColumnIndex)
        {
            if (!HasSlot(logicalColumnIndex))
                return null;

            return values[logicalColumnIndex];
        }

        /// <summary>逻辑列号 → 原始物理列号；未裁剪前导列时二者相同。</summary>
        public int GetPhysicalColumn(int logicalColumnIndex)
        {
            if (columnMap != null && logicalColumnIndex >= 0 && logicalColumnIndex < columnMap.Length)
                return columnMap[logicalColumnIndex];

            return logicalColumnIndex;
        }

        /// <summary>移除一个逻辑列（读取配置裁剪前导/尾随空列时使用），同步维护物理列映射。</summary>
        public void RemoveColumn(int logicalColumnIndex)
        {
            if (logicalColumnIndex < 0 || logicalColumnIndex >= values.Count)
                return;

            values.RemoveAt(logicalColumnIndex);

            if (slotPresence != null && logicalColumnIndex < slotPresence.Length)
            {
                var removedSlots = new bool[slotPresence.Length - 1];
                Array.Copy(slotPresence, 0, removedSlots, 0, logicalColumnIndex);
                Array.Copy(slotPresence, logicalColumnIndex + 1, removedSlots, logicalColumnIndex,
                    slotPresence.Length - logicalColumnIndex - 1);
                slotPresence = removedSlots;
            }

            if (columnMap == null)
            {
                columnMap = new int[values.Count + 1];
                for (var i = 0; i < columnMap.Length; i++)
                    columnMap[i] = i;
            }

            if (logicalColumnIndex < columnMap.Length)
            {
                var removed = new int[columnMap.Length - 1];
                Array.Copy(columnMap, 0, removed, 0, logicalColumnIndex);
                Array.Copy(columnMap, logicalColumnIndex + 1, removed, logicalColumnIndex,
                    columnMap.Length - logicalColumnIndex - 1);
                columnMap = removed;
            }

            UpdateComparisonCount();
        }

        /// <summary>供裁剪重建行时沿用物理列映射。</summary>
        internal int[] ColumnMapSnapshot
        {
            get { return columnMap == null ? null : (int[])columnMap.Clone(); }
        }

        /// <summary>裁剪首尾空行后重排逻辑行号；值/槽位/物理列映射保持不变。</summary>
        internal ExcelRow CloneWithIndex(int index)
        {
            var clone = new ExcelRow(
                index, OriginalRowIndex, new List<string>(values),
                slotPresence == null ? null : (bool[])slotPresence.Clone());
            clone.columnMap = ColumnMapSnapshot;
            return clone;
        }

        public override bool Equals(object obj)
        {
            return Equals(obj as ExcelRow);
        }

        public override int GetHashCode()
        {
            var hash = 7;
            for (var i = 0; i < ComparisonCount; i++)
            {
                var value = HasSlot(i) ? (values[i] ?? string.Empty) : "\u0001";
                hash = hash * 13 + value.GetHashCode();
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

            if (ComparisonCount != other.ComparisonCount)
                return false;

            for (var i = 0; i < ComparisonCount; i++)
            {
                if (HasSlot(i) != other.HasSlot(i))
                    return false;

                if (!HasSlot(i))
                    continue;

                var left = values[i] ?? string.Empty;
                var right = other.values[i] ?? string.Empty;
                if (!string.Equals(left, right, StringComparison.Ordinal))
                    return false;
            }

            return true;
        }

        public bool IsBlank()
        {
            for (var i = 0; i < values.Count; i++)
            {
                if (!string.IsNullOrEmpty(values[i]))
                    return false;
            }

            return true;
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

            var xValues = x.RawValues;
            var yValues = y.RawValues;
            var xSlots = x.RawSlots;
            var ySlots = y.RawSlots;

            var common = Math.Min(x.ComparisonCount, y.ComparisonCount);
            for (var i = 0; i < common; i++)
            {
                if (IgnoreColumns.Contains(i))
                    continue;

                var xHasSlot = xSlots == null || xSlots[i];
                var yHasSlot = ySlots == null || ySlots[i];
                if (xHasSlot != yHasSlot)
                    return false;

                if (!xHasSlot)
                    continue;

                var left = xValues[i] ?? string.Empty;
                var right = yValues[i] ?? string.Empty;
                if (!ValueComparison.AreEqual(left, right, ignoreCase, ignoreWhitespace))
                    return false;
            }

            // 多出来的列只有被忽略时才允许存在，和 GetHashCode 的口径一致。
            for (var i = common; i < x.ComparisonCount; i++)
            {
                if (!IgnoreColumns.Contains(i) && (xSlots == null || xSlots[i]))
                    return false;
            }

            for (var i = common; i < y.ComparisonCount; i++)
            {
                if (!IgnoreColumns.Contains(i) && (ySlots == null || ySlots[i]))
                    return false;
            }

            return true;
        }

        public int GetHashCode(ExcelRow obj)
        {
            var hash = 7;
            var values = obj.RawValues;
            var slots = obj.RawSlots;

            for (var i = 0; i < obj.ComparisonCount; i++)
            {
                if (IgnoreColumns.Contains(i))
                    continue;

                // 列不存在与存在但为空的哈希必须不同，否则对齐副本的缺失列会被当成等值。
                var value = slots == null || slots[i]
                    ? (values[i] ?? string.Empty)
                    : "\u0001";
                hash = hash * 13 + ValueComparison.GetHashCode(value, ignoreCase, ignoreWhitespace);
            }

            return hash;
        }
    }
}
