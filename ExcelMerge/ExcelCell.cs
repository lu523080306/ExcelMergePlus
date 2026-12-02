namespace ExcelMerge
{
    public class ExcelCell
    {
        /// <summary>
        /// 共享的空占位合成格（坐标固定 0,0）。仅用于对齐补位/占位，
        /// IsSynthetic=true，写回定位一律跳过，因此可安全复用；不要用于需要真实坐标的场景。
        /// </summary>
        public static readonly ExcelCell EmptySynthetic =
            new ExcelCell(string.Empty, 0, 0, true);

        public string Value { get; private set; }
        public int OriginalColumnIndex { get; private set; }
        public int OriginalRowIndex { get; private set; }

        /// <summary>合成格：对齐/列结构补位产生，没有真实物理坐标，禁止用于定位写回。</summary>
        public bool IsSynthetic { get; private set; }

        public ExcelCell(string value, int originalColumnIndex, int originalRowIndex)
            : this(value, originalColumnIndex, originalRowIndex, false)
        {
        }

        public ExcelCell(string value, int originalColumnIndex, int originalRowIndex, bool isSynthetic)
        {
            Value = value;
            OriginalColumnIndex = originalColumnIndex;
            OriginalRowIndex = originalRowIndex;
            IsSynthetic = isSynthetic;
        }
    }
}
