using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Media;
using FastWpfGrid;

namespace ExcelMerge.GUI.Models
{
    public class DiffGridModel : FastGridModelBase
    {
        private int columnCount;
        private int rowCount;
        private Color? backgroundColor = null;
        private Color? decorationColor = null;
        private CellDecoration decoration = CellDecoration.None;
        private string toolTipText = string.Empty;
        private Dictionary<int, int> rowIndexMap = new Dictionary<int, int>();
        private Dictionary<int, int> diffToVisualRow = new Dictionary<int, int>();
        // diff 行是否仍有差异的缓存：渲染/小地图/汇总都会重复问同一行，
        // 每次重扫整行的代价在显示开窗和小地图重建时会被放大。
        private readonly Dictionary<int, bool> rowModifiedCache = new Dictionary<int, bool>();
        private int rowModifiedCacheVersion = -1;
        // 大表显示窗口是否已经建立：避免 ExecuteDiff 后 ShowEqualRows 再建一次同样的窗口。
        private bool displayWindowBuilt;
        private readonly MergeOverlay overlay;

        public override int ColumnCount
        {
            get { return columnCount; }
        }

        public override int RowCount
        {
            get { return rowCount; }
        }

        public override Color? BackgroundColor
        {
            get { return backgroundColor; }
        }

        public override Color? DecorationColor
        {
            get { return decorationColor; }
        }

        public override CellDecoration Decoration
        {
            get { return decoration; }
        }

        public override string ToolTipText
        {
            get { return toolTipText; }
        }

        public override TooltipVisibilityMode ToolTipVisibility
        {
            get { return TooltipVisibilityMode.OnlyWhenTrimmed; }
        }

        public int ColumnHeaderIndex { get; private set; }
        public int RowHeaderIndex { get; private set; } = -1;
        public DiffType DiffType { get; private set; }
        public ExcelSheetDiff SheetDiff { get; private set; }

        public DiffGridModel(ExcelSheetDiff sheetDiff, DiffType type) : this(sheetDiff, type, null)
        {
        }

        public DiffGridModel(ExcelSheetDiff sheetDiff, DiffType type, MergeOverlay overlay) : base()
        {
            DiffType = type;
            SheetDiff = sheetDiff;
            this.overlay = overlay;

            rowCount = SheetDiff.Rows.Count;
            // O2 阶段 A：列数由列对齐结果显式提供（AlignedColumnCount），不再从 Cells.Count 推导；
            // 手工构造且未设置布局的 diff 回退到旧口径。
            columnCount = SheetDiff.AlignedColumnCount;

            // 数据层不再截断超大表(apply 需要完整 diff.Rows)。
            // 显示层开窗：只显示"前 100 + 差异行附近"，其余行交给 FastWpfGrid 隐藏，
            // 保证大表的渲染/周视图/着色/行高同步仍按千级行数工作。
            if (rowCount > 10000)
                BuildDisplayWindow();

            settingUpdatedHandler = InvalidateAll;
            App.Instance.OnSettingUpdated += settingUpdatedHandler;
        }

        private readonly Action settingUpdatedHandler;
        private bool detached;

        /// <summary>
        /// 取消对静态设置事件的订阅。模型被替换/视图卸载时必须调用，否则静态事件会
        /// 一直持有模型及其 SheetDiff，切换 Sheet 时内存只涨不降。
        /// </summary>
        public void Detach()
        {
            if (detached)
                return;

            detached = true;
            if (App.Instance != null && settingUpdatedHandler != null)
                App.Instance.OnSettingUpdated -= settingUpdatedHandler;
        }

        /// <summary>大表显示窗口：保留前 100 行 + 每个差异行前后各 100 行，其余隐藏。</summary>
        private void BuildDisplayWindow()
        {
            var total = rowCount;
            var keep = new HashSet<int>();
            for (var i = 0; i < total && i < 100; i++)
                keep.Add(i);

            foreach (var pair in SheetDiff.Rows)
            {
                var row = pair.Value;
                var isDiff = IsRowModified(row);
                if (!isDiff)
                    continue;

                var center = pair.Key;
                for (var i = Math.Max(0, center - 100); i <= Math.Min(total - 1, center + 100); i++)
                    keep.Add(i);
            }

            var hidden = new HashSet<int>();
            var visualIndex = 0;
            rowIndexMap.Clear();
            diffToVisualRow.Clear();
            foreach (var pair in SheetDiff.Rows)
            {
                if (keep.Contains(pair.Key))
                {
                    rowIndexMap[visualIndex] = pair.Key;
                    diffToVisualRow[pair.Key] = visualIndex;
                    visualIndex++;
                }
                else
                {
                    hidden.Add(pair.Key);
                }
            }

            SetRowArrange(hidden, new HashSet<int>());
            displayWindowBuilt = true;
        }

        public override string GetColumnHeaderText(int column)
        {
            return GetExcelColumnLetter(column);
        }

        /// <summary>Excel 原生列字母：0→A, 1→B, ..., 25→Z, 26→AA ...</summary>
        public static string GetExcelColumnLetter(int column)
        {
            var index = column + 1;
            var result = string.Empty;
            while (index > 0)
            {
                var rem = (index - 1) % 26;
                result = (char)('A' + rem) + result;
                index = (index - 1) / 26;
            }

            return result;
        }

        /// <summary>不含列号的原始表头文本（用于按表头名匹配等）。</summary>
        public string GetColumnHeaderRawText(int column)
        {
            return GetCellText(ColumnHeaderIndex, column, false);
        }

        public override string GetRowHeaderText(int row)
        {
            if (RowHeaderIndex < 0)
                return base.GetRowHeaderText(row);

            return GetCellText(row, RowHeaderIndex, false);
        }

        public override string GetCellText(int row, int column)
        {
            return GetCellText(row, column, false);
        }

        public string GetCellText(int row, int column, bool direct)
        {
            ExcelRowDiff rowDiff;
            ExcelCellView view;
            if (!TryGetCellView(row, column, direct, out rowDiff, out view))
                return string.Empty;

            return GetCellText(rowDiff, column, view);
        }

        private string GetCellText(ExcelRowDiff rowDiff, int column, ExcelCellView view)
        {
            // 合并后的值优先于原始 diff 值：左右两侧都显示“合并结果”。
            // 阶段 C 结构行没有 ExcelCellDiff，用视图的真实侧 cell 查 patch。
            if (overlay != null)
            {
                CellPatch patch;
                if (overlay.TryGetPatch(view, out patch))
                    return patch.Value;
            }

            switch (view.Status)
            {
                case ExcelCellStatus.None:
                    return view.SrcValue;
                case ExcelCellStatus.Modified:
                    return DiffType == DiffType.Source ? view.SrcValue : view.DstValue;
                case ExcelCellStatus.Added:
                    return DiffType == DiffType.Source ? view.SrcValue : view.DstValue;
                case ExcelCellStatus.Removed:
                    return DiffType == DiffType.Source ? view.SrcValue : view.DstValue;
            }

            return string.Empty;
        }

        /// <summary>取对齐格视图：差异格命中稀疏集合，等值格按列映射从原始行读取。</summary>
        private bool TryGetCellView(int row, int column, bool direct, out ExcelRowDiff rowDiff, out ExcelCellView view)
        {
            rowDiff = null;
            view = default(ExcelCellView);

            if (!TryGetRowDiff(row, out rowDiff, direct))
                return false;

            view = SheetDiff.GetCellView(rowDiff, column);
            return view.IsValid;
        }

        public string GetCellText(FastGridCellAddress address, bool direct)
        {
            if (address.IsEmpty)
                return string.Empty;

            return GetCellText(address.Row.Value, address.Column.Value, true);
        }

        private bool TryGetRowDiff(int row, out ExcelRowDiff rowDiff, bool direct = false)
        {
            if (direct)
                row = rowIndexMap.ContainsKey(row) ? rowIndexMap[row] : row;

            return SheetDiff.Rows.TryGetValue(row, out rowDiff);
        }

        private Color? GetColor(ExcelCellStatus status)
        {
            switch (status)
            {
                case ExcelCellStatus.Modified:
                    return App.Instance.Setting.ModifiedColor;
                case ExcelCellStatus.Added:
                    return App.Instance.Setting.AddedColor;
                case ExcelCellStatus.Removed:
                    return App.Instance.Setting.RemovedColor;
            }

            return null;
        }

        public bool IsModifiedRow(int row, bool direct)
        {
            if (direct)
                row = rowIndexMap.ContainsKey(row) ? rowIndexMap[row] : row;

            ExcelRowDiff rowDiff;
            if (SheetDiff.Rows.TryGetValue(row, out rowDiff))
                return IsRowModified(rowDiff);

            return false;
        }

        /// <summary>行内是否仍有未解决的差异（合并后已解决的格不再计入）。</summary>
        private bool IsRowModified(ExcelRowDiff rowDiff)
        {
            if (rowDiff == null)
                return false;

            // 会话每次变更都会递增版本；即使调用方漏掉局部失效，也不会读到过期状态。
            if (overlay != null && overlay.Session != null)
            {
                var version = overlay.Session.Version;
                if (rowModifiedCacheVersion != version)
                {
                    rowModifiedCache.Clear();
                    rowModifiedCacheVersion = version;
                }
            }

            bool cached;
            if (rowModifiedCache.TryGetValue(rowDiff.Index, out cached))
                return cached;

            var modified = ComputeRowModified(rowDiff);
            rowModifiedCache[rowDiff.Index] = modified;

            return modified;
        }

        private bool ComputeRowModified(ExcelRowDiff rowDiff)
        {
            // 还没有任何 patch 时直接用 diff 预计算的行状态（O(1)）。
            if (overlay == null || overlay.Session == null || !overlay.Session.HasDisplayPatches)
                return rowDiff.IsModified();

            if (rowDiff.IsAdded() || rowDiff.IsRemoved())
            {
                // 阶段 C：结构行没有格子。行级待保存操作解决后整行不再算差异；
                // 否则按列视图检查单格 patch 是否已全部解决。
                if (IsStructuralRowResolved(rowDiff))
                    return false;

                for (var column = 0; column < SheetDiff.AlignedColumnCount; column++)
                {
                    var view = SheetDiff.GetCellView(rowDiff, column);
                    if (view.IsValid &&
                        overlay.GetEffectiveStatus(view) != ExcelCellStatus.None)
                        return true;
                }

                return false;
            }

            foreach (var cell in rowDiff.Cells.Values)
            {
                if (overlay.GetEffectiveStatus(cell) != ExcelCellStatus.None)
                    return true;
            }

            return false;
        }

        private bool IsStructuralRowResolved(ExcelRowDiff rowDiff)
        {
            var session = overlay == null ? null : overlay.Session;
            if (session == null)
                return false;

            foreach (var apply in session.PendingApplies)
            {
                if (apply.Scope == MergeApplyScope.Full)
                    return true;
                if (apply.Scope == MergeApplyScope.Rows && apply.Indices.Contains(rowDiff.Index))
                    return true;
            }

            return false;
        }

        private bool IsCellModified(ExcelCellDiff cell)
        {
            return (overlay != null ? overlay.GetEffectiveStatus(cell) : cell.Status) != ExcelCellStatus.None;
        }

        public bool IsRemovedRow(int row, bool direct)
        {
            if (direct)
                row = rowIndexMap.ContainsKey(row) ? rowIndexMap[row] : row;

            ExcelRowDiff rowDiff;
            if (SheetDiff.Rows.TryGetValue(row, out rowDiff))
                return rowDiff.IsRemoved();

            return false;
        }

        public bool IsAddedRow(int row, bool direct)
        {
            if (direct)
                row = rowIndexMap.ContainsKey(row) ? rowIndexMap[row] : row;

            ExcelRowDiff rowDiff;
            if (SheetDiff.Rows.TryGetValue(row, out rowDiff))
                return rowDiff.IsAdded();

            return false;
        }

        public override IFastGridCell GetRowHeader(IFastGridView view, int row)
        {
            var header = base.GetRowHeader(view, row) as DiffGridModel;
            if (header == null)
                return header;

            header.backgroundColor = App.Instance.Setting.RowHeaderColor;

            return header;
        }

        public override IFastGridCell GetColumnHeader(IFastGridView view, int column)
        {
            var header = base.GetColumnHeader(view, column) as DiffGridModel;
            if (header == null)
                return header;

            header.backgroundColor = App.Instance.Setting.ColumnHeaderColor;

            return header;
        }

        public IFastGridCell GetCell(IFastGridView view, int row, int column, bool direct)
        {
            toolTipText = GetCellText(row, column, direct);

            var cell = base.GetCell(view, row, column) as DiffGridModel;
            if (cell == null)
                return cell;

            ExcelRowDiff rowDiff;
            ExcelCellView cellView;
            var status = ExcelCellStatus.None;
            if (TryGetCellView(row, column, direct, out rowDiff, out cellView))
            {
                status = cellView.Status;

                // 只有差异格才可能有合并 patch；等值格查询不会命中。
                if (overlay != null)
                    status = overlay.GetEffectiveStatus(cellView);

                if (status == ExcelCellStatus.Added && DiffType == DiffType.Source)
                    status = ExcelCellStatus.Removed;
                else if (status == ExcelCellStatus.Removed && DiffType == DiffType.Source)
                    status = ExcelCellStatus.Added;
            }

            cell.backgroundColor = null;

            if (App.Instance.Setting.ColorModifiedRow && IsModifiedRow(row, direct))
                cell.backgroundColor = App.Instance.Setting.ModifiedRowColor;

            cell.backgroundColor = GetColor(status) ?? cell.backgroundColor;

            return cell;
        }

        public override IFastGridCell GetCell(IFastGridView view, int row, int column)
        {
            return GetCell(view, row, column, false);
        }

        /// <summary>把可视格子地址映射到底层 diff 格子（选中格应用用）。映射失败返回 null。</summary>
        public ExcelCellDiff GetCellDiffForVisualAddress(FastGridCellAddress visualCellAddress)
        {
            if (visualCellAddress.IsEmpty)
                return null;

            var real = GetRealCellAddress(visualCellAddress);
            ExcelRowDiff rowDiff;
            if (real.IsEmpty || !SheetDiff.Rows.TryGetValue(real.Row.Value, out rowDiff))
                return null;

            var column = real.Column.Value;
            ExcelCellDiff cellDiff;
            if (rowDiff.Cells.TryGetValue(column, out cellDiff))
                return cellDiff;

            // 阶段 C：结构行的格不在稀疏集合里，按行状态临时构造（一次性，不常驻模型）。
            if (rowDiff.IsAdded() || rowDiff.IsRemoved())
            {
                var view = SheetDiff.GetCellView(rowDiff, column);
                if (!view.IsValid)
                    return null;

                // 空值格没有可同步的内容；只为结构行真实存在的非空值构造一次性 cell。
                if (view.Status == ExcelCellStatus.Added)
                {
                    if (string.IsNullOrEmpty(view.DstText))
                        return null;

                    return new ExcelCellDiff(
                        column, rowDiff.Index,
                        ExcelCell.EmptySynthetic,
                        new ExcelCell(view.DstText, view.DstOriginalColumn, view.DstOriginalRow),
                        view.Status);
                }

                if (view.Status == ExcelCellStatus.Removed)
                {
                    if (string.IsNullOrEmpty(view.SrcText))
                        return null;

                    return new ExcelCellDiff(
                        column, rowDiff.Index,
                        new ExcelCell(view.SrcText, view.SrcOriginalColumn, view.SrcOriginalRow),
                        ExcelCell.EmptySynthetic,
                        view.Status);
                }
            }

            return null;
        }

        /// <summary>把可视行号映射到 diff 行索引（整行应用用）。无对应行返回 -1。</summary>
        public int GetRowDiffIndexForVisualRow(int visualRow)
        {
            var real = rowIndexMap.ContainsKey(visualRow) ? rowIndexMap[visualRow] : visualRow;
            return SheetDiff.Rows.ContainsKey(real) ? real : -1;
        }

        /// <summary>
        /// 当前显示下仍可见的 diff 行号范围（“只显示差异”/大表窗口隐藏的行不计入）。
        /// 未隐藏任何行时返回 0..RowCount-1。
        /// </summary>
        public bool TryGetVisibleDiffRowRange(out int start, out int end)
        {
            if (rowCount <= 0)
            {
                start = 0;
                end = -1;
                return false;
            }

            if (diffToVisualRow.Count == 0)
            {
                start = 0;
                end = rowCount - 1;
                return true;
            }

            start = int.MaxValue;
            end = int.MinValue;
            foreach (var diffRow in diffToVisualRow.Keys)
            {
                if (diffRow < start) start = diffRow;
                if (diffRow > end) end = diffRow;
            }

            return start <= end;
        }

        private FastGridCellAddress GetVisualCellAddress(FastGridCellAddress realCellAddress)
        {
            if (realCellAddress.IsEmpty)
                return FastGridCellAddress.Empty;

            int visualRow;
            if (diffToVisualRow.TryGetValue(realCellAddress.Row.Value, out visualRow))
                return new FastGridCellAddress(visualRow, realCellAddress.Column.Value, realCellAddress.IsGridHeader);

            return rowIndexMap.Count > 0 ? FastGridCellAddress.Empty : realCellAddress;
        }

        private FastGridCellAddress GetRealCellAddress(FastGridCellAddress visualCellAddress)
        {
            if (visualCellAddress.IsEmpty)
                return FastGridCellAddress.Empty;

            int realRow;
            if (rowIndexMap.TryGetValue(visualCellAddress.Row.Value, out realRow))
                return new FastGridCellAddress(realRow, visualCellAddress.Column.Value, visualCellAddress.IsGridHeader);

            return rowIndexMap.Any() ? FastGridCellAddress.Empty : visualCellAddress;
        }

        public FastGridCellAddress GetNextModifiedCell(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row + 1, (row, rowDiff) =>
            {
                var cells = rowDiff.Cells;
                var next = row == realAddress.Row
                ? cells.Skip(realAddress.Column.Value + 1).FirstOrDefault(c => IsCellModified(c.Value))
                : cells.FirstOrDefault(c => IsCellModified(c.Value));

                var address = next.Value != null ? new FastGridCellAddress(row, next.Key) : FastGridCellAddress.Empty;

                return GetVisualCellAddress(address);
            });
        }

        public FastGridCellAddress GetPreviousModifiedCell(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row - 1, (row, rowDiff) =>
            {
                var cells = rowDiff.Cells;
                var next = row == realAddress.Row
                    ? cells.Take(realAddress.Column.Value).LastOrDefault(c => IsCellModified(c.Value))
                    : cells.LastOrDefault(c => IsCellModified(c.Value));

                var address = next.Value != null ? new FastGridCellAddress(row, next.Key) : FastGridCellAddress.Empty;

                return GetVisualCellAddress(address);
            });
        }

        public FastGridCellAddress GetNextModifiedRow(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row + 1, (row, rowDiff) =>
            {
                if (row == realAddress.Row)
                    return FastGridCellAddress.Empty;

                if (rowDiff.Cells.Any(c => IsCellModified(c.Value)))
                    return GetVisualCellAddress(new FastGridCellAddress(row, realAddress.Column));

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetPreviousModifiedRow(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row - 1, (row, rowDiff) =>
            {
                if (row == realAddress.Row)
                    return FastGridCellAddress.Empty;

                if (rowDiff.Cells.Any(c => IsCellModified(c.Value)))
                    return GetVisualCellAddress(new FastGridCellAddress(row, realAddress.Column));

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetNextAddedRow(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row + 1, (row, rowDiff) =>
            {
                if (row == realAddress.Row)
                    return FastGridCellAddress.Empty;

                if (rowDiff.Cells.All(c => c.Value.Status == ExcelCellStatus.Added))
                    return GetVisualCellAddress(new FastGridCellAddress(row, realAddress.Column));

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetPreviousAddedRow(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row - 1, (row, rowDiff) =>
            {
                if (row == realAddress.Row)
                    return FastGridCellAddress.Empty;

                if (rowDiff.Cells.All(c => c.Value.Status == ExcelCellStatus.Added))
                    return GetVisualCellAddress(new FastGridCellAddress(row, realAddress.Column));

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetNextRemovedRow(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row + 1, (row, rowDiff) =>
            {
                if (row == realAddress.Row)
                    return FastGridCellAddress.Empty;

                if (rowDiff.Cells.All(c => c.Value.Status == ExcelCellStatus.Removed))
                    return GetVisualCellAddress(new FastGridCellAddress(row, realAddress.Column));

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetPreviousRemovedRow(FastGridCellAddress current)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row - 1, (row, rowDiff) =>
            {
                if (row == realAddress.Row)
                    return FastGridCellAddress.Empty;

                if (rowDiff.Cells.All(c => c.Value.Status == ExcelCellStatus.Removed))
                    return GetVisualCellAddress(new FastGridCellAddress(row, realAddress.Column));

                return FastGridCellAddress.Empty;
            });
        }

        private bool IsMatch(ExcelRowDiff rowDiff, int column, string text, bool exactMatch, bool caseSensitive, bool useRegex)
        {
            var cellSrcValue = GetEffectiveValue(rowDiff, column, true);
            var cellDstValue = GetEffectiveValue(rowDiff, column, false);

            if (useRegex)
            {
                // 正则要保留原文大小写语义，大小写不敏感交给 RegexOptions，
                // 不能先 ToUpper（那会破坏 [a-z]、\w、锚点等正则语义）
                try
                {
                    var options = caseSensitive ? RegexOptions.None : RegexOptions.IgnoreCase;
                    var regex = new Regex(text, options);
                    return regex.IsMatch(cellSrcValue) || regex.IsMatch(cellDstValue);
                }
                catch (ArgumentException)
                {
                    // 用户输入了非法正则（如未闭合的 "["），视为不匹配而不是崩溃
                    return false;
                }
            }

            var srcValue = caseSensitive ? cellSrcValue : cellSrcValue.ToUpper();
            var dstValue = caseSensitive ? cellDstValue : cellDstValue.ToUpper();
            var target = caseSensitive ? text : text.ToUpper();

            if (exactMatch)
                return target == srcValue || target == dstValue;

            return srcValue.Contains(target) || dstValue.Contains(target);
        }

        private string GetEffectiveValue(ExcelRowDiff rowDiff, int column, bool source)
        {
            var view = SheetDiff.GetCellView(rowDiff, column);
            if (overlay != null)
            {
                CellPatch patch;
                if (overlay.TryGetPatch(view, out patch))
                    return patch.Value;
            }

            return source ? view.SrcValue : view.DstValue;
        }

        public FastGridCellAddress GetNextMatchCell(FastGridCellAddress current, string text, bool exactMatch, bool caseSensitive, bool useRegex, bool onlyDiff)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row + 1, (row, rowDiff) =>
            {
                if (onlyDiff && GetVisualCellAddress(realAddress).IsEmpty)
                    return FastGridCellAddress.Empty;

                // 搜索必须覆盖等值格：稀疏集合只剩差异格，这里按对齐列逐个按需读取。
                var start = row == realAddress.Row ? realAddress.Column.Value + 1 : 0;
                for (var column = start; column < SheetDiff.AlignedColumnCount; column++)
                {
                    if (IsMatch(rowDiff, column, text, exactMatch, caseSensitive, useRegex))
                        return GetVisualCellAddress(new FastGridCellAddress(row, column));
                }

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetPreviousMatchCell(FastGridCellAddress current, string text, bool exactMatch, bool caseSensitive, bool useRegex, bool onlyDiff)
        {
            var realAddress = GetRealCellAddress(current);
            return GetNextCell(realAddress, (row) => row - 1, (row, rowDiff) =>
            {
                if (onlyDiff && GetVisualCellAddress(realAddress).IsEmpty)
                    return FastGridCellAddress.Empty;

                var start = row == realAddress.Row
                    ? Math.Min(realAddress.Column.Value - 1, SheetDiff.AlignedColumnCount - 1)
                    : SheetDiff.AlignedColumnCount - 1;
                for (var column = start; column >= 0; column--)
                {
                    if (IsMatch(rowDiff, column, text, exactMatch, caseSensitive, useRegex))
                        return GetVisualCellAddress(new FastGridCellAddress(row, column));
                }

                return FastGridCellAddress.Empty;
            });
        }

        public FastGridCellAddress GetNextCell(
                FastGridCellAddress current, Func<int, int> rowSelector, Func<int, ExcelRowDiff, FastGridCellAddress> selector)
        {
            if (current.IsEmpty)
                return current;

            var rowIndex = current.Row.Value;
            while (true)
            {
                ExcelRowDiff rowDiff;
                if (!TryGetRowDiff(rowIndex, out rowDiff, false))
                    break;

                var next = selector(rowIndex, rowDiff);
                if (!next.IsEmpty)
                    return next;

                rowIndex = rowSelector(rowIndex);
            }

            return FastGridCellAddress.Empty;
        }

        public void SetRowHeader(int? column)
        {
            if (column.HasValue)
                RowHeaderIndex = column.Value;
        }

        public void SetRowHeader(string columnHeaderName)
        {
            for (int i = 0; i < columnCount; i++)
            {
                if (columnHeaderName == GetColumnHeaderRawText(i) || columnHeaderName == GetColumnHeaderText(i))
                {
                    SetRowHeader(i);
                    return;
                }
            }
        }

        public void SetColumnHeader(int? row)
        {
            if (row.HasValue)
                ColumnHeaderIndex = row.Value;
        }

        public void HideEqualRows()
        {
            rowIndexMap.Clear();
            diffToVisualRow.Clear();
            var equalRows = new HashSet<int>();
            var originalIndex = 0;
            var index = 0;

            foreach (var r in SheetDiff.Rows)
            {
                if (IsRowModified(r.Value))
                {
                    rowIndexMap.Add(index, originalIndex);
                    diffToVisualRow[originalIndex] = index;
                    index++;
                }
                else
                {
                    equalRows.Add(r.Key);
                }

                originalIndex++;
            }

            SetRowArrange(equalRows, new HashSet<int>());
            // “只显示差异”用的是另一套隐藏集合，下面再切回“显示全部”时需要重建显示窗口。
            displayWindowBuilt = false;
        }

        public void ShowEqualRows()
        {
            // 大表在构造时已经建过显示窗口；ExecuteDiff 结束后还会再调一次本方法，
            // 这里不能先 SetRowArrange(空) 再把同样的窗口重建一遍。
            if (rowCount > 10000)
            {
                if (displayWindowBuilt)
                    return;

                SetRowArrange(new HashSet<int>(), new HashSet<int>());
                rowIndexMap.Clear();
                diffToVisualRow.Clear();
                BuildDisplayWindow();
                return;
            }

            SetRowArrange(new HashSet<int>(), new HashSet<int>());

            rowIndexMap.Clear();
            diffToVisualRow.Clear();
            displayWindowBuilt = false;
        }

        /// <summary>按 diff 行号局部失效一个格子（合并/撤销后调用）。</summary>
        public void InvalidateDiffCell(int diffRow, int diffColumn)
        {
            rowModifiedCache.Remove(diffRow);

            // FastGridModelBase.InvalidateCell 接收的是 model/diff 行号；
            // 隐藏行由 ModelToReal 返回 -1，自动变成 no-op。
            InvalidateCell(diffRow, diffColumn);
        }

        /// <summary>按 diff 行号局部失效整行（行背景/行头随合并状态变化）。</summary>
        public void InvalidateDiffRow(int diffRow)
        {
            rowModifiedCache.Remove(diffRow);
            InvalidateRow(diffRow);
        }
    }
}
