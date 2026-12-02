using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Controls;
using System.Windows.Shapes;
using System.Windows.Media;
using System.Windows.Input;
using FastWpfGrid;
using Microsoft.Practices.Unity;
using SKCore.Collection;
using SKCore.Wpf.Controls.Utilities;
using ExcelMerge.GUI.Models;
using ExcelMerge.GUI.Settings;

namespace ExcelMerge.GUI.Views
{
    class DiffViewEventHandler : IDataGridEventListener, ILocationGridEventListener, IViewportEventListener, IValueTextBoxEventListener
    {
        /// <summary>正在两侧镜像选择：挡住“同步当前格”同步派发回来的嵌套选择事件。</summary>
        [ThreadStatic]
        private static bool isSyncingSelection;

        public string Key { get; }

        public DiffViewEventHandler(string key)
        {
            Key = key;
        }

        #region DataGrid

        public void OnParentLoaded(DiffViewEventArgs<FastGridControl> e)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                var a = new DiffViewEventArgs<FastGridControl>(grid, e.Container);

                grid.ScrolledModelRows += (sender, args)
                    => DataGridEventDispatcher.Instance.DispatchScrollEvnet(a);
                grid.ScrolledModelColumns += (sender, args)
                    => DataGridEventDispatcher.Instance.DispatchScrollEvnet(a);
                grid.ColumnWidthChanged += (sender, args)
                    => DataGridEventDispatcher.Instance.DispatchColumnWidthChangeEvent(a, args);
                grid.HoverRowChanged += (sender, args)
                    => DataGridEventDispatcher.Instance.DispatchHoverRowChangeEvent(a, args);
                grid.FontSizeChanged += (sender, args)
                    => DataGridEventDispatcher.Instance.DispatchFontSizeChangeEvent(a, args);
            }
        }

        public void OnPreExecuteDiff(DiffViewEventArgs<FastGridControl> e)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                // 模型订阅了静态 App.OnSettingUpdated；切 Sheet/重新对比前必须解绑，
                // 否则旧模型（含整份 SheetDiff）会一直被静态事件持有。
                var model = grid.Model as DiffGridModel;
                if (model != null)
                    model.Detach();

                grid.Model = null;
                grid.ScrollIntoView(FastGridCellAddress.Empty);
                grid.FirstVisibleColumnScrollIndex = 0;
                grid.FirstVisibleRowScrollIndex = 0;
                grid.InitializeComponent();
            }

            DataGridEventDispatcher.Instance.DispatchApplicationSettingUpdateEvent(e);
        }

        public void OnPostExecuteDiff(DiffViewEventArgs<FastGridControl> e)
        {
            //SyncRowHeight(e.Container);
        }

        public void OnFileSettingUpdated(DiffViewEventArgs<FastGridControl> e, FileSetting fileSetting)
        {
            if (e.Sender != e.Container.Resolve<FastGridControl>(Key))
                return;

            if (fileSetting != null)
            {
                var model = e.Sender.Model as DiffGridModel;
                if (model != null)
                {
                    model.SetColumnHeader(fileSetting.ColumnHeaderIndex);
                    if (string.IsNullOrEmpty(fileSetting.RowHeaderName))
                        model.SetRowHeader(fileSetting.RowHeaderIndex);
                    else
                        model.SetRowHeader(fileSetting.RowHeaderName);
                }

                e.Sender.MaxRowHeaderWidth = fileSetting.MaxRowHeaderWidth;
            }
        }

        public void OnApplicationSettingUpdated(DiffViewEventArgs<FastGridControl> e)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                grid.AlternatingColors = App.Instance.Setting.AlternatingColors;
                grid.CellFontName = App.Instance.Setting.FontName;
                grid.SetMaxColumnSize(App.Instance.Setting.ColumnWidth);
                grid.SetMinColumnSize(App.Instance.Setting.ColumnWidth);
                grid.SetMaxRowSize(App.Instance.Setting.MaxRowHeight);
                grid.AllowFlexibleRows = App.Instance.Setting.FitRowHeight;

                var args = new DiffViewEventArgs<FastGridControl>(grid, e.Container);
                DataGridEventDispatcher.Instance.DispatchModelUpdateEvent(args);
            }

            foreach (var textBox in e.Container.ResolveAll<RichTextBox>())
            {
                var args = new DiffViewEventArgs<RichTextBox>(textBox, e.Container);
                ValueTextBoxEventDispatcher.Instance.DispatchLostFocusEvent(args);
            }

            SyncRowHeight(e.Container);
        }

        public void OnScrolled(DiffViewEventArgs<FastGridControl> e)
        {
            var dataGrid = e.Container.Resolve<FastGridControl>(Key);

            if (dataGrid == null || dataGrid == e.Sender)
                return;

            SyncScroll(e.Sender, dataGrid);
            RecalculateViewport(e.Container.Resolve<Rectangle>(Key), dataGrid);
        }

        public void OnSizeChanged(DiffViewEventArgs<FastGridControl> e, SizeChangedEventArgs se)
        {
            var dataGrid = e.Container.Resolve<FastGridControl>(Key);

            if (dataGrid == null || dataGrid != e.Sender)
                return;

            RecalculateViewport(e.Container.Resolve<Rectangle>(Key), dataGrid);
        }

        public void OnModelUpdated(DiffViewEventArgs<FastGridControl> e)
        {
            var dataGrid = e.Container.Resolve<FastGridControl>(Key);
            if (e.Sender.Model == null || e.Sender != dataGrid)
                return;

            var locationGrid = e.Container.Resolve<Grid>(Key);
            if (locationGrid == null)
                return;

            var rowCount = e.Sender.Model.RowCount - e.Sender.Model.GetHiddenRows(e.Sender).Count;
            var colCount = e.Sender.Model.ColumnCount;
            UpdateLocationGridDefinisions(locationGrid, locationGrid.RenderSize, rowCount, colCount);

            var viewport = e.Container.Resolve<Rectangle>(Key);
            RecalculateViewport(viewport, e.Sender);

            var colorMap = CreateColorMap(e.Sender);
            UpdateLocationGridColors(locationGrid, colorMap, viewport);

            e.Sender.NotifyRefresh();
        }

        public void OnSelectedCellChanged(DiffViewEventArgs<FastGridControl> e)
        {
            var dataGrid = e.Container.Resolve<FastGridControl>(Key);
            if (e.Sender == dataGrid)
                return;

            // 同步当前格会同步触发本方法（MoveCurrentCell 内部派发选择变更事件）。
            // 用重入标记挡住嵌套调用，否则“设置当前格”引发的内层同步会先把选择集合
            // 覆盖成单个格子，外层再镜像回去时整行/多选就丢了。
            if (isSyncingSelection)
                return;

            if (dataGrid.Model == null)
                return;

            var targetCell = new FastGridCellAddress(e.Sender.CurrentCell.Row, e.Sender.CurrentCell.Column);

            // 当前格越界（点到了数据区外）不能直接 return：那会“点哪边清哪边”，
            // 另一侧保留旧选择。统一降级为 Empty，让两侧一起清空。
            if ((targetCell.Row.HasValue && (targetCell.Row.Value < 0 || targetCell.Row.Value >= dataGrid.RealRowCount)) ||
                (targetCell.Column.HasValue && (targetCell.Column.Value < 0 || targetCell.Column.Value >= dataGrid.RealColumnCount)))
            {
                targetCell = FastGridCellAddress.Empty;
            }

            isSyncingSelection = true;
            try
            {
                if (!targetCell.Equals(dataGrid.CurrentCell))
                    dataGrid.CurrentCell = targetCell;

                // 当前格没变不代表选择没变：点选当前格所在的整行、Shift 框选、Ctrl 加选
                // 都不会改变 CurrentCell。因此选择集合必须每次按 real 坐标整体镜像
                // （SelectedCells 存的是隐藏行后的可见行号，两侧共享同一隐藏布局）。
                dataGrid.SetSelectedCells(e.Sender.SelectedCells);
            }
            finally
            {
                isSyncingSelection = false;
            }
        }

        public void OnColumnHeaderChanged(DiffViewEventArgs<FastGridControl> e)
        {
            var row = e.Sender.CurrentCell.Row;

            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                (grid.Model as DiffGridModel).SetColumnHeader(row);
                grid.NotifyRefresh();
            }
        }

        public void OnColumnHeaderReset(DiffViewEventArgs<FastGridControl> e)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                (grid.Model as DiffGridModel).SetColumnHeader(0);
                grid.NotifyRefresh();
            }
        }

        public void OnRowHeaderChanged(DiffViewEventArgs<FastGridControl> e)
        {
            var column = e.Sender.CurrentCell.Column;

            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                (grid.Model as DiffGridModel).SetRowHeader(column);
                grid.NotifyRefresh();
            }
        }

        public void OnRowHeaderReset(DiffViewEventArgs<FastGridControl> e)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                (grid.Model as DiffGridModel).SetRowHeader(-1);
                grid.NotifyRefresh();
            }
        }

        public void OnDiffDisplayFormatChanged(DiffViewEventArgs<FastGridControl> e, bool onlyDiff)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                if (onlyDiff)

                    (grid.Model as DiffGridModel)?.HideEqualRows();
                else
                    (grid.Model as DiffGridModel)?.ShowEqualRows();

                var args = new DiffViewEventArgs<FastGridControl>(grid, e.Container);
                DataGridEventDispatcher.Instance.DispatchModelUpdateEvent(args);

                grid.FirstVisibleRowScrollIndex = 0;
            }

            SyncRowHeight(e.Container);
        }

        public void OnColumnWidthChanged(DiffViewEventArgs<FastGridControl> e, ColumnWidthChangedEventArgs ce)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                if (grid == e.Sender)
                    continue;

                grid.ResizeColumn(ce.NewWidth, ce.Column);
            }
        }

        public void OnHoverRowChanged(DiffViewEventArgs<FastGridControl> e, HoverRowChangedEventArgs he)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                if (e.Sender == grid)
                    continue;

                grid.SetHoverRow(he.Cell);
            }
        }

        public void OnFontSizeChanged(DiffViewEventArgs<FastGridControl> e, FontSizeChangedEventArgs fe)
        {
            foreach (var grid in e.Container.ResolveAll<FastGridControl>())
            {
                if (e.Sender == grid)
                    continue;

                grid.CellFontSize = fe.NewSize;
            }

            SyncRowHeight(e.Container);
        }

        #endregion

        #region LocationGrid

        public void OnMouseDown(DiffViewEventArgs<Grid> e, MouseEventArgs me)
        {
            if (e.Sender != e.Container.Resolve<Grid>(Key))
                return;

            var viewport = e.Container.Resolve<Rectangle>(Key);

            var rowSpan = Grid.GetRowSpan(viewport);
            var currentRow = Grid.GetRow(viewport);

            var row = e.Sender.GetRow(me.GetPosition(e.Sender));
            if (!row.HasValue)
                return;

            while (row + rowSpan / 2 > e.Sender.RowDefinitions.Count)
                row--;

            Grid.SetRow(viewport, Math.Max(row.Value - rowSpan / 2, 0));

            var colSpan = Grid.GetColumnSpan(viewport);
            var currentCol = Grid.GetColumn(viewport);

            var col = e.Sender.GetColumn(me.GetPosition(e.Sender));
            if (!col.HasValue)
                return;

            while (col + colSpan / 2 > e.Sender.ColumnDefinitions.Count)
                col--;

            Grid.SetColumn(viewport, Math.Max(col.Value - colSpan / 2, 0));

            if (currentRow != row || currentCol != col)
            {
                var args = new DiffViewEventArgs<Rectangle>(viewport, e.Container);
                ViewportEventDispatcher.Instance.DispatchMoveEvent(args);
            }
        }

        public void OnMouseWheel(DiffViewEventArgs<Grid> e, MouseWheelEventArgs me)
        {
            if (e.Sender != e.Container.Resolve<Grid>(Key))
                return;

            var viewport = e.Container.Resolve<Rectangle>(Key);

            var rowSpan = Grid.GetRowSpan(viewport);
            var currentRow = Grid.GetRow(viewport);
            var row = currentRow - (Math.Sign(me.Delta) * rowSpan / 2);
            var last = Math.Max((e.Sender.RowDefinitions.Count) - Grid.GetRowSpan(viewport), 0);
            row = Math.Max(row, 0);
            row = Math.Min(row, last);

            Grid.SetRow(viewport, row);

            if (currentRow != row)
            {
                var args = new DiffViewEventArgs<Rectangle>(viewport, e.Container);
                ViewportEventDispatcher.Instance.DispatchMoveEvent(args);
            }
        }

        public void OnSizeChanged(DiffViewEventArgs<Grid> e, SizeChangedEventArgs me)
        {
        }

        #endregion

        #region Viewport

        public void OnViewportMoved(DiffViewEventArgs<Rectangle> e)
        {
            var row = Grid.GetRow(e.Sender);
            var col = Grid.GetColumn(e.Sender);

            e.Container.Resolve<FastGridControl>(Key).Scroll(row, col, row, col);
        }

        #endregion

        #region ValueTextbox

        public void OnGotFocus(DiffViewEventArgs<RichTextBox> e)
        {
            var margin = 10;
            var textHeightList = e.Container.ResolveAll<RichTextBox>().Select(rtb => CalculateTextBoxHeight(rtb) + margin);

            var height = Math.Min(textHeightList.Max(), App.Instance.MainWindow.Height / 3);

            foreach (var rtb in e.Container.ResolveAll<RichTextBox>())
                rtb.Height = height;
        }

        public void OnLostFocus(DiffViewEventArgs<RichTextBox> e)
        {
            foreach (var rtb in e.Container.ResolveAll<RichTextBox>())
                rtb.Height = 30d;
        }

        public void OnScrolled(DiffViewEventArgs<RichTextBox> e, ScrollChangedEventArgs se)
        {
            foreach (var rtb in e.Container.ResolveAll<RichTextBox>())
            {
                rtb.ScrollToVerticalOffset(se.VerticalOffset);
                rtb.ScrollToHorizontalOffset(se.HorizontalOffset);
            }
        }

        #endregion

        #region

        private void SyncRowHeight(IUnityContainer container)
        {
            var grids = container.ResolveAll<FastGridControl>().ToList();
            if (grids.Count == 0)
                return;

            // 固定行高时两侧 CalculateModelRowHeight 都返回 DefaultSize，逐行同步没有意义；
            // 大表（显示窗口仍可能保留数万行）上这一步会白白遍历整表。
            if (grids.All(g => !g.AllowFlexibleRows))
                return;

            foreach (var grid in grids)
                grid.ClearRowSizeOverrides();

            var maxRowCount = grids.Max(g => g.RealRowCount);

            for (int i = 0; i < maxRowCount; i++)
            {
                var modelRow = grids.First().RealToModelRow(i);
                var maxHeight = grids.Max(g => g.CalculateModelRowHeight(modelRow));
                foreach (var grid in grids)
                {
                    if (grid.GetModelRowHeight(modelRow) != maxHeight)
                        grid.PutSizeOverride(modelRow, maxHeight);
                }
            }

            foreach (var grid in grids)
                grid.BuildRowIndex();
        }

        private void SyncScroll(FastGridControl src, FastGridControl dst)
        {
            dst.Scroll(src.FirstVisibleRowScrollIndex, src.FirstVisibleColumnScrollIndex, src.VerticalScrollBarOffset, src.HorizontalScrollBarOffset);
        }

        private void RecalculateViewport(Rectangle viewport, FastGridControl dataGrid)
        {
            if (dataGrid.VisibleColumnCount <= 0 || dataGrid.VisibleRowCount <= 0)
                return;

            Grid.SetColumn(viewport, dataGrid.FirstVisibleColumnScrollIndex);
            Grid.SetColumnSpan(viewport, dataGrid.VisibleColumnCount);
            Grid.SetRow(viewport, dataGrid.FirstVisibleRowScrollIndex);
            Grid.SetRowSpan(viewport, dataGrid.VisibleRowCount);
        }

        private void UpdateLocationGridDefinisions(Grid grid, Size newGridSize, int rowCount, int columnCount)
        {
            // 行列数没变时复用现有定义：OnModelUpdated 在每次对比、切换“仅显示差异”、
            // 改设置时都会触发，反复 Clear + new 上千个 RowDefinition 是纯浪费。
            if (grid.RowDefinitions.Count == rowCount && grid.ColumnDefinitions.Count == columnCount)
                return;

            grid.ColumnDefinitions.Clear();
            for (int i = 0; i < columnCount; i++)
            {
                grid.ColumnDefinitions.Add(new ColumnDefinition
                {
                    Width = new GridLength(1, GridUnitType.Star),
                });
            }

            grid.RowDefinitions.Clear();
            for (int i = 0; i < rowCount; i++)
            {
                grid.RowDefinitions.Add(new RowDefinition
                {
                    Height = new GridLength(1, GridUnitType.Star),
                });
            }
        }

        private void UpdateLocationGridColors(
            Grid locationGrid,
            List<KeyValuePair<int, Dictionary<int, Color?>>> colorMaps,
            Rectangle viewport)
        {
            locationGrid.ClearChildren<Rectangle>(new List<UIElement> { viewport });

            var rowDefinitions = locationGrid.RowDefinitions.Count;
            var columnDefinitions = locationGrid.ColumnDefinitions.Count;
            if (rowDefinitions == 0 || columnDefinitions == 0)
                return;

            // 定义现在是 1*，不能再用 Height.Value 当像素；按实际渲染尺寸换算出
            // “5 像素至少占几个格”，保持原来小色块不会细到看不见的效果。
            var columnPixels = locationGrid.RenderSize.Width > 0
                ? locationGrid.RenderSize.Width / columnDefinitions
                : 1d;
            var rowPixels = locationGrid.RenderSize.Height > 0
                ? locationGrid.RenderSize.Height / rowDefinitions
                : 1d;
            var minColumnSpan = Math.Min(
                columnDefinitions, Math.Max(1, (int)Math.Ceiling(5d / Math.Max(columnPixels, 0.001))));
            var minRowSpan = Math.Min(
                rowDefinitions, Math.Max(1, (int)Math.Ceiling(5d / Math.Max(rowPixels, 0.001))));

            foreach (var pair in colorMaps)
            {
                var rowIndex = pair.Key;
                var sections = pair.Value.SplitByRegularity((items, current) => EqualColor(items.Last().Value, current.Value));
                foreach (var section in sections)
                {
                    var color = section.First().Value;
                    if (!color.HasValue)
                        continue;

                    var colSpan = Math.Max(section.Last().Key - section.First().Key + 1, minColumnSpan);
                    var rowSpan = Math.Max(1, minRowSpan);

                    var rectangle = new Rectangle();
                    rectangle.Fill = new SolidColorBrush(color.Value);

                    Grid.SetRow(rectangle, rowIndex);
                    Grid.SetRowSpan(rectangle, rowSpan);
                    Grid.SetColumn(rectangle, section.First().Key);
                    Grid.SetColumnSpan(rectangle, colSpan);
                    Grid.SetZIndex(rectangle, 0);

                    locationGrid.Children.Add(rectangle);
                }
            }
        }


        /// <summary>
        /// 小地图最多参与着色的行数。稠密差异（例如 4.8 万行里 3.5 万行都有差异）时，
        /// 逐行建字典 + 每列 GetCell + 每个色块一个 Rectangle 会把 UI 线程卡住；
        /// 超过该值时按行桶采样，每个桶只取第一条差异行（小地图高度远小于该值，视觉无损失）。
        /// </summary>
        private const int MaxLocationColorRows = 1000;

        private static List<KeyValuePair<int, Dictionary<int, Color?>>> CreateColorMap(FastGridControl dataGrid)
        {
            var ret = new List<KeyValuePair<int, Dictionary<int, Color?>>>();

            if (dataGrid.Model == null)
                return ret;

            var model = dataGrid.Model as DiffGridModel;
            if (model == null)
                return ret;

            var rowCount = model.RowCount - model.GetHiddenRows(dataGrid).Count;
            var sample = rowCount > MaxLocationColorRows;
            var sampledBucket = -1;

            for (int i = 0; i < rowCount; i++)
            {
                // 等值行不会有任何颜色。原实现对每个格子都调一次 GetCell，
                // 大表会退化成 行×列 次状态判定；跳过等值行只剩差异行×列。
                if (!model.IsModifiedRow(i, true))
                    continue;

                if (sample)
                {
                    // 每个行桶只取第一条差异行：颜色仍覆盖整个滚动范围，
                    // 但不会为上万行稠密差异创建上万个字典和色块。
                    var bucket = (int)((long)i * MaxLocationColorRows / rowCount);
                    if (bucket == sampledBucket)
                        continue;

                    sampledBucket = bucket;
                }

                var columnColorMap = new Dictionary<int, Color?>(model.ColumnCount);
                for (int j = 0, ccount = model.ColumnCount; j < ccount; j++)
                {
                    columnColorMap.Add(j, model.GetCell(dataGrid, i, j, true)?.BackgroundColor);
                }

                ret.Add(new KeyValuePair<int, Dictionary<int, Color?>>(i, columnColorMap));
            }

            return ret;
        }

        private static bool EqualColor(Color? lhs, Color? rhs)
        {
            if (!lhs.HasValue && !rhs.HasValue)
                return true;

            return lhs.Equals(rhs);
        }

        private double CalculateTextBoxHeight(RichTextBox rtb)
        {
            var text = string.Join("", rtb.Document.Blocks.First().ContentStart.Paragraph.Inlines.Select(i => new TextRange(i.ContentStart, i.ContentEnd).Text));
            var height = Math.Ceiling(rtb.FontSize * rtb.FontFamily.LineSpacing);

            return text.Split('\n').Count() * height;
        }

        #endregion
    }
}
