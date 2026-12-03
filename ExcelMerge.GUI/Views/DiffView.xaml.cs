using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Practices.Unity;
using FastWpfGrid;
using NetDiff;
using ExcelMerge.GUI.Utilities;
using ExcelMerge.GUI.ViewModels;
using ExcelMerge.GUI.Settings;
using ExcelMerge.GUI.Models;
using ExcelMerge.GUI.Styles;

namespace ExcelMerge.GUI.Views
{
    public partial class DiffView : UserControl
    {
        private ExcelSheetDiffConfig diffConfig = new ExcelSheetDiffConfig();
        private ExcelSheetDiff currentSheetDiff;
        private IUnityContainer container;
        private FastGridControl pendingColumnGrid;
        private int? pendingColumnIndex;
        private bool isLock;
        // 下拉框切换 Sheet 已排队，等待下拉列表关闭后再执行对比。
        private bool isSheetSwitchPending;
        private int pendingSheetSwitchIndex = -1;
        private const string srcKey = "src";
        private const string dstKey = "dst";

        private FastGridControl copyTargetGrid;

        // P0 内存合并：所有合并动作先写入 patches，点“保存”时才落盘。
        private MergeSession mergeSession;
        private MergeOverlay mergeOverlay;
        private readonly Dictionary<int, int> rowModifiedCounts = new Dictionary<int, int>();
        private int mergeModifiedCellCount;
        private int mergeModifiedRowCount;
        private int mergeAddedRowCount;
        private int mergeRemovedRowCount;
        private DateTime? srcBaselineWriteTime;
        private DateTime? dstBaselineWriteTime;

        // O1：同一对文件反复切换 Sheet 时复用已解析的 Sheet（diff 不再原地改写，
        // 因此缓存对象可以安全复用）。
        // 一次对比占 2 条缓存（源 + 目标）。容量 4 = 当前 Sheet 对 + 上一对完整缓存；
        // 容量 3 只能留住上一对的一半，切回时仍会重读一侧，表现像“没有缓存”。
        private readonly SheetCache sheetCache = new SheetCache(4);
        private readonly SheetDiffCache sheetDiffCache = new SheetDiffCache(2);

        /// <summary>是否还有未保存的暂存合并（窗口关闭/重新对比前检查）。</summary>
        public bool HasPendingMergeChanges
        {
            get { return mergeSession != null && mergeSession.HasChanges; }
        }

        public DiffView()
        {
            InitializeComponent();
            InitializeContainer();
            InitializeEventListeners();

            SrcDataGrid.ColumnHeaderClick += (s, e) => SetPendingColumn(SrcDataGrid, e.Column);
            DstDataGrid.ColumnHeaderClick += (s, e) => SetPendingColumn(DstDataGrid, e.Column);

            Unloaded += UserControl_Unloaded;

            SearchTextCombobox.ItemsSource = App.Instance.Setting.SearchHistory.ToList();

            // In order to enable Ctrl + F immediately after startup.
            ToolExpander.IsExpanded = true;
        }

        private DiffViewModel GetViewModel()
        {
            return DataContext as DiffViewModel;
        }

        private void InitializeContainer()
        {
            container = new UnityContainer();
            container
                .RegisterInstance(srcKey, SrcDataGrid)
                .RegisterInstance(dstKey, DstDataGrid)
                .RegisterInstance(srcKey, SrcLocationGrid)
                .RegisterInstance(dstKey, DstLocationGrid)
                .RegisterInstance(srcKey, SrcViewRectangle)
                .RegisterInstance(dstKey, DstViewRectangle)
                .RegisterInstance(srcKey, SrcValueTextBox)
                .RegisterInstance(dstKey, DstValueTextBox);
        }

        private void InitializeEventListeners()
        {
            var srcEventHandler = new DiffViewEventHandler(srcKey);
            var dstEventHandler = new DiffViewEventHandler(dstKey);

            DataGridEventDispatcher.Instance.Listeners.Add(srcEventHandler);
            DataGridEventDispatcher.Instance.Listeners.Add(dstEventHandler);
            LocationGridEventDispatcher.Instance.Listeners.Add(srcEventHandler);
            LocationGridEventDispatcher.Instance.Listeners.Add(dstEventHandler);
            ViewportEventDispatcher.Instance.Listeners.Add(srcEventHandler);
            ViewportEventDispatcher.Instance.Listeners.Add(dstEventHandler);
            ValueTextBoxEventDispatcher.Instance.Listeners.Add(srcEventHandler);
            ValueTextBoxEventDispatcher.Instance.Listeners.Add(dstEventHandler);
        }

        private void OnApplicationSettingUpdated()
        {
            var e = new DiffViewEventArgs<FastGridControl>(null, container, TargetType.First);
            DataGridEventDispatcher.Instance.DispatchApplicationSettingUpdateEvent(e);
        }

        private void UserControl_Loaded(object sender, RoutedEventArgs e)
        {
            // Loaded 可能在标签页切换后重复触发：先减再加，保证只订阅一次。
            App.Instance.OnSettingUpdated -= OnApplicationSettingUpdated;
            App.Instance.OnSettingUpdated += OnApplicationSettingUpdated;

            var args = new DiffViewEventArgs<FastGridControl>(null, container, TargetType.First);
            DataGridEventDispatcher.Instance.DispatchParentLoadEvent(args);

            ExecuteDiff(isStartup: true);

            // In order to enable Ctrl + F immediately after startup.
            ToolExpander.IsExpanded = false;
        }

        private void UserControl_Unloaded(object sender, RoutedEventArgs e)
        {
            App.Instance.OnSettingUpdated -= OnApplicationSettingUpdated;

            // 视图卸载时释放模型对静态设置事件的引用；旧模型及其 SheetDiff 才能被 GC。
            DetachGridModel(SrcDataGrid);
            DetachGridModel(DstDataGrid);
            SrcDataGrid.Model = null;
            DstDataGrid.Model = null;
        }

        private static void DetachGridModel(FastGridControl grid)
        {
            var model = grid == null ? null : grid.Model as DiffGridModel;
            if (model != null)
                model.Detach();
        }

        private ExcelSheetDiffConfig CreateDiffConfig(FileSetting srcFileSetting, FileSetting dstFileSetting, bool isStartup)
        {
            var config = new ExcelSheetDiffConfig();

            config.IgnoreCase = App.Instance.Setting.CompareIgnoreCase;
            config.IgnoreWhitespace = App.Instance.Setting.CompareIgnoreWhitespace;

            config.SrcSheetIndex = SrcSheetCombobox.SelectedIndex;
            config.DstSheetIndex = DstSheetCombobox.SelectedIndex;

            if (srcFileSetting != null)
            {
                if (isStartup)
                    config.SrcSheetIndex = GetSheetIndex(srcFileSetting, SrcSheetCombobox.Items);

                config.SrcHeaderIndex = srcFileSetting.ColumnHeaderIndex;
            }

            if (dstFileSetting != null)
            {
                if (isStartup)
                    config.DstSheetIndex = GetSheetIndex(dstFileSetting, DstSheetCombobox.Items);

                config.DstHeaderIndex = dstFileSetting.ColumnHeaderIndex;
            }

            return config;
        }

        private int GetSheetIndex(FileSetting fileSetting, ItemCollection sheetNames)
        {
            if (fileSetting == null)
                return -1;

            var index = fileSetting.SheetIndex;
            if (!string.IsNullOrEmpty(fileSetting.SheetName))
                index = sheetNames.IndexOf(fileSetting.SheetName);

            if (index < 0 || index >= sheetNames.Count)
            {
                MessageBox.Show(Properties.Resources.Msg_OutofSheetRange);
                index = 0;
            }

            return index;
        }

        private void LocationGrid_MouseDown(object sender, MouseEventArgs e)
        {
            var args = new DiffViewEventArgs<Grid>(sender as Grid, container);
            LocationGridEventDispatcher.Instance.DispatchMouseDownEvent(args, e);
        }

        private void LocationGrid_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed)
            {
                var args = new DiffViewEventArgs<Grid>(sender as Grid, container);
                LocationGridEventDispatcher.Instance.DispatchMouseDownEvent(args, e);
            }
        }

        private void LocationGrid_MouseWheel(object sender, MouseWheelEventArgs e)
        {
            var args = new DiffViewEventArgs<Grid>(sender as Grid, container);
            LocationGridEventDispatcher.Instance.DispatchMouseWheelEvent(args, e);
        }

        private void DataGrid_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            var args = new DiffViewEventArgs<FastGridControl>(sender as FastGridControl, container);
            DataGridEventDispatcher.Instance.DispatchSizeChangeEvent(args, e);
        }

        private void LocationGrid_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            var args = new DiffViewEventArgs<Grid>(sender as Grid, container);
            LocationGridEventDispatcher.Instance.DispatchSizeChangeEvent(args, e);
        }

        private void DataGrid_SelectedCellsChanged(object sender, FastWpfGrid.SelectionChangedEventArgs e)
        {
            // 左键重新选格即取消右键块高亮；右键产生的选择变化随后会在菜单打开时重新高亮。
            if (e.IsInvokedByUser)
                ClearBlockHighlight();

            var grid = copyTargetGrid = sender as FastGridControl;
            if (grid == null)
                return;

            // 点数据格 = 放弃之前的列头列意图
            if (pendingColumnGrid == grid && grid.CurrentCell != null && !grid.CurrentCell.IsColumnHeader)
                pendingColumnIndex = null;

            copyTargetGrid = grid;

            var args = new DiffViewEventArgs<FastGridControl>(sender as FastGridControl, container);
            DataGridEventDispatcher.Instance.DispatchSelectedCellChangeEvent(args);

            if (!SrcDataGrid.CurrentCell.Row.HasValue || !DstDataGrid.CurrentCell.Row.HasValue)
                return;

            if (!SrcDataGrid.CurrentCell.Column.HasValue || !DstDataGrid.CurrentCell.Column.HasValue)
                return;

            if (SrcDataGrid.Model == null || DstDataGrid.Model == null)
                return;

            var srcValue =
                (SrcDataGrid.Model as DiffGridModel).GetCellText(SrcDataGrid.CurrentCell.Row.Value, SrcDataGrid.CurrentCell.Column.Value, true);
            var dstValue =
                (DstDataGrid.Model as DiffGridModel).GetCellText(DstDataGrid.CurrentCell.Row.Value, DstDataGrid.CurrentCell.Column.Value, true);

            UpdateValueDiff(srcValue, dstValue);

            if (App.Instance.Setting.AlwaysExpandCellDiff)
            {
                var a = new DiffViewEventArgs<RichTextBox>(null, container, TargetType.First);
                ValueTextBoxEventDispatcher.Instance.DispatchGotFocusEvent(a);
            }
        }

        private void ValueTextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            var args = new DiffViewEventArgs<RichTextBox>(sender as RichTextBox, container, TargetType.First);
            ValueTextBoxEventDispatcher.Instance.DispatchGotFocusEvent(args);
        }

        private void ValueTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            var args = new DiffViewEventArgs<RichTextBox>(sender as RichTextBox, container, TargetType.First);
            ValueTextBoxEventDispatcher.Instance.DispatchLostFocusEvent(args);
        }

        private string GetRichTextString(RichTextBox textBox)
        {
            var textRange = new TextRange(textBox.Document.ContentStart, textBox.Document.ContentEnd);

            return textRange.Text;
        }

        private IEnumerable<DiffResult<string>> DiffCellValue(IEnumerable<string> src, IEnumerable<string> dst)
        {
            var r = DiffUtil.Diff(src, dst);
            r = DiffUtil.Order(r, DiffOrderType.LazyDeleteFirst);
            return DiffUtil.OptimizeCaseDeletedFirst(r);
        }

        private string ConvertWhiteSpaces(string str)
        {
            return new string(str.Select(c =>
            {
                if (Encoding.UTF8.GetByteCount(c.ToString()) == 1)
                    return ' ';
                else
                    return '　';

            }).ToArray());
        }

        private string ConvertWhiteSpaces(char c)
        {
            if (Encoding.UTF8.GetByteCount(c.ToString()) == 1)
                return " ";
            else
                return "　";
        }

        private void DiffModifiedLine(IEnumerable<DiffResult<char>> results, List<Tuple<string, Color?>> ranges, bool isSrc)
        {
            var splited = results.SplitByRegularity((items, current) => items.Last().Status.Equals(current.Status)).ToList();

            foreach (var sr in splited)
            {
                var status = sr.First().Status;
                if (status == DiffStatus.Equal)
                {
                    ranges.Add(Tuple.Create<string, Color?>(new string(sr.Select(r => r.Obj1).ToArray()), null));
                }
                else if (status == DiffStatus.Modified)
                {
                    var str = new string(sr.Select(r => isSrc ? r.Obj1 : r.Obj2).ToArray());
                    ranges.Add(Tuple.Create<string, Color?>(str, EMColor.LightOrange));
                }
                else if (status == DiffStatus.Deleted)
                {
                    var str = new string(sr.Select(r => r.Obj1).ToArray());
                    ranges.Add(Tuple.Create<string, Color?>(str, EMColor.LightGray));
                }
                else if (status == DiffStatus.Inserted)
                {
                    var str = new string(sr.Select(r => r.Obj2).ToArray());
                    ranges.Add(Tuple.Create<string, Color?>(str, EMColor.Orange));
                }
            }

            ranges.Add(Tuple.Create<string, Color?>("\n", null));
        }

        private void DiffEqualLine(DiffResult<string> lineDiffResult, List<Tuple<string, Color?>> ranges)
        {
            ranges.Add(Tuple.Create<string, Color?>(lineDiffResult.Obj1, null));
            ranges.Add(Tuple.Create<string, Color?>("\n", null));
        }

        private void DiffDeletedLine(DiffResult<string> lineDiffResult, List<Tuple<string, Color?>> ranges, bool isSrc)
        {
            var str = isSrc ? lineDiffResult.Obj1 : ConvertWhiteSpaces(lineDiffResult.Obj1.ToString());
            ranges.Add(Tuple.Create<string, Color?>(str, isSrc ? EMColor.LightGray : EMColor.LightGray));
            ranges.Add(Tuple.Create<string, Color?>("\n", null));
        }

        private void DiffInsertedLine(DiffResult<string> lineDiffResult, List<Tuple<string, Color?>> ranges, bool isSrc)
        {
            var str = isSrc ? ConvertWhiteSpaces(lineDiffResult.Obj2) : lineDiffResult.Obj2;
            ranges.Add(Tuple.Create<string, Color?>(str, isSrc ? EMColor.LightGray : EMColor.Orange));
            ranges.Add(Tuple.Create<string, Color?>("\n", null));
        }

        private void UpdateValueDiff(string srcValue, string dstValue)
        {
            SrcValueTextBox.Document.Blocks.First().ContentStart.Paragraph.Inlines.Clear();
            DstValueTextBox.Document.Blocks.First().ContentStart.Paragraph.Inlines.Clear();

            var srcLines = srcValue.Split('\n').Select(s => s.TrimEnd());
            var dstLines = dstValue.Split('\n').Select(s => s.TrimEnd());

            var lineDiffResults = DiffCellValue(srcLines, dstLines).ToList();

            var srcRange = new List<Tuple<string, Color?>>();
            var dstRange = new List<Tuple<string, Color?>>();
            foreach (var lineDiffResult in lineDiffResults)
            {
                if (lineDiffResult.Status == DiffStatus.Equal)
                {
                    DiffEqualLine(lineDiffResult, srcRange);
                    DiffEqualLine(lineDiffResult, dstRange);
                }
                else if (lineDiffResult.Status == DiffStatus.Modified)
                {
                    var charDiffResults = DiffUtil.Diff(lineDiffResult.Obj1, lineDiffResult.Obj2);
                    charDiffResults = DiffUtil.Order(charDiffResults, DiffOrderType.LazyDeleteFirst);
                    charDiffResults = DiffUtil.OptimizeCaseDeletedFirst(charDiffResults);

                    DiffModifiedLine(charDiffResults.Where(r => r.Status != DiffStatus.Inserted), srcRange, true);
                    DiffModifiedLine(charDiffResults.Where(r => r.Status != DiffStatus.Deleted), dstRange, false);
                }
                else if (lineDiffResult.Status == DiffStatus.Deleted)
                {
                    DiffDeletedLine(lineDiffResult, srcRange, true);
                    DiffDeletedLine(lineDiffResult, dstRange, false);
                }
                else if (lineDiffResult.Status == DiffStatus.Inserted)
                {
                    DiffInsertedLine(lineDiffResult, srcRange, true);
                    DiffInsertedLine(lineDiffResult, dstRange, false);
                }
            }

            foreach (var r in srcRange)
            {
                var bc = r.Item2.HasValue ? new SolidColorBrush(r.Item2.Value) : new SolidColorBrush();
                SrcValueTextBox.Document.Blocks.First().ContentStart.Paragraph.Inlines.Add(new Run(r.Item1) { Background = bc });
            }

            foreach (var r in dstRange)
            {
                var bc = r.Item2.HasValue ? new SolidColorBrush(r.Item2.Value) : new SolidColorBrush();
                DstValueTextBox.Document.Blocks.First().ContentStart.Paragraph.Inlines.Add(new Run(r.Item1) { Background = bc });
            }
        }

        private void DiffButton_Click(object sender, RoutedEventArgs e)
        {
            ExecuteDiff();
        }

        private void ApplyDiff(ExcelDiffDirection direction)
        {
            if (!CanApplyDirection(direction))
                return;

            var srcToDst = direction == ExcelDiffDirection.SrcToDst;
            var targetPath = srcToDst ? DstPathTextBox.Text : SrcPathTextBox.Text;
            var targetSheet = (srcToDst ? DstSheetCombobox.SelectedItem : SrcSheetCombobox.SelectedItem)?.ToString();

            // ① 整列选中 → 只同步这些列（列优先于行级：拖选整列会顺带触到个别结构行）
            var colInfo = CollectSelectedColumns(direction);

            // 列头点击＝明确列意图：优先于选择检测（消除"新增多个行"时误判为行级）
            if (colInfo == null && pendingColumnIndex.HasValue && pendingColumnGrid != null)
            {
                colInfo = Tuple.Create(new HashSet<int> { pendingColumnIndex.Value }, true);
                pendingColumnIndex = null;
            }

            if (colInfo != null)
            {
                ApplyColumnsIntent(colInfo.Item1, direction, targetPath, targetSheet);
                return;
            }

            // 点结构列里的任意格 → 直接按整列同步（用户期望：空列点一格就同步整列）。
            var structuralColumn = GetStructuralColumnForSelection(direction);
            if (structuralColumn.HasValue)
            {
                ApplyColumnsIntent(
                    new HashSet<int> { structuralColumn.Value }, direction, targetPath, targetSheet);
                return;
            }

            // ② 行级：只有“整行选中”才走行同步；结构行里的单格不再自动升级为整行
            var rowInfo = CollectSelectedRowsAndMode(direction);
            if (rowInfo != null && rowInfo.Item2)
            {
                ApplyRowsIntent(rowInfo.Item1, direction, targetPath, targetSheet);
                return;
            }

            // ③ 格子级：选择只负责“选出受影响的 diff 单元格”，patch 由统一工厂生成
            var selectedCells = SelectCellsFromSelection(direction).ToList();
            var selectedPatches = mergeOverlay.CreateCellLevelPatches(
                selectedCells, direction, currentSheetDiff);
            if (selectedPatches.Count > 0)
            {
                ApplyPatches(selectedPatches, Properties.Resources.Description_SyncSelectedCell);
                return;
            }

            // 有选中但无法归类 → 提示而不是默默全量同步
            if (SrcDataGrid.SelectedCells.Any() || DstDataGrid.SelectedCells.Any())
            {
                var hasStructuralSelection = selectedCells.Any(c =>
                    c.Status == ExcelCellStatus.Added || c.Status == ExcelCellStatus.Removed);
                MessageBox.Show(
                    hasStructuralSelection
                        ? Properties.Resources.Msg_StructuralCellsNotMergeable
                        : Properties.Resources.Msg_SelectedCellsNoValueDiff,
                    Properties.Resources.Title_StageMerge, MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            // ④ 无选中：全量同步
            ApplyFullIntent(direction, targetPath, targetSheet);
        }

        /// <summary>列同步：纯值列直接生成 patch；含结构列/行增删则登记为一个待保存操作。</summary>
        private bool ApplyColumnsIntent(
            HashSet<int> columns, ExcelDiffDirection direction, string targetPath, string targetSheet)
        {
            var colNames = string.Join(Properties.Resources.ListSeparator,
                columns.OrderBy(c => c).Select(c => string.Format(
                    Properties.Resources.Description_ColumnLabel, DiffGridModel.GetExcelColumnLetter(c))));
            var description = string.Format(Properties.Resources.Description_SyncColumns, colNames);

            if (ColumnsAreValueOnly(columns))
            {
                var patches = mergeOverlay.CreateValuePatches(SelectCellsForColumns(columns), direction);
                if (patches.Count == 0)
                {
                    MessageBox.Show(Properties.Resources.Msg_NoStagedValueDiffInColumn, Properties.Resources.Title_StageMerge, MessageBoxButton.OK, MessageBoxImage.Information);
                    return false;
                }

                return ApplyPatches(patches, description);
            }

            var preview = mergeOverlay.CreatePreviewPatches(SelectCellsForColumns(columns), direction);
            return QueuePendingApply(new PendingApply(
                MergeApplyScope.Columns, direction, columns,
                targetPath, targetSheet, description, currentSheetDiff, preview));
        }

        /// <summary>行同步：纯值行直接生成 patch；含新增/删除行或结构列则登记为一个待保存操作。</summary>
        private bool ApplyRowsIntent(
            HashSet<int> rows, ExcelDiffDirection direction, string targetPath, string targetSheet)
        {
            var description = string.Format(Properties.Resources.Description_SyncRows, rows.Count);

            if (!HasStructuralChanges(rows))
            {
                var patches = mergeOverlay.CreateCellLevelPatches(SelectCellsForRows(rows), direction, currentSheetDiff);
                if (patches.Count == 0)
                {
                    MessageBox.Show(Properties.Resources.Msg_SelectedRowsNoValueDiff, Properties.Resources.Title_StageMerge, MessageBoxButton.OK, MessageBoxImage.Information);
                    return false;
                }

                return ApplyPatches(patches, description);
            }

            var preview = mergeOverlay.CreatePreviewPatches(SelectCellsForRows(rows), direction);
            return QueuePendingApply(new PendingApply(
                MergeApplyScope.Rows, direction, rows,
                targetPath, targetSheet, description, currentSheetDiff, preview));
        }

        /// <summary>全量同步：纯值差异生成 patch；含行列结构则登记为一个待保存操作。</summary>
        private bool ApplyFullIntent(
            ExcelDiffDirection direction, string targetPath, string targetSheet)
        {
            if (!HasAnyStructuralDiff())
            {
                var patches = mergeOverlay.CreateCellLevelPatches(SelectAllCells(), direction, currentSheetDiff);
                if (patches.Count == 0)
                {
                    MessageBox.Show(Properties.Resources.Msg_NoStagedValueDiff, Properties.Resources.Title_StageMerge, MessageBoxButton.OK, MessageBoxImage.Information);
                    return false;
                }

                return ApplyPatches(patches, Properties.Resources.Description_SyncAllValues);
            }

            var preview = mergeOverlay.CreatePreviewPatches(SelectAllCells(), direction);
            return QueuePendingApply(new PendingApply(
                MergeApplyScope.Full, direction, null,
                targetPath, targetSheet, Properties.Resources.Description_SyncAllWithStructure, currentSheetDiff, preview));
        }

        /// <summary>方向可用性兜底：按钮已按方向禁用，这里防止菜单/快捷键绕过。</summary>
        private bool CanApplyDirection(ExcelDiffDirection direction)
        {
            if (currentSheetDiff == null)
            {
                MessageBox.Show(Properties.Resources.Msg_RunDiffFirst, Properties.Resources.Title_ApplyChanges,
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return false;
            }

            var vm = GetViewModel();
            if (vm == null)
                return true;

            var canApply = direction == ExcelDiffDirection.SrcToDst
                ? vm.CanMergeToDst
                : vm.CanMergeToSrc;
            if (canApply)
                return true;

            var message = direction == ExcelDiffDirection.SrcToDst
                ? Properties.Resources.Msg_RightIsSvnHistoryCantWrite
                : Properties.Resources.Msg_LeftIsSvnHistoryCantWrite;
            MessageBox.Show(message, Properties.Resources.Title_CannotMerge, MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        /// <summary>当前工作表在指定方向下的块计划（只用于 SVN 分块模式）。</summary>
        private MergeBlockPlan BuildCurrentMergeBlockPlan(ExcelDiffDirection direction)
        {
            if (currentSheetDiff == null)
                return null;

            return MergeBlockBuilder.Build(currentSheetDiff, mergeOverlay, mergeSession, direction);
        }

        /// <summary>当前光标所在的差异块；整表单块不需要光标。优先用触发右键的网格定位。</summary>
        private MergeBlock GetCurrentMergeBlock(MergeBlockPlan plan, FastGridControl sourceGrid)
        {
            if (plan == null || plan.Blocks.Count == 0)
                return null;

            if (plan.Mode == MergeBlockMode.WholeSheet)
                return plan.Blocks[0];

            var cell = GetCurrentDiffCell(sourceGrid);
            if (cell == null)
                return null;

            var index = plan.Mode == MergeBlockMode.Row ? cell.RowIndex : cell.ColumnIndex;
            foreach (var block in plan.Blocks)
            {
                if (block.Contains(index))
                    return block;
            }

            return null;
        }

        private ExcelCellDiff GetCurrentDiffCell(FastGridControl sourceGrid)
        {
            var fromSource = TryGetDiffCell(sourceGrid);
            if (fromSource != null)
                return fromSource;

            foreach (var grid in new[] { SrcDataGrid, DstDataGrid })
            {
                var cell = TryGetDiffCell(grid);
                if (cell != null)
                    return cell;
            }

            return null;
        }

        private static ExcelCellDiff TryGetDiffCell(FastGridControl grid)
        {
            var model = grid == null ? null : grid.Model as DiffGridModel;
            if (model == null)
                return null;

            // 右键定位用命中的格子；键盘菜单等没有右键记录时退回当前格。
            var address = grid.ContextMenuCell;
            if (!address.IsCell)
                address = grid.CurrentCell;

            return address.IsCell ? model.GetCellDiffForVisualAddress(address) : null;
        }

        private void ApplyBlockFromMenu_Click(object sender, RoutedEventArgs e)
        {
            var grid = GetContextMenuGrid(sender);
            ApplyCurrentMergeBlock(GetMenuDirection(grid), grid);
        }

        private void ApplyWholeFileFromMenu_Click(object sender, RoutedEventArgs e)
        {
            ApplyWholeFile(GetMenuDirection(GetContextMenuGrid(sender)));
        }

        /// <summary>细粒度入口：按左键选区合并到对侧；左表→右，右表→左。</summary>
        private void ApplySelectionFromMenu_Click(object sender, RoutedEventArgs e)
        {
            if (!SrcDataGrid.SelectedCells.Any() && !DstDataGrid.SelectedCells.Any())
                return;

            ApplyDiff(GetMenuDirection(GetContextMenuGrid(sender)));
            ClearBlockHighlight();
        }

        /// <summary>右键菜单方向：普通对比左表 = 左→右、右表 = 右→左；SVN 模式固定左→右。</summary>
        private ExcelDiffDirection GetMenuDirection(FastGridControl grid)
        {
            var vm = GetViewModel();
            if (vm != null && vm.IsSvnMergeMode)
                return ExcelDiffDirection.SrcToDst;

            return ReferenceEquals(grid, DstDataGrid)
                ? ExcelDiffDirection.DstToSrc
                : ExcelDiffDirection.SrcToDst;
        }

        /// <summary>
        /// 合并项文案：普通对比双向，两侧都显示 Use this…；
        /// SVN 固定左→右，右表只能用对侧，才显示 Use other…。
        /// </summary>
        private static string GetMergeMenuHeader(string tag, bool isDstGrid, bool svn)
        {
            var useOther = svn && isDstGrid;
            switch (tag)
            {
                case "MergeBlock":
                    return useOther ? "Use other xlsx block" : "Use this xlsx block";
                case "MergeWholeFile":
                    return useOther ? "Use whole other file" : "Use this whole file";
                case "MergeSelection":
                    return useOther ? "Use other selection" : "Use this selection";
                default:
                    return null;
            }
        }

        private static FastGridControl GetContextMenuGrid(object sender)
        {
            var menu = sender is MenuItem ? (sender as MenuItem).Parent as ContextMenu : null;
            return menu == null ? null : menu.PlacementTarget as FastGridControl;
        }

        /// <summary>采用光标所在块：行块走 ApplyRowsIntent，列块走 ApplyColumnsIntent，整表走全量。</summary>
        private void ApplyCurrentMergeBlock(ExcelDiffDirection direction, FastGridControl sourceGrid)
        {
            if (!CanApplyDirection(direction))
                return;

            var plan = BuildCurrentMergeBlockPlan(direction);
            if (plan == null || plan.Blocks.Count == 0)
            {
                MessageBox.Show(Properties.Resources.Msg_NoApplicableDiffBlock, Properties.Resources.Title_SvnBlockMerge,
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var block = GetCurrentMergeBlock(plan, sourceGrid);
            if (block == null)
            {
                MessageBox.Show(
                    plan.Mode == MergeBlockMode.Row
                        ? Properties.Resources.Msg_ClickRowBlockCell
                        : Properties.Resources.Msg_ClickColumnBlockCell,
                    Properties.Resources.Title_SvnBlockMerge, MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var targetPath = direction == ExcelDiffDirection.SrcToDst
                ? DstPathTextBox.Text
                : SrcPathTextBox.Text;
            var targetSheet = (direction == ExcelDiffDirection.SrcToDst
                ? DstSheetCombobox.SelectedItem
                : SrcSheetCombobox.SelectedItem)?.ToString();

            bool applied;
            switch (plan.Mode)
            {
                case MergeBlockMode.Row:
                    applied = ApplyRowsIntent(new HashSet<int>(block.Indices), direction, targetPath, targetSheet);
                    break;
                case MergeBlockMode.Column:
                    applied = ApplyColumnsIntent(new HashSet<int>(block.Indices), direction, targetPath, targetSheet);
                    break;
                default:
                    applied = ApplyFullIntent(direction, targetPath, targetSheet);
                    break;
            }

            // 块已暂存合并（从可操作列表消失）后，外框同步消失；取消/失败则保留。
            if (applied)
                ClearBlockHighlight();
        }

        /// <summary>采用整个文件：跳过选择判断，始终走全量同步。</summary>
        private void ApplyWholeFile(ExcelDiffDirection direction)
        {
            if (!CanApplyDirection(direction))
                return;

            var targetPath = direction == ExcelDiffDirection.SrcToDst
                ? DstPathTextBox.Text
                : SrcPathTextBox.Text;
            var targetSheet = (direction == ExcelDiffDirection.SrcToDst
                ? DstSheetCombobox.SelectedItem
                : SrcSheetCombobox.SelectedItem)?.ToString();

            if (ApplyFullIntent(direction, targetPath, targetSheet))
                ClearBlockHighlight();
        }

        /// <summary>
        /// 两种模式共用同一套右键入口：左表 = 左→右，右表 = 右→左；
        /// SVN 分块模式仍固定左→右；普通对比额外显示细粒度“应用选区”。
        /// </summary>
        private void DataGrid_ContextMenuOpening(object sender, ContextMenuEventArgs e)
        {
            var grid = sender as FastGridControl;
            var menu = grid == null ? null : grid.ContextMenu;
            if (menu == null)
                return;

            var vm = GetViewModel();
            var svn = vm != null && vm.IsSvnMergeMode;
            var direction = GetMenuDirection(grid);

            var plan = BuildCurrentMergeBlockPlan(direction);
            var block = plan == null ? null : GetCurrentMergeBlock(plan, grid);

            // 右键只用于选块，不改变左键选区；SVN 模式仍清空左键选择，避免与块外框混淆。
            if (block != null && svn)
            {
                SrcDataGrid.ClearSelection();
                DstDataGrid.ClearSelection();
            }

            UpdateBlockHighlight(plan, block);

            var canApply = vm == null ||
                (direction == ExcelDiffDirection.SrcToDst ? vm.CanMergeToDst : vm.CanMergeToSrc);
            var hasSelection = SrcDataGrid.SelectedCells.Any() || DstDataGrid.SelectedCells.Any();

            foreach (var entry in menu.Items)
            {
                var separator = entry as Separator;
                if (separator != null)
                {
                    separator.Visibility = svn ? Visibility.Collapsed : Visibility.Visible;
                    continue;
                }

                var item = entry as MenuItem;
                if (item == null)
                    continue;

                var tag = item.Tag as string;
                var isMergeItem = tag == "MergeBlock" || tag == "MergeWholeFile" || tag == "MergeSelection";
                if (!isMergeItem)
                {
                    item.Visibility = svn ? Visibility.Collapsed : Visibility.Visible;
                    continue;
                }

                // 普通对比是双向的：两侧都显示“Use this…”。
                // SVN 分块固定左→右，右表只能用对侧，才显示“Use other…”。
                item.Header = GetMergeMenuHeader(tag, ReferenceEquals(grid, DstDataGrid), svn);
                item.Visibility = tag == "MergeSelection" && svn ? Visibility.Collapsed : Visibility.Visible;
                item.IsEnabled = canApply && (tag != "MergeSelection" || hasSelection);
            }
        }

        /// <summary>右键选中的块用 2px 实线框标出；行块画满整行、列块画满整列，整表画全表。</summary>
        private void UpdateBlockHighlight(MergeBlockPlan plan, MergeBlock block)
        {
            ClearBlockHighlight();
            if (plan == null || block == null || currentSheetDiff == null || currentSheetDiff.Rows.Count == 0)
                return;

            var srcModel = SrcDataGrid.Model as DiffGridModel;
            int visibleStart, visibleEnd;
            if (srcModel == null || !srcModel.TryGetVisibleDiffRowRange(out visibleStart, out visibleEnd))
                return;

            int diffRowStart, diffRowEnd, diffColStart, diffColEnd;
            switch (plan.Mode)
            {
                case MergeBlockMode.Row:
                    diffRowStart = Math.Max(block.Start, visibleStart);
                    diffRowEnd = Math.Min(block.End, visibleEnd);
                    diffColStart = 0;
                    diffColEnd = int.MaxValue; // 由各表格自己的列数决定
                    break;

                case MergeBlockMode.Column:
                    diffRowStart = visibleStart;
                    diffRowEnd = visibleEnd;
                    diffColStart = block.Start;
                    diffColEnd = block.End;
                    break;

                default:
                    diffRowStart = visibleStart;
                    diffRowEnd = visibleEnd;
                    diffColStart = 0;
                    diffColEnd = int.MaxValue;
                    break;
            }

            if (diffRowEnd < diffRowStart)
                return;

            HighlightBlock(SrcDataGrid, diffRowStart, diffRowEnd, diffColStart, diffColEnd);
            HighlightBlock(DstDataGrid, diffRowStart, diffRowEnd, diffColStart, diffColEnd);
        }

        private static void HighlightBlock(
            FastGridControl grid, int modelRowStart, int modelRowEnd, int modelColStart, int modelColEnd)
        {
            var model = grid == null ? null : grid.Model as DiffGridModel;
            if (model == null || model.ColumnCount <= 0)
                return;

            var columnEnd = modelColEnd == int.MaxValue ? model.ColumnCount - 1 : modelColEnd;
            if (modelColStart < 0 || columnEnd < modelColStart)
                return;

            grid.SetBlockHighlight(
                new FastGridCellAddress(modelRowStart, modelColStart),
                new FastGridCellAddress(modelRowEnd, columnEnd));
        }

        private void ClearBlockHighlight()
        {
            if (SrcDataGrid != null)
                SrcDataGrid.ClearBlockHighlight();
            if (DstDataGrid != null)
                DstDataGrid.ClearBlockHighlight();
        }

        /// <summary>选择器：当前网格选中的 diff 单元格。只选格，不生成 patch。</summary>
        private IEnumerable<ExcelCellDiff> SelectCellsFromSelection(ExcelDiffDirection direction)
        {
            var sourceGrid = GetActiveSelectionGrid(direction);
            var model = sourceGrid.Model as DiffGridModel;
            if (model == null)
                yield break;

            foreach (var address in sourceGrid.SelectedCells)
            {
                var cell = model.GetCellDiffForVisualAddress(address);
                if (cell != null)
                    yield return cell;
            }
        }

        private IEnumerable<ExcelCellDiff> SelectCellsForRows(HashSet<int> diffRowIndexes)
        {
            if (currentSheetDiff == null)
                yield break;

            foreach (var idx in diffRowIndexes)
            {
                ExcelRowDiff row;
                if (!currentSheetDiff.Rows.TryGetValue(idx, out row))
                    continue;

                foreach (var cell in currentSheetDiff.EnumerateCellDiffs(row))
                    yield return cell;
            }
        }

        private IEnumerable<ExcelCellDiff> SelectCellsForColumns(HashSet<int> columns)
        {
            if (currentSheetDiff == null)
                yield break;

            foreach (var row in currentSheetDiff.Rows.Values)
            {
                foreach (var cell in currentSheetDiff.EnumerateCellDiffs(row))
                {
                    if (columns.Contains(cell.ColumnIndex))
                        yield return cell;
                }
            }
        }

        private IEnumerable<ExcelCellDiff> SelectAllCells()
        {
            if (currentSheetDiff == null)
                yield break;

            foreach (var row in currentSheetDiff.Rows.Values)
            {
                foreach (var cell in currentSheetDiff.EnumerateCellDiffs(row))
                    yield return cell;
            }
        }

        /// <summary>选中的列是否只包含可安全用值 patch 表达的内容。</summary>
        private bool ColumnsAreValueOnly(HashSet<int> columns)
        {
            if (currentSheetDiff == null || currentSheetDiff.ColumnStatusMap == null)
                return false;

            foreach (var col in columns)
            {
                ExcelColumnStatus status;
                if (!currentSheetDiff.ColumnStatusMap.TryGetValue(col, out status) ||
                    status != ExcelColumnStatus.None)
                    return false;
            }

            foreach (var row in currentSheetDiff.Rows.Values)
            {
                if (row.IsAdded() || row.IsRemoved())
                    return false;

                foreach (var col in columns)
                {
                    ExcelCellDiff cell;
                    if (row.Cells.TryGetValue(col, out cell) &&
                        (cell.Status == ExcelCellStatus.Added || cell.Status == ExcelCellStatus.Removed))
                        return false;
                }
            }

            return true;
        }

        private bool HasStructuralChanges(HashSet<int> diffRowIndexes)
        {
            if (currentSheetDiff == null)
                return true;

            // 列结构无法用值 patch 表达，仍按结构处理。
            if (currentSheetDiff.ColumnStatusMap != null)
            {
                foreach (var status in currentSheetDiff.ColumnStatusMap.Values)
                {
                    if (status != ExcelColumnStatus.None)
                        return true;
                }
            }

            // 只有“行新增/删除”才是结构；单元格级 Added/Removed（一端有值一端空）
            // 可由值 patch 表达（写值/清格），不再当作结构，避免退回 NPOI 全量。
            foreach (var idx in diffRowIndexes)
            {
                ExcelRowDiff row;
                if (!currentSheetDiff.Rows.TryGetValue(idx, out row))
                    continue;

                if (row.IsAdded() || row.IsRemoved())
                    return true;
            }

            return false;
        }

        private bool HasAnyStructuralDiff()
        {
            if (currentSheetDiff == null)
                return true;

            if (currentSheetDiff.ColumnStatusMap != null)
            {
                foreach (var status in currentSheetDiff.ColumnStatusMap.Values)
                {
                    if (status != ExcelColumnStatus.None)
                        return true;
                }
            }

            foreach (var row in currentSheetDiff.Rows.Values)
            {
                if (row.IsAdded() || row.IsRemoved())
                    return true;
            }

            return false;
        }

        private static DateTime? TryGetWriteTimeUtc(string path)
        {
            try
            {
                return File.Exists(path) ? File.GetLastWriteTimeUtc(path) : (DateTime?)null;
            }
            catch
            {
                return null;
            }
        }

        private bool ApplyPatches(List<CellPatch> patches, string description)
        {
            if (mergeSession == null || patches == null || patches.Count == 0)
            {
                MessageBox.Show(Properties.Resources.Msg_NoMergeableDiff, Properties.Resources.Title_StageMerge, MessageBoxButton.OK, MessageBoxImage.Information);
                return false;
            }

            // 合并确认弹窗暂时关闭，便于连续合并；排查问题时取消下面注释即可恢复。
            // var targetPath = patches[0].Key.TargetFile;
            // var confirm = MessageBox.Show(
            //     string.Format("将 {0} 个差异格暂存到内存（{1}）。\n目标文件: {2}\n\n点击“保存”后才会写入文件；可用“撤销”移除。",
            //         patches.Count, description, targetPath),
            //     "暂存合并", MessageBoxButton.YesNo, MessageBoxImage.Question);
            //
            // if (confirm != MessageBoxResult.Yes)
            //     return false;

            var action = mergeSession.Apply(patches, description);
            UpdateMergeStats(action.Command, 1);
            InvalidateMergeCommand(action.Command);
            RefreshMiniMaps();
            RefreshMergeUi();
            return true;
        }

        /// <summary>
        /// 结构级同步只登记为一个待保存操作（不拆成逐格 patch），
        /// 保存时才调用 ExcelDiffApplier 真正写盘；撤销会把它从会话中移除。
        /// </summary>
        private bool QueuePendingApply(PendingApply apply)
        {
            if (mergeSession == null || apply == null)
                return false;

            // 允许多次暂存同一目标/方向/范围的结构同步；保存时合并成一次 applier 调用。
            foreach (var existing in mergeSession.PendingApplies)
            {
                var sameTarget =
                    string.Equals(existing.TargetFile, apply.TargetFile, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(existing.TargetSheet, apply.TargetSheet, StringComparison.OrdinalIgnoreCase);
                var sameIntent = existing.Direction == apply.Direction && existing.Scope == apply.Scope;

                if (!sameTarget || !sameIntent || apply.Scope == MergeApplyScope.Full)
                {
                    MessageBox.Show(
                        Properties.Resources.Msg_PendingApplyConstraint,
                        Properties.Resources.Title_StageStructuralSync, MessageBoxButton.OK, MessageBoxImage.Warning);
                    return false;
                }
            }

            apply = FilterNewPreviewPatches(apply);

            // 结构合并确认弹窗暂时关闭；排查问题时取消下面注释即可恢复。
            // var confirm = MessageBox.Show(
            //     "该同步包含新增/删除行列，将先暂存为待保存操作。\n" + apply.Description +
            //     "\n目标文件: " + apply.TargetFile +
            //     "\n\n值差异会立即预览；行列增删保存后才生效；可用“撤销”移除。",
            //     "暂存结构同步", MessageBoxButton.YesNo, MessageBoxImage.Question);
            //
            // if (confirm != MessageBoxResult.Yes)
            //     return false;

            mergeSession.QueueApply(apply);

            var previewCommand = CreatePreviewCommand(apply);
            UpdateMergeStats(previewCommand, 1);
            InvalidateMergeCommand(previewCommand);
            RefreshMiniMaps();
            RefreshMergeUi();
            return true;
        }

        private static MergeCommand CreatePreviewCommand(PendingApply apply)
        {
            var command = new MergeCommand(apply.Description);
            foreach (var patch in apply.PreviewPatches)
                command.Edits.Add(new CellEdit(patch.Key, null, patch));

            return command;
        }

        /// <summary>多次结构同步时，已被前一次预览覆盖的格子不再重复计数。</summary>
        private PendingApply FilterNewPreviewPatches(PendingApply apply)
        {
            if (apply.PreviewPatches.Count == 0)
                return apply;

            var filtered = new List<CellPatch>();
            foreach (var patch in apply.PreviewPatches)
            {
                CellPatch existing;
                if (!mergeSession.TryGetPatch(patch.Key, out existing))
                    filtered.Add(patch);
            }

            if (filtered.Count == apply.PreviewPatches.Count)
                return apply;

            return new PendingApply(
                apply.Scope,
                apply.Direction,
                apply.Indices,
                apply.TargetFile,
                apply.TargetSheet,
                apply.Description,
                apply.Diff,
                filtered);
        }

        /// <summary>把当前会话写盘；值 patch 与结构待保存操作二选一（同时存在会被入口阻止）。</summary>
        private bool SavePendingChanges(bool refreshAfterSave, bool confirm = true)
        {
            if (mergeSession == null || !mergeSession.HasChanges)
            {
                // 没有需要写入的改动，但文件本身可能已经被 WPS/Excel 重写过：
                // 内容与 SVN 基线一致、只是字节不同，SVN 会一直显示“已修改”。
                // 用户主动点保存时，把这类文件对齐回基线字节，做到“无差异 == SVN 无修改”。
                if (confirm && mergeSession != null)
                    AlignOpenFilesWithoutChanges();

                return true;
            }

            // 保存确认弹窗暂时关闭；排查问题时取消下面注释即可恢复。
            // if (confirm && !ConfirmSave())
            //     return false;

            if (!ConfirmAllTargetsUnchanged())
                return false;

            var applies = mergeSession.PendingApplies.ToList();
            var allPatches = mergeSession.Patches.ToList();

            // 列同步会把缺失行一并插入；与该目标上的单格 patch 合并到同一次 applier 调用，
            // 否则列同步会按旧 diff 再插一行，导致单格行重复/移位。
            var columnApplyDirections = new HashSet<ExcelDiffDirection>();
            var fullApplyDirections = new HashSet<ExcelDiffDirection>();
            var rowApplyIndices = new Dictionary<ExcelDiffDirection, HashSet<int>>();

            foreach (var apply in applies)
            {
                switch (apply.Scope)
                {
                    case MergeApplyScope.Columns:
                        columnApplyDirections.Add(apply.Direction);
                        break;
                    case MergeApplyScope.Full:
                        fullApplyDirections.Add(apply.Direction);
                        break;
                    case MergeApplyScope.Rows:
                        HashSet<int> rowSet;
                        if (!rowApplyIndices.TryGetValue(apply.Direction, out rowSet))
                        {
                            rowSet = new HashSet<int>();
                            rowApplyIndices[apply.Direction] = rowSet;
                        }

                        foreach (var index in apply.Indices)
                            rowSet.Add(index);
                        break;
                }
            }

            var standalonePatches = allPatches
                .Where(p =>
                {
                    if (columnApplyDirections.Contains(p.Direction) ||
                        fullApplyDirections.Contains(p.Direction))
                        return false;

                    HashSet<int> rowSet;
                    if (rowApplyIndices.TryGetValue(p.Direction, out rowSet) &&
                        rowSet.Contains(p.DiffRowIndex))
                        return false;

                    return true;
                })
                .ToList();

            // 单格行插入也是结构变化，必须重读；纯值 patch 可以留在内存里当新基线。
            var hasStructuralPatches = allPatches.Any(p => p.InsertRowIfMissing);
            var hasStructureSave = applies.Count > 0 || hasStructuralPatches;

            // 写入涉及打开/序列化完整目标工作簿，放到后台并把进度窗口显示出来，
            // 避免保存时 UI 线程无响应。
            // 多目标保存：先备份所有将被写入的文件；任一目标失败时回滚已写入的文件，
            // 避免“一个成功一个失败”留下半套结果。
            var targetFiles = standalonePatches
                .Select(p => p.Key.TargetFile)
                .Concat(applies.Select(a => a.TargetFile))
                .Where(file => !string.IsNullOrEmpty(file))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            // 记录每个目标文件写到了哪些 Sheet，供写盘后做“内容是否真的变了”的核对。
            var writtenSheets = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (var patch in standalonePatches)
                AddWrittenSheet(writtenSheets, patch.Key.TargetFile, patch.Key.SheetName);
            foreach (var apply in applies)
                AddWrittenSheet(writtenSheets, apply.TargetFile, apply.TargetSheet);

            // 兜底：任何写回目标都必须是可写的工作副本，不能是临时副本。
            var vm = GetViewModel();
            if (vm != null)
            {
                var invalidTarget = targetFiles.FirstOrDefault(file => !vm.CanWriteTo(file));
                if (invalidTarget != null)
                {
                    MessageBox.Show(
                        string.Format(Properties.Resources.Msg_TargetIsTemporaryCantWrite, invalidTarget),
                        Properties.Resources.Title_CannotSave, MessageBoxButton.OK, MessageBoxImage.Warning);
                    return false;
                }
            }

            // 写后“内容与对侧一致则用对侧字节覆盖”的比较要读取两侧整本工作簿（所有 sheet + diff），
            // 挪到后台进度里做，避免在 UI 线程读全部 sheet 导致界面几秒未响应。
            var mirrorPairs = new List<Tuple<string, string>>();
            foreach (var target in writtenSheets.Keys)
            {
                var peer = GetPeerPath(target);
                if (!string.IsNullOrEmpty(target) && !string.IsNullOrEmpty(peer) &&
                    !string.Equals(peer, target, StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(target) && File.Exists(peer))
                {
                    mirrorPairs.Add(Tuple.Create(target, peer));
                }
            }

            var restoreWarnings = new List<string>();

            var backups = new SaveBackupSet();

            string applyError = null;
            var skippedFormulaCells = 0;
            try
            {
                ProgressWindow.DoWorkWithModal(progress =>
                {
                    progress.Report(Properties.Resources.Msg_Writing);

                    string backupError;
                    if (!backups.Create(targetFiles, out backupError))
                    {
                        applyError = backupError;
                        return;
                    }

                    if (standalonePatches.Count > 0)
                    {
                        int skipped;
                        if (!ApplyPatchesToDisk(standalonePatches, out applyError, out skipped))
                            return;

                        skippedFormulaCells += skipped;
                    }

                    if (applies.Count > 0)
                    {
                        int skipped;
                        ApplyPendingAppliesToDisk(out applyError, out skipped);
                        skippedFormulaCells += skipped;
                    }

                    // 内容一致性校验（可能读整本）放到这里的后台线程；失败仅告警不阻断。
                    if (mirrorPairs.Count > 0 && string.IsNullOrEmpty(applyError))
                    {
                        progress.Report(Properties.Resources.Msg_Writing);
                        foreach (var pair in mirrorPairs)
                        {
                            HashSet<string> written;
                            writtenSheets.TryGetValue(pair.Item1, out written);

                            string error;
                            if (!WorkbookFileMirror.TryMirrorIfEquivalent(pair.Item1, pair.Item2, written, out error) &&
                                !string.IsNullOrEmpty(error))
                            {
                                restoreWarnings.Add(pair.Item1 + "\n" + error);
                            }
                        }
                    }
                });
            }
            catch (Exception ex)
            {
                applyError = ex.Message;
            }

            if (!string.IsNullOrEmpty(applyError))
            {
                var rollbackErrors = backups.Restore();
                backups.Delete();
                InvalidateSheetCache();

                var message = applyError;
                if (rollbackErrors.Count > 0)
                {
                    message += string.Format(Properties.Resources.Msg_RollbackFailed, string.Join("\n", rollbackErrors));
                }
                else if (backups.Count > 0)
                {
                    message += Properties.Resources.Msg_RolledBack;
                }

                MessageBox.Show(message, Properties.Resources.Title_SaveFailed, MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }

            backups.Delete();

            // 磁盘内容已变化：Sheet 缓存不能再用。
            InvalidateSheetCache();

            if (skippedFormulaCells > 0)
            {
                MessageBox.Show(
                    string.Format(Properties.Resources.Msg_FormulasKept, skippedFormulaCells),
                    Properties.Resources.Title_FormulaCellsSkipped, MessageBoxButton.OK, MessageBoxImage.Information);
            }

            if (restoreWarnings.Count > 0)
            {
                MessageBox.Show(
                    string.Format(Properties.Resources.Msg_RestoreBytesFailed, string.Join("\n\n", restoreWarnings)),
                    Properties.Resources.Title_RestoreBytesFailed, MessageBoxButton.OK, MessageBoxImage.Warning);
            }

            if (hasStructureSave)
            {
                mergeSession.Clear();
                RefreshMergeUi();

                if (refreshAfterSave)
                    ExecuteDiff();
            }
            else
            {
                // 值级保存：不重读文件，把 patch 固化为显示基线。
                mergeSession.MarkSaved();

                // 只更新实际写入目标的基线，避免把未写入侧的外部修改也放过。
                foreach (var target in standalonePatches
                    .Select(p => p.Key.TargetFile)
                    .Distinct(StringComparer.OrdinalIgnoreCase))
                {
                    if (string.Equals(target, SrcPathTextBox.Text, StringComparison.OrdinalIgnoreCase))
                        srcBaselineWriteTime = TryGetWriteTimeUtc(target);
                    else if (string.Equals(target, DstPathTextBox.Text, StringComparison.OrdinalIgnoreCase))
                        dstBaselineWriteTime = TryGetWriteTimeUtc(target);
                }

                RefreshMiniMaps();
                RefreshMergeUi();
            }

            return true;
        }

        private static void AddWrittenSheet(
            IDictionary<string, HashSet<string>> writtenSheets, string file, string sheetName)
        {
            if (string.IsNullOrEmpty(file) || string.IsNullOrEmpty(sheetName))
                return;

            HashSet<string> sheets;
            if (!writtenSheets.TryGetValue(file, out sheets))
            {
                sheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                writtenSheets[file] = sheets;
            }

            sheets.Add(sheetName);
        }

        /// <summary>
        /// 没有待保存改动时调用：左右内容一致时，直接把目标字节覆盖成对侧字节。
        /// 不依赖 SVN；内容不同的文件不会被碰。
        /// </summary>
        private void AlignOpenFilesWithoutChanges()
        {
            var targets = new[] { SrcPathTextBox.Text, DstPathTextBox.Text }
                .Where(file => !string.IsNullOrEmpty(file))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (targets.Count == 0)
                return;

            var vm = GetViewModel();
            var restored = new List<string>();
            var warnings = new List<string>();

            foreach (var target in targets)
            {
                if (!File.Exists(target))
                    continue;

                // 只处理可写的工作副本；SVN 历史版本等临时副本本来就只读。
                if (vm != null && !vm.CanWriteTo(target))
                    continue;

                var peer = GetPeerPath(target);
                if (string.IsNullOrEmpty(peer) || !File.Exists(peer) ||
                    string.Equals(peer, target, StringComparison.OrdinalIgnoreCase))
                    continue;

                string error;
                if (WorkbookFileMirror.TryMirrorIfEquivalent(target, peer, null, out error))
                    restored.Add(target);
                else if (!string.IsNullOrEmpty(error))
                    warnings.Add(target + "\n" + error);
            }

            if (restored.Count == 0 && warnings.Count == 0)
                return;

            // 恢复是默认静默规则，不弹成功提示；只有恢复失败时才提示。
            if (restored.Count > 0)
                InvalidateSheetCache();

            if (warnings.Count == 0)
                return;

            MessageBox.Show(
                string.Format(Properties.Resources.Msg_RestoreBytesFailed, string.Join("\n\n", warnings)),
                Properties.Resources.Title_RestoreBytesFailed, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        /// <summary>
        /// 写盘后核对内容：目标与另一侧内容一致时，直接用对侧原始字节覆盖目标。
        /// 不依赖 SVN；内容不同的文件保留写入结果。
        /// </summary>
        /// <summary>返回与 target 对应的另一个打开文件；target 不是当前两侧之一时返回 null。</summary>
        private string GetPeerPath(string target)
        {
            if (string.IsNullOrEmpty(target))
                return null;

            if (string.Equals(target, SrcPathTextBox.Text, StringComparison.OrdinalIgnoreCase))
                return DstPathTextBox.Text;

            if (string.Equals(target, DstPathTextBox.Text, StringComparison.OrdinalIgnoreCase))
                return SrcPathTextBox.Text;

            return null;
        }
        private bool ConfirmSave()
        {
            var lines = new List<string>();
            if (mergeSession.HasPatchChanges)
            {
                lines.AddRange(mergeSession.Patches
                    .GroupBy(p => new { p.Key.TargetFile, p.Key.SheetName })
                    .Select(g => string.Format(
                        Properties.Resources.Msg_ValueLine, g.Key.TargetFile, g.Key.SheetName, g.Count())));
            }

            if (mergeSession.HasPendingApply)
            {
                lines.AddRange(mergeSession.PendingApplies
                    .Select(a => string.Format(
                        Properties.Resources.Msg_StructureLine, a.Description, a.TargetFile)));
            }

            var hasStructure = mergeSession.HasPendingApply ||
                mergeSession.Patches.Any(p => p.InsertRowIfMissing);
            var suffix = hasStructure
                ? Properties.Resources.Msg_SuffixReloadAfterSave
                : Properties.Resources.Msg_SuffixMemoryAfterSave;

            var answer = MessageBox.Show(
                string.Format(Properties.Resources.Msg_ConfirmSave, string.Join("\n", lines), suffix),
                Properties.Resources.Title_SaveMerge, MessageBoxButton.YesNo, MessageBoxImage.Question);
            return answer == MessageBoxResult.Yes;
        }

        /// <summary>所有目标文件只在写盘前检查一次，避免前一次写入把自己的时间戳当成外部修改。</summary>
        private bool ConfirmAllTargetsUnchanged()
        {
            var targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (mergeSession.HasPatchChanges)
            {
                foreach (var patch in mergeSession.Patches)
                    targets.Add(patch.Key.TargetFile);
            }

            if (mergeSession.HasPendingApply)
            {
                foreach (var apply in mergeSession.PendingApplies)
                    targets.Add(apply.TargetFile);
            }

            foreach (var target in targets)
            {
                if (!ConfirmTargetUnchanged(target))
                    return false;
            }

            return true;
        }

        private bool ApplyPatchesToDisk(IList<CellPatch> patches, out string error, out int skippedFormulas)
        {
            error = null;
            skippedFormulas = 0;
            var groups = patches
                .GroupBy(p => new { p.Key.TargetFile, p.Key.SheetName })
                .ToList();

            var applier = new ExcelDiffApplier();
            foreach (var group in groups)
            {
                var normal = group.Where(p => !p.InsertRowIfMissing).ToList();
                if (normal.Count > 0)
                {
                    var changes = normal
                        .Select(p => new CellChange(p.TargetRow, p.TargetColumn, p.Value))
                        .ToList();

                    var result = applier.ApplyExplicit(group.Key.TargetFile, group.Key.SheetName, changes);
                    skippedFormulas += result.SkippedFormulaCellCount;
                    if (!result.IsSuccess)
                    {
                        error = result.Message;
                        return false;
                    }
                }

                var inserts = group.Where(p => p.InsertRowIfMissing).ToList();
                if (inserts.Count > 0)
                {
                    var direction = group.First().Direction;

                    var cellChanges = inserts
                        .Select(p => new CellOnlyChange(p.DiffRowIndex, p.DiffColumnIndex, p.Value))
                        .ToList();

                    var insertResult = applier.ApplyCellOnlyChanges(
                        currentSheetDiff, group.Key.TargetFile, group.Key.SheetName, direction, cellChanges);

                    skippedFormulas += insertResult.SkippedFormulaCellCount;
                    if (!insertResult.IsSuccess)
                    {
                        error = insertResult.Message;
                        return false;
                    }
                }
            }

            return true;
        }

        private bool ApplyPendingAppliesToDisk(out string error, out int skippedFormulas)
        {
            error = null;
            skippedFormulas = 0;
            var applies = mergeSession.PendingApplies.ToList();
            if (applies.Count == 0)
                return true;

            // 同一目标/方向/范围的多次暂存合并成一次 applier 调用。
            var first = applies[0];
            var indices = applies.SelectMany(a => a.Indices).Distinct().ToList();

            var cellChanges = mergeSession.Patches
                .Where(p => p.Direction == first.Direction)
                .Select(p => new CellOnlyChange(p.DiffRowIndex, p.DiffColumnIndex, p.Value))
                .ToList();

            var applier = new ExcelDiffApplier();
            ExcelApplyResult result;
            switch (first.Scope)
            {
                case MergeApplyScope.Rows:
                    result = applier.ApplyRows(
                        first.Diff, first.TargetFile, first.TargetSheet, first.Direction, indices);
                    break;
                case MergeApplyScope.Columns:
                    result = applier.ApplyColumns(
                        first.Diff, first.TargetFile, first.TargetSheet, first.Direction, indices, cellChanges);
                    break;
                default:
                    result = applier.Apply(
                        first.Diff, first.TargetFile, first.TargetSheet, first.Direction);
                    break;
            }

            if (!result.IsSuccess)
            {
                error = result.Message;
                return false;
            }

            skippedFormulas += result.SkippedFormulaCellCount;
            return true;
        }

        /// <summary>对比后被外部修改过，旧坐标可能已经错位；写入前明确提示。</summary>
        private bool ConfirmTargetUnchanged(string targetFile)
        {
            var baseline = string.Equals(targetFile, SrcPathTextBox.Text, StringComparison.OrdinalIgnoreCase)
                ? srcBaselineWriteTime
                : string.Equals(targetFile, DstPathTextBox.Text, StringComparison.OrdinalIgnoreCase)
                    ? dstBaselineWriteTime
                    : null;
            var current = TryGetWriteTimeUtc(targetFile);

            if (baseline.HasValue && current.HasValue && baseline.Value != current.Value)
            {
                var answer = MessageBox.Show(
                    string.Format(Properties.Resources.Msg_TargetModifiedExternally, targetFile),
                    Properties.Resources.Title_FileChanged, MessageBoxButton.YesNo, MessageBoxImage.Warning);
                return answer == MessageBoxResult.Yes;
            }

            return true;
        }

        /// <summary>窗口关闭时调用：不再弹保存确认（关闭流程已确认），保存失败则取消关闭。</summary>
        public bool SavePendingMergeChangesForClose()
        {
            return SavePendingChanges(false, false);
        }

        private void UndoMerge()
        {
            if (mergeSession == null)
                return;

            var action = mergeSession.Undo();
            if (action == null)
                return;

            if (action.Kind == MergeActionKind.Patches)
            {
                UpdateMergeStats(action.Command, -1);
                InvalidateMergeCommand(action.Command);
            }
            else
            {
                var previewCommand = CreatePreviewCommand(action.Apply);
                UpdateMergeStats(previewCommand, -1);
                InvalidateMergeCommand(previewCommand);
            }

            RefreshMiniMaps();
            RefreshMergeUi();
        }

        private void RedoMerge()
        {
            if (mergeSession == null)
                return;

            var action = mergeSession.Redo();
            if (action == null)
                return;

            if (action.Kind == MergeActionKind.Patches)
            {
                UpdateMergeStats(action.Command, 1);
                InvalidateMergeCommand(action.Command);
            }
            else
            {
                var previewCommand = CreatePreviewCommand(action.Apply);
                UpdateMergeStats(previewCommand, 1);
                InvalidateMergeCommand(previewCommand);
            }

            RefreshMiniMaps();
            RefreshMergeUi();
        }

        /// <summary>合并/撤销/保存后重绘小地图：它不跟随格子的局部失效，必须主动刷新。</summary>
        private void RefreshMiniMaps()
        {
            if (container == null)
                return;

            foreach (var grid in container.ResolveAll<FastGridControl>())
            {
                if (grid.Model == null)
                    continue;

                var args = new DiffViewEventArgs<FastGridControl>(grid, container);
                DataGridEventDispatcher.Instance.DispatchModelUpdateEvent(args);
            }
        }

        /// <summary>增量更新“修改格/修改行”计数；sign=+1 应用/重做，-1 撤销。</summary>
        private void UpdateMergeStats(MergeCommand command, int sign)
        {
            if (command == null)
                return;

            foreach (var edit in command.Edits)
            {
                // 同一格被重复 patch 时，只有第一次解决/最后一次恢复影响计数。
                if (edit.Before != null)
                    continue;

                if (edit.After.OriginalStatus == ExcelCellStatus.None ||
                    edit.After.Status != ExcelCellStatus.None)
                    continue;

                var row = edit.After.DiffRowIndex;
                int count;
                if (!rowModifiedCounts.TryGetValue(row, out count))
                    continue;

                if (sign > 0)
                {
                    if (count <= 0)
                        continue;

                    rowModifiedCounts[row] = count - 1;
                    if (mergeModifiedCellCount > 0)
                        mergeModifiedCellCount--;
                    if (count == 1 && mergeModifiedRowCount > 0)
                        mergeModifiedRowCount--;
                }
                else
                {
                    rowModifiedCounts[row] = count + 1;
                    mergeModifiedCellCount++;
                    if (count == 0)
                        mergeModifiedRowCount++;
                }
            }

            UpdateViewModelSummary();
        }

        private void RebuildMergeStats(ExcelSheetDiff diff, ExcelSheetDiffSummary summary)
        {
            rowModifiedCounts.Clear();
            mergeModifiedCellCount = summary.ModifiedCellCount;
            mergeModifiedRowCount = summary.ModifiedRowCount;
            mergeAddedRowCount = summary.AddedRowCount;
            mergeRemovedRowCount = summary.RemovedRowCount;

            foreach (var pair in diff.Rows)
            {
                // 新增/删除行不计入“修改行”，与 CreateSummary 的口径保持一致，
                // 否则合并这些行的格子会把修改行计数减到不属于它的数上。
                if (pair.Value.IsAdded() || pair.Value.IsRemoved())
                    continue;

                rowModifiedCounts[pair.Key] = pair.Value.ModifiedCellCount;
            }

            UpdateViewModelSummary();
        }

        private void UpdateViewModelSummary()
        {
            var vm = GetViewModel();
            if (vm == null)
                return;

            vm.UpdateDiffSummary(new ExcelSheetDiffSummary
            {
                ModifiedCellCount = mergeModifiedCellCount,
                ModifiedRowCount = mergeModifiedRowCount,
                AddedRowCount = mergeAddedRowCount,
                RemovedRowCount = mergeRemovedRowCount,
            });
        }

        private void InvalidateMergeCommand(MergeCommand command)
        {
            var srcModel = SrcDataGrid.Model as DiffGridModel;
            var dstModel = DstDataGrid.Model as DiffGridModel;

            foreach (var edit in command.Edits)
            {
                var row = edit.After.DiffRowIndex;
                var column = edit.After.DiffColumnIndex;

                if (srcModel != null)
                {
                    srcModel.InvalidateDiffCell(row, column);
                    srcModel.InvalidateDiffRow(row);
                }

                if (dstModel != null)
                {
                    dstModel.InvalidateDiffCell(row, column);
                    dstModel.InvalidateDiffRow(row);
                }
            }
        }

        private void RefreshMergeUi()
        {
            var vm = GetViewModel();
            if (vm == null)
                return;

            if (mergeSession == null)
            {
                vm.UpdateMergeState(false, false, false, 0, false, false);
                return;
            }

            vm.UpdateMergeState(
                mergeSession.CanUndo,
                mergeSession.CanRedo,
                mergeSession.HasChanges,
                mergeSession.Count,
                HasPendingChangesFor(SrcPathTextBox.Text),
                HasPendingChangesFor(DstPathTextBox.Text));
        }

        /// <summary>待保存改动的目标文件是否就是这一侧（用于路径框旁的“未保存 *”标记）。</summary>
        private bool HasPendingChangesFor(string path)
        {
            if (string.IsNullOrEmpty(path))
                return false;

            foreach (var target in mergeSession.GetPendingTargetFiles())
            {
                if (string.Equals(target, path, StringComparison.OrdinalIgnoreCase))
                    return true;

                try
                {
                    if (string.Equals(
                        Path.GetFullPath(target),
                        Path.GetFullPath(path),
                        StringComparison.OrdinalIgnoreCase))
                        return true;
                }
                catch
                {
                    // 非法路径：按字符串比较结果为准。
                }
            }

            return false;
        }

        /// <summary>重新对比前处理暂存改动：保存 / 丢弃 / 取消。</summary>
        private bool ConfirmContinueWithPendingChanges()
        {
            if (mergeSession == null || !mergeSession.HasChanges)
                return true;

            var result = MessageBox.Show(
                string.Format(Properties.Resources.Msg_PendingChangesOnRediff, mergeSession.Count),
                Properties.Resources.Title_UnsavedMerge, MessageBoxButton.YesNoCancel, MessageBoxImage.Warning);

            if (result == MessageBoxResult.Cancel)
                return false;

            if (result == MessageBoxResult.Yes)
                return SavePendingChanges(false, false);

            mergeSession.Clear();
            RefreshMergeUi();
            return true;
        }

        /// <summary>
        /// 收集选中范围所触达的 diff 行索引。第二项=true 表示应走"整行同步"：
        /// 只要有任何一行是整行选中 或 结构行(新增/删除行)，就按行级处理。
        /// 未选中任何行返回 null。
        /// </summary>
        private Tuple<HashSet<int>, bool> CollectSelectedRowsAndMode(ExcelDiffDirection direction)
        {
            var grid = GetActiveSelectionGrid(direction);
            var model = grid.Model as DiffGridModel;
            if (model == null)
                return null;

            var rowIndexes = new HashSet<int>();
            var rowLevel = false;

            foreach (var group in grid.SelectedCells.GroupBy(c => c.Row.Value))
            {
                var diffIndex = model.GetRowDiffIndexForVisualRow(group.Key);
                if (diffIndex < 0)
                    continue;

                rowIndexes.Add(diffIndex);

                // 只有“整行选中”才算行意图；结构行里的单格不再自动升级为整行。
                if (group.Count() >= model.ColumnCount)
                    rowLevel = true;
            }

            return rowIndexes.Count == 0 ? null : Tuple.Create(rowIndexes, rowLevel);
        }

        /// <summary>
        /// 点“空列”里的任意格 → 整列意图。空列包括：
        ///   - ColumnStatusMap 标记的结构列（Inserted/Deleted）；
        ///   - 一侧整列为空、另一侧有值的列。
        /// 只在“选中格全部落在同一个列”时生效。
        /// </summary>
        private int? GetStructuralColumnForSelection(ExcelDiffDirection direction)
        {
            if (currentSheetDiff == null)
                return null;

            var grid = GetActiveSelectionGrid(direction);
            var cells = grid.SelectedCells
                .Where(c => c.Column.HasValue)
                .ToList();

            if (cells.Count == 0)
                return null;

            var columns = cells.Select(c => c.Column.Value).Distinct().ToList();
            if (columns.Count != 1)
                return null;

            var column = columns[0];
            ExcelColumnStatus status;
            var structural = currentSheetDiff.ColumnStatusMap != null &&
                currentSheetDiff.ColumnStatusMap.TryGetValue(column, out status) &&
                status != ExcelColumnStatus.None;

            if (structural || IsEmptyColumnOnOneSide(column))
                return column;

            return null;
        }

        /// <summary>该列是否一侧全空、另一侧有值（用户所说的“空列”）。</summary>
        private bool IsEmptyColumnOnOneSide(int column)
        {
            if (currentSheetDiff == null)
                return false;

            var srcHasValue = false;
            var dstHasValue = false;

            foreach (var row in currentSheetDiff.Rows.Values)
            {
                var view = currentSheetDiff.GetCellView(row, column);
                if (!view.IsValid)
                    continue;

                if (HasCellValue(view.SrcText))
                    srcHasValue = true;
                if (HasCellValue(view.DstText))
                    dstHasValue = true;

                if (srcHasValue && dstHasValue)
                    return false;
            }

            return srcHasValue != dstHasValue;
        }

        private static bool HasCellValue(string value)
        {
            return !string.IsNullOrEmpty(value);
        }

        /// <summary>
        /// 整列选中检测：某列的选中格数 ≥ 网格可视行数（用户拖选整列时会覆盖所有可见行）。
        /// 未选中整列返回 null。
        /// </summary>
        private Tuple<HashSet<int>, bool> CollectSelectedColumns(ExcelDiffDirection direction)
        {
            var srcToDst = direction == ExcelDiffDirection.SrcToDst;
            var grid = GetActiveSelectionGrid(direction);
            var model = grid.Model as DiffGridModel;
            if (model == null)
                return null;

            var cells = grid.SelectedCells
                .Where(c => c.Row.HasValue && c.Column.HasValue)
                .ToList();

            if (cells.Count < 2)
                return null;

            var distinctColumns = cells.Select(c => c.Column.Value).Distinct().Count();
            var distinctRows = cells.Select(c => c.Row.Value).Distinct().Count();

            // 同一列、跨多行，且(该列为结构列 或 覆盖全部行) → 列意图
            if (distinctColumns == 1 && distinctRows >= 2)
            {
                var col = cells[0].Column.Value;
                var isStructural = currentSheetDiff != null && currentSheetDiff.ColumnStatusMap != null
                    && currentSheetDiff.ColumnStatusMap.ContainsKey(col)
                    && (currentSheetDiff.ColumnStatusMap[col] == ExcelColumnStatus.Inserted
                        || currentSheetDiff.ColumnStatusMap[col] == ExcelColumnStatus.Deleted);

                if (isStructural || distinctRows >= model.RowCount)
                    return Tuple.Create(new HashSet<int> { col }, true);
            }

            return null;
        }

        /// <summary>
        /// 选中的来源网格：优先用用户最后点选/选中的网格，方向不再决定"必须选在哪侧"。
        /// </summary>
        private FastGridControl GetActiveSelectionGrid(ExcelDiffDirection direction)
        {
            if (copyTargetGrid != null && copyTargetGrid.SelectedCells.Any())
                return copyTargetGrid;

            return direction == ExcelDiffDirection.SrcToDst ? SrcDataGrid : DstDataGrid;
        }

        /// <summary>列头点击：记录明确的列同步意图。</summary>
        private void SetPendingColumn(FastGridControl grid, int column)
        {
            pendingColumnGrid = grid;
            pendingColumnIndex = column;
        }

        /// <summary>列的同步摘要（"同步本列/整列"确认弹窗用，不展示数据明细）。</summary>
        private string DescribeColumnOps(HashSet<int> columns, ExcelDiffDirection direction)
        {
            var structural = columns.Any(c => currentSheetDiff.ColumnStatusMap != null
                && currentSheetDiff.ColumnStatusMap.ContainsKey(c)
                && (currentSheetDiff.ColumnStatusMap[c] == ExcelColumnStatus.Inserted
                    || currentSheetDiff.ColumnStatusMap[c] == ExcelColumnStatus.Deleted));

            if (structural)
                return Properties.Resources.Desc_StructuralColumns;

            var total = 0;
            foreach (var c in columns)
            {
                foreach (var row in currentSheetDiff.Rows.Values)
                {
                    ExcelCellDiff cell;
                    if (row.Cells.TryGetValue(c, out cell) && cell.Status == ExcelCellStatus.Modified)
                        total++;
                }
            }

            return string.Format(Properties.Resources.Desc_TotalValueCells, total);
        }

        /// <summary>行的同步摘要（"同步选中行"确认弹窗用，只统计操作类型，不展示数据）。</summary>
        private string DescribeRowOperations(HashSet<int> diffRowIndexes, ExcelDiffDirection direction)
        {
            var srcToDst = direction == ExcelDiffDirection.SrcToDst;
            var insert = 0;
            var del = 0;
            var modify = 0;

            foreach (var idx in diffRowIndexes)
            {
                ExcelRowDiff rowDiff;
                if (!currentSheetDiff.Rows.TryGetValue(idx, out rowDiff))
                    continue;

                // 阶段 C：结构行不建格，不能仅凭 Cells.Count 判空行。
                if (!rowDiff.IsAdded() && !rowDiff.IsRemoved() && rowDiff.Cells.Count == 0)
                    continue;

                if (rowDiff.IsAdded() || rowDiff.IsRemoved())
                {
                    if (srcToDst)
                    {
                        if (rowDiff.IsAdded()) del++;
                        else insert++;
                    }
                    else
                    {
                        if (rowDiff.IsAdded()) insert++;
                        else del++;
                    }
                }
                else
                {
                    modify++;
                }
            }

            var parts = new List<string>();
            if (insert > 0) parts.Add(string.Format(Properties.Resources.Desc_InsertRows, insert));
            if (del > 0) parts.Add(string.Format(Properties.Resources.Desc_DeleteRows, del));
            if (modify > 0) parts.Add(string.Format(Properties.Resources.Desc_ModifyRows, modify));

            return parts.Count == 0
                ? Properties.Resources.Desc_OnlyValueCells
                : "  " + string.Join(Properties.Resources.ListSeparator_Semicolon, parts);
        }

        private string DescribeFullDiff(ExcelDiffDirection direction)
        {
            var srcToDst = direction == ExcelDiffDirection.SrcToDst;
            var modCells = 0;
            var addRows = 0;
            var remRows = 0;
            var addCols = 0;
            var remCols = 0;

            foreach (var row in currentSheetDiff.Rows.Values)
            {
                if (row.IsAdded()) addRows++;
                else if (row.IsRemoved()) remRows++;

                foreach (var c in row.Cells.Values)
                    if (c.Status == ExcelCellStatus.Modified) modCells++;
            }

            if (currentSheetDiff.ColumnStatusMap != null)
            {
                foreach (var kv in currentSheetDiff.ColumnStatusMap)
                {
                    if (kv.Value == ExcelColumnStatus.Inserted) addCols++;
                    else if (kv.Value == ExcelColumnStatus.Deleted) remCols++;
                }
            }

            var parts = new List<string>();
            if (modCells > 0) parts.Add(string.Format(Properties.Resources.Desc_ValueDiffCells, modCells));
            if (addRows > 0) parts.Add(string.Format(
                srcToDst ? Properties.Resources.Desc_DeleteRightRows : Properties.Resources.Desc_InsertLeftRows, addRows));
            if (remRows > 0) parts.Add(string.Format(
                srcToDst ? Properties.Resources.Desc_InsertRightRows : Properties.Resources.Desc_DeleteLeftRows, remRows));
            if (addCols > 0) parts.Add(string.Format(
                srcToDst ? Properties.Resources.Desc_DeleteRightCols : Properties.Resources.Desc_InsertLeftCols, addCols));
            if (remCols > 0) parts.Add(string.Format(
                srcToDst ? Properties.Resources.Desc_InsertRightCols : Properties.Resources.Desc_DeleteLeftCols, remCols));

            return parts.Count == 0
                ? Properties.Resources.Desc_NoDiff
                : "\n  " + string.Join(Properties.Resources.ListSeparator_Semicolon, parts);
        }

        private ExcelSheetReadConfig CreateReadConfig()
        {
            var setting = ((App)Application.Current).Setting;

            return new ExcelSheetReadConfig()
            {
                TrimFirstBlankRows = setting.SkipFirstBlankRows,
                TrimFirstBlankColumns = setting.SkipFirstBlankColumns,
                TrimLastBlankRows = setting.TrimLastBlankRows,
                TrimLastBlankColumns = setting.TrimLastBlankColumns,
            };
        }

        private Tuple<ExcelWorkbook, ExcelWorkbook> ReadWorkbooks(string srcSheetName, string dstSheetName)
        {
            var srcPath = SrcPathTextBox.Text;
            var dstPath = DstPathTextBox.Text;
            var config = CreateReadConfig();
            var configKey = SheetCache.CreateConfigKey(config);

            var cachedSrc = TryGetCachedSheet(srcPath, srcSheetName, configKey);
            var cachedDst = TryGetCachedSheet(dstPath, dstSheetName, configKey);
            if (cachedSrc != null && cachedDst != null)
            {
                // 两侧都命中：不弹进度窗，直接复用已解析的 Sheet。
                return Tuple.Create(
                    CreateSingleSheetWorkbook(cachedSrc, srcSheetName),
                    CreateSingleSheetWorkbook(cachedDst, dstSheetName));
            }

            // 写入时间在读取前记录：若读取期间文件又被修改，下次命中会因时间不一致而失效。
            var srcWriteTime = TryGetWriteTimeUtc(srcPath);
            var dstWriteTime = TryGetWriteTimeUtc(dstPath);

            while (true)
            {
                try
                {
                    var srcSheet = cachedSrc;
                    var dstSheet = cachedDst;
                    ProgressWindow.DoWorkWithModal(progress =>
                    {
                        progress.Report(Properties.Resources.Msg_ReadingFiles);

                        if (srcSheet == null)
                            srcSheet = ExcelWorkbook.CreateSheetStreaming(srcPath, srcSheetName, config);
                        if (dstSheet == null)
                            dstSheet = ExcelWorkbook.CreateSheetStreaming(dstPath, dstSheetName, config);
                    });

                    if (srcSheet == null || dstSheet == null)
                        throw new System.IO.IOException(Properties.Resources.Msg_ReadFileFailed);

                    PutCachedSheet(srcPath, srcSheetName, configKey, srcWriteTime, srcSheet);
                    PutCachedSheet(dstPath, dstSheetName, configKey, dstWriteTime, dstSheet);

                    return Tuple.Create(
                        CreateSingleSheetWorkbook(srcSheet, srcSheetName),
                        CreateSingleSheetWorkbook(dstSheet, dstSheetName));
                }
                catch (Exception ex)
                {
                    var owner = Window.GetWindow(this);

                    // 文件被其他程序（WPS/Excel）占用：给出可重试的紧凑提示，而不是
                    // 让异常冒泡到全局处理器、把整段堆栈塞进会铺满全屏的 MessageBox。
                    var lockedPath = IsFileLocked(srcPath) ? srcPath
                        : (IsFileLocked(dstPath) ? dstPath : null);

                    if (lockedPath != null)
                    {
                        var retry = MessageDialog.ShowRetry(owner, Properties.Resources.Title_FileLocked,
                            string.Format(Properties.Resources.Msg_FileLockedRetry, lockedPath),
                            ex.Message);

                        if (retry)
                        {
                            // 重试时重新校验缓存与写入时间
                            cachedSrc = TryGetCachedSheet(srcPath, srcSheetName, configKey);
                            cachedDst = TryGetCachedSheet(dstPath, dstSheetName, configKey);
                            srcWriteTime = TryGetWriteTimeUtc(srcPath);
                            dstWriteTime = TryGetWriteTimeUtc(dstPath);
                            continue;
                        }

                        throw new OperationCanceledException();
                    }

                    MessageDialog.ShowInfo(owner, Properties.Resources.Title_ReadFileFailed,
                        string.Format(Properties.Resources.Msg_ReadFileFailedDetail, ex.Message),
                        ex.ToString());

                    throw new OperationCanceledException();
                }
            }
        }

        /// <summary>命中条件：路径、Sheet、读取配置、文件写入时间全部一致。</summary>
        private ExcelSheet TryGetCachedSheet(string path, string sheetName, string configKey)
        {
            var writeTime = TryGetWriteTimeUtc(path);
            if (!writeTime.HasValue)
                return null;

            ExcelSheet sheet;
            return sheetCache.TryGet(path, sheetName, configKey, writeTime.Value, out sheet) ? sheet : null;
        }

        private void PutCachedSheet(
            string path, string sheetName, string configKey, DateTime? writeTime, ExcelSheet sheet)
        {
            if (!writeTime.HasValue)
                return;

            sheetCache.Put(path, sheetName, configKey, writeTime.Value, sheet);
        }

        /// <summary>保存写盘后文件内容已变化，缓存必须整体失效。</summary>
        private void InvalidateSheetCache()
        {
            sheetCache.Clear();
            sheetDiffCache.Clear();
        }

        /// <summary>把已解析的单个 Sheet 包成只含该 Sheet 的工作簿。</summary>
        private static ExcelWorkbook CreateSingleSheetWorkbook(ExcelSheet sheet, string sheetName)
        {
            sheet.Name = sheetName;

            var wb = new ExcelWorkbook();
            wb.Sheets.Add(sheetName, sheet);

            return wb;
        }

        /// <summary>文件是否被其他程序独占（读取失败时用于区分“被占用”和“格式错误”）。</summary>
        private static bool IsFileLocked(string path)
        {
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
                return false;

            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    return false;
                }
            }
            catch (IOException)
            {
                return true;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
        }

        private Tuple<FileSetting, FileSetting> FindFileSettings(bool isStartup)
        {
            FileSetting srcSetting = null;
            FileSetting dstSetting = null;
            var srcPath = SrcPathTextBox.Text;
            var dstPath = DstPathTextBox.Text;
            if (!IgnoreFileSettingCheckbox.IsChecked.Value)
            {
                srcSetting =
                    FindFilseSetting(Path.GetFileName(srcPath), SrcSheetCombobox.SelectedIndex, SrcSheetCombobox.SelectedItem.ToString(), isStartup);

                dstSetting =
                    FindFilseSetting(Path.GetFileName(dstPath), DstSheetCombobox.SelectedIndex, DstSheetCombobox.SelectedItem.ToString(), isStartup);

                diffConfig = CreateDiffConfig(srcSetting, dstSetting, isStartup);
            }
            else
            {
                diffConfig = new ExcelSheetDiffConfig();

                diffConfig.IgnoreCase = App.Instance.Setting.CompareIgnoreCase;
                diffConfig.IgnoreWhitespace = App.Instance.Setting.CompareIgnoreWhitespace;

                diffConfig.SrcSheetIndex = Math.Max(SrcSheetCombobox.SelectedIndex, 0);
                diffConfig.DstSheetIndex = Math.Max(DstSheetCombobox.SelectedIndex, 0);
            }

            return Tuple.Create(srcSetting, dstSetting);
        }

        /// <summary>用 R1 轻量读取补齐 Sheet 名列表；失败时保留空列表由调用方提示。</summary>
        private void EnsureSheetNameLists()
        {
            var vm = GetViewModel();
            if (vm == null)
                return;

            if (vm.SrcSheetNames == null || vm.SrcSheetNames.Count == 0)
            {
                try
                {
                    vm.EnsureSheetNames(
                        ExcelWorkbook.GetSheetNames(SrcPathTextBox.Text).ToList(),
                        vm.DstSheetNames ?? new List<string>());
                }
                catch
                {
                    // 文件被占用/格式异常：保留空列表
                }
            }

            if (vm.DstSheetNames == null || vm.DstSheetNames.Count == 0)
            {
                try
                {
                    vm.EnsureSheetNames(
                        vm.SrcSheetNames ?? new List<string>(),
                        ExcelWorkbook.GetSheetNames(DstPathTextBox.Text).ToList());
                }
                catch
                {
                    // 文件被占用/格式异常：保留空列表
                }
            }
        }

        private static int ResolveSheetIndex(ComboBox combo, List<string> names, int configured)
        {
            if (names == null || names.Count == 0)
                return -1;

            if (configured >= 0 && configured < names.Count)
                return configured;

            if (combo != null && combo.SelectedIndex >= 0 && combo.SelectedIndex < names.Count)
                return combo.SelectedIndex;

            return 0;
        }

        private void ExecuteDiff(bool isStartup = false, ExcelSheetDiff specificSheetDiff = null)
        {
            if (!File.Exists(SrcPathTextBox.Text) || !File.Exists(DstPathTextBox.Text))
                return;

            // 重新对比/切换 Sheet 会替换当前 diff 与会话；有暂存 patch 时先确认。
            if (!ConfirmContinueWithPendingChanges())
                return;

            // 下拉框重复选中当前 diff 时不重建会话（否则已保存基线会丢失）。
            if (specificSheetDiff != null && ReferenceEquals(specificSheetDiff, currentSheetDiff))
                return;

            var args = new DiffViewEventArgs<FastGridControl>(null, container, TargetType.First);
            DataGridEventDispatcher.Instance.DispatchPreExecuteDiffEvent(args);

            ExcelSheetDiff diff = specificSheetDiff;

            FileSetting srcFileSetting = null;
            FileSetting dstFileSetting = null;

            if (diff == null)
            {
                // O1：只加载当前选中的 Sheet 对。Sheet 名先用 R1 轻量读取。
                EnsureSheetNameLists();

                var srcNames = GetViewModel().SrcSheetNames;
                var dstNames = GetViewModel().DstSheetNames;
                if (srcNames == null || srcNames.Count == 0 ||
                    dstNames == null || dstNames.Count == 0)
                {
                    MessageBox.Show(
                        Properties.Resources.Msg_ReadSheetNamesFailed,
                        Properties.Resources.Title_ReadFailed, MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // 不在 FindFileSettings 之前用旧 diffConfig 覆盖下拉框选择。
                if (SrcSheetCombobox.SelectedIndex < 0)
                    SrcSheetCombobox.SelectedIndex = 0;
                if (DstSheetCombobox.SelectedIndex < 0)
                    DstSheetCombobox.SelectedIndex = 0;

                // 文件设置可能指定启动 Sheet；先应用，再决定要加载哪一对。
                var fileSettings = FindFileSettings(isStartup);
                srcFileSetting = fileSettings.Item1;
                dstFileSetting = fileSettings.Item2;

                var srcIndex = ResolveSheetIndex(
                    SrcSheetCombobox, srcNames, diffConfig.SrcSheetIndex);
                var dstIndex = ResolveSheetIndex(
                    DstSheetCombobox, dstNames, diffConfig.DstSheetIndex);

                if (srcIndex < 0 || dstIndex < 0)
                    return;

                SrcSheetCombobox.SelectedIndex = srcIndex;
                DstSheetCombobox.SelectedIndex = dstIndex;

                var srcSheetName = srcNames[srcIndex];
                var dstSheetName = dstNames[dstIndex];

                var compareConfig = new ExcelSheetDiffConfig
                {
                    SrcHeaderIndex = diffConfig.SrcHeaderIndex,
                    DstHeaderIndex = diffConfig.DstHeaderIndex,
                    IgnoreCase = diffConfig.IgnoreCase,
                    IgnoreWhitespace = diffConfig.IgnoreWhitespace,
                };

                // 切回上一个 Sheet 时直接复用已算好的 diff：不读文件、不重新比较、不弹进度窗。
                var srcPath = SrcPathTextBox.Text;
                var dstPath = DstPathTextBox.Text;
                var srcWriteTime = TryGetWriteTimeUtc(srcPath);
                var dstWriteTime = TryGetWriteTimeUtc(dstPath);
                var diffConfigKey = SheetDiffCache.CreateConfigKey(CreateReadConfig(), compareConfig);

                ExcelSheetDiff cachedDiff;
                if (srcWriteTime.HasValue && dstWriteTime.HasValue &&
                    sheetDiffCache.TryGet(srcPath, srcSheetName, dstPath, dstSheetName,
                        diffConfigKey, srcWriteTime.Value, dstWriteTime.Value, out cachedDiff))
                {
                    diff = cachedDiff;
                }
                else
                {
                    Tuple<ExcelWorkbook, ExcelWorkbook> workbooks;
                    try
                    {
                        workbooks = ReadWorkbooks(srcSheetName, dstSheetName);
                    }
                    catch (OperationCanceledException)
                    {
                        // 用户选择取消（文件被占用/读取失败）：留在当前界面，等用户处理后再对比
                        return;
                    }

                    ExcelSheet srcSheet;
                    ExcelSheet dstSheet;
                    if (!workbooks.Item1.Sheets.TryGetValue(srcSheetName, out srcSheet) ||
                        !workbooks.Item2.Sheets.TryGetValue(dstSheetName, out dstSheet))
                        return;

                    if (srcSheet.Rows.Count > 10000 || dstSheet.Rows.Count > 10000)
                        MessageBox.Show(Properties.Resources.Msg_WarnSize);

                    // 大表 Diff 可能持续数秒；放到模态进度窗的后台线程执行，避免提示框关闭后
                    // UI 线程被同步对比卡住。小表保持原地执行，避免进度窗一闪而过。
                    if (srcSheet.Rows.Count > 10000 || dstSheet.Rows.Count > 10000)
                    {
                        ExcelSheetDiff computedDiff = null;
                        ProgressWindow.DoWorkWithModal(progress =>
                        {
                            progress.Report(Properties.Resources.Msg_ComparingFiles);
                            computedDiff = ExcelSheet.Diff(srcSheet, dstSheet, compareConfig);
                        });
                        diff = computedDiff;
                    }
                    else
                    {
                        diff = ExcelSheet.Diff(srcSheet, dstSheet, compareConfig);
                    }

                    if (diff != null && srcWriteTime.HasValue && dstWriteTime.HasValue)
                    {
                        sheetDiffCache.Put(srcPath, srcSheetName, dstPath, dstSheetName,
                            diffConfigKey, srcWriteTime.Value, dstWriteTime.Value, diff);
                    }
                }

                // O1：缓存列表里只保留当前 Sheet 对，避免切换下拉框时二次触发。
                isLock = true;
                try
                {
                    GetViewModel().SheetDiffInfoList.Clear();
                    GetViewModel().AddSheetDiff(diff);
                }
                finally
                {
                    isLock = false;
                }
            }
            else
            {
                var fileSettings = FindFileSettings(isStartup);
                srcFileSetting = fileSettings.Item1;
                dstFileSetting = fileSettings.Item2;

                SrcSheetCombobox.SelectedIndex = diffConfig.SrcSheetIndex;
                DstSheetCombobox.SelectedIndex = diffConfig.DstSheetIndex;
            }

            currentSheetDiff = diff;
            SrcSheetCombobox.SelectedIndex = GetViewModel().GetSrcSheetIndex(diff.SrcSheet.Name);
            DstSheetCombobox.SelectedIndex = GetViewModel().GetDstSheetIndex(diff.DstSheet.Name);
            diffConfig.SrcSheetIndex = SrcSheetCombobox.SelectedIndex;
            diffConfig.DstSheetIndex = DstSheetCombobox.SelectedIndex;

            // 每次新 diff 建立独立的内存合并会话；保存前不产生任何磁盘 I/O。
            mergeSession = new MergeSession();
            mergeOverlay = new MergeOverlay(
                mergeSession,
                SrcPathTextBox.Text,
                diff.SrcSheet.Name,
                DstPathTextBox.Text,
                diff.DstSheet.Name);

            SrcDataGrid.Model = new DiffGridModel(diff, DiffType.Source, mergeOverlay);
            DstDataGrid.Model = new DiffGridModel(diff, DiffType.Dest, mergeOverlay);

            // 记录对比时的文件时间，保存前检测外部修改。
            srcBaselineWriteTime = TryGetWriteTimeUtc(SrcPathTextBox.Text);
            dstBaselineWriteTime = TryGetWriteTimeUtc(DstPathTextBox.Text);

            args = new DiffViewEventArgs<FastGridControl>(SrcDataGrid, container);
            DataGridEventDispatcher.Instance.DispatchFileSettingUpdateEvent(args, srcFileSetting);

            args = new DiffViewEventArgs<FastGridControl>(DstDataGrid, container);
            DataGridEventDispatcher.Instance.DispatchFileSettingUpdateEvent(args, dstFileSetting);

            args = new DiffViewEventArgs<FastGridControl>(null, container, TargetType.First);
            DataGridEventDispatcher.Instance.DispatchDisplayFormatChangeEvent(args, ShowOnlyDiffRadioButton.IsChecked.Value);
            DataGridEventDispatcher.Instance.DispatchPostExecuteDiffEvent(args);

            var summary = diff.CreateSummary();
            RebuildMergeStats(diff, summary);
            RefreshMergeUi();

            if (!App.Instance.KeepFileHistory)
                App.Instance.UpdateRecentFiles(SrcPathTextBox.Text, DstPathTextBox.Text);

            if (App.Instance.Setting.NotifyEqual && !summary.HasDiff)
                MessageBox.Show(Properties.Resources.Message_NoDiff);

            if (App.Instance.Setting.FocusFirstDiff)
                MoveNextModifiedCell();
        }

        private FileSetting FindFilseSetting(string fileName, int sheetIndex, string sheetName, bool isStartup)
        {
            var results = new List<FileSetting>();
            foreach (var setting in App.Instance.Setting.FileSettings)
            {
                if (setting.UseRegex)
                {
                    var regex = new System.Text.RegularExpressions.Regex(setting.Name);

                    if (regex.IsMatch(fileName))
                        results.Add(setting);
                }
                else
                {
                    if (setting.ExactMatch)
                    {
                        if (setting.Name == fileName)
                            results.Add(setting);
                    }
                    else
                    {
                        if (fileName.Contains(setting.Name))
                            results.Add(setting);
                    }
                }
            }

            if (isStartup)
                return results.FirstOrDefault(r => r.IsStartupSheet) ?? results.FirstOrDefault() ?? null;

            return results.FirstOrDefault(r => r.SheetName == sheetName) ?? results.FirstOrDefault(r => r.SheetIndex == sheetIndex) ?? null;
        }

        private void SetRowHeader_Click(object sender, RoutedEventArgs e)
        {
            var menuItem = sender as MenuItem;
            if (menuItem != null)
            {
                var dataGrid = ((ContextMenu)menuItem.Parent).PlacementTarget as FastGridControl;
                if (dataGrid != null)
                {
                    var args = new DiffViewEventArgs<FastGridControl>(dataGrid, container, TargetType.First);
                    DataGridEventDispatcher.Instance.DispatchRowHeaderChagneEvent(args);
                }
            }
        }

        private void ResetRowHeader_Click(object sender, RoutedEventArgs e)
        {
            var menuItem = sender as MenuItem;
            if (menuItem != null)
            {
                var dataGrid = ((ContextMenu)menuItem.Parent).PlacementTarget as FastGridControl;
                if (dataGrid != null)
                {
                    var args = new DiffViewEventArgs<FastGridControl>(dataGrid, container, TargetType.First);
                    DataGridEventDispatcher.Instance.DispatchRowHeaderResetEvent(args);
                }
            }
        }

        private void SetColumnHeader_Click(object sender, RoutedEventArgs e)
        {
            var menuItem = sender as MenuItem;
            if (menuItem != null)
            {
                var dataGrid = ((ContextMenu)menuItem.Parent).PlacementTarget as FastGridControl;
                if (dataGrid != null)
                {
                    var args = new DiffViewEventArgs<FastGridControl>(dataGrid, container, TargetType.First);
                    DataGridEventDispatcher.Instance.DispatchColumnHeaderChangeEvent(args);
                }
            }
        }

        private void ResetColumnHeader_Click(object sender, RoutedEventArgs e)
        {
            var menuItem = sender as MenuItem;
            if (menuItem != null)
            {
                var dataGrid = ((ContextMenu)menuItem.Parent).PlacementTarget as FastGridControl;
                if (dataGrid != null)
                {
                    var args = new DiffViewEventArgs<FastGridControl>(dataGrid, container, TargetType.First);
                    DataGridEventDispatcher.Instance.DispatchColumnHeaderResetEvent(args);
                }
            }
        }

        private void SwapButton_Click(object sender, RoutedEventArgs e)
        {
            Swap();
        }

        private void Swap()
        {
            var srcTmp = SrcSheetCombobox.SelectedIndex;
            var dstTmp = DstSheetCombobox.SelectedIndex;

            var tmp = SrcPathTextBox.Text;
            SrcPathTextBox.Text = DstPathTextBox.Text;
            DstPathTextBox.Text = tmp;

            diffConfig.SrcSheetIndex = dstTmp;
            diffConfig.DstSheetIndex = srcTmp;

            ExecuteDiff();
        }

        private void PrevSheetButton_Click(object sender, RoutedEventArgs e)
        {
            ShowPrevSheetDiff();
        }

        private void NextSheetButton_Click(object sender, RoutedEventArgs e)
        {
            ShowNextSheetDiff();
        }

        private void SelectedSheetDiffCombobox_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (isLock)
                return;

            var diffInfo = (sender as ComboBox)?.SelectedItem as ExcelSheetDiffInfo;
            if (diffInfo == null)
                return;

            SrcSheetCombobox.SelectedItem = diffInfo.SheetDiff.SrcSheet.Name;
            DstSheetCombobox.SelectedItem = diffInfo.SheetDiff.DstSheet.Name;

            ExecuteDiff(specificSheetDiff: diffInfo.SheetDiff);
        }

        /// <summary>
        /// 手动从下拉框切换 Sheet：两侧按同一序号成对切换，然后重新读取并对比。
        /// 任一文件没有该序号的 Sheet 时不切换，保持两侧成对。
        /// 初始化绑定与 ExecuteDiff 回写 SelectedIndex 也会触发本事件，需过滤防重入。
        /// </summary>
        private void SheetCombobox_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (!IsLoaded || isLock || isSheetSwitchPending || currentSheetDiff == null)
                return;

            var combo = sender as ComboBox;
            var vm = GetViewModel();
            if (combo == null || vm == null || combo.SelectedIndex < 0)
                return;

            // ExecuteDiff 会把两侧 SelectedIndex 回写成当前 diff 的 Sheet；已是该状态时忽略。
            var currentSrcIndex = vm.GetSrcSheetIndex(currentSheetDiff.SrcSheet.Name);
            var currentDstIndex = vm.GetDstSheetIndex(currentSheetDiff.DstSheet.Name);
            if (SrcSheetCombobox.SelectedIndex == currentSrcIndex &&
                DstSheetCombobox.SelectedIndex == currentDstIndex)
                return;

            if (combo.IsDropDownOpen)
            {
                // 弹出列表尚未关闭：此时仍在 ComboBox 的嵌套消息循环里，弹出进度窗/提示框
                // 会因下拉框持有鼠标捕获而卡住 UI。只记录目标，等 DropDownClosed 回到
                // 主消息循环后，再走与“上一张/下一张”按钮完全相同的切换流程。
                isSheetSwitchPending = true;
                pendingSheetSwitchIndex = combo.SelectedIndex;
                return;
            }

            // 键盘在未展开列表上改选择：没有弹层捕获，直接按按钮同一路径执行。
            ApplySheetComboSwitch(combo.SelectedIndex, currentSrcIndex, currentDstIndex);
        }

        /// <summary>下拉列表关闭（切回主消息循环）后再执行挂起的 Sheet 切换。</summary>
        private void SheetCombobox_DropDownClosed(object sender, EventArgs e)
        {
            if (!isSheetSwitchPending)
                return;

            isSheetSwitchPending = false;
            var index = pendingSheetSwitchIndex;
            pendingSheetSwitchIndex = -1;

            var vm = GetViewModel();
            if (index < 0 || vm == null || currentSheetDiff == null)
                return;

            ApplySheetComboSwitch(
                index,
                vm.GetSrcSheetIndex(currentSheetDiff.SrcSheet.Name),
                vm.GetDstSheetIndex(currentSheetDiff.DstSheet.Name));
        }

        /// <summary>两侧成对切到指定序号并重新对比（下拉框与上一个/下一个按钮共用）。</summary>
        private void ApplySheetComboSwitch(int index, int currentSrcIndex, int currentDstIndex)
        {
            if (index >= SrcSheetCombobox.Items.Count || index >= DstSheetCombobox.Items.Count)
            {
                // 另一侧没有同序号 Sheet：回退，避免出现“单边切换”。
                RestoreSheetPairSelection(currentSrcIndex, currentDstIndex);
                return;
            }

            SwitchToSheetPair(index, index);

            // 用户取消（未完成修改确认）或读取失败时回退选择，避免下拉框与当前对比不一致。
            var vm = GetViewModel();
            if (vm == null || currentSheetDiff == null)
                return;

            var newSrcIndex = vm.GetSrcSheetIndex(currentSheetDiff.SrcSheet.Name);
            var newDstIndex = vm.GetDstSheetIndex(currentSheetDiff.DstSheet.Name);
            if (SrcSheetCombobox.SelectedIndex != newSrcIndex ||
                DstSheetCombobox.SelectedIndex != newDstIndex)
            {
                RestoreSheetPairSelection(newSrcIndex, newDstIndex);
            }
        }

        /// <summary>两侧成对切到指定序号并重新对比（下拉框与上一个/下一个按钮共用）。</summary>
        private void SwitchToSheetPair(int srcIndex, int dstIndex)
        {
            isLock = true;
            try
            {
                SrcSheetCombobox.SelectedIndex = srcIndex;
                diffConfig.SrcSheetIndex = SrcSheetCombobox.SelectedIndex;
                DstSheetCombobox.SelectedIndex = dstIndex;
                diffConfig.DstSheetIndex = DstSheetCombobox.SelectedIndex;

                ExecuteDiff();
            }
            finally
            {
                isLock = false;
            }
        }

        /// <summary>只同步两侧下拉框到当前 diff 的 Sheet，不重新对比。</summary>
        private void RestoreSheetPairSelection(int srcIndex, int dstIndex)
        {
            isLock = true;
            try
            {
                SrcSheetCombobox.SelectedIndex = srcIndex;
                DstSheetCombobox.SelectedIndex = dstIndex;
                diffConfig.SrcSheetIndex = srcIndex;
                diffConfig.DstSheetIndex = dstIndex;
            }
            finally
            {
                isLock = false;
            }
        }

        private void ShowNextSheetDiff()
        {
            if (isLock)
                return;

            var next = SrcSheetCombobox.SelectedIndex + 1;
            if (next >= SrcSheetCombobox.Items.Count ||
                next >= DstSheetCombobox.Items.Count)
                return;

            SwitchToSheetPair(next, next);
        }

        private void ShowPrevSheetDiff()
        {
            if (isLock)
                return;

            var prev = SrcSheetCombobox.SelectedIndex - 1;
            if (prev < 0 || prev >= DstSheetCombobox.Items.Count)
                return;

            SwitchToSheetPair(prev, prev);
        }

        private void DiffByHeaderSrc_Click(object sender, RoutedEventArgs e)
        {
            var headerIndex = SrcDataGrid.CurrentCell.Row.HasValue ? SrcDataGrid.CurrentCell.Row.Value : -1;

            diffConfig.SrcHeaderIndex= headerIndex;

            ExecuteDiff();
        }

        private void DiffByHeaderDst_Click(object sender, RoutedEventArgs e)
        {
            var headerIndex = DstDataGrid.CurrentCell.Row.HasValue ? DstDataGrid.CurrentCell.Row.Value : -1;

            diffConfig.DstHeaderIndex = headerIndex;

            ExecuteDiff();
        }

        private void ShowAllRadioButton_Checked(object sender, RoutedEventArgs e)
        {
            var args = new DiffViewEventArgs<FastGridControl>(null, container, TargetType.First);
            DataGridEventDispatcher.Instance.DispatchDisplayFormatChangeEvent(args, false);
        }

        private void ShowOnlyDiffRadioButton_Checked(object sender, RoutedEventArgs e)
        {
            var args = new DiffViewEventArgs<FastGridControl>(null, container, TargetType.First);
            DataGridEventDispatcher.Instance.DispatchDisplayFormatChangeEvent(args, true);
        }

        private bool ValidateDataGrids()
        {
            return SrcDataGrid.Model != null && DstDataGrid.Model != null;
        }

        private void ValuteTextBox_ScrollChanged(object sender, RoutedEventArgs e)
        {
            var args = new DiffViewEventArgs<RichTextBox>(sender as RichTextBox, container);
            ValueTextBoxEventDispatcher.Instance.DispatchScrolledEvent(args, (ScrollChangedEventArgs)e);
        }

        private void NextModifiedCellButton_Click(object sender, RoutedEventArgs e)
        {
            MoveNextModifiedCell();
        }

        private void MoveNextModifiedCell()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetNextModifiedCell(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void PrevModifiedCellButton_Click(object sender, RoutedEventArgs e)
        {
            MovePrevModifiedCell();
        }

        private void MovePrevModifiedCell()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetPreviousModifiedCell(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void NextModifiedRowButton_Click(object sender, RoutedEventArgs e)
        {
            MoveNextModifiedRow();
        }

        private void MoveNextModifiedRow()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetNextModifiedRow(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void PrevModifiedRowButton_Click(object sender, RoutedEventArgs e)
        {
            MovePrevModifiedRow();
        }

        private void MovePrevModifiedRow()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetPreviousModifiedRow(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void NextAddedRowButton_Click(object sender, RoutedEventArgs e)
        {
            MoveNextAddedRow();
        }

        private void MoveNextAddedRow()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetNextAddedRow(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void PrevAddedRowButton_Click(object sender, RoutedEventArgs e)
        {
            MovePrevAddedRow();
        }

        private void MovePrevAddedRow()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetPreviousAddedRow(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void NextRemovedRowButton_Click(object sender, RoutedEventArgs e)
        {
            MoveNextRemovedRow();
        }

        private void MoveNextRemovedRow()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetNextRemovedRow(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void PrevRemovedRowButton_Click(object sender, RoutedEventArgs e)
        {
            MovePrevRemovedRow();
        }

        private void MovePrevRemovedRow()
        {
            if (!ValidateDataGrids())
                return;

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetPreviousRemovedRow(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void PrevMatchCellButton_Click(object sender, RoutedEventArgs e)
        {
            MovePrevMatchCell();
        }

        private void MovePrevMatchCell()
        {
            if (!ValidateDataGrids())
                return;

            var text = SearchTextCombobox.Text;
            if (string.IsNullOrEmpty(text))
                return;

            var history = App.Instance.Setting.SearchHistory.ToList();
            if (history.Contains(text))
                history.Remove(text);

            history.Insert(0, text);
            history = history.Take(10).ToList();

            App.Instance.Setting.SearchHistory = new ObservableCollection<string>(history);
            App.Instance.Setting.Save();

            SearchTextCombobox.ItemsSource = App.Instance.Setting.SearchHistory.ToList();

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetPreviousMatchCell(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell, text,
                ExactMatchCheckBox.IsChecked.Value, CaseSensitiveCheckBox.IsChecked.Value, RegexCheckBox.IsChecked.Value, ShowOnlyDiffRadioButton.IsChecked.Value);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void NextMatchCellButton_Click(object sender, RoutedEventArgs e)
        {
            MoveNextMatchCell();
        }

        private void MoveNextMatchCell()
        {
            if (!ValidateDataGrids())
                return;

            var text = SearchTextCombobox.Text;
            if (string.IsNullOrEmpty(text))
                return;

            var history = App.Instance.Setting.SearchHistory.ToList();
            if (history.Contains(text))
                history.Remove(text);

            history.Insert(0, text);
            history = history.Take(10).ToList();

            App.Instance.Setting.SearchHistory = new ObservableCollection<string>(history);
            App.Instance.Setting.Save();

            SearchTextCombobox.ItemsSource = App.Instance.Setting.SearchHistory.ToList();

            var nextCell = (SrcDataGrid.Model as DiffGridModel).GetNextMatchCell(
                SrcDataGrid.CurrentCell.IsEmpty ? FastGridCellAddress.Zero : SrcDataGrid.CurrentCell, text,
                ExactMatchCheckBox.IsChecked.Value, CaseSensitiveCheckBox.IsChecked.Value, RegexCheckBox.IsChecked.Value, ShowOnlyDiffRadioButton.IsChecked.Value);
            if (nextCell.IsEmpty)
                return;

            SrcDataGrid.CurrentCell = nextCell;
        }

        private void CopyToClipboardSelectedCells(string separator)
        {
            if (copyTargetGrid == null)
                return;

            var model = copyTargetGrid.Model as DiffGridModel;
            if (model == null)
                return;

            var tsv = string.Join(Environment.NewLine,
               copyTargetGrid.SelectedCells
              .GroupBy(c => c.Row.Value)
              .OrderBy(g => g.Key)
              .Select(g => string.Join(separator, g.Select(c => model.GetCellText(c, true)))));

            Clipboard.SetDataObject(tsv);
        }

        private void UserControl_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            switch (e.Key)
            {
                case Key.Right:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MoveNextModifiedCell();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.Left:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MovePrevModifiedCell();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.Down:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MoveNextModifiedRow();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.Up:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MovePrevModifiedRow();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.L:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MoveNextRemovedRow();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.O:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MovePrevRemovedRow();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.K:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MoveNextAddedRow();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.I:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            MovePrevAddedRow();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.F8:
                    {
                        MovePrevMatchCell();
                        e.Handled = true;
                    }
                    break;
                case Key.F9:
                    {
                        MoveNextMatchCell();
                        e.Handled = true;
                    }
                    break;
                case Key.F:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            ToolExpander.IsExpanded = true;
                            SearchTextCombobox.Focus();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.C:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            CopyToClipboardSelectedCells(Keyboard.IsKeyDown(Key.RightShift) || Keyboard.IsKeyDown(Key.LeftShift) ? "," : "\t");
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.B:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            ShowLog();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.S:
                    {
                        if (IsCtrlDown() && mergeSession != null && mergeSession.HasChanges)
                        {
                            SavePendingChanges(true);
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.Z:
                    {
                        // 焦点在输入框时让位给文本框自身的撤销。
                        if (IsCtrlDown() && !IsTextInputFocused() &&
                            mergeSession != null && mergeSession.CanUndo)
                        {
                            UndoMerge();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.Y:
                    {
                        // 焦点在输入框时让位给文本框自身的重做。
                        if (IsCtrlDown() && !IsTextInputFocused() &&
                            mergeSession != null && mergeSession.CanRedo)
                        {
                            RedoMerge();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.PageDown:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            ShowNextSheetDiff();
                            e.Handled = true;
                        }
                    }
                    break;
                case Key.PageUp:
                    {
                        if (Keyboard.IsKeyDown(Key.LeftCtrl))
                        {
                            ShowPrevSheetDiff();
                            e.Handled = true;
                        }
                    }
                    break;
            }
        }

        private static bool IsCtrlDown()
        {
            return Keyboard.IsKeyDown(Key.LeftCtrl) || Keyboard.IsKeyDown(Key.RightCtrl);
        }

        /// <summary>焦点是否在可编辑文本框中（可编辑 ComboBox 的内部焦点也是 TextBox）。</summary>
        private static bool IsTextInputFocused()
        {
            return Keyboard.FocusedElement is TextBox;
        }

        private void ShowLog()
        {
            var log = BuildCellBaseLog();

            (App.Current.MainWindow as MainWindow).WriteToConsole(log);
        }

        private void BuildCellBaseLog_Click(object sender, RoutedEventArgs e)
        {
            ShowLog();
        }

        private string BuildCellBaseLog()
        {
            var srcModel = SrcDataGrid.Model as DiffGridModel;
            if (srcModel == null)
                return string.Empty;

            var dstModel = DstDataGrid.Model as DiffGridModel;
            if (dstModel == null)
                return string.Empty;

            var builder = new StringBuilder();

            var selectedCells = SrcDataGrid.SelectedCells;

            var modifiedLogFormat = App.Instance.Setting.LogFormat;
            var addedLogFormat = App.Instance.Setting.AddedRowLogFormat;
            var removedLogFormat = App.Instance.Setting.RemovedRowLogFormat;

            foreach (var row in SrcDataGrid.SelectedCells.GroupBy(c => c.Row))
            {
                var rowHeaderText = srcModel.GetRowHeaderText(row.Key.Value);
                if (string.IsNullOrEmpty(rowHeaderText))
                    rowHeaderText = dstModel.GetRowHeaderText(row.Key.Value);

                if (dstModel.IsAddedRow(row.Key.Value, true))
                {
                    var log = addedLogFormat
                        .Replace("${ROW}", RemoveMultiLine(rowHeaderText));

                    builder.AppendLine(log);

                    continue;
                }

                if (dstModel.IsRemovedRow(row.Key.Value, true))
                {
                    var log = removedLogFormat
                        .Replace("${ROW}", RemoveMultiLine(rowHeaderText));

                    builder.AppendLine(log);

                    continue;
                }

                foreach (var cell in row)
                {
                    if (cell.Row.Value == srcModel.ColumnHeaderIndex)
                        continue;

                    var srcText = srcModel.GetCellText(cell, true);
                    var dstText = dstModel.GetCellText(cell, true);
                    if (srcText == dstText)
                        continue;

                    var colHeaderText = srcModel.GetColumnHeaderText(cell.Column.Value);

                    if (string.IsNullOrEmpty(colHeaderText))
                        colHeaderText = dstModel.GetColumnHeaderText(cell.Column.Value);

                    if (string.IsNullOrEmpty(srcText))
                        srcText = Properties.Resources.Word_Blank;

                    if (string.IsNullOrEmpty(dstText))
                        dstText = Properties.Resources.Word_Blank;

                    if (string.IsNullOrEmpty(rowHeaderText))
                        rowHeaderText = Properties.Resources.Word_Blank;

                    if (string.IsNullOrEmpty(colHeaderText))
                        colHeaderText = Properties.Resources.Word_Blank;

                    var log = modifiedLogFormat
                        .Replace("${ROW}", RemoveMultiLine(rowHeaderText))
                        .Replace("${COL}", RemoveMultiLine(colHeaderText))
                        .Replace("${LEFT}", RemoveMultiLine(srcText))
                        .Replace("${RIGHT}", RemoveMultiLine(dstText));

                    builder.AppendLine(log);
                }
            }

            return builder.ToString();
        }

        private string RemoveMultiLine(string log)
        {
            return log.Replace("\r\n", " ").Replace("\n", " ").Replace("\r", " ");
        }

        private void CopyAsTsv_Click(object sender, RoutedEventArgs e)
        {
            CopyToClipboardSelectedCells("\t");
        }

        private void CopyAsCsv_Click(object sender, RoutedEventArgs e)
        {
            CopyToClipboardSelectedCells(",");
        }
    }
}
