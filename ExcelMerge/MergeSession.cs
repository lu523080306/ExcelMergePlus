using System;
using System.Collections.Generic;

namespace ExcelMerge
{
    /// <summary>一次待落盘的变更类型。P0 只使用 Value，其余为后续扩展预留。</summary>
    public enum PatchKind
    {
        Value,
        Formula,
        Style,
        RowInsert,
        RowDelete,
        ColumnInsert,
        ColumnDelete,
    }

    /// <summary>结构级同步的作用范围。</summary>
    public enum MergeApplyScope
    {
        Rows,
        Columns,
        Full,
    }

    /// <summary>
    /// 目标文件中一个格子的物理坐标。写回一律使用 Original 坐标，
    /// 不能使用对齐后的 RowIndex/ColumnIndex。
    /// </summary>
    public sealed class CellKey : IEquatable<CellKey>
    {
        public string TargetFile { get; private set; }
        public string SheetName { get; private set; }
        public int OriginalRow { get; private set; }
        public int OriginalColumn { get; private set; }

        public CellKey(string targetFile, string sheetName, int originalRow, int originalColumn)
        {
            TargetFile = targetFile ?? string.Empty;
            SheetName = sheetName ?? string.Empty;
            OriginalRow = originalRow;
            OriginalColumn = originalColumn;
        }

        public bool Equals(CellKey other)
        {
            if (ReferenceEquals(other, null))
                return false;

            return OriginalRow == other.OriginalRow
                && OriginalColumn == other.OriginalColumn
                && string.Equals(TargetFile, other.TargetFile, StringComparison.OrdinalIgnoreCase)
                && string.Equals(SheetName, other.SheetName, StringComparison.OrdinalIgnoreCase);
        }

        public override bool Equals(object obj)
        {
            return Equals(obj as CellKey);
        }

        public override int GetHashCode()
        {
            unchecked
            {
                var hash = 17;
                hash = hash * 31 + StringComparer.OrdinalIgnoreCase.GetHashCode(TargetFile);
                hash = hash * 31 + StringComparer.OrdinalIgnoreCase.GetHashCode(SheetName);
                hash = hash * 31 + OriginalRow;
                hash = hash * 31 + OriginalColumn;
                return hash;
            }
        }

        public override string ToString()
        {
            return string.Format("{0}|{1}|R{2}C{3}", TargetFile, SheetName, OriginalRow, OriginalColumn);
        }
    }

    /// <summary>
    /// 一个格子的合并意图。Value/Status 是“保存后目标文件应该是什么样”，
    /// OriginalStatus/DiffRowIndex/DiffColumnIndex 只是显示与统计用的提示，
    /// 写回时以 Key 为准。
    /// </summary>
    public sealed class CellPatch
    {
        public CellKey Key { get; private set; }
        public string Value { get; private set; }
        public ExcelCellStatus Status { get; private set; }
        public PatchKind Kind { get; private set; }

        /// <summary>对齐后的 diff 行号（仅用于局部刷新与摘要，不用于写回）。</summary>
        public int DiffRowIndex { get; private set; }

        /// <summary>对齐后的 diff 列号（仅用于局部刷新与摘要，不用于写回）。</summary>
        public int DiffColumnIndex { get; private set; }

        /// <summary>打 patch 前该格在 diff 中的原始状态（P0 为 Modified）。</summary>
        public ExcelCellStatus OriginalStatus { get; private set; }

        /// <summary>实际写回的目标物理行（默认等于 Key.OriginalRow）。</summary>
        public int TargetRow { get; private set; }

        /// <summary>实际写回的目标物理列（默认等于 Key.OriginalColumn）。</summary>
        public int TargetColumn { get; private set; }

        /// <summary>目标行不存在时，是否允许只插入这一格所在的行（行内其他列留空）。</summary>
        public bool InsertRowIfMissing { get; private set; }

        /// <summary>该 patch 的合并方向；保存时按方向与结构同步合并，避免路径字符串差异导致漏 patch。</summary>
        public ExcelDiffDirection Direction { get; private set; }

        public CellPatch(
            CellKey key,
            string value,
            ExcelCellStatus status,
            PatchKind kind,
            int diffRowIndex,
            int diffColumnIndex,
            ExcelCellStatus originalStatus,
            int? targetRow = null,
            int? targetColumn = null,
            bool insertRowIfMissing = false,
            ExcelDiffDirection direction = ExcelDiffDirection.SrcToDst)
        {
            Key = key;
            Value = value;
            Status = status;
            Kind = kind;
            DiffRowIndex = diffRowIndex;
            DiffColumnIndex = diffColumnIndex;
            OriginalStatus = originalStatus;
            TargetRow = targetRow ?? key.OriginalRow;
            TargetColumn = targetColumn ?? key.OriginalColumn;
            InsertRowIfMissing = insertRowIfMissing;
            Direction = direction;
        }
    }

    /// <summary>命令中的一条格子编辑：Before=null 表示该格之前没有 patch。</summary>
    public sealed class CellEdit
    {
        public CellKey Key { get; private set; }
        public CellPatch Before { get; private set; }
        public CellPatch After { get; private set; }

        public CellEdit(CellKey key, CellPatch before, CellPatch after)
        {
            Key = key;
            Before = before;
            After = after;
        }
    }

    /// <summary>一次值级合并动作，可能包含一个或多个格子 patch。</summary>
    public sealed class MergeCommand
    {
        public string Description { get; private set; }
        public List<CellEdit> Edits { get; private set; }

        public MergeCommand(string description)
        {
            Description = description ?? string.Empty;
            Edits = new List<CellEdit>();
        }
    }

    /// <summary>
    /// 结构级同步（行/列/全量）。只记录意图，保存时才调用 ExcelDiffApplier 真正落盘。
    /// 保留 Diff 引用是因为应用时需要完整的对齐信息。
    /// </summary>
    public sealed class PendingApply
    {
        public MergeApplyScope Scope { get; private set; }
        public ExcelDiffDirection Direction { get; private set; }
        public List<int> Indices { get; private set; }
        public string TargetFile { get; private set; }
        public string TargetSheet { get; private set; }
        public string Description { get; private set; }
        public ExcelSheetDiff Diff { get; private set; }

        /// <summary>
        /// 结构操作里“值部分”的预览 patch（只影响界面显示，不单独写盘；
        /// 保存时由 ApplyRows/ApplyColumns/Apply 一并写入）。
        /// </summary>
        public List<CellPatch> PreviewPatches { get; private set; }

        public PendingApply(
            MergeApplyScope scope,
            ExcelDiffDirection direction,
            IEnumerable<int> indices,
            string targetFile,
            string targetSheet,
            string description,
            ExcelSheetDiff diff,
            IEnumerable<CellPatch> previewPatches = null)
        {
            Scope = scope;
            Direction = direction;
            Indices = indices == null ? new List<int>() : new List<int>(indices);
            TargetFile = targetFile ?? string.Empty;
            TargetSheet = targetSheet ?? string.Empty;
            Description = description ?? string.Empty;
            Diff = diff;
            PreviewPatches = previewPatches == null
                ? new List<CellPatch>()
                : new List<CellPatch>(previewPatches);
        }
    }

    public enum MergeActionKind
    {
        Patches,
        PendingApply,
    }

    /// <summary>撤销栈的统一条目：值级命令或结构级待保存操作。</summary>
    public sealed class MergeAction
    {
        public MergeActionKind Kind { get; private set; }
        public MergeCommand Command { get; private set; }
        public PendingApply Apply { get; private set; }

        public string Description
        {
            get
            {
                return Kind == MergeActionKind.Patches
                    ? Command.Description
                    : Apply.Description;
            }
        }

        private MergeAction(MergeActionKind kind, MergeCommand command, PendingApply apply)
        {
            Kind = kind;
            Command = command;
            Apply = apply;
        }

        public static MergeAction ForPatches(MergeCommand command)
        {
            return new MergeAction(MergeActionKind.Patches, command, null);
        }

        public static MergeAction ForApply(PendingApply apply)
        {
            return new MergeAction(MergeActionKind.PendingApply, null, apply);
        }
    }

    /// <summary>
    /// 会话内的内存合并状态：
    ///   patches       = 已预览的值级改动，保存时一次写回；
    ///   pendingApplies = 结构级同步意图，保存时才执行；
    ///   undo/redo 栈  = 两类操作共用的历史。
    /// 保存前不产生任何磁盘 I/O。
    /// </summary>
    public sealed class MergeSession
    {
        private readonly Dictionary<CellKey, CellPatch> patches = new Dictionary<CellKey, CellPatch>();
        // 已保存到磁盘的 patch：继续作为界面显示基线，但不再算待保存/可撤销。
        private readonly Dictionary<CellKey, CellPatch> savedPatches = new Dictionary<CellKey, CellPatch>();
        private readonly Dictionary<CellKey, CellPatch> previewPatches = new Dictionary<CellKey, CellPatch>();
        private readonly List<PendingApply> pendingApplies = new List<PendingApply>();
        private readonly Stack<MergeAction> undoStack = new Stack<MergeAction>();
        private readonly Stack<MergeAction> redoStack = new Stack<MergeAction>();

        public bool HasChanges
        {
            get { return patches.Count > 0 || pendingApplies.Count > 0; }
        }

        /// <summary>界面显示是否有覆盖（含已保存基线）；与“待保存”HasChanges 区分。</summary>
        public bool HasDisplayPatches
        {
            get { return patches.Count > 0 || savedPatches.Count > 0 || previewPatches.Count > 0; }
        }

        public bool HasPatchChanges
        {
            get { return patches.Count > 0; }
        }

        public bool HasPendingApply
        {
            get { return pendingApplies.Count > 0; }
        }

        public int Count
        {
            get { return patches.Count + pendingApplies.Count; }
        }

        /// <summary>
        /// 待保存改动涉及的目标文件（值级 patch + 待执行结构同步）。
        /// GUI 用它判断左右哪一侧需要显示“未保存 *”标记。
        /// </summary>
        public ICollection<string> GetPendingTargetFiles()
        {
            var targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var key in patches.Keys)
            {
                if (!string.IsNullOrEmpty(key.TargetFile))
                    targets.Add(key.TargetFile);
            }

            foreach (var apply in pendingApplies)
            {
                if (apply != null && !string.IsNullOrEmpty(apply.TargetFile))
                    targets.Add(apply.TargetFile);
            }

            return targets;
        }

        /// <summary>每次会话内容变化都会递增；显示层用它判断缓存的行状态是否过期。</summary>
        public int Version { get; private set; }

        public bool CanUndo
        {
            get { return undoStack.Count > 0; }
        }

        public bool CanRedo
        {
            get { return redoStack.Count > 0; }
        }

        public IEnumerable<CellPatch> Patches
        {
            get { return patches.Values; }
        }

        public IEnumerable<PendingApply> PendingApplies
        {
            get { return pendingApplies; }
        }

        public bool TryGetPatch(CellKey key, out CellPatch patch)
        {
            if (key == null)
            {
                patch = null;
                return false;
            }

            return patches.TryGetValue(key, out patch)
                || savedPatches.TryGetValue(key, out patch)
                || previewPatches.TryGetValue(key, out patch);
        }

        /// <summary>应用一批值级 patch，并作为一个可撤销命令入栈。新的合并会清空 redo。</summary>
        public MergeAction Apply(IEnumerable<CellPatch> newPatches, string description)
        {
            if (newPatches == null)
                throw new ArgumentNullException("newPatches");

            var command = new MergeCommand(description);
            foreach (var patch in newPatches)
            {
                CellPatch before;
                patches.TryGetValue(patch.Key, out before);
                command.Edits.Add(new CellEdit(patch.Key, before, patch));
                patches[patch.Key] = patch;
            }

            var action = MergeAction.ForPatches(command);
            undoStack.Push(action);
            redoStack.Clear();
            Version++;
            return action;
        }

        /// <summary>登记一个结构级同步意图；保存时才执行。新的操作会清空 redo。</summary>
        public MergeAction QueueApply(PendingApply apply)
        {
            if (apply == null)
                throw new ArgumentNullException("apply");

            pendingApplies.Add(apply);
            RebuildPreviewPatches();
            var action = MergeAction.ForApply(apply);
            undoStack.Push(action);
            redoStack.Clear();
            Version++;
            return action;
        }

        /// <summary>撤销最后一个操作；返回被撤销的动作，栈空时返回 null。</summary>
        public MergeAction Undo()
        {
            if (undoStack.Count == 0)
                return null;

            var action = undoStack.Pop();
            if (action.Kind == MergeActionKind.Patches)
            {
                var command = action.Command;
                for (var i = command.Edits.Count - 1; i >= 0; i--)
                {
                    var edit = command.Edits[i];
                    if (edit.Before == null)
                        patches.Remove(edit.Key);
                    else
                        patches[edit.Key] = edit.Before;
                }
            }
            else
            {
                pendingApplies.Remove(action.Apply);
                RebuildPreviewPatches();
            }

            redoStack.Push(action);
            Version++;
            return action;
        }

        /// <summary>重做最近一次撤销；返回被重做的动作，栈空时返回 null。</summary>
        public MergeAction Redo()
        {
            if (redoStack.Count == 0)
                return null;

            var action = redoStack.Pop();
            if (action.Kind == MergeActionKind.Patches)
            {
                foreach (var edit in action.Command.Edits)
                    patches[edit.Key] = edit.After;
            }
            else
            {
                pendingApplies.Add(action.Apply);
                RebuildPreviewPatches();
            }

            undoStack.Push(action);
            Version++;
            return action;
        }

        private void RebuildPreviewPatches()
        {
            previewPatches.Clear();
            foreach (var apply in pendingApplies)
            {
                foreach (var patch in apply.PreviewPatches)
                    previewPatches[patch.Key] = patch;
            }
        }

        public void Clear()
        {
            patches.Clear();
            savedPatches.Clear();
            previewPatches.Clear();
            pendingApplies.Clear();
            undoStack.Clear();
            redoStack.Clear();
            Version++;
        }

        /// <summary>
        /// 值级保存成功后调用：把当前 patch 固化为“已保存显示基线”，
        /// 清空待保存/撤销状态，但不清除显示覆盖，因此不需要重新读取文件。
        /// </summary>
        public void MarkSaved()
        {
            foreach (var pair in patches)
                savedPatches[pair.Key] = pair.Value;

            patches.Clear();
            previewPatches.Clear();
            pendingApplies.Clear();
            undoStack.Clear();
            redoStack.Clear();
            Version++;
        }
    }
}