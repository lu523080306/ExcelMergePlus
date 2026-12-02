using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using ExcelMerge;

/// <summary>
/// O2 阶段 0 基线探针（只读，不修改产品代码）。
///
/// 用法：
///   DenseModelProbe.exe model &lt;src.xlsx&gt; &lt;dst.xlsx&gt; &lt;sheet&gt;
///       统计稠密 diff 模型对象数、状态分布、托管堆与峰值工作集。
///       用于 NpcL/NpcR 的 NpcTagEnemy 这类大表。
///
///   DenseModelProbe.exe snapshot &lt;out.txt&gt; &lt;src&gt; &lt;dst&gt; [sheet]
///       导出单对文件的逐行/逐格 (alignedRow, col, Status) 行为快照。
///       sheet 缺省时 xlsx 取第一个 sheet、csv 取文件名。
///
///   DenseModelProbe.exe fixtures &lt;outDir&gt; &lt;fixtureDir&gt;
///       对 tests/fixtures 中约定的文件对批量导出快照。
///
/// 输出为稳定的 key=value / 定长行文本，便于阶段 A/B 做逐格比对。
/// </summary>
internal static class DenseModelProbe
{
    private static readonly string[] FixturePairs =
    {
        "probe_myL.xlsx|probe_myR.xlsx",
        "axis_col.xlsx|axis_col_E.xlsx",
        "a.csv|b.csv",
        "a.csv|c.csv",
        "a.csv|wide.csv",
    };

    private static int Main(string[] args)
    {
        if (args.Length == 0)
        {
            PrintUsage();
            return 0;
        }

        switch (args[0])
        {
            case "model":
                RunModel(args);
                return 0;
            case "snapshot":
                RunSnapshot(args);
                return 0;
            case "fixtures":
                return RunFixtures(args);
            case "validate-layout":
                return RunValidateLayout(args);
            default:
                PrintUsage();
                return 0;
        }
    }

    private static void PrintUsage()
    {
        Console.WriteLine("usage:");
        Console.WriteLine("  DenseModelProbe.exe model <src> <dst> [sheet|-]");
        Console.WriteLine("  DenseModelProbe.exe snapshot <out.txt> <src> <dst> [sheet]");
        Console.WriteLine("  DenseModelProbe.exe fixtures <outDir> <fixtureDir>");
        Console.WriteLine("  DenseModelProbe.exe validate-layout <fixtureDir>");
    }

    // ==================== validate-layout ====================

    /// <summary>
    /// 阶段 A 闸门：校验显式列布局与旧口径等价，且列映射与结构列补位一致。
    /// </summary>
    private static int RunValidateLayout(string[] args)
    {
        if (args.Length < 2)
        {
            PrintUsage();
            return 1;
        }

        var fixtureDir = args[1];
        var totalMismatches = 0;

        foreach (var pair in FixturePairs)
        {
            var parts = pair.Split('|');
            var srcPath = Path.Combine(fixtureDir, parts[0]);
            var dstPath = Path.Combine(fixtureDir, parts[1]);
            if (!File.Exists(srcPath) || !File.Exists(dstPath))
            {
                Console.WriteLine("[SKIP] missing fixture pair: " + pair);
                continue;
            }

            var readConfig = new ExcelSheetReadConfig();
            var src = ExcelWorkbook.CreateSheetStreaming(srcPath, ResolveSheetName(srcPath), readConfig);
            var dst = ExcelWorkbook.CreateSheetStreaming(dstPath, ResolveSheetName(dstPath), readConfig);

            // 正反两个方向都验证：正向覆盖 src 侧结构列（Inserted），反向覆盖 dst 侧结构列（Deleted）。
            totalMismatches += ValidateOnePair(pair + " src->dst", src, dst);
            totalMismatches += ValidateOnePair(pair + " dst->src", dst, src);
        }

        Console.WriteLine("totalMismatches=" + totalMismatches);
        if (totalMismatches != 0)
        {
            Console.WriteLine("[FAIL] column layout validation failed");
            return 1;
        }

        Console.WriteLine("[OK] column layout validation passed");
        return 0;
    }

    private static int ValidateOnePair(string label, ExcelSheet src, ExcelSheet dst)
    {
        var diff = ExcelSheet.Diff(src, dst, new ExcelSheetDiffConfig());

        var mismatches = ValidateLayout(diff);

        long storedCells = 0;
        foreach (var row in diff.Rows.Values)
            storedCells += row.Cells.Count;

        var srcMinusOne = CountMinusOne(diff.SrcCellIndexByAlignedColumn);
        var dstMinusOne = CountMinusOne(diff.DstCellIndexByAlignedColumn);
        var expectedSrc = CountStatus(diff.ColumnStatusMap, ExcelColumnStatus.Inserted);
        var expectedDst = CountStatus(diff.ColumnStatusMap, ExcelColumnStatus.Deleted);

        Console.WriteLine("pair=" + label +
                          " explicit=" + diff.HasExplicitColumnLayout +
                          " aligned=" + diff.AlignedColumnCount +
                          " columnMap=" + (diff.ColumnStatusMap == null ? 0 : diff.ColumnStatusMap.Count) +
                          " storedCells=" + storedCells +
                          " srcMapMinusOne=" + srcMinusOne + "/" + expectedSrc +
                          " dstMapMinusOne=" + dstMinusOne + "/" + expectedDst +
                          " mismatches=" + mismatches);

        return mismatches;
    }

    private static int ValidateLayout(ExcelSheetDiff diff)
    {
        var mismatches = 0;

        if (!diff.HasExplicitColumnLayout)
        {
            Console.WriteLine("  [FAIL] diff has no explicit column layout");
            return 1;
        }

        var columnMapCount = diff.ColumnStatusMap == null ? 0 : diff.ColumnStatusMap.Count;
        if (diff.AlignedColumnCount != columnMapCount)
        {
            Console.WriteLine("  [FAIL] AlignedColumnCount=" + diff.AlignedColumnCount +
                              " != ColumnStatusMap.Count=" + columnMapCount);
            mismatches++;
        }

        // 阶段 B/C 稀疏一致性：GetCellView 的全量状态与模型必须一一对应
        // （普通行非 None 必须被存储且状态相同；None 不得出现在稀疏集合里；
        //  结构行由行状态表达，不要求存储格，但视图状态/合成补位必须正确）。
        foreach (var pair in diff.Rows)
        {
            var row = pair.Value;
            var structural = row.IsAdded() || row.IsRemoved();

            for (var column = 0; column < diff.AlignedColumnCount; column++)
            {
                var view = diff.GetCellView(row, column);

                if (structural)
                {
                    // 旧稠密模型里结构行只覆盖 0..StructuralCellCount-1。
                    if (column >= row.StructuralCellCount)
                        continue;

                    var expected = row.IsAdded() ? ExcelCellStatus.Added : ExcelCellStatus.Removed;
                    if (view.Status != expected)
                    {
                        Console.WriteLine("  [FAIL] row=" + row.Index + " col=" + column +
                                          " structural view=" + view.Status + " expected=" + expected);
                        mismatches++;
                    }

                    if (row.IsAdded())
                    {
                        if (!view.SrcSynthetic || !view.DstExists)
                        {
                            Console.WriteLine("  [FAIL] row=" + row.Index + " col=" + column +
                                              " added row missing synthetic src / dst slot");
                            mismatches++;
                        }
                    }
                    else if (!view.DstSynthetic || !view.SrcExists)
                    {
                        Console.WriteLine("  [FAIL] row=" + row.Index + " col=" + column +
                                          " removed row missing synthetic dst / src slot");
                        mismatches++;
                    }

                    continue;
                }

                ExcelCellDiff stored;
                var hasStored = row.Cells.TryGetValue(column, out stored);

                if (view.Status != ExcelCellStatus.None)
                {
                    if (!hasStored || stored.Status != view.Status)
                    {
                        Console.WriteLine("  [FAIL] row=" + row.Index + " col=" + column +
                                          " view=" + view.Status + " stored=" +
                                          (hasStored ? stored.Status.ToString() : "missing"));
                        mismatches++;
                    }
                }
                else if (hasStored)
                {
                    Console.WriteLine("  [FAIL] row=" + row.Index + " col=" + column +
                                      " stored None cell in sparse model");
                    mismatches++;
                }
                else if (view.SrcValue != view.DstValue)
                {
                    // 未存储 ⇒ 等值格；按需读取的两侧值必须相等（含两侧缺格视为空串）。
                    Console.WriteLine("  [FAIL] row=" + row.Index + " col=" + column +
                                      " on-demand values differ: src=[" + view.SrcValue +
                                      "] dst=[" + view.DstValue + "]");
                    mismatches++;
                }
            }
        }

        if (CountMinusOne(diff.SrcCellIndexByAlignedColumn) !=
            CountStatus(diff.ColumnStatusMap, ExcelColumnStatus.Inserted))
        {
            Console.WriteLine("  [FAIL] src map -1 count != Inserted column count");
            mismatches++;
        }

        if (CountMinusOne(diff.DstCellIndexByAlignedColumn) !=
            CountStatus(diff.ColumnStatusMap, ExcelColumnStatus.Deleted))
        {
            Console.WriteLine("  [FAIL] dst map -1 count != Deleted column count");
            mismatches++;
        }

        foreach (var pair in diff.Rows)
        {
            var row = pair.Value;
            if (row.ExistsInSrc && row.SrcRow != null)
                mismatches += ValidateSide(row, row.SrcRow, diff.SrcCellIndexByAlignedColumn, true);
            if (row.ExistsInDst && row.DstRow != null)
                mismatches += ValidateSide(row, row.DstRow, diff.DstCellIndexByAlignedColumn, false);
        }

        return mismatches;
    }

    private static int ValidateSide(
        ExcelRowDiff rowDiff, ExcelRow originalRow, int[] cellIndexMap, bool srcSide)
    {
        var mismatches = 0;
        foreach (var pair in rowDiff.Cells)
        {
            var alignedColumn = pair.Key;
            var cellDiff = pair.Value;
            var cell = srcSide ? cellDiff.SrcCell : cellDiff.DstCell;

            if (alignedColumn < 0 || alignedColumn >= cellIndexMap.Length)
            {
                Console.WriteLine("  [FAIL] row=" + rowDiff.Index + " col=" + alignedColumn +
                                  " outside map length=" + cellIndexMap.Length);
                mismatches++;
                continue;
            }

            var cellIndex = cellIndexMap[alignedColumn];
            if (cellIndex < 0)
            {
                if (cell == null || !cell.IsSynthetic)
                {
                    Console.WriteLine("  [FAIL] row=" + rowDiff.Index + " col=" + alignedColumn +
                                      " structure column should be synthetic on " +
                                      (srcSide ? "src" : "dst"));
                    mismatches++;
                }
            }
            else if (cellIndex < originalRow.CellCount)
            {
                var originalValue = originalRow.GetValue(cellIndex) ?? string.Empty;
                var cellValue = cell == null ? null : cell.Value;
                if (cellValue != originalValue)
                {
                    Console.WriteLine("  [FAIL] row=" + rowDiff.Index + " col=" + alignedColumn +
                                      " value mismatch original='" + originalValue +
                                      "' diff='" + cellValue + "' on " + (srcSide ? "src" : "dst"));
                    mismatches++;
                }
                else if (cell != null && cell.OriginalColumnIndex != originalRow.GetPhysicalColumn(cellIndex))
                {
                    Console.WriteLine("  [FAIL] row=" + rowDiff.Index + " col=" + alignedColumn +
                                      " physical column mismatch on " + (srcSide ? "src" : "dst"));
                    mismatches++;
                }
            }
            else if (cell == null || !cell.IsSynthetic)
            {
                Console.WriteLine("  [FAIL] row=" + rowDiff.Index + " col=" + alignedColumn +
                                  " missing short-row cell should be synthetic on " +
                                  (srcSide ? "src" : "dst"));
                mismatches++;
            }
        }

        return mismatches;
    }

    private static int CountMinusOne(int[] map)
    {
        if (map == null)
            return 0;

        var count = 0;
        foreach (var value in map)
            if (value < 0)
                count++;

        return count;
    }

    private static int CountStatus(Dictionary<int, ExcelColumnStatus> columnStatusMap, ExcelColumnStatus status)
    {
        if (columnStatusMap == null)
            return 0;

        var count = 0;
        foreach (var pair in columnStatusMap)
            if (pair.Value == status)
                count++;

        return count;
    }

    // ==================== model ====================

    private static void RunModel(string[] args)
    {
        if (args.Length < 3)
        {
            PrintUsage();
            return;
        }

        var srcPath = args[1];
        var dstPath = args[2];
        var explicitSheet = args.Length > 3 && !string.IsNullOrEmpty(args[3]) && args[3] != "-"
            ? args[3]
            : null;
        var srcSheetName = explicitSheet ?? ResolveSheetName(srcPath);
        var dstSheetName = explicitSheet ?? ResolveSheetName(dstPath);
        var readConfig = new ExcelSheetReadConfig();

        var process = Process.GetCurrentProcess();
        process.Refresh();
        var peakBefore = process.PeakWorkingSet64;

        bool srcStreaming;
        bool dstStreaming;
        var src = ExcelWorkbook.CreateSheetStreaming(srcPath, srcSheetName, readConfig, out srcStreaming);
        var dst = ExcelWorkbook.CreateSheetStreaming(dstPath, dstSheetName, readConfig, out dstStreaming);

        // diff 前的存活托管堆（先强制回收，排除读取阶段的临时对象）。
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        var heapBeforeDiff = GC.GetTotalMemory(true);
        var gen0Before = GC.CollectionCount(0);
        var gen1Before = GC.CollectionCount(1);
        var gen2Before = GC.CollectionCount(2);

        var sw = Stopwatch.StartNew();
        var diff = ExcelSheet.Diff(src, dst, new ExcelSheetDiffConfig());
        sw.Stop();

        var heapAfterDiffNoGc = GC.GetTotalMemory(false);

        long diffRowCount = diff.Rows.Count;
        long storedCellDiffs = 0;
        long storedNoneCount = 0;
        long modifiedCount = 0;
        long addedCount = 0;
        long removedCount = 0;
        long rowEqualCount = 0;
        long rowModifiedCount = 0;
        long rowAddedCount = 0;
        long rowRemovedCount = 0;
        long rowsWithStoredCells = 0;
        long logicalCells = 0;

        var alignedColumnCount = diff.ColumnStatusMap.Count;

        foreach (var pair in diff.Rows)
        {
            var row = pair.Value;
            var cells = row.Cells.Count;
            storedCellDiffs += cells;
            if (cells > 0)
                rowsWithStoredCells++;

            // 对齐格总数（通过按需视图枚举，稀疏模型下仍能覆盖全量）。
            for (var column = 0; column < alignedColumnCount; column++)
            {
                if (diff.GetCellView(row, column).IsValid)
                    logicalCells++;
            }

            foreach (var cellPair in row.Cells)
            {
                switch (cellPair.Value.Status)
                {
                    case ExcelCellStatus.None:
                        storedNoneCount++;
                        break;
                    case ExcelCellStatus.Modified:
                        modifiedCount++;
                        break;
                    case ExcelCellStatus.Added:
                        addedCount++;
                        break;
                    case ExcelCellStatus.Removed:
                        removedCount++;
                        break;
                }
            }

            if (row.IsAdded())
                rowAddedCount++;
            else if (row.IsRemoved())
                rowRemovedCount++;
            else if (row.IsModified())
                rowModifiedCount++;
            else
                rowEqualCount++;
        }

        long nonNoneCount = storedCellDiffs - storedNoneCount;

        // diff 后的存活托管堆（强制回收后仍被 sheetDiff 持有的对象）。
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        var heapAfterDiffGc = GC.GetTotalMemory(true);
        // 固定测量口径：保证 diff 模型在 GC 时可达，否则 JIT 可能提前判定其死亡。
        GC.KeepAlive(diff);

        process.Refresh();
        var peakAfter = process.PeakWorkingSet64;

        Console.WriteLine("# O2 dense diff model baseline");
        Console.WriteLine("src=" + srcPath);
        Console.WriteLine("dst=" + dstPath);
        Console.WriteLine("sheet=" + srcSheetName);
        if (dstSheetName != srcSheetName)
            Console.WriteLine("dstSheet=" + dstSheetName);
        Console.WriteLine("processBits=" + (IntPtr.Size * 8));
        Console.WriteLine("srcRows=" + src.Rows.Count);
        Console.WriteLine("dstRows=" + dst.Rows.Count);
        Console.WriteLine("srcStreaming=" + srcStreaming);
        Console.WriteLine("dstStreaming=" + dstStreaming);
        Console.WriteLine("alignedColumns=" + alignedColumnCount);
        Console.WriteLine("diffRows=" + diffRowCount);
        Console.WriteLine("rowEqual=" + rowEqualCount);
        Console.WriteLine("rowModified=" + rowModifiedCount);
        Console.WriteLine("rowAdded=" + rowAddedCount);
        Console.WriteLine("rowRemoved=" + rowRemovedCount);
        Console.WriteLine("cellDiffStored=" + storedCellDiffs);
        Console.WriteLine("cellDiffNoneStored=" + storedNoneCount);
        Console.WriteLine("cellDiffNonNone=" + nonNoneCount);
        Console.WriteLine("logicalCells=" + logicalCells);
        Console.WriteLine("rowsWithStoredCells=" + rowsWithStoredCells);
        Console.WriteLine("cellModified=" + modifiedCount);
        Console.WriteLine("cellAdded=" + addedCount);
        Console.WriteLine("cellRemoved=" + removedCount);
        Console.WriteLine("diffMs=" + sw.ElapsedMilliseconds);
        Console.WriteLine("managedHeapBeforeDiff=" + heapBeforeDiff);
        Console.WriteLine("managedHeapAfterDiffNoGC=" + heapAfterDiffNoGc);
        Console.WriteLine("managedHeapAfterDiffGC=" + heapAfterDiffGc);
        Console.WriteLine("managedHeapDeltaGC=" + (heapAfterDiffGc - heapBeforeDiff));
        Console.WriteLine("gcGen0Delta=" + (GC.CollectionCount(0) - gen0Before));
        Console.WriteLine("gcGen1Delta=" + (GC.CollectionCount(1) - gen1Before));
        Console.WriteLine("gcGen2Delta=" + (GC.CollectionCount(2) - gen2Before));
        Console.WriteLine("peakWorkingSetBefore=" + peakBefore);
        Console.WriteLine("peakWorkingSetAfter=" + peakAfter);
    }

    // ==================== snapshot ====================

    private static void RunSnapshot(string[] args)
    {
        if (args.Length < 4)
        {
            PrintUsage();
            return;
        }

        var outPath = args[1];
        var srcPath = args[2];
        var dstPath = args[3];
        var sheetName = args.Length > 4 ? args[4] : null;

        var text = BuildSnapshot(srcPath, dstPath, sheetName);
        var dir = Path.GetDirectoryName(Path.GetFullPath(outPath));
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        File.WriteAllText(outPath, text, new UTF8Encoding(false));
        Console.WriteLine("snapshot written: " + outPath + " (" + text.Length + " chars)");
    }

    private static int RunFixtures(string[] args)
    {
        if (args.Length < 3)
        {
            PrintUsage();
            return 1;
        }

        var outDir = args[1];
        var fixtureDir = args[2];
        if (!Directory.Exists(outDir))
            Directory.CreateDirectory(outDir);

        var failed = 0;
        foreach (var pair in FixturePairs)
        {
            var parts = pair.Split('|');
            var srcPath = Path.Combine(fixtureDir, parts[0]);
            var dstPath = Path.Combine(fixtureDir, parts[1]);
            if (!File.Exists(srcPath) || !File.Exists(dstPath))
            {
                Console.WriteLine("[SKIP] missing fixture pair: " + pair);
                continue;
            }

            try
            {
                var name = Path.GetFileNameWithoutExtension(parts[0]) + "__" +
                           Path.GetFileNameWithoutExtension(parts[1]);
                var outPath = Path.Combine(outDir, "o2-snapshot-" + name + ".txt");
                var text = BuildSnapshot(srcPath, dstPath, null);
                File.WriteAllText(outPath, text, new UTF8Encoding(false));
                Console.WriteLine("snapshot written: " + outPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("[FAIL] " + pair + " ==> " + ex.Message);
                failed++;
            }
        }

        return failed == 0 ? 0 : 1;
    }

    private static string ResolveSheetName(string path)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        if (extension == ".csv" || extension == ".tsv")
            return Path.GetFileName(path);

        return ExcelWorkbook.GetSheetNames(path).First();
    }

    private static string BuildSnapshot(string srcPath, string dstPath, string sheetName)
    {
        var srcSheetName = sheetName ?? ResolveSheetName(srcPath);
        var dstSheetName = sheetName ?? ResolveSheetName(dstPath);

        var readConfig = new ExcelSheetReadConfig();
        var src = ExcelWorkbook.CreateSheetStreaming(srcPath, srcSheetName, readConfig);
        var dst = ExcelWorkbook.CreateSheetStreaming(dstPath, dstSheetName, readConfig);
        var diff = ExcelSheet.Diff(src, dst, new ExcelSheetDiffConfig());

        var sb = new StringBuilder();
        sb.AppendLine("# O2 dense diff snapshot (all aligned cells, including None)");
        sb.AppendLine("src=" + Path.GetFileName(srcPath));
        sb.AppendLine("dst=" + Path.GetFileName(dstPath));
        sb.AppendLine("sheet=" + srcSheetName);
        sb.AppendLine("dstSheet=" + dstSheetName);
        sb.AppendLine("alignedColumns=" + diff.ColumnStatusMap.Count);
        sb.AppendLine("diffRows=" + diff.Rows.Count);

        long modified = 0;
        long added = 0;
        long removed = 0;
        long addedRows = 0;
        long removedRows = 0;

        foreach (var pair in diff.Rows)
        {
            var row = pair.Value;
            var flags = new StringBuilder();
            if (row.IsAdded()) { flags.Append(" added"); addedRows++; }
            else if (row.IsRemoved()) { flags.Append(" removed"); removedRows++; }
            else if (row.IsModified()) flags.Append(" modified");

            sb.Append("R ");
            sb.Append(row.Index);
            sb.Append(' ');
            sb.Append(row.ExistsInSrc ? row.SrcRowIndex.Value.ToString() : "-");
            sb.Append(' ');
            sb.Append(row.ExistsInDst ? row.DstRowIndex.Value.ToString() : "-");
            sb.AppendLine(flags.ToString());

            if (row.IsAdded() || row.IsRemoved())
            {
                // 阶段 C：结构行不存格，按记录的格数用按需视图还原旧的稠密快照形状。
                var cellCount = row.StructuralCellCount;
                if (cellCount == 0 && row.Cells.Count > 0)
                    cellCount = row.Cells.Count;

                for (var column = 0; column < cellCount; column++)
                {
                    var view = diff.GetCellView(row, column);
                    if (!view.IsValid)
                        continue;

                    CountSnapshotStatus(view.Status, ref modified, ref added, ref removed);
                    sb.Append("C ");
                    sb.Append(row.Index);
                    sb.Append(' ');
                    sb.Append(column);
                    sb.Append(' ');
                    sb.AppendLine(view.Status.ToString());
                }
            }
            else
            {
                // 等值/修改行：稀疏集合只剩差异格，这里用按需视图输出全量对齐格（含 None），
                // 保证与阶段 A 的稠密快照可直接逐字节对比。
                for (var column = 0; column < diff.AlignedColumnCount; column++)
                {
                    var view = diff.GetCellView(row, column);
                    if (!view.IsValid)
                        continue;

                    CountSnapshotStatus(view.Status, ref modified, ref added, ref removed);
                    sb.Append("C ");
                    sb.Append(row.Index);
                    sb.Append(' ');
                    sb.Append(column);
                    sb.Append(' ');
                    sb.AppendLine(view.Status.ToString());
                }
            }
        }

        sb.AppendLine("summary mod=" + modified + " add=" + added + " rem=" + removed +
                      " addRow=" + addedRows + " remRow=" + removedRows);
        return sb.ToString();
    }

    private static void CountSnapshotStatus(
        ExcelCellStatus status, ref long modified, ref long added, ref long removed)
    {
        switch (status)
        {
            case ExcelCellStatus.Modified:
                modified++;
                break;
            case ExcelCellStatus.Added:
                added++;
                break;
            case ExcelCellStatus.Removed:
                removed++;
                break;
        }
    }
}
