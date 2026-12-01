using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace ExcelMerge
{
    /// <summary>整个工作簿的值比较结果（只比较单元格值/行列结构，不比较样式、批注、公式文本）。</summary>
    public sealed class WorkbookCompareResult
    {
        public bool IsIdentical { get; set; }
        public string Message { get; set; }
        public List<string> SheetDifferences { get; private set; }

        public WorkbookCompareResult()
        {
            SheetDifferences = new List<string>();
        }
    }

    /// <summary>
    /// 按 Sheet 名逐张比较两个文件的值/行列结构。
    /// 用于“左右内容一致时，直接把目标字节覆盖成对侧字节”的安全校验。
    /// </summary>
    public static class WorkbookValueComparer
    {
        public static WorkbookCompareResult Compare(
            string pathA,
            string pathB,
            ExcelSheetDiffConfig diffConfig = null,
            ExcelSheetReadConfig readConfig = null,
            Action<string> progress = null,
            bool stopOnFirstDifference = false,
            IEnumerable<string> prioritySheets = null,
            int maxDegreeOfParallelism = 1)
        {
            var result = new WorkbookCompareResult();

            if (string.IsNullOrEmpty(pathA) || string.IsNullOrEmpty(pathB) ||
                !File.Exists(pathA) || !File.Exists(pathB))
            {
                result.Message = "文件不存在或路径为空。";
                return result;
            }

            var extA = Path.GetExtension(pathA).ToLowerInvariant();
            var extB = Path.GetExtension(pathB).ToLowerInvariant();
            var separatedA = extA == ".csv" || extA == ".tsv";
            var separatedB = extB == ".csv" || extB == ".tsv";

            if (separatedA || separatedB)
            {
                if (extA != extB)
                {
                    result.Message = "两个文件的类型不同。";
                    return result;
                }

                return CompareSeparatedValues(pathA, pathB, diffConfig, readConfig, progress);
            }

            List<string> namesA;
            List<string> namesB;
            try
            {
                namesA = ExcelWorkbook.GetSheetNames(pathA).ToList();
                namesB = ExcelWorkbook.GetSheetNames(pathB).ToList();
            }
            catch (Exception ex)
            {
                result.Message = "读取 Sheet 名失败: " + ex.Message;
                return result;
            }

            if (namesA.Count != namesB.Count ||
                !namesA.SequenceEqual(namesB, StringComparer.OrdinalIgnoreCase))
            {
                result.Message = "Sheet 结构不同: " +
                    string.Join("、", namesA.ToArray()) + " / " +
                    string.Join("、", namesB.ToArray());
                return result;
            }

            // 优先比较本次改动过的 sheet（部分合并时通常第一个就不同，配合早停可大幅省时）。
            var order = Enumerable.Range(0, namesA.Count).ToList();
            if (prioritySheets != null)
            {
                var priority = new HashSet<string>(prioritySheets, StringComparer.OrdinalIgnoreCase);
                order = order.OrderBy(i => priority.Contains(namesA[i]) ? 0 : 1).ToList();
            }

            if (maxDegreeOfParallelism > 1 && order.Count > 1)
            {
                RunParallel(pathA, pathB, namesA, namesB, order, readConfig, diffConfig, progress,
                    result, stopOnFirstDifference, maxDegreeOfParallelism);
            }
            else
            {
                foreach (var i in order)
                {
                    var local = new WorkbookCompareResult();
                    var hadDiff = CompareOne(
                        pathA, pathB, namesA[i], namesB[i], readConfig, diffConfig, progress, local);
                    MergeDifferences(result, local);

                    // 只要判定“不等价”就无需再读其余 sheet（mirror 只关心是否完全一致）。
                    if (hadDiff && stopOnFirstDifference)
                        break;
                }
            }

            result.IsIdentical = result.SheetDifferences.Count == 0;
            result.Message = result.IsIdentical
                ? "全部 " + namesA.Count + " 个 Sheet 无值差异。"
                : "存在值差异。";
            return result;
        }

        private static WorkbookCompareResult CompareSeparatedValues(
            string pathA,
            string pathB,
            ExcelSheetDiffConfig diffConfig,
            ExcelSheetReadConfig readConfig,
            Action<string> progress)
        {
            var result = new WorkbookCompareResult();
            var nameA = Path.GetFileName(pathA);
            var nameB = Path.GetFileName(pathB);

            try
            {
                if (progress != null)
                    progress("比较 " + nameA);

                var sheetA = ExcelWorkbook.CreateSheetStreaming(
                    pathA, nameA, readConfig ?? new ExcelSheetReadConfig());
                var sheetB = ExcelWorkbook.CreateSheetStreaming(
                    pathB, nameB, readConfig ?? new ExcelSheetReadConfig());

                CompareSheet(result, nameA, sheetA, sheetB, diffConfig);
            }
            catch (Exception ex)
            {
                result.SheetDifferences.Add(nameA + ": 读取失败 - " + ex.Message);
            }

            result.IsIdentical = result.SheetDifferences.Count == 0;
            result.Message = result.IsIdentical ? "内容无值差异。" : "存在值差异。";
            return result;
        }

        /// <returns>true 表示该 sheet 存在差异（用于 stopOnFirstDifference 早停）。</returns>
        private static bool CompareSheet(
            WorkbookCompareResult result,
            string sheetName,
            ExcelSheet sheetA,
            ExcelSheet sheetB,
            ExcelSheetDiffConfig diffConfig)
        {
            var diff = ExcelSheet.Diff(
                sheetA, sheetB, diffConfig ?? new ExcelSheetDiffConfig());
            var summary = diff.CreateSummary();

            // CreateSummary 只统计行/值，列结构单独检查，避免漏掉整列新增/删除。
            var hasColumnChange = diff.ColumnStatusMap != null &&
                diff.ColumnStatusMap.Values.Any(s => s != ExcelColumnStatus.None);

            if (!summary.HasDiff && !hasColumnChange)
                return false;

            var parts = new List<string>();
            if (summary.ModifiedRowCount > 0)
                parts.Add("修改行 " + summary.ModifiedRowCount);
            if (summary.AddedRowCount > 0)
                parts.Add("新增行 " + summary.AddedRowCount);
            if (summary.RemovedRowCount > 0)
                parts.Add("删除行 " + summary.RemovedRowCount);
            if (summary.ModifiedCellCount > 0)
                parts.Add("差异格 " + summary.ModifiedCellCount);
            if (hasColumnChange)
                parts.Add("列结构不同");

            result.SheetDifferences.Add(
                sheetName + ": " + string.Join(", ", parts.ToArray()));
            return true;
        }

        /// <summary>比较单个 sheet（结果写入 local，便于并行时各任务独立收集）。</summary>
        private static bool CompareOne(
            string pathA, string pathB, string nameA, string nameB,
            ExcelSheetReadConfig readConfig, ExcelSheetDiffConfig diffConfig,
            Action<string> progress, WorkbookCompareResult local, object gate = null)
        {
            try
            {
                if (progress != null)
                {
                    if (gate != null) lock (gate) progress("比较 Sheet: " + nameA);
                    else progress("比较 Sheet: " + nameA);
                }

                var sheetA = ExcelWorkbook.CreateSheetStreaming(
                    pathA, nameA, readConfig ?? new ExcelSheetReadConfig());
                var sheetB = ExcelWorkbook.CreateSheetStreaming(
                    pathB, nameB, readConfig ?? new ExcelSheetReadConfig());

                return CompareSheet(local, nameA, sheetA, sheetB, diffConfig);
            }
            catch (Exception ex)
            {
                local.SheetDifferences.Add(nameA + ": 读取失败 - " + ex.Message);
                return true;
            }
        }

        private static void MergeDifferences(WorkbookCompareResult result, WorkbookCompareResult local)
        {
            if (local.SheetDifferences.Count > 0)
                result.SheetDifferences.AddRange(local.SheetDifferences);
        }

        /// <summary>并行比较各 sheet：结果按任务本地收集后合并；发现差异且要求早停时取消其余任务。</summary>
        private static void RunParallel(
            string pathA, string pathB, List<string> namesA, List<string> namesB, List<int> order,
            ExcelSheetReadConfig readConfig, ExcelSheetDiffConfig diffConfig, Action<string> progress,
            WorkbookCompareResult result, bool stopOnFirstDifference, int maxDegreeOfParallelism)
        {
            var gate = new object();
            using (var cts = new CancellationTokenSource())
            {
                var options = new ParallelOptions
                {
                    MaxDegreeOfParallelism = maxDegreeOfParallelism,
                    CancellationToken = cts.Token,
                };

                try
                {
                    Parallel.ForEach(order, options, i =>
                    {
                        var local = new WorkbookCompareResult();
                        var hadDiff = CompareOne(
                            pathA, pathB, namesA[i], namesB[i], readConfig, diffConfig, progress, local, gate);

                        if (local.SheetDifferences.Count > 0)
                            lock (gate) result.SheetDifferences.AddRange(local.SheetDifferences);

                        if (hadDiff && stopOnFirstDifference)
                            lock (gate) { if (!cts.IsCancellationRequested) cts.Cancel(); }
                    });
                }
                catch (OperationCanceledException)
                {
                    // 早停触发的取消：已比较出的差异已合并，正常返回。
                }
            }
        }
    }
}
