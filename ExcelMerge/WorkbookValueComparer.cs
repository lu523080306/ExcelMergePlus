using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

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
            Action<string> progress = null)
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

            for (var i = 0; i < namesA.Count; i++)
            {
                var name = namesA[i];
                try
                {
                    if (progress != null)
                        progress("比较 Sheet: " + name);

                    var sheetA = ExcelWorkbook.CreateSheetStreaming(
                        pathA, name, readConfig ?? new ExcelSheetReadConfig());
                    var sheetB = ExcelWorkbook.CreateSheetStreaming(
                        pathB, namesB[i], readConfig ?? new ExcelSheetReadConfig());

                    CompareSheet(result, name, sheetA, sheetB, diffConfig);
                }
                catch (Exception ex)
                {
                    result.SheetDifferences.Add(name + ": 读取失败 - " + ex.Message);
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

        private static void CompareSheet(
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
                return;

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
        }
    }
}
