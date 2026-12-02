using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ExcelMerge;
using NetDiff;

/// <summary>
/// 验证 O9 的收益上限：用“每行只算一次哈希”的比较器重跑 DiffUtil.Diff，
/// 与 ExcelSheet.Diff（每次比较都重算整行哈希）对照。
/// 假设当前两侧无插入/删除列，列平移是空操作，可直接对比 seq。
/// 用法：DiffPerfProbe.exe src.xlsx dst.xlsx SheetName
/// </summary>
internal static class DiffPerfProbe
{
    private sealed class RefEq : IEqualityComparer<ExcelRow>
    {
        public bool Equals(ExcelRow x, ExcelRow y) { return ReferenceEquals(x, y); }
        public int GetHashCode(ExcelRow obj)
        {
            return System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj);
        }
    }

    private sealed class CachedComparer : IEqualityComparer<ExcelRow>    {
        private readonly Dictionary<ExcelRow, int> cache =
            new Dictionary<ExcelRow, int>(new RefEq());

        public long HashComputations;
        public long Compares;

        public int GetRowHash(ExcelRow row)
        {
            int hash;
            if (!cache.TryGetValue(row, out hash))
            {
                HashComputations++;
                hash = 7;
                for (var c = 0; c < row.CellCount; c++)
                    hash = hash * 13 + (row.GetValue(c) ?? string.Empty).GetHashCode();

                cache[row] = hash;
            }

            return hash;
        }

        public bool Equals(ExcelRow x, ExcelRow y)
        {
            Compares++;
            return GetRowHash(x) == GetRowHash(y);
        }

        public int GetHashCode(ExcelRow obj)
        {
            return GetRowHash(obj);
        }
    }

    private sealed class RawComparer : IEqualityComparer<ExcelRow>
    {
        public long Compares;

        private static int RowHash(ExcelRow row)
        {
            var hash = 7;
            for (var c = 0; c < row.CellCount; c++)
                hash = hash * 13 + (row.GetValue(c) ?? string.Empty).GetHashCode();

            return hash;
        }

        public bool Equals(ExcelRow x, ExcelRow y)
        {
            Compares++;
            return RowHash(x) == RowHash(y);
        }

        public int GetHashCode(ExcelRow obj)
        {
            return RowHash(obj);
        }
    }

    private static void Main(string[] args)
    {
        var config = new ExcelSheetReadConfig();
        bool usedStreaming;
        var src = ExcelWorkbook.CreateSheetStreaming(args[0], args[2], config, out usedStreaming);
        var dst = ExcelWorkbook.CreateSheetStreaming(args[1], args[2], config, out usedStreaming);

        Console.WriteLine("rows=" + src.Rows.Count + "/" + dst.Rows.Count);

        // 单次全量哈希成本（O9 的“一次算完”下限）
        var sw = Stopwatch.StartNew();
        long once = 0;
        foreach (var row in src.Rows.Values)
        {
            var h = 7;
            for (var c = 0; c < row.CellCount; c++)
                h = h * 13 + (row.GetValue(c) ?? string.Empty).GetHashCode();
            once += h & 1;
        }
        foreach (var row in dst.Rows.Values)
        {
            var h = 7;
            for (var c = 0; c < row.CellCount; c++)
                h = h * 13 + (row.GetValue(c) ?? string.Empty).GetHashCode();
            once += h & 1;
        }
        sw.Stop();
        Console.WriteLine("hash all rows once     " + sw.ElapsedMilliseconds + " ms  (seed=" + once + ")");

        var comparer = new CachedComparer();
        var option = new DiffOption<ExcelRow> { EqualityComparer = comparer };

        sw = Stopwatch.StartNew();
        var result = DiffUtil.Diff(src.Rows.Values, dst.Rows.Values, option);
        var ordered = DiffUtil.Order(result, DiffOrderType.LazyDeleteFirst);
        var arr = DiffUtil.OptimizeCaseDeletedFirst(ordered).ToArray();
        sw.Stop();

        Console.WriteLine("DiffUtil.Diff (cached) " + sw.ElapsedMilliseconds + " ms");
        Console.WriteLine("  compares=" + comparer.Compares +
                          "  rowHashes=" + comparer.HashComputations +
                          "  results=" + arr.Length);

        var naiveHashWork = comparer.Compares * 2L;
        Console.WriteLine("  raw comparer would compute ~" + naiveHashWork + " row hashes" +
                          " (" + (naiveHashWork / Math.Max(1, comparer.HashComputations)) + "x of cached)");

        // 模拟修复前的 RowComparer：每次相等判断都重算两边的整行哈希
        var raw = new RawComparer();
        var rawOption = new DiffOption<ExcelRow> { EqualityComparer = raw };

        sw = Stopwatch.StartNew();
        var rawResult = DiffUtil.Diff(src.Rows.Values, dst.Rows.Values, rawOption);
        var rawOrdered = DiffUtil.Order(rawResult, DiffOrderType.LazyDeleteFirst);
        var rawArr = DiffUtil.OptimizeCaseDeletedFirst(rawOrdered).ToArray();
        sw.Stop();

        Console.WriteLine("DiffUtil.Diff (raw)    " + sw.ElapsedMilliseconds + " ms  compares=" +
                          raw.Compares + "  results=" + rawArr.Length);
    }
}