using System;
using System.Collections.Generic;

namespace ExcelMerge.GUI.Utilities
{
    internal static class EnumerableExtensions
    {
        /// <summary>
        /// 按 predicate 把连续元素切成若干段；predicate 收到当前段和下一个元素。
        /// </summary>
        public static IEnumerable<IEnumerable<T>> SplitByRegularity<T>(
            this IEnumerable<T> source, Func<List<T>, T, bool> predicate)
        {
            var items = new List<T>();
            foreach (var item in source)
            {
                if (items.Count > 0 && !predicate(items, item))
                {
                    yield return items;
                    items = new List<T>();
                }

                items.Add(item);
            }

            if (items.Count > 0)
                yield return items;
        }
    }
}
