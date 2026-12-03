using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace ExcelMerge.GUI.Utilities
{
    internal static class PanelExtensions
    {
        public static int ClearChildren<T>(this Panel panel) where T : UIElement
        {
            return ClearChildren<T>(panel, Enumerable.Empty<UIElement>());
        }

        /// <summary>
        /// 移除 panel 中类型恰为 T 的子元素，ignoreElements 中的元素保留；返回移除数量。
        /// </summary>
        public static int ClearChildren<T>(this Panel panel, IEnumerable<UIElement> ignoreElements) where T : UIElement
        {
            var ignored = ignoreElements ?? Enumerable.Empty<UIElement>();
            var removed = 0;

            for (var i = panel.Children.Count - 1; i >= 0; i--)
            {
                var child = panel.Children[i];
                if (child.GetType() == typeof(T) && !ignored.Contains(child))
                {
                    panel.Children.Remove(child);
                    removed++;
                }
            }

            return removed;
        }
    }
}
