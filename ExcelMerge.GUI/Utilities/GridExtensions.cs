using System.Windows;
using System.Windows.Controls;

namespace ExcelMerge.GUI.Utilities
{
    internal static class GridExtensions
    {
        /// <summary>返回纵向坐标 point.Y 所在的 RowDefinition 序号；越界返回 null。</summary>
        public static int? GetRow(this Grid grid, Point point)
        {
            if (point.Y < 0)
                return null;

            var offset = 0.0;
            var index = 0;
            foreach (var row in grid.RowDefinitions)
            {
                offset += row.Height.IsAbsolute ? row.Height.Value : row.ActualHeight;
                if (point.Y < offset)
                    return index;

                index++;
            }

            return null;
        }

        /// <summary>返回横向坐标 point.X 所在的 ColumnDefinition 序号；越界返回 null。</summary>
        public static int? GetColumn(this Grid grid, Point point)
        {
            if (point.X < 0)
                return null;

            var offset = 0.0;
            var index = 0;
            foreach (var column in grid.ColumnDefinitions)
            {
                offset += column.Width.IsAbsolute ? column.Width.Value : column.ActualWidth;
                if (point.X < offset)
                    return index;

                index++;
            }

            return null;
        }
    }
}
