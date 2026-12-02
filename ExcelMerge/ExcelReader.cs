using System.Collections.Generic;
using NPOI.SS.UserModel;

namespace ExcelMerge
{
    internal class ExcelReader
    {
        internal static IEnumerable<ExcelRow> Read(ISheet sheet)
        {
            var pool = new StringPool();
            var actualRowIndex = 0;
            for (int rowIndex = 0; rowIndex <= sheet.LastRowNum; rowIndex++)
            {
                var row = sheet.GetRow(rowIndex);
                if (row == null)
                {
                    // 中间的空行（null 行）也必须保留：否则模型行号被压缩，
                    // 后面的数据会顶到空行位置，与 Excel 行号及另一侧 diff 行整体错位。
                    // 物理行号仍记在 OriginalRowIndex，写回时用它定位。
                    yield return ExcelRow.FromValues(actualRowIndex++, rowIndex, new List<string>());
                    continue;
                }

                // 值模型：只保存 string，空值保留 null，不再为每格创建 ExcelCell。
                var cells = new List<string>(row.LastCellNum);
                for (int columnIndex = 0; columnIndex < row.LastCellNum; columnIndex++)
                {
                    var cell = row.GetCell(columnIndex);
                    var stringValue = pool.Intern(ExcelUtility.GetCellStringValue(cell));

                    cells.Add(string.IsNullOrEmpty(stringValue) ? null : stringValue);
                }

                yield return ExcelRow.FromValues(actualRowIndex++, rowIndex, cells);
            }
        }
    }
}
