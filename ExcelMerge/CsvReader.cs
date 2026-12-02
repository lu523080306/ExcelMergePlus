using System.IO;
using System.Collections.Generic;
using System.Text;

namespace ExcelMerge
{
    internal class CsvReader
    {
        internal static IEnumerable<ExcelRow> Read(string path)
        {
            using (var sr = new StreamReader(path, Encoding.UTF8))
            {
                var pool = new StringPool();
                var rowIndex = 0;
                while (!sr.EndOfStream)
                {
                    var fields = sr.ReadLine().Split(',');
                    var cells = new List<string>(fields.Length);
                    foreach (var field in fields)
                    {
                        var value = pool.Intern(field);
                        cells.Add(string.IsNullOrEmpty(value) ? null : value);
                    }

                    yield return ExcelRow.FromValues(rowIndex, rowIndex, cells);
                    rowIndex++;
                }
            }
        }
    }
}
