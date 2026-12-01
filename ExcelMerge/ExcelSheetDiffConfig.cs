using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelMerge
{
    public class ExcelSheetDiffConfig
    {
        public int SrcSheetIndex { get; set; }
        public int DstSheetIndex { get; set; }
        public int SrcHeaderIndex { get; set; }
        public int DstHeaderIndex { get; set; }

        /// <summary>值比较时忽略大小写（默认 false，保持严格比较）。</summary>
        public bool IgnoreCase { get; set; }

        /// <summary>值比较时忽略首尾空白（默认 false，保持严格比较）。</summary>
        public bool IgnoreWhitespace { get; set; }
    }
}
