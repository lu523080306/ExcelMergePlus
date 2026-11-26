using System;
using System.IO;
using System.Text.RegularExpressions;

namespace ExcelMerge.GUI.Models
{
    /// <summary>
    /// 判断某个文件是否可以作为合并写回目标。
    /// SVN 等外部工具对比历史版本时，会把历史版本写成临时副本再传给本工具；
    /// 写回这些副本没有任何业务意义（工具一关就丢失），必须禁止。
    ///
    /// 只按 TortoiseSVN 生成的文件名识别，不看所在目录：
    ///   xxx.xlsx-rev405746.svn000.tmp.xlsx   对比两个具体版本
    ///   xxx.xlsx-revBASE.svn00d.tmp.xlsx     对比 BASE 与工作副本（-s %base -d %mine 的实际传参）
    ///   xxx.xlsx.svn000.tmp.xlsx             不带 rev 的副本
    /// 注意：rev 后面可能是版本号，也可能是 BASE/HEAD 等修订关键字；
    /// svn 后面的编号是十六进制（svn000、svn00b、svn00d），不能用 \d 匹配。
    /// 普通文件即使放在临时目录，也按工作副本处理。
    /// </summary>
    public static class MergeTargetPolicy
    {
        private static readonly Regex SvnTemporaryNamePattern = new Regex(
            @"(?:-rev(?:BASE|HEAD|COMMITTED|PREV|\d+))?\.svn[0-9a-f]+\.tmp\.",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 是否为 SVN 外部 diff 传入的历史副本（只看文件名，不看所在目录）。
        /// </summary>
        public static bool IsSvnTemporaryCopy(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return false;

            string fileName;
            try
            {
                fileName = Path.GetFileName(path);
            }
            catch
            {
                return false;
            }

            return !string.IsNullOrEmpty(fileName) &&
                   SvnTemporaryNamePattern.IsMatch(fileName);
        }
    }
}
