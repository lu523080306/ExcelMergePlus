using System;
using System.IO;

namespace ExcelMerge.GUI.Models
{
    /// <summary>
    /// 判断某个文件是否可以作为合并写回目标。
    /// SVN/Git 等外部工具对比历史版本时，传来的往往是系统临时目录下的副本，
    /// 写回这些副本没有任何业务意义（工具一关就丢失），必须禁止。
    /// </summary>
    public static class MergeTargetPolicy
    {
        /// <summary>
        /// 是否为临时副本：位于系统临时目录，或是 SVN 的 .svn-base 基准文件。
        /// </summary>
        public static bool IsTemporaryCopy(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return false;

            string fullPath;
            try
            {
                fullPath = Path.GetFullPath(path);
            }
            catch
            {
                // 非法路径不在这里拦截，交给后续文件读写逻辑报错。
                return false;
            }

            foreach (var candidate in new[]
                     {
                         Path.GetTempPath(),
                         Environment.GetEnvironmentVariable("TEMP"),
                         Environment.GetEnvironmentVariable("TMP"),
                     })
            {
                var tempRoot = NormalizeDirectory(candidate);
                if (tempRoot != null &&
                    fullPath.StartsWith(tempRoot, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            var fileName = Path.GetFileName(fullPath);
            return !string.IsNullOrEmpty(fileName) &&
                   fileName.EndsWith(".svn-base", StringComparison.OrdinalIgnoreCase);
        }

        private static string NormalizeDirectory(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return null;

            try
            {
                var fullPath = Path.GetFullPath(path);
                if (!fullPath.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal))
                    fullPath += Path.DirectorySeparatorChar;
                return fullPath;
            }
            catch
            {
                return null;
            }
        }
    }
}
