using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;

namespace ExcelMerge
{
    /// <summary>
    /// 保存写盘后：若目标与对侧文件的内容等价，直接用对侧原始字节覆盖目标。
    ///
    /// 不依赖版本控制命令。用于“右边和左边内容一样时，文件字节也完全一样”，
    /// 这样 SVN/Git 等按字节比较的工具不会因为 NPOI 重写整包而报“已修改”。
    /// </summary>
    public static class WorkbookFileMirror
    {
        /// <summary>
        /// 内容等价时把 peerPath 的字节原子地覆盖到 targetPath。
        /// 返回 true 表示已覆盖；内容不等价返回 false 且 error 为 null；
        /// 比较或覆盖过程出错返回 false 并设置 error。
        /// </summary>
        public static bool TryMirrorIfEquivalent(
            string targetPath,
            string peerPath,
            IEnumerable<string> prioritySheets,
            out string error)
        {
            error = null;

            if (string.IsNullOrEmpty(targetPath) || string.IsNullOrEmpty(peerPath) ||
                string.Equals(targetPath, peerPath, StringComparison.OrdinalIgnoreCase))
                return false;

            if (!File.Exists(targetPath) || !File.Exists(peerPath))
                return false;

            try
            {
                // 严格按物理位置比较值和行列结构，不套用表头/裁剪设置。
                var compare = WorkbookValueComparer.Compare(
                    targetPath,
                    peerPath,
                    new ExcelSheetDiffConfig { SrcHeaderIndex = -1, DstHeaderIndex = -1 },
                    new ExcelSheetReadConfig(),
                    null,
                    stopOnFirstDifference: true,
                    prioritySheets: prioritySheets,
                    maxDegreeOfParallelism: 2);

                if (compare == null || !compare.IsIdentical)
                    return false;
            }
            catch (Exception ex)
            {
                error = "内容比较失败：" + ex.Message;
                return false;
            }

            return TryCopyBytes(peerPath, targetPath, out error);
        }

        /// <summary>兼容旧签名（无优先 sheet）。</summary>
        public static bool TryMirrorIfEquivalent(string targetPath, string peerPath, out string error)
        {
            return TryMirrorIfEquivalent(targetPath, peerPath, null, out error);
        }

        /// <summary>
        /// 先复制到目标同目录的临时文件，再 File.Replace 原子替换；
        /// 失败时目标保持原样，不会出现写了一半的 xlsx。
        /// </summary>
        private static bool TryCopyBytes(string source, string target, out string error)
        {
            error = null;
            var temp = target + ".emmirror";
            var backup = target + ".emmirror.bak";

            try
            {
                Exception last = null;
                for (var attempt = 0; attempt < 10; attempt++)
                {
                    try
                    {
                        // 属性必须以目标本身为准：SVN 传给外部 diff 的历史副本是只读的，
                        // File.Copy 会把只读位复制到 temp，File.Replace 又让目标完整继承 temp 的属性，
                        // 结果“内容已和 BASE 一致、文件却变成只读”。
                        var targetAttributes = File.GetAttributes(target);

                        File.Copy(source, temp, true);
                        File.SetAttributes(temp, targetAttributes);
                        File.Replace(temp, target, backup, true);
                        return true;
                    }
                    catch (Exception ex)
                    {
                        // TortoiseSVN 等进程可能短暂持有文件句柄；重试几次即可。
                        last = ex;
                        Thread.Sleep(100);
                    }
                }

                error = "覆盖对侧字节失败：" + (last == null ? "未知错误" : last.Message);
                return false;
            }
            finally
            {
                Delete(temp);
                Delete(backup);
            }
        }

        private static void Delete(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                    File.Delete(path);
            }
            catch
            {
            }
        }
    }
}
