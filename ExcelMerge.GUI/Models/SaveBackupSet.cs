using System;
using System.Collections.Generic;
using System.IO;

namespace ExcelMerge.GUI.Models
{
    /// <summary>
    /// 多目标保存的回滚点：写入前备份所有目标文件，任一目标失败时整体还原，
    /// 避免“第一个文件写成功、第二个失败”留下半套结果。只处理普通文件。
    /// </summary>
    public sealed class SaveBackupSet
    {
        private readonly List<KeyValuePair<string, string>> backups =
            new List<KeyValuePair<string, string>>();

        public int Count
        {
            get { return backups.Count; }
        }

        public bool Create(IEnumerable<string> targetFiles, out string error)
        {
            error = null;
            Delete();

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var target in targetFiles)
            {
                if (string.IsNullOrEmpty(target) || !File.Exists(target))
                    continue;

                if (!seen.Add(target))
                    continue;

                var backup = Path.Combine(
                    Path.GetTempPath(), "em_bak_" + Guid.NewGuid().ToString("N"));

                try
                {
                    File.Copy(target, backup, true);
                    backups.Add(new KeyValuePair<string, string>(target, backup));
                }
                catch (Exception ex)
                {
                    error = string.Format(Properties.Resources.Msg_SaveBackupFailed, target, ex.Message);
                    Delete();
                    return false;
                }
            }

            return true;
        }

        /// <summary>把备份复制回原路径；返回失败的项（供提示）。</summary>
        public List<string> Restore()
        {
            var errors = new List<string>();

            foreach (var pair in backups)
            {
                try
                {
                    File.Copy(pair.Value, pair.Key, true);
                }
                catch (Exception ex)
                {
                    errors.Add(pair.Key + "：" + ex.Message);
                }
            }

            return errors;
        }

        public void Delete()
        {
            foreach (var pair in backups)
            {
                try
                {
                    if (File.Exists(pair.Value))
                        File.Delete(pair.Value);
                }
                catch
                {
                }
            }

            backups.Clear();
        }
    }
}