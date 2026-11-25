using System;
using System.IO;
using NPOI.OpenXml4Net.OPC;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace ExcelMerge
{
    /// <summary>
    /// 以“绝不回写”的方式打开工作簿。
    ///
    /// NPOI 的 OPCPackage 默认以 READ_WRITE 打开，底层是 SharpZipLib 的 Update 模式 ZipFile；
    /// 关闭时会把整个包重新压缩写回原文件。哪怕一个格都没动，xlsx 的字节（压缩方式、
    /// 共享字符串、样式表、docProps 时间戳等）也全都会变，SVN 这类按字节比较的版本控制
    /// 就会把文件标成“已修改”，而用本工具 diff 又是“无差异”。
    ///
    /// 因此凡是“读”的场景（diff、取 Sheet 名、取值、内容核对）一律走只读包。
    /// 只有真正要保存的 ExcelWriteTarget 才需要可写打开。
    /// </summary>
    internal static class WorkbookFileOpener
    {
        /// <summary>是否为 OOXML 包（xlsx/xlsm/xltx/xltm）。</summary>
        public static bool IsOpenXml(string path)
        {
            var extension = Path.GetExtension(path);
            if (string.IsNullOrEmpty(extension))
                return false;

            extension = extension.ToLowerInvariant();
            return extension == ".xlsx" || extension == ".xlsm" ||
                   extension == ".xltx" || extension == ".xltm";
        }

        /// <summary>
        /// 只读打开工作簿；关闭后不会改动磁盘上的文件字节。
        /// 非标准包/旧格式回退到内存副本（同样保证不回写）。
        /// </summary>
        public static IWorkbook OpenReadOnly(string path)
        {
            if (IsOpenXml(path))
            {
                try
                {
                    var package = OPCPackage.Open(path, PackageAccess.READ);
                    return new XSSFWorkbook(package);
                }
                catch
                {
                    // 非标准 OOXML/损坏的中央目录 → 退到内存副本，仍然不写磁盘。
                }
            }

            // 用内存副本：即使底层是 xlsx，关闭时也只会写进内存流，不会碰原文件。
            return WorkbookFactory.Create(new MemoryStream(File.ReadAllBytes(path), false));
        }
    }
}