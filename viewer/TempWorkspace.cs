using System.IO;

namespace ExcelViewer;

/// <summary>
/// 查看器的临时工作区，放两类文件：
///
///   * 写回原文件前的自动备份（<see cref="BackupDir"/>）；
///   * SVN 外部 diff 需要的、带正确扩展名的临时副本（<see cref="SvnDiffDir"/>）。
///
/// 位于 %LOCALAPPDATA%\ExcelViewer\ 下（不是 TEMP），免得被系统清理掉；
/// 可用环境变量 EXCELVIEWER_WORKSPACE 覆盖（便携使用/测试用）。
/// </summary>
public static class TempWorkspace
{
    private const string RootName = "ExcelViewer";

    private const string WorkspaceEnvVar = "EXCELVIEWER_WORKSPACE";

    /// <summary>工作区根目录。</summary>
    public static string Root
    {
        get
        {
            var custom = Environment.GetEnvironmentVariable(WorkspaceEnvVar);
            var dir = !string.IsNullOrWhiteSpace(custom)
                ? custom
                : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), RootName);
            Directory.CreateDirectory(dir);
            return dir;
        }
    }

    /// <summary>写回前的自动备份目录。</summary>
    public static string BackupDir
    {
        get
        {
            var dir = Path.Combine(Root, "backup");
            Directory.CreateDirectory(dir);
            return dir;
        }
    }

    /// <summary>
    /// SVN 外部 diff 用的临时副本目录（`--diff-svn`）。
    /// svn 传进来的旧版本文件常常是 `.svn\pristine\XX\&lt;sha1&gt;.svn-base`，**没有扩展名**，
    /// 而查看器是按扩展名挑解析器的，所以要先按文件头嗅探格式、复制成带扩展名的副本。
    /// </summary>
    public static string SvnDiffDir
    {
        get
        {
            var dir = Path.Combine(Root, "svn-diff");
            Directory.CreateDirectory(dir);
            return dir;
        }
    }

    /// <summary>
    /// 清掉过期的临时副本。这些副本在查看器关掉后就没用了，但当时可能正被读取，
    /// 所以不在退出时删，而是每次新建副本前顺手清理几天前的。
    /// </summary>
    public static void CleanupSvnDiff(TimeSpan olderThan)
    {
        try
        {
            var root = SvnDiffDir;
            var deadline = DateTime.Now - olderThan;
            foreach (var dir in Directory.EnumerateDirectories(root))
            {
                try
                {
                    if (Directory.GetLastWriteTime(dir) < deadline)
                    {
                        Directory.Delete(dir, recursive: true);
                    }
                }
                catch (IOException)
                {
                    // 还在被别的查看器窗口读着，下次再说
                }
                catch (UnauthorizedAccessException)
                {
                }
            }
        }
        catch (IOException)
        {
        }
    }
}
