using System.IO;
using System.Text.Json;
using ExcelViewer.Model;

namespace ExcelViewer;

/// <summary>
/// 命令行里「无界面比对」的结果输出（<c>--diff-json</c>）。
/// </summary>
public static class DiffJsonOutput
{
    /// <summary>
    /// 无界面比对：把结果输出成 JSON，供脚本判断"到底有没有改动"。
    /// 因为这是 WinExe，stdout 在有些启动方式下拿不到，所以支持 --out= 写文件。
    /// 退出码 1 表示有改动，0 表示一致，2 表示出错。
    /// </summary>
    public static int DumpJson(string oldPath, string newPath, string? outPath = null)
    {
        string json;
        int exitCode;
        try
        {
            var report = DiffService.Compare(oldPath, newPath);
            json = JsonSerializer.Serialize(
                new
                {
                    hasChanges = report.HasChanges,
                    summary = report.Summary,
                    totalChangedCells = report.TotalChangedCells,
                    totalAddedRows = report.TotalAddedRows,
                    totalRemovedRows = report.TotalRemovedRows,
                    elapsedMs = report.ElapsedMs,
                    addedSheets = report.AddedSheets,
                    removedSheets = report.RemovedSheets,
                    sheets = report.Sheets.Where(s => s.HasChanges).Select(s => new
                    {
                        name = s.SheetName,
                        summary = s.ChangeSummary,
                        changes = s.ChangedCellCount,
                        addedRows = s.AddedRowCount,
                        removedRows = s.RemovedRowCount,
                        oldRows = s.OldRowCount,
                        newRows = s.NewRowCount,
                        addedColumns = s.AddedColumns,
                        removedColumns = s.RemovedColumns,
                        sample = s.Rows.Take(30).Select(r => new
                        {
                            kind = r.KindText,
                            row = r.DisplayRow + 1,
                            key = r.Key,
                            col = r.Kind == RowChangeKind.Modified && r.Cells.Count > 0 ? r.Cells[0].Col : -1,
                            oldValue = r.Kind == RowChangeKind.Modified ? string.Join(" | ", r.Cells.Select(c => c.OldValue)) : r.RowText,
                            newValue = r.Kind == RowChangeKind.Modified ? string.Join(" | ", r.Cells.Select(c => c.NewValue)) : string.Empty,
                        }),
                    }),
                },
                new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
                });

            exitCode = report.HasChanges ? 1 : 0;
        }
        catch (Exception ex)
        {
            json = "{\"error\":\"" + ex.Message.Replace("\"", "'") + "\"}";
            exitCode = 2;
        }

        if (!string.IsNullOrEmpty(outPath))
        {
            File.WriteAllText(outPath, json, new System.Text.UTF8Encoding(false));
        }

        try
        {
            Console.WriteLine(json);
        }
        catch (Exception)
        {
            // 无控制台时忽略
        }

        return exitCode;
    }
}
