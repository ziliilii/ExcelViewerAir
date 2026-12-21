using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using ExcelDataReader;

namespace ExcelViewer.Model;

/// <summary>
/// Excel 自己存的冻结窗格设置（sheetView/pane）：冻结的行数 / 列数。
///
/// 为什么用它来认表头：配表里「哪几行是表头」是编辑者自己冻出来的，
/// 这是 Excel 写进文件里的显式配置，比任何项目内的标记（GDE_* 之类）都通用 ——
/// 冻结 4 行就说明前 4 行是表头块，冻结 1 行就说明第一行是表头。
/// </summary>
public readonly record struct FreezePanes(int Rows, int Cols)
{
    public static readonly FreezePanes None = new(0, 0);

    public bool IsEmpty => Rows <= 0 && Cols <= 0;
}

/// <summary>工作簿加载器：xlsx / xls / xlsm / csv 只读解析，不修改源文件。</summary>
public static partial class WorkbookLoader
{
    private const string RelationshipNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static readonly XmlReaderSettings XmlSettings = new()
    {
        DtdProcessing = DtdProcessing.Ignore,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        CheckCharacters = false,
    };

    static WorkbookLoader()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public static bool IsSupported(string path)
    {
        var ext = Path.GetExtension(path);
        return ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".xlsm", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".xlsb", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".xls", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".csv", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>先只拿 sheet 名单，用于建标签页（避免为了列名解析一遍数据）。</summary>
    public static List<string> ReadSheetNames(string path)
    {
        if (Path.GetExtension(path).Equals(".csv", StringComparison.OrdinalIgnoreCase))
        {
            return new List<string> { Path.GetFileNameWithoutExtension(path) };
        }

        using var stream = OpenRead(path);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var names = new List<string>();
        do
        {
            names.Add(reader.Name ?? $"Sheet{names.Count + 1}");
        } while (reader.NextResult());

        return names.Count == 0 ? new List<string> { "Sheet1" } : names;
    }

    /// <summary>
    /// 读取指定序号的工作表。<paramref name="sheetIndex"/> 从 0 开始。
    /// 会在后台线程调用，不触碰 UI。
    /// </summary>
    public static Sheet LoadSheet(string path, int sheetIndex, StringPool pool, CancellationToken ct = default, bool includeComments = true)
    {
        var sw = Stopwatch.StartNew();
        Sheet sheet;
        if (Path.GetExtension(path).Equals(".csv", StringComparison.OrdinalIgnoreCase))
        {
            sheet = LoadCsv(path, pool, ct);
        }
        else
        {
            sheet = LoadExcelSheet(path, sheetIndex, pool, ct);
        }

        sheet.Finish();

        // 冻结窗格：Excel 里冻住的那几行/几列就是表头，冻结信息拿不到就按不冻结处理。
        // 至少留一行/一列可滚动，避免整表都被冻住导致滚动模型退化。
        var pane = ReadMetadata(path, sheetIndex, includeComments ? sheet : null, ct);
        sheet.FreezeRows = Math.Min(pane.Rows, Math.Max(0, sheet.RowCount - 1));
        sheet.FreezeCols = Math.Min(pane.Cols, Math.Max(0, sheet.ColCount - 1));

        sheet.LoadMs = sw.ElapsedMilliseconds;
        return sheet;
    }

    /// <summary>
    /// 读指定工作表的冻结窗格配置。只认 state="frozen" / "frozenSplit"（真冻结），
    /// "split"（可拖动的分割条）不算表头。xls / xlsb / csv 读不到，返回 <see cref="FreezePanes.None"/>。
    /// </summary>
    public static FreezePanes ReadFreezePanes(string path, int sheetIndex) =>
        ReadMetadata(path, sheetIndex, null, CancellationToken.None);

    private static FreezePanes ReadMetadata(string path, int index, Sheet? sheet, CancellationToken ct)
    {
        var pane = FreezePanes.None;
        var ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext == ".csv")
        {
            return pane;
        }

        try
        {
            using var stream = OpenRead(path);
            if (ext == ".xls")
            {
                if (sheet != null)
                {
                    BinaryComments.ReadXls(stream, sheet, ct);
                }
                return pane;
            }

            using var zip = new ZipArchive(stream, ZipArchiveMode.Read);
            var binary = ext == ".xlsb";
            var workbook = binary ? "xl/workbook.bin" : "xl/workbook.xml";
            var entry = FindEntry(zip, workbook);
            if (entry == null)
            {
                return pane;
            }

            var links = Relationships(zip, workbook);
            var id = binary ? BinaryComments.SheetId(entry, sheet?.Name, index, ct) : SheetId(entry, sheet?.Name, index);
            if (id == null || !links.TryGetValue(id, out var link))
            {
                return pane;
            }

            if (!binary)
            {
                pane = ReadPane(zip, link.Target);
            }
            if (sheet != null)
            {
                try
                {
                    ReadComments(zip, link.Target, links.Values, sheet, ct);
                }
                catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException)
                {
                    // 单独的批注部件损坏不应影响工作表中的公式。
                    Debug.WriteLine(ex);
                }
                if (FindEntry(zip, link.Target) is { } part)
                {
                    if (binary)
                    {
                        BinaryComments.ReadXlsbFormulas(part, sheet, ct);
                    }
                    else
                    {
                        ReadFormulas(part, sheet, ct);
                    }
                }
            }
        }
        catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException)
        {
            // 部分第三方导出器的批注或关系文件不完整，仍允许只读查看表格正文。
            Debug.WriteLine(ex);
        }

        return pane;
    }

    private static string? SheetId(ZipArchiveEntry entry, string? name, int index)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, XmlSettings);
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheet" &&
                (name == null ? index-- == 0 : reader.GetAttribute("name") == name))
            {
                return reader.GetAttribute("id", RelationshipNs) ?? reader.GetAttribute("r:id");
            }
        }
        return null;
    }

    /// <summary>只读到 &lt;sheetData&gt; 之前就停：sheetViews 在它前面，不用解压整张表。</summary>
    private static FreezePanes ReadPane(ZipArchive zip, string partName)
    {
        var entry = FindEntry(zip, partName);
        if (entry is null)
        {
            return FreezePanes.None;
        }

        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, XmlSettings);
        var rows = 0;
        var cols = 0;
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            if (reader.LocalName == "pane")
            {
                var state = reader.GetAttribute("state");
                if (state is "frozen" or "frozenSplit")
                {
                    cols = SplitCount(reader.GetAttribute("xSplit"));
                    rows = SplitCount(reader.GetAttribute("ySplit"));
                }
            }
            else if (reader.LocalName == "sheetData")
            {
                break;
            }
        }

        return new FreezePanes(rows, cols);
    }

    /// <summary>xSplit / ySplit 可能是 "4" 也可能是 "3.5"，一律向上取整。</summary>
    private static int SplitCount(string? raw) =>
        double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v > 0
            ? (int)Math.Ceiling(v)
            : 0;

    private static ZipArchiveEntry? FindEntry(ZipArchive zip, string name)
    {
        foreach (var entry in zip.Entries)
        {
            if (string.Equals(entry.FullName, name, StringComparison.OrdinalIgnoreCase))
            {
                return entry;
            }
        }

        return null;
    }

    private static Sheet LoadExcelSheet(string path, int sheetIndex, StringPool pool, CancellationToken ct)
    {
        using var stream = OpenRead(path);
        using var reader = ExcelReaderFactory.CreateReader(stream);

        var index = 0;
        while (index < sheetIndex && reader.NextResult())
        {
            index++;
        }

        if (index != sheetIndex)
        {
            throw new InvalidOperationException($"工作表序号 {sheetIndex} 不存在。");
        }

        var name = reader.Name ?? $"Sheet{sheetIndex + 1}";
        var sheet = new Sheet(name, pool);

        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            sheet.BeginRow();
            var n = reader.FieldCount;
            for (var c = 0; c < n; c++)
            {
                if (reader.IsDBNull(c))
                {
                    sheet.AddCell(null);
                    continue;
                }

                // 日期列整体是 DateTime，混排列要逐格判类型，这里只做一次 GetFieldType
                var type = reader.GetFieldType(c);
                if (type == typeof(DateTime))
                {
                    sheet.AddCell(FormatDate(reader.GetDateTime(c)));
                    continue;
                }
                var value = reader.GetValue(c);
                if (value is string raw && raw.AsSpan().ContainsAny('\r', '\n'))
                {
                    sheet.AddMultilineCell(raw.Trim());
                }
                else
                {
                    sheet.AddCell(FormatValue(value, out _));
                }
            }

            sheet.EndRow();
        }

        return sheet;
    }

    private static Sheet LoadCsv(string path, StringPool pool, CancellationToken ct)
    {
        var sheet = new Sheet(Path.GetFileNameWithoutExtension(path), pool);

        // 编码探测：有 BOM 按 BOM，否则按 UTF-8 严格解码，失败再退回 GBK。
        using var stream = OpenRead(path);
        using var reader = new StreamReader(stream, DetectEncoding(stream), detectEncodingFromByteOrderMarks: true);

        var parser = new CsvParser();
        string? line;
        while ((line = reader.ReadLine()) is not null)
        {
            ct.ThrowIfCancellationRequested();
            sheet.BeginRow();
            parser.Parse(line, sheet);
            sheet.EndRow();
        }

        return sheet;
    }

    private static Encoding DetectEncoding(Stream stream)
    {
        Span<byte> head = stackalloc byte[3];
        var read = stream.Read(head);
        stream.Seek(-read, SeekOrigin.Current);
        if (read >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF)
        {
            return new UTF8Encoding(true);
        }

        if (read >= 2 && head[0] == 0xFF && head[1] == 0xFE)
        {
            return Encoding.Unicode;
        }

        if (read >= 2 && head[0] == 0xFE && head[1] == 0xFF)
        {
            return Encoding.BigEndianUnicode;
        }

        return new UTF8Encoding(false);
    }

    private static FileStream OpenRead(string path) =>
        new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16, FileOptions.SequentialScan);

    private static string FormatDate(DateTime dt) => dt.TimeOfDay == TimeSpan.Zero
        ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
        : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);

    /// <summary>把单元格值转成显示文本。数字用最短往返表示，避免 1.0000000000000002 之类噪声。</summary>
    public static string FormatValue(object? value, out bool isNumeric)
    {
        switch (value)
        {
            case null:
                isNumeric = false;
                return string.Empty;
            case string s:
                isNumeric = false;
                return DisplayWidth.Flatten(s.Trim());
            case double d:
                isNumeric = true;
                return FormatDouble(d);
            case float f:
                isNumeric = true;
                return FormatDouble(f);
            case decimal m:
                isNumeric = true;
                return m.ToString(CultureInfo.InvariantCulture);
            case int or long or short or byte or sbyte or uint or ulong or ushort:
                isNumeric = true;
                return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
            case bool b:
                isNumeric = false;
                return b ? "TRUE" : "FALSE";
            case DateTime dt:
                isNumeric = false;
                return FormatDate(dt);
            case TimeSpan ts:
                isNumeric = false;
                return ts.ToString();
            default:
                isNumeric = false;
                return DisplayWidth.Flatten(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
        }
    }

    private static string FormatDouble(double d)
    {
        if (double.IsNaN(d) || double.IsInfinity(d))
        {
            return d.ToString(CultureInfo.InvariantCulture);
        }

        // 整数用定点输出，避免出现 1E+06 这种表格里很别扭的写法
        if (d == Math.Floor(d) && Math.Abs(d) < 1e15)
        {
            return ((long)d).ToString(CultureInfo.InvariantCulture);
        }

        return d.ToString("R", CultureInfo.InvariantCulture);
    }
}

/// <summary>最小 RFC4180 CSV 解析器（支持引号包裹、双引号转义、字段内换行由调用方保证单行）。</summary>
internal sealed class CsvParser
{
    private readonly StringBuilder _field = new(64);

    public void Parse(string line, Sheet sheet)
    {
        _field.Clear();
        var inQuotes = false;
        for (var i = 0; i < line.Length; i++)
        {
            var ch = line[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        _field.Append('"');
                        i++;
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    _field.Append(ch);
                }
            }
            else if (ch == '"')
            {
                inQuotes = true;
            }
            else if (ch == ',')
            {
                sheet.AddCell(_field.ToString());
                _field.Clear();
            }
            else
            {
                _field.Append(ch);
            }
        }

        sheet.AddCell(_field.ToString());
    }
}
