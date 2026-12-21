using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml;

namespace ExcelViewer.Model;

public static partial class WorkbookLoader
{
    // 只读取工作表中实际存在的 f 节点，不执行公式、宏或外部链接。
    private static void ReadFormulas(ZipArchiveEntry part, Sheet sheet, CancellationToken ct)
    {
        using var input = part.Open();
        using var xml = XmlReader.Create(input, XmlSettings);
        var masters = new Dictionary<string, (int Row, int Col, string Text)>();
        var pending = new List<(int Row, int Col, string Id)>();
        int row = -1, col = -1;
        string? type = null, expression = null, sharedId = null, raw = null;
        var inData = false;
        var cellDepth = -1;
        while (xml.Read())
        {
            if (xml.NodeType == XmlNodeType.EndElement)
            {
                if (xml.LocalName == "sheetData")
                {
                    break;
                }
                if (xml.Depth != cellDepth || xml.LocalName != "c")
                {
                    continue;
                }
                cellDepth = -1;
                if (expression == null)
                {
                    continue;
                }

                // 错误值在主读取器中可能是 null。空字符串结果与完全没有缓存分开处理。
                var value = sheet.GetValueText(row, col);
                string? cached = type switch
                {
                    "str" or "e" => raw,
                    _ when string.IsNullOrEmpty(raw) => null,
                    _ => value.Length > 0 ? value : raw,
                };
                if (sharedId != null)
                {
                    if (expression.Length != 0)
                    {
                        masters[sharedId] = (row, col, expression);
                    }
                    else if (masters.TryGetValue(sharedId, out var master))
                    {
                        expression = TranslateShared(master.Text, row - master.Row, col - master.Col);
                    }
                    else
                    {
                        pending.Add((row, col, sharedId));
                    }
                }
                sheet.SetFormula(row, col, expression, cached);
                continue;
            }

            if (xml.NodeType != XmlNodeType.Element)
            {
                continue;
            }
            if (!inData)
            {
                inData = xml.LocalName == "sheetData";
                continue;
            }

            switch (xml.LocalName)
            {
                case "row":
                    ct.ThrowIfCancellationRequested();
                    row = int.TryParse(xml.GetAttribute("r"), out var n) ? n - 1 : row + 1;
                    col = -1;
                    break;
                case "c":
                    col++;
                    if (TryCell(xml.GetAttribute("r"), out var address))
                    {
                        (row, col) = address;
                    }
                    type = xml.GetAttribute("t");
                    expression = sharedId = raw = null;
                    cellDepth = xml.IsEmptyElement ? -1 : xml.Depth;
                    break;
                case "f" when cellDepth >= 0 && xml.Depth == cellDepth + 1:
                    sharedId = xml.GetAttribute("t") == "shared" ? xml.GetAttribute("si") : null;
                    expression = xml.IsEmptyElement ? "" : xml.ReadString();
                    break;
                case "v" when expression != null && xml.Depth == cellDepth + 1:
                    raw = xml.IsEmptyElement ? "" : xml.ReadString();
                    break;
            }
        }

        foreach (var (r, c, id) in pending)
        {
            ct.ThrowIfCancellationRequested();
            if (masters.TryGetValue(id, out var master))
            {
                sheet.SetFormula(r, c, TranslateShared(master.Text, r - master.Row, c - master.Col),
                    sheet.GetFormula(r, c)?.Cached);
            }
        }
    }

    // 共享公式只在首格保存原文。跳过文本常量、工作表名、结构化引用和函数名。
    private static readonly Regex SharedTokens = new(
        """
        "(?:""|[^"])*"|'(?:''|[^'])*'|\[[^\]]*\]|(?<![\w.$])(?:(?<col>\$?[a-zA-Z]{1,3})(?<row>\$?[1-9][0-9]{0,6})|(?<cols>\$?[a-zA-Z]{1,3}:\$?[a-zA-Z]{1,3})|(?<rows>\$?[1-9][0-9]{0,6}:\$?[1-9][0-9]{0,6}))(?![\w.!$\(])
        """, RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private static string TranslateShared(string text, int dr, int dc)
    {
        string Shift(string part, bool column)
        {
            if (part.StartsWith('$'))
            {
                return part;
            }
            var n = 0;
            if (column)
            {
                foreach (var ch in part)
                {
                    n = n * 26 + char.ToUpperInvariant(ch) - 'A' + 1;
                }
            }
            else
            {
                n = int.Parse(part, CultureInfo.InvariantCulture);
            }
            var limit = column ? 16384 : 1048576;
            if (n > limit)
            {
                return part;
            }
            n += column ? dc : dr;
            if (n < 1 || n > limit)
            {
                return "#REF!";
            }
            if (!column)
            {
                return n.ToString(CultureInfo.InvariantCulture);
            }
            var letters = "";
            while (n > 0)
            {
                n--;
                letters = (char)('A' + n % 26) + letters;
                n /= 26;
            }
            return letters;
        }

        return SharedTokens.Replace(text, m =>
        {
            if (m.Groups["col"].Success)
            {
                if (!TryCell(m.Value, out _))
                {
                    return m.Value;
                }
                var col = Shift(m.Groups["col"].Value, true);
                var row = Shift(m.Groups["row"].Value, false);
                return col == "#REF!" || row == "#REF!" ? "#REF!" : col + row;
            }
            var columns = m.Groups["cols"].Success;
            if (columns || m.Groups["rows"].Success)
            {
                var parts = m.Value.Split(':');
                return Shift(parts[0], columns) + ":" + Shift(parts[1], columns);
            }
            return m.Value;
        });
    }
}
