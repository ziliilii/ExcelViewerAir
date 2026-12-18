using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace ExcelViewer.Model;

public static partial class WorkbookLoader
{
    private readonly record struct Link(string Type, string Target);

    // 批注部件的编号和工作表序号没有对应关系，只跟随当前部件的内部关系。
    private static Dictionary<string, Link> Relationships(ZipArchive zip, string part)
    {
        var links = new Dictionary<string, Link>(StringComparer.Ordinal);
        var split = part.LastIndexOf('/') + 1;
        var entry = FindEntry(zip, part[..split] + "_rels/" + part[split..] + ".rels");
        if (entry == null)
        {
            return links;
        }

        var source = new Uri("https://package.invalid/" + part);
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, XmlSettings);
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship" ||
                reader.GetAttribute("TargetMode") == "External" || reader.GetAttribute("Id") is not { } id ||
                reader.GetAttribute("Target") is not { } raw || reader.GetAttribute("Type") is not { } type ||
                !Uri.TryCreate(source, raw.Replace('\\', '/'), out var target) || target.Host != source.Host)
            {
                continue;
            }

            links[id] = new Link(type[(type.LastIndexOf('/') + 1)..], Uri.UnescapeDataString(target.AbsolutePath[1..]));
        }
        return links;
    }

    private static void ReadComments(ZipArchive zip, string part, IEnumerable<Link> workbookLinks, Sheet sheet, CancellationToken ct)
    {
        var links = Relationships(zip, part);
        // Excel 也会为新式批注写入兼容提示。先读旧式备注，同一格有讨论时用真实对话替换提示。
        foreach (var link in links.Values.OrderBy(l => l.Type != "comments"))
        {
            if (link.Type is not ("comments" or "threadedComment" or "threadedComments") ||
                FindEntry(zip, link.Target) is not { } entry)
            {
                continue;
            }

            try
            {
                if (link.Type != "comments")
                {
                    var people = workbookLinks.FirstOrDefault(l => l.Type is "person" or "persons").Target;
                    ReadThreads(entry, FindEntry(zip, people ?? "xl/persons/person.xml"), sheet, ct);
                }
                else if (entry.Name.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
                {
                    BinaryComments.ReadXlsb(entry, sheet, ct);
                }
                else
                {
                    ReadNotes(entry, sheet, ct);
                }
            }
            catch (XmlException)
            {
                // 某个批注部件损坏时仍尝试同一张工作表的其他批注部件。
            }
        }
    }

    private static void ReadNotes(ZipArchiveEntry entry, Sheet sheet, CancellationToken ct)
    {
        var authors = new List<string>();
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, XmlSettings);
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName is not ("author" or "comment"))
            {
                continue;
            }

            using var subtree = reader.ReadSubtree();
            var element = XElement.Load(subtree, LoadOptions.PreserveWhitespace);
            if (element.Name.LocalName == "author")
            {
                authors.Add(element.Value);
                continue;
            }

            if (TryCell((string?)element.Attribute("ref"), out var cell))
            {
                var author = int.TryParse((string?)element.Attribute("authorId"), out var index)
                    ? authors.ElementAtOrDefault(index) : null;
                var text = string.Concat(element.Descendants().Where(e => e.Name.LocalName == "t" &&
                    e.Parent?.Name.LocalName is "r" or "text").Select(e => e.Value));
                sheet.SetComment(cell.Row, cell.Col, FormatComment(author, text));
            }
        }
    }

    private static void ReadThreads(ZipArchiveEntry entry, ZipArchiveEntry? people, Sheet sheet, CancellationToken ct)
    {
        var authors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (people != null)
        {
            using var input = people.Open();
            using var names = XmlReader.Create(input, XmlSettings);
            while (names.Read())
            {
                if (names.NodeType == XmlNodeType.Element && names.LocalName == "person" &&
                    names.GetAttribute("id") is { } id && names.GetAttribute("displayName") is { } name)
                {
                    authors[id] = name;
                }
            }
        }

        var threads = new Dictionary<(int Row, int Col), List<string>>();
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, XmlSettings);
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "threadedComment" ||
                !TryCell(reader.GetAttribute("ref"), out var cell))
            {
                continue;
            }

            var author = authors.GetValueOrDefault(reader.GetAttribute("personId") ?? "");
            var reply = reader.GetAttribute("parentId") != null;
            using var subtree = reader.ReadSubtree();
            var item = XElement.Load(subtree, LoadOptions.PreserveWhitespace);
            var text = item.Elements().FirstOrDefault(e => e.Name.LocalName == "text")?.Value;
            if (string.IsNullOrWhiteSpace(text))
            {
                continue;
            }
            if (!threads.TryGetValue(cell, out var messages))
            {
                threads[cell] = messages = [];
            }

            var message = FormatComment(author, text);
            if (reply)
            {
                messages.Add("↳ " + message);
            }
            else
            {
                messages.Insert(0, message);
            }
        }

        foreach (var (cell, messages) in threads)
        {
            sheet.SetComment(cell.Row, cell.Col, string.Join("\n\n", messages));
        }
    }

    internal static string FormatComment(string? author, string text)
    {
        text = text.ReplaceLineEndings("\n").Trim();
        author = author?.Trim();
        if (string.IsNullOrEmpty(author) || text.Length == 0 ||
            text.StartsWith(author + ":", StringComparison.Ordinal) || text.StartsWith(author + "：", StringComparison.Ordinal))
        {
            return text;
        }

        return $"{author}：{text}";
    }

    private static bool TryCell(string? address, out (int Row, int Col) cell)
    {
        cell = default;
        var span = address.AsSpan().TrimStart('$');
        var col = 0;
        while (!span.IsEmpty && char.IsAsciiLetter(span[0]))
        {
            col = col * 26 + char.ToUpperInvariant(span[0]) - 'A' + 1;
            if (col > 16384)
            {
                return false;
            }
            span = span[1..];
        }

        if (col == 0 || !int.TryParse(span.TrimStart('$'), NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            || row is < 1 or > 1048576)
        {
            return false;
        }

        cell = (row - 1, col - 1);
        return true;
    }
}
