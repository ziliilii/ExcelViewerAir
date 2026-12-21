using System.Buffers.Binary;
using System.IO;
using System.IO.Compression;
using System.Text;
using OpenMcdf;

namespace ExcelViewer.Model;

/// <summary>补读 XLSB 与 BIFF8 中的批注和公式，表格正文仍由 ExcelDataReader 读取。</summary>
internal static partial class BinaryComments
{
    public static string? SheetId(ZipArchiveEntry entry, string? name, int index, CancellationToken ct)
    {
        foreach (var (kind, data) in Records(entry, ct))
        {
            if (kind != 156) // BrtBundleSh
            {
                continue;
            }

            var id = WideString(data.AsSpan(8));
            var title = WideString(data.AsSpan(12 + id.Length * 2));
            if (name == null ? index-- == 0 : name == title)
            {
                return id;
            }
        }
        return null;
    }

    public static void ReadXlsb(ZipArchiveEntry entry, Sheet sheet, CancellationToken ct)
    {
        var authors = new List<string>();
        var row = -1;
        var col = -1;
        string? author = null;
        foreach (var (kind, data) in Records(entry, ct))
        {
            switch (kind)
            {
                case 632: // BrtCommentAuthor
                    authors.Add(WideString(data));
                    break;
                case 635: // BrtBeginComment: iauthor + UncheckedRfX
                    author = authors.ElementAtOrDefault(BinaryPrimitives.ReadInt32LittleEndian(data));
                    row = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(4));
                    col = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(12));
                    break;
                case 637: // BrtCommentText: RichStr 的首字节是格式标记
                    sheet.SetComment(row, col, WorkbookLoader.FormatComment(author, WideString(data.AsSpan(1))));
                    break;
                case 636: // BrtEndComment
                    row = col = -1;
                    break;
            }
        }
    }

    private static string WideString(ReadOnlySpan<byte> data)
    {
        var length = BinaryPrimitives.ReadInt32LittleEndian(data);
        return Encoding.Unicode.GetString(data.Slice(4, checked(length * 2)));
    }

    private static IEnumerable<(int Kind, byte[] Data)> Records(ZipArchiveEntry entry, CancellationToken ct)
    {
        using var reader = new BinaryReader(new BufferedStream(entry.Open()));
        int first;
        while ((first = reader.BaseStream.ReadByte()) >= 0)
        {
            ct.ThrowIfCancellationRequested();
            var kind = first < 128 ? first : (first & 127) | (reader.ReadByte() << 7);
            var length = reader.Read7BitEncodedInt();
            if ((uint)length > 16 * 1024 * 1024)
            {
                throw new InvalidDataException("XLSB 记录长度异常");
            }

            yield return (kind, reader.ReadBytes(length));
        }
    }

    // BIFF8 的 Note 只给出位置、作者和对象编号，正文在同编号 Obj 后的 TxO / Continue 记录里。
    public static void ReadXls(Stream input, Sheet sheet, CancellationToken ct)
    {
        using var storage = RootStorage.Open(input);
        using var reader = new BinaryReader(new BufferedStream(storage.OpenStream("Workbook"), 65536));
        var stream = reader.BaseStream;
        var onSheet = false;
        var nested = 0;
        var objectId = -1;
        var textById = new Dictionary<int, string>();
        while (stream.Position + 4 <= stream.Length)
        {
            ct.ThrowIfCancellationRequested();
            var kind = reader.ReadUInt16();
            var size = reader.ReadUInt16();
            var end = stream.Position + size;
            if (end > stream.Length)
            {
                break;
            }

            if (!onSheet && kind == 0x0085 && size >= 8) // BoundSheet8
            {
                var offset = reader.ReadUInt32();
                reader.ReadUInt16();
                if (ReadCharacters(reader, reader.ReadByte()) == sheet.Name && offset >= end && offset < stream.Length)
                {
                    stream.Position = offset;
                    onSheet = true;
                    continue;
                }
            }
            else if (onSheet && kind == 0x0809) // BOF，嵌入图表可能有自己的子流
            {
                nested++;
            }
            else if (kind == 0x000A && --nested <= 0) // EOF
            {
                break;
            }
            else if (nested == 1 && kind == 0x0006 && size >= 22) // Formula
            {
                ReadXlsFormula(reader.ReadBytes(size), sheet);
            }
            else if (nested == 1 && kind == 0x005D && size >= 8) // Obj / FtCmo
            {
                reader.ReadUInt32();
                objectId = reader.ReadUInt16() == 0x19 ? reader.ReadUInt16() : -1;
            }
            else if (nested == 1 && kind == 0x01B6 && size >= 12 && objectId >= 0) // TxO
            {
                stream.Position += 10;
                var count = reader.ReadUInt16();
                stream.Position = end;
                var text = new StringBuilder(count);
                while (text.Length < count && stream.Position + 4 <= stream.Length)
                {
                    if (reader.ReadUInt16() != 0x003C) // Continue
                    {
                        stream.Position -= 2;
                        break;
                    }
                    var bytes = reader.ReadUInt16();
                    if (bytes < 2)
                    {
                        return;
                    }
                    var encoding = ReadEncoding(reader);
                    var chunk = reader.ReadBytes(bytes - 1);
                    text.Append(encoding.GetString(chunk));
                }

                textById[objectId] = text.ToString();
                objectId = -1;
                continue;
            }
            else if (nested == 1 && kind == 0x001C && size >= 11) // Note
            {
                var row = reader.ReadUInt16();
                var col = reader.ReadUInt16();
                reader.ReadUInt16();
                var id = reader.ReadUInt16();
                var author = ReadCharacters(reader, reader.ReadUInt16());
                if (textById.TryGetValue(id, out var text))
                {
                    sheet.SetComment(row, col, WorkbookLoader.FormatComment(author, text));
                }
            }

            stream.Position = end;
        }
    }

    private static Encoding ReadEncoding(BinaryReader reader) =>
        (reader.ReadByte() & 1) == 0 ? Encoding.Latin1 : Encoding.Unicode;

    private static string ReadCharacters(BinaryReader reader, int count)
    {
        var encoding = ReadEncoding(reader);
        return encoding.GetString(reader.ReadBytes(encoding.IsSingleByte ? count : count * 2));
    }
}
