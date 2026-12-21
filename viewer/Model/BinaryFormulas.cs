using System.Buffers.Binary;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace ExcelViewer.Model;

internal static partial class BinaryComments
{
    private static void ReadXlsFormula(ReadOnlySpan<byte> record, Sheet sheet)
    {
        var row = BinaryPrimitives.ReadUInt16LittleEndian(record);
        var col = BinaryPrimitives.ReadUInt16LittleEndian(record[2..]);
        var size = BinaryPrimitives.ReadUInt16LittleEndian(record[20..]);
        var value = sheet.GetValueText(row, col);
        if (record[12] == 255 && record[13] == 255 && record[6] == 2)
        {
            value = ErrorName(record[8]);
        }
        var text = size <= record.Length - 22 ? Decode(record.Slice(22, size), false) : null;
        sheet.SetFormula(row, col, text, value.Length == 0 ? null : value);
    }

    public static void ReadXlsbFormulas(ZipArchiveEntry part, Sheet sheet, CancellationToken ct)
    {
        var row = -1;
        foreach (var (kind, bytes) in Records(part, ct))
        {
            var data = bytes.AsSpan();
            if (kind == 0 && data.Length >= 4) // BrtRowHdr
            {
                row = BinaryPrimitives.ReadInt32LittleEndian(data);
            }
            if (kind is < 8 or > 11 || row < 0 || data.Length < 15)
            {
                continue;
            }
            // BrtFmlaString / Num / Bool / Error，缓存值之后是两字节标志和 CellParsedFormula。
            var col = BinaryPrimitives.ReadInt32LittleEndian(data);
            var offset = kind switch
            {
                8 => 14L + 2L * BinaryPrimitives.ReadUInt32LittleEndian(data[8..]),
                9 => 18,
                _ => 11,
            };
            if (offset + 4 > data.Length)
            {
                continue;
            }
            var formula = data[(int)offset..];
            var size = BinaryPrimitives.ReadInt32LittleEndian(formula);
            var text = size > 0 && size <= formula.Length - 4 ? Decode(formula.Slice(4, size), true) : null;
            var value = kind == 11 ? ErrorName(data[8]) : sheet.GetValueText(row, col);
            sheet.SetFormula(row, col, text, value.Length == 0 && kind != 8 ? null : value);
        }
    }

    private static string ErrorName(byte code) => code switch
    {
        0 => "#NULL!", 7 => "#DIV/0!", 15 => "#VALUE!", 23 => "#REF!", 29 => "#NAME?",
        36 => "#NUM!", 42 => "#N/A", 43 => "#GETTING_DATA", _ => "#ERROR!",
    };

    private static readonly string[] Operators =
        ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":"];

    // 两种二进制格式都用后缀记号。只还原能确定含义的表达式，不将未知标记猜成公式。
    private static string? Decode(ReadOnlySpan<byte> bytes, bool xlsb)
    {
        if (bytes.Length is 0 or > 16384)
        {
            return null;
        }
        var stack = new Stack<string>();
        using var reader = new BinaryReader(new MemoryStream(bytes.ToArray()));
        int Row() => xlsb ? reader.ReadInt32() : reader.ReadUInt16();
        static string Reference(int row, int flags)
        {
            var col = flags & 0x3fff;
            if ((uint)row >= 1048576)
            {
                return "#REF!";
            }
            var letters = "";
            for (var i = col + 1; i > 0; i /= 26)
            {
                i--;
                letters = (char)('A' + i % 26) + letters;
            }
            return ((flags & 0x4000) == 0 ? "$" : "") + letters +
                ((flags & 0x8000) == 0 ? "$" : "") + (row + 1);
        }
        try
        {
            while (reader.BaseStream.Position < bytes.Length)
            {
                int op = reader.ReadByte();
                if (op >= 0x40 && op < 0x80)
                {
                    op = 0x20 | (op & 0x1f);
                }
                switch (op)
                {
                    case >= 3 and <= 17:
                        var right = stack.Pop();
                        stack.Push(stack.Pop() + Operators[op - 3] + right);
                        break;
                    case 18: stack.Push("+" + stack.Pop()); break;
                    case 19: stack.Push("-" + stack.Pop()); break;
                    case 20: stack.Push(stack.Pop() + "%"); break;
                    case 21: stack.Push("(" + stack.Pop() + ")"); break;
                    case 22: stack.Push(""); break;
                    case 23:
                        var count = xlsb ? reader.ReadUInt16() : reader.ReadByte();
                        var encoding = xlsb ? Encoding.Unicode : ReadEncoding(reader);
                        var length = count * (encoding.IsSingleByte ? 1 : 2);
                        var raw = reader.ReadBytes(length);
                        if (raw.Length != length) return null;
                        stack.Push("\"" + encoding.GetString(raw).Replace("\"", "\"\"") + "\"");
                        break;
                    case 25: // PtgAttr：优化分支、空白或 SUM
                        var flag = reader.ReadByte();
                        reader.ReadUInt16();
                        if (flag == 16) stack.Push("SUM(" + stack.Pop() + ")");
                        else if (flag is not (1 or 2 or 8 or 64 or 65 or 128)) return null;
                        break;
                    case 28: stack.Push(ErrorName(reader.ReadByte())); break;
                    case 29: stack.Push(reader.ReadByte() == 0 ? "FALSE" : "TRUE"); break;
                    case 30: stack.Push(reader.ReadUInt16().ToString(CultureInfo.InvariantCulture)); break;
                    case 31: stack.Push(reader.ReadDouble().ToString("R", CultureInfo.InvariantCulture)); break;
                    case 33:
                    case 34:
                        var argc = op == 34 ? (int)reader.ReadByte() : -1;
                        var id = reader.ReadUInt16();
                        if (!Functions.TryGetValue(id, out var function)) return null;
                        if (argc < 0) argc = function.Args;
                        if (argc < 0 || argc > stack.Count) return null;
                        var args = new string[argc];
                        for (var i = argc - 1; i >= 0; i--) args[i] = stack.Pop();
                        stack.Push(function.Name + "(" + string.Join(",", args) + ")");
                        break;
                    case 36:
                        stack.Push(Reference(Row(), reader.ReadUInt16()));
                        break;
                    case 37:
                        var r1 = Row();
                        var r2 = Row();
                        stack.Push(Reference(r1, reader.ReadUInt16()) + ":" + Reference(r2, reader.ReadUInt16()));
                        break;
                    default:
                        return null;
                }
                if (stack.Count > 0 && stack.Peek().Length > 32768) return null;
            }
        }
        catch (Exception e) when (e is EndOfStreamException or InvalidOperationException)
        {
            return null;
        }
        return stack.Count == 1 ? stack.Pop() : null;
    }

    // Ftab 中固定参数个数的函数，-1 表示参数个数由 PtgFuncVar 给出。
    private static readonly Dictionary<int, (string Name, int Args)> Functions = new()
    {
        [0] = ("COUNT",-1), [1] = ("IF",-1), [2] = ("ISNA",1), [3] = ("ISERROR",1),
        [4] = ("SUM",-1), [5] = ("AVERAGE",-1), [6] = ("MIN",-1), [7] = ("MAX",-1),
        [8] = ("ROW",-1), [9] = ("COLUMN",-1), [10] = ("NA",0), [11] = ("NPV",-1),
        [12] = ("STDEV",-1), [13] = ("DOLLAR",-1), [14] = ("FIXED",-1), [15] = ("SIN",1),
        [16] = ("COS",1), [17] = ("TAN",1), [18] = ("ATAN",1), [19] = ("PI",0),
        [20] = ("SQRT",1), [21] = ("EXP",1), [22] = ("LN",1), [23] = ("LOG10",1),
        [24] = ("ABS",1), [25] = ("INT",1), [26] = ("SIGN",1), [27] = ("ROUND",2),
        [28] = ("LOOKUP",-1), [29] = ("INDEX",-1), [30] = ("REPT",2), [31] = ("MID",3),
        [32] = ("LEN",1), [33] = ("VALUE",1), [34] = ("TRUE",0), [35] = ("FALSE",0),
        [36] = ("AND",-1), [37] = ("OR",-1), [38] = ("NOT",1), [39] = ("MOD",2),
        [46] = ("VAR",-1), [48] = ("TEXT",2), [63] = ("RAND",0), [64] = ("MATCH",-1),
        [65] = ("DATE",3), [66] = ("TIME",3), [67] = ("DAY",1), [68] = ("MONTH",1),
        [69] = ("YEAR",1), [70] = ("WEEKDAY",-1), [71] = ("HOUR",1), [72] = ("MINUTE",1),
        [73] = ("SECOND",1), [74] = ("NOW",0), [75] = ("AREAS",1), [76] = ("ROWS",1),
        [77] = ("COLUMNS",1), [78] = ("OFFSET",-1), [97] = ("ATAN2",2), [100] = ("CHOOSE",-1),
        [101] = ("HLOOKUP",-1), [102] = ("VLOOKUP",-1), [109] = ("LOG",-1), [111] = ("CHAR",1),
        [112] = ("LOWER",1), [113] = ("UPPER",1), [114] = ("PROPER",1), [115] = ("LEFT",-1),
        [116] = ("RIGHT",-1), [117] = ("EXACT",2), [118] = ("TRIM",1), [119] = ("REPLACE",4),
        [120] = ("SUBSTITUTE",-1), [124] = ("FIND",-1), [127] = ("ISTEXT",1), [128] = ("ISNUMBER",1),
        [129] = ("ISBLANK",1), [148] = ("INDIRECT",-1), [169] = ("COUNTA",-1), [183] = ("PRODUCT",-1),
        [184] = ("FACT",1), [197] = ("TRUNC",-1), [212] = ("ROUNDUP",2), [213] = ("ROUNDDOWN",2),
        [221] = ("TODAY",0), [228] = ("SUMPRODUCT",-1), [336] = ("CONCATENATE",-1), [337] = ("POWER",2),
        [344] = ("SUBTOTAL",-1), [345] = ("SUMIF",-1), [346] = ("COUNTIF",2), [347] = ("COUNTBLANK",1),
    };
}
