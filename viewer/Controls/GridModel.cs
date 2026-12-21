using ExcelViewer.Model;

namespace ExcelViewer.Controls;

/// <summary>只保存用户调整过的尺寸，按文件和工作表隔离，不引用工作表数据。</summary>
internal sealed class SheetSizes
{
    public Dictionary<int, double> Columns { get; } = new();
    public Dictionary<int, double> Rows { get; } = new();
}

/// <summary>列宽用累积数组，行高按默认值加上手动调整的差值计算。</summary>
public sealed class GridModel
{
    public const double DefaultRowHeight = 22.0;
    public const double MinRowHeight = 12.0;
    public const double MinColumnWidth = 36.0;
    public const double MaxAutoColumnWidth = 520.0;
    public const double CellPaddingX = 6.0;
    public const double RowNumberGutterWidth = 56.0;

    private double[] _colWidths = Array.Empty<double>();
    private double[] _colOffsets = Array.Empty<double>(); // 长度 = 列数 + 1，最后一项是总宽
    private Sheet? _sheet;
    internal SheetSizes Sizes { get; private set; } = new();
    // 首次调整行高时才建树状数组。拖动时只更新 O(log n) 个节点，不重算后面几十万行。
    private double[]? _rowDeltas;
    private bool _showRowNumbers = true;

    public Sheet? Sheet => _sheet;
    public bool ShowFormulas { get; internal set; }

    /// <summary>识别出的表头行（-1 表示没有），列宽自适应时保证它被采样到。</summary>
    public int HeaderRowIndex { get; set; } = -1;

    /// <summary>冻结在顶部的行数（0 = 不冻结）。这几行不参与纵向滚动。</summary>
    public int FreezeRows { get; private set; }

    /// <summary>冻结在左侧的列数（0 = 不冻结）。这几列不参与横向滚动。</summary>
    public int FreezeCols { get; private set; }

    /// <summary>冻结行占的高度。</summary>
    public double FrozenRowsHeight => RowOffset(FreezeRows);

    /// <summary>冻结列占的宽度（不含行号栏）。</summary>
    public double FrozenColsWidth => FreezeCols <= 0 ? 0 : Math.Max(0, ColumnRight(FreezeCols - 1) - GutterWidth);

    /// <summary>可纵向滚动的行数。</summary>
    public int ScrollableRowCount => Math.Max(0, RowCount - FreezeRows);

    public void SetFreeze(int rows, int cols)
    {
        FreezeRows = Math.Clamp(rows, 0, Math.Max(0, RowCount));
        FreezeCols = Math.Clamp(cols, 0, Math.Max(0, ColCount));
    }

    public int RowCount => _sheet?.RowCount ?? 0;

    public int ColCount => _sheet?.ColCount ?? 0;

    public double HeaderHeight { get; set; } = 26.0;

    public bool ShowRowNumbers
    {
        get => _showRowNumbers;
        set
        {
            _showRowNumbers = value;
            RebuildOffsets();
        }
    }

    /// <summary>行号栏宽度（不显示时为 0）。</summary>
    public double GutterWidth => ShowRowNumbers ? RowNumberGutterWidth : 0;

    public double TotalWidth => _colOffsets.Length == 0 ? 0 : _colOffsets[^1];

    public double TotalHeight => HeaderHeight + RowOffset(RowCount);

    public void SetSheet(Sheet? sheet, bool resetWidths = true) =>
        SetSheet(sheet, resetWidths ? null : Sizes);

    internal void SetSheet(Sheet? sheet, SheetSizes? sizes)
    {
        _sheet = sheet;
        Sizes = sizes ?? new();
        _rowDeltas = null;
        foreach (var (row, height) in Sizes.Rows)
        {
            if ((uint)row < (uint)RowCount)
            {
                AddRowDelta(row, height - DefaultRowHeight);
            }
        }
        SetFreeze(FreezeRows, FreezeCols); // 换表后重新夹一次，避免旧表的冻结行数越界
        AutoFitColumns();
    }

    /// <summary>
    /// 真实文本测量回调：由 ExcelGrid 在初始化时注入（用当前字体/DPI 排版一次）。
    /// 为 null 时退化为按半角单位估算，保证不依赖 UI 也能算出可用的列宽。
    /// </summary>
    public Func<string, double>? TextMeasurer { get; set; }

    /// <summary>
    /// 计算初始列宽。
    /// 采样范围：前若干行 + 识别出的表头行（保证字段名完整显示），
    /// 太长或太宽的列一律截断到上限 —— 配表里某些列是整段说明文本，全量测量既慢又没意义。
    /// </summary>
    public void AutoFitColumns()
    {
        if (_sheet is null || _sheet.ColCount == 0)
        {
            _colWidths = Array.Empty<double>();
            RebuildOffsets();
            return;
        }

        _colWidths = new double[ColCount];
        for (var c = 0; c < ColCount; c++)
        {
            _colWidths[c] = Sizes.Columns.TryGetValue(c, out var manual)
                ? manual : MeasureColumn(c, 0, Math.Min(80, RowCount));
        }

        RebuildOffsets();
    }

    internal double MeasureColumn(int col, int start, int end)
    {
        double Measure(int row)
        {
            var value = _sheet!.GetDisplayText(row, col, ShowFormulas);
            if (value.Length == 0)
            {
                return 0;
            }

            var width = TextMeasurer?.Invoke(value) ?? DisplayWidth.MeasureCapped(value, 110) * 7.2;
            return row == HeaderRowIndex ? width * 1.08 : width;
        }

        var max = start == 0 && HeaderRowIndex >= end && HeaderRowIndex < RowCount
            ? Measure(HeaderRowIndex) : 0;
        for (var r = start; r < end && max < MaxAutoColumnWidth; r++)
        {
            max = Math.Max(max, Measure(r));
        }
        return Math.Clamp(Math.Ceiling(max + CellPaddingX * 2 + 1), MinColumnWidth, MaxAutoColumnWidth);
    }

    public void SetColumnWidth(int col, double width)
    {
        if (col < 0 || col >= _colWidths.Length)
        {
            return;
        }

        Sizes.Columns[col] = _colWidths[col] = Math.Max(width, MinColumnWidth);
        RebuildOffsets();
    }

    public double GetColumnWidth(int col) =>
        (uint)col < (uint)_colWidths.Length ? _colWidths[col] : MinColumnWidth;

    private void RebuildOffsets()
    {
        if (_colWidths.Length == 0)
        {
            _colOffsets = Array.Empty<double>();
            return;
        }

        var offsets = _colOffsets.Length == _colWidths.Length + 1 ? _colOffsets : new double[_colWidths.Length + 1];
        var acc = GutterWidth;
        offsets[0] = acc;
        for (var c = 0; c < _colWidths.Length; c++)
        {
            acc += _colWidths[c];
            offsets[c + 1] = acc;
        }

        _colOffsets = offsets;
    }

    /// <summary>列左边界（含行号栏偏移）。</summary>
    public double ColumnLeft(int col) => (uint)col < (uint)_colWidths.Length ? _colOffsets[col] : 0;

    public double ColumnRight(int col) => (uint)col < (uint)_colWidths.Length ? _colOffsets[col + 1] : 0;

    /// <summary>内容区总宽（不含行号栏）。</summary>
    public double ContentWidth => Math.Max(0, TotalWidth - GutterWidth);

    /// <summary>由 x（grid 内部坐标，已含横向滚动偏移）反查列号，越界返回 -1。</summary>
    public int ColumnAt(double x)
    {
        if (_colWidths.Length == 0 || x < GutterWidth)
        {
            return -1;
        }

        var lo = 0;
        var hi = _colWidths.Length - 1;
        while (lo < hi)
        {
            var mid = (lo + hi + 1) / 2;
            if (_colOffsets[mid] <= x)
            {
                lo = mid;
            }
            else
            {
                hi = mid - 1;
            }
        }

        return lo < _colWidths.Length && x < _colOffsets[lo + 1] ? lo : -1;
    }

    public double GetRowHeight(int row) => Sizes.Rows.GetValueOrDefault(row, DefaultRowHeight);

    public void SetRowHeight(int row, double height)
    {
        if ((uint)row >= (uint)RowCount)
        {
            return;
        }

        height = Math.Max(MinRowHeight, Math.Round(height));
        var delta = height - GetRowHeight(row);
        if (delta == 0)
        {
            return;
        }

        if (height == DefaultRowHeight)
        {
            Sizes.Rows.Remove(row);
        }
        else
        {
            Sizes.Rows[row] = height;
        }
        AddRowDelta(row, delta);
    }

    private void AddRowDelta(int row, double delta)
    {
        _rowDeltas ??= new double[RowCount + 1];
        for (var i = row + 1; i < _rowDeltas.Length; i += i & -i)
        {
            _rowDeltas[i] += delta;
        }
    }

    /// <summary>前 row 行的总高度。允许 row == RowCount，不含列标。</summary>
    public double RowOffset(int row)
    {
        var y = row * DefaultRowHeight;
        if (_rowDeltas != null)
        {
            for (var i = row; i > 0; i -= i & -i)
            {
                y += _rowDeltas[i];
            }
        }
        return y;
    }

    /// <summary>按树状数组的区间高度从高位向低位查找，边界属于下一行。</summary>
    public int RowAt(double y)
    {
        if (y < 0 || y >= RowOffset(RowCount))
        {
            return -1;
        }
        if (_rowDeltas == null)
        {
            return (int)(y / DefaultRowHeight);
        }

        var row = 0;
        for (var step = 1 << System.Numerics.BitOperations.Log2((uint)RowCount); step > 0; step >>= 1)
        {
            var next = row + step;
            if (next > RowCount)
            {
                continue;
            }

            var height = step * DefaultRowHeight + _rowDeltas[next];
            if (height <= y)
            {
                y -= height;
                row = next;
            }
        }
        return row;
    }
}
