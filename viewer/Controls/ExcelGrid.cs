using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelViewer.Model;
using ExcelViewer.Search;

namespace ExcelViewer.Controls;

/// <summary>
/// 自绘只读表格。
///
/// 性能策略：
///   1. 只绘制可视区的行/列（虚拟化），滚动到第 3 万行的代价与第 3 行相同；
///   2. 绘制发生在 <see cref="OnRender"/>，只在滚动/选中/搜索/尺寸变化时触发，不做定时重绘；
///   3. 单元格文本走 <see cref="CellTextRenderer"/>，绘制阶段几乎零分配；
///   4. 列宽取自加载时的估算，渲染路径上不做字体测量。
///
/// 直接继承 FrameworkElement 而不是 Panel/DataGrid：完全掌控视觉树与绘制，
/// 滚动条作为两个子元素手工布局，避免 DataGrid 那套容器+绑定带来的开销。
/// </summary>
public sealed class ExcelGrid : FrameworkElement
{
    private const int HeaderRowIndex = 0;

    /// <summary>
    /// 内容到底之后仍可继续滚动的余量：纵向 3 行、横向 160px。
    /// 最后一行/最后一列因此能滚离视口边缘，不会被滚动条或窗口边框压住。
    /// </summary>
    private const int OverscrollRows = 3;

    private const double OverscrollWidth = 160;

    private GridTheme _theme = GridTheme.Light;
    private readonly GridModel _model = new();
    private readonly ScrollBar _vBar;
    private readonly ScrollBar _hBar;
    private readonly DrawingVisual _visual = new();

    private CellTextRenderer? _text;
    private CellTextRenderer? _boldText;
    private double _vOffset;
    private double _hOffset;
    private double _fontSizePt = 13;
    private int _activeRow = HeaderRowIndex;
    private int _activeCol;
    private int _anchorRow = HeaderRowIndex;
    private int _anchorCol;
    private bool _dragging;
    private (bool IsRow, int Index, double Start, double Size)? _resize;
    private int _fitVersion;
    private SearchResult _search = SearchResult.Empty;
    private List<int> _activeRowHitCols = new();
    private int _badgeCol = -1;
    private string _badgeText = string.Empty;
    private bool _suspendScrollSync;
    private static readonly Geometry CommentCorner = CreateCorner("M -7,0 L 0,0 L 0,7 Z");
    private static readonly Geometry FormulaCorner = CreateCorner("M 0,0 L 7,0 L 0,7 Z");
    private readonly DispatcherTimer _commentDelay = new() { Interval = TimeSpan.FromMilliseconds(350) };
    private readonly ToolTip _commentTip = new()
    {
        Placement = PlacementMode.MousePoint,
        VerticalOffset = 16,
        IsHitTestVisible = false,
        StaysOpen = true,
    };
    private (int Row, int Col)? _hoverCell;

    public ExcelGrid()
    {
        ClipToBounds = true;
        SnapsToDevicePixels = true;
        Focusable = true;
        FocusVisualStyle = null;
        UseLayoutRounding = true;

        _vBar = new ScrollBar
        {
            Orientation = Orientation.Vertical,
            Width = 15,
            Minimum = 0,
            SmallChange = 40,
            LargeChange = 400,
            Focusable = false,
        };
        _hBar = new ScrollBar
        {
            Orientation = Orientation.Horizontal,
            Height = 15,
            Minimum = 0,
            SmallChange = 80,
            LargeChange = 400,
            Focusable = false,
        };
        _vBar.Scroll += (_, _) => OnScrollChanged();
        _hBar.Scroll += (_, _) => OnScrollChanged();

        AddVisualChild(_visual);
        AddLogicalChild(_visual);
        AddVisualChild(_vBar);
        AddVisualChild(_hBar);
        AddLogicalChild(_vBar);
        AddLogicalChild(_hBar);

        _commentDelay.Tick += (_, _) => ShowComment();
        MouseLeave += (_, _) => HideComment();
        Unloaded += (_, _) => HideComment();
        IsVisibleChanged += (_, _) => HideComment();
        ViewportChanged += (_, _) => HideComment();
        RebuildTextRenderer();
    }

    // ---------------- 对外状态 ----------------

    public GridModel Model => _model;

    public Sheet? Sheet => _model.Sheet;

    public int ActiveRow => _activeRow;

    public int ActiveCol => _activeCol;

    public SearchResult Search
    {
        get => _search;
        set
        {
            _search = value ?? SearchResult.Empty;
            _badgeCol = -1;
            RefreshActiveRowHits();
            InvalidateVisual();
            RaiseViewportChanged();
        }
    }

    public double FontSizePt
    {
        get => _fontSizePt;
        set
        {
            var v = Math.Clamp(value, 8, 28);
            if (Math.Abs(_fontSizePt - v) < 0.01)
            {
                return;
            }

            _fontSizePt = v;
            RebuildTextRenderer();
            _fitVersion++;
            _model.AutoFitColumns();
            RefreshGeometry();
        }
    }

    public bool ShowFormulas
    {
        get => _model.ShowFormulas;
        set
        {
            if (value == _model.ShowFormulas)
            {
                return;
            }
            _model.ShowFormulas = value;
            _fitVersion++;
            _model.AutoFitColumns();
            RefreshGeometry();
            KeepActiveCellVisible();
        }
    }

    public bool ShowRowNumbers
    {
        get => _model.ShowRowNumbers;
        set
        {
            _model.ShowRowNumbers = value;
            UpdateScrollBars();
            InvalidateVisual();
        }
    }

    /// <summary>识别出的表头行（-1 表示没有）。该行用加粗+淡蓝底显示，方便一眼定位字段名。</summary>
    public int DetectedHeaderRow
    {
        get => _headerRowIndex;
        set
        {
            if (_headerRowIndex == value)
            {
                return;
            }

            _headerRowIndex = value;
            InvalidateVisual();
        }
    }

    private int _headerRowIndex = -1;

    /// <summary>是否冻结表头（把 Excel 里冻住的那几行/几列钉住不动）。</summary>
    public bool HideHeaderRow
    {
        get => _hideHeaderRow;
        set
        {
            if (_hideHeaderRow == value)
            {
                return;
            }

            _hideHeaderRow = value;
            UpdateScrollBars();
            InvalidateVisual();
            RaiseViewportChanged();
        }
    }

    private bool _hideHeaderRow;

    /// <summary>冻结在顶部的行数（0 = 没冻）。</summary>
    public int FrozenRowCount => _model.FreezeRows;

    /// <summary>冻结在左侧的列数（0 = 没冻）。</summary>
    public int FrozenColCount => _model.FreezeCols;

    public int VisibleRowCount => Math.Max(1, LastVisibleRow - TopVisibleRow + 1);

    /// <summary>诊断用：当前排版缓存条目数。</summary>
    public int TextLayoutCacheCount => _text?.LayoutCacheCount ?? 0;

    private int RowAtOrLast(double y)
    {
        var row = _model.RowAt(y);
        return row < 0 ? Math.Max(0, _model.RowCount - 1) : row;
    }

    public int TopVisibleRow => RowAtOrLast(_model.FrozenRowsHeight + _vOffset);
    private int LastVisibleRow => RowAtOrLast(Math.BitDecrement(_model.FrozenRowsHeight + _vOffset + ViewportHeight));

    // ---------------- 冻结窗格几何 ----------------

    /// <summary>可滚动内容的上边界：列标之下、冻结行之下。</summary>
    private double ContentTop => _model.HeaderHeight + _model.FrozenRowsHeight;

    /// <summary>可滚动内容的左边界：行号栏 + 冻结列之后。</summary>
    private double ContentLeft => _model.GutterWidth + _model.FrozenColsWidth;

    private double ContentBottom => Math.Max(ContentTop, ActualHeight - (_hBar.Visibility == Visibility.Visible ? _hBar.Height : 0));

    private double ContentRight => Math.Max(ContentLeft, ActualWidth - (_vBar.Visibility == Visibility.Visible ? _vBar.Width : 0));

    /// <summary>可滚动区的可视高度：扣掉列标、冻结行，以及实际占位的横向滚动条。</summary>
    private double ViewportHeight => Math.Max(1, ContentBottom - ContentTop);

    /// <summary>可滚动区的可视宽度：扣掉行号栏、冻结列，以及实际占位的纵向滚动条。</summary>
    private double ViewportWidth => Math.Max(1, ContentRight - ContentLeft);

    /// <summary>某个数据行的上边界；冻结行不受滚动影响，其余行减去滚动偏移。</summary>
    private double RowTop(int row) =>
        _model.HeaderHeight + _model.RowOffset(row) - (row < _model.FreezeRows ? 0 : _vOffset);

    private double RowBottom(int row) => RowTop(row) + _model.GetRowHeight(row);

    private double ColLeft(int col) => _model.ColumnLeft(col) - (col < _model.FreezeCols ? 0 : _hOffset);

    private double ColRight(int col) => ColLeft(col) + _model.GetColumnWidth(col);

    internal int RowAtY(double y) =>
        _model.RowAt(y - _model.HeaderHeight + (y < ContentTop ? 0 : _vOffset));

    private int ColAtX(double x) => _model.ColumnAt(x + (x < ContentLeft ? 0 : _hOffset));

    private void ApplyFreeze()
    {
        var sheet = _model.Sheet;
        _model.SetFreeze(
            _hideHeaderRow ? 0 : sheet?.FreezeRows ?? 0,
            _hideHeaderRow ? 0 : sheet?.FreezeCols ?? 0);
    }

    public event EventHandler? ViewportChanged;

    public event EventHandler? ActiveCellChanged;

    // ---------------- 视觉树 ----------------

    protected override int VisualChildrenCount => 3;

    protected override Visual GetVisualChild(int index) => index switch
    {
        0 => _visual,
        1 => _vBar,
        2 => _hBar,
        _ => throw new ArgumentOutOfRangeException(nameof(index)),
    };

    protected override Size MeasureOverride(Size availableSize)
    {
        _vBar.Measure(new Size(_vBar.Width, availableSize.Height));
        _hBar.Measure(new Size(availableSize.Width, _hBar.Height));
        return new Size(0, 0);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        var vBarW = _vBar.Visibility == Visibility.Visible ? _vBar.Width : 0;
        var hBarH = _hBar.Visibility == Visibility.Visible ? _hBar.Height : 0;
        _vBar.Arrange(new Rect(Math.Max(0, finalSize.Width - vBarW), 0, vBarW, Math.Max(0, finalSize.Height - hBarH)));
        _hBar.Arrange(new Rect(0, Math.Max(0, finalSize.Height - hBarH), Math.Max(0, finalSize.Width - vBarW), hBarH));

        UpdateScrollBars();
        InvalidateVisual();
        return finalSize;
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        UpdateScrollBars();
        InvalidateVisual();
        RaiseViewportChanged();
    }

    protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
    {
        base.OnDpiChanged(oldDpi, newDpi);
        RebuildTextRenderer();
        InvalidateVisual();
    }

    private void UpdateScrollBars()
    {
        var vBarW = _vBar.Width;
        var hBarH = _hBar.Height;

        var totalH = _model.TotalHeight;
        var totalW = _model.TotalWidth;

        var needV = totalH > ActualHeight;
        var needH = totalW > ActualWidth;

        // 一个方向出现滚动条会压缩另一个方向的可视区，最多迭代两次即可稳定
        for (var i = 0; i < 3; i++)
        {
            var viewportH = Math.Max(0, ActualHeight - (needH ? hBarH : 0));
            var viewportW = Math.Max(0, ActualWidth - (needV ? vBarW : 0));
            var newNeedV = totalH > viewportH;
            var newNeedH = totalW > viewportW;
            if (newNeedV == needV && newNeedH == needH)
            {
                break;
            }

            needV = newNeedV;
            needH = newNeedH;
        }

        _vBar.Visibility = needV ? Visibility.Visible : Visibility.Collapsed;
        _hBar.Visibility = needH ? Visibility.Visible : Visibility.Collapsed;

        // 拉得比窗口还大的冻结区会挡住后续内容和自己的分隔线。
        // 空间不足时仅在该方向暂时取消冻结，缩回后自动恢复。
        ApplyFreeze();
        var availableH = ActualHeight - (needH ? hBarH : 0);
        var availableW = ActualWidth - (needV ? vBarW : 0);
        if (ActualHeight > 0 && ActualWidth > 0)
        {
            _model.SetFreeze(
                ContentTop + GridModel.MinRowHeight > availableH ? 0 : _model.FreezeRows,
                ContentLeft + GridModel.MinColumnWidth > availableW ? 0 : _model.FreezeCols);
        }

        // 冻结的行/列不参与滚动：滚动范围只算剩下的那部分；
        // 末尾再留出 OverscrollRows / OverscrollWidth 的余量，让最后一行、最后一列能滚离视口边缘。
        var frozenW = _model.FrozenColsWidth;
        var scrollH = totalH - ContentTop + OverscrollRows * GridModel.DefaultRowHeight;
        var scrollW = Math.Max(0, totalW - _model.GutterWidth - frozenW) + OverscrollWidth;

        // 可视区高度/宽度与 OnRender 用的是同一套几何：滚动条不可见时不占位，
        // 滚动范围按实际能画到的区域计算，最后一行/最后一列都能滚出来。
        _suspendScrollSync = true;
        _vBar.ViewportSize = ViewportHeight;
        _vBar.Maximum = needV ? Math.Max(0, scrollH - ViewportHeight) : 0;
        _hBar.ViewportSize = ViewportWidth;
        _hBar.Maximum = needH ? Math.Max(0, scrollW - ViewportWidth) : 0;

        _vOffset = Math.Clamp(_vOffset, 0, _vBar.Maximum);
        _hOffset = Math.Clamp(_hOffset, 0, _hBar.Maximum);
        _vBar.Value = _vOffset;
        _hBar.Value = _hOffset;
        _suspendScrollSync = false;
    }

    private void OnScrollChanged()
    {
        if (_suspendScrollSync)
        {
            return;
        }

        _vOffset = _vBar.Value;
        _hOffset = _hBar.Value;
        InvalidateVisual();
        RaiseViewportChanged();
    }

    // ---------------- 数据 ----------------

    internal readonly record struct ViewPosition(int Row, int Col, int AnchorRow, int AnchorCol, double X, double Y);

    internal ViewPosition CapturePosition() => new(_activeRow, _activeCol, _anchorRow, _anchorCol, _hOffset, _vOffset);

    public void SetSheet(Sheet? sheet, bool keepScroll) =>
        SetSheet(sheet, keepScroll ? CapturePosition() : null, keepScroll ? _model.Sizes : null);

    internal void SetSheet(Sheet? sheet, ViewPosition? position, SheetSizes? sizes)
    {
        if (sizes != _model.Sizes)
        {
            EndDrag();
        }
        _fitVersion++;
        _model.HeaderRowIndex = _headerRowIndex;
        _model.SetSheet(sheet, sizes);
        if (_resize is { } drag && drag.Index >= (drag.IsRow ? _model.RowCount : _model.ColCount))
        {
            EndDrag();
        }
        var view = position.GetValueOrDefault();
        var lastRow = Math.Max(0, _model.RowCount - 1);
        var lastCol = Math.Max(0, _model.ColCount - 1);
        _activeRow = Math.Clamp(view.Row, 0, lastRow);
        _activeCol = Math.Clamp(view.Col, 0, lastCol);
        _anchorRow = Math.Clamp(view.AnchorRow, 0, lastRow);
        _anchorCol = Math.Clamp(view.AnchorCol, 0, lastCol);
        _hOffset = view.X;
        _vOffset = view.Y;

        _activeRowHitCols.Clear();
        _badgeCol = -1;
        _badgeText = string.Empty;
        UpdateScrollBars();
        InvalidateVisual();
        RaiseViewportChanged();
        RaiseActiveCellChanged();
    }

    public void ClearSearch() => Search = SearchResult.Empty;

    // ---------------- 绘制 ----------------

    protected override void OnRender(DrawingContext dc)
    {
        var sheet = _model.Sheet;
        var width = ActualWidth;
        var height = ActualHeight;

        dc.DrawRectangle(_theme.EmptyAreaBackground, null, new Rect(0, 0, width, height));
        if (sheet is null || sheet.RowCount == 0)
        {
            DrawEmptyMessage(dc, sheet is null ? "把 Excel / CSV 拖到这里，或按 Ctrl+O 打开" : "这个工作表没有内容");
            return;
        }

        _text ??= CreateTextRendererFallback();

        var contentTop = ContentTop;
        var contentBottom = ContentBottom;
        var contentLeft = ContentLeft;
        var contentRight = ContentRight;
        var freezeRows = _model.FreezeRows;

        var firstRow = Math.Max(freezeRows, TopVisibleRow);
        var lastRow = LastVisibleRow;
        var firstCol = _model.ColumnAt(contentLeft + _hOffset);
        if (firstCol < 0)
        {
            firstCol = sheet.ColCount;
        }
        var lastCol = _model.ColumnAt(contentRight + _hOffset);
        if (lastCol < 0)
        {
            lastCol = sheet.ColCount - 1;
        }

        // 冻结行同样按冻结列和滚动列分区裁剪，横向滚动时批注角标与正文始终对齐。
        void DrawRows(int start, int end, double top, double height)
        {
            if (start > end || height <= 0)
            {
                return;
            }

            var frozen = _model.FreezeCols;
            if (frozen > 0)
            {
                var clip = new Rect(_model.GutterWidth, top, _model.FrozenColsWidth, height);
                DrawCells(dc, sheet, start, end, 0, frozen - 1, clip);
            }
            if (firstCol <= lastCol)
            {
                var clip = new Rect(contentLeft, top, Math.Max(0, contentRight - contentLeft), height);
                DrawCells(dc, sheet, start, end, firstCol, lastCol, clip);
            }
        }

        DrawRows(0, freezeRows - 1, _model.HeaderHeight, _model.FrozenRowsHeight);
        DrawRows(firstRow, lastRow, contentTop, contentBottom - contentTop);

        DrawColumnHeaders(dc, firstCol, lastCol);
        DrawGutter(dc, 0, Math.Min(freezeRows, sheet.RowCount) - 1);
        if (sheet.RowCount > freezeRows)
        {
            DrawGutter(dc, firstRow, lastRow);
        }

        DrawFreezeLines(dc, freezeRows);
        DrawCorner(dc);
        DrawBadge(dc);
    }

    /// <summary>冻结边界：画一条稍深的线，让「钉住的部分」和「滚动的部分」一眼分得开。</summary>
    private void DrawFreezeLines(DrawingContext dc, int freezeRows)
    {
        var pen = new Pen(_theme.HeaderLine, 1);
        pen.Freeze();

        if (freezeRows > 0)
        {
            var y = Math.Round(_model.HeaderHeight + _model.FrozenRowsHeight) + 0.5;
            dc.DrawLine(pen, new Point(0, y), new Point(ActualWidth, y));
        }

        if (_model.FreezeCols > 0)
        {
            var x = Math.Round(ContentLeft) + 0.5;
            dc.DrawLine(pen, new Point(x, 0), new Point(x, ActualHeight));
        }
    }

    private void DrawCells(
        DrawingContext dc,
        Sheet sheet,
        int firstRow,
        int lastRow,
        int firstCol,
        int lastCol,
        Rect clip)
    {
        var selTop = Math.Min(_anchorRow, _activeRow);
        var selBottom = Math.Max(_anchorRow, _activeRow);
        var selLeft = Math.Min(_anchorCol, _activeCol);
        var selRight = Math.Max(_anchorCol, _activeCol);
        var freezeRows = _model.FreezeRows;

        dc.PushClip(new RectangleGeometry(clip));

        for (var r = firstRow; r <= lastRow; r++)
        {
            var y = RowTop(r);
            var rowH = _model.GetRowHeight(r);
            var isFrozenRow = r < freezeRows;
            var isDetectedHeader = r == _headerRowIndex;
            var isSearchRow = _search.RowIsHit(r);
            var inSelection = r >= selTop && r <= selBottom;

            Brush background;
            if (isFrozenRow)
            {
                // 冻结块 = 表头块：整块淡蓝，一眼能看出这几行是钉住的
                background = isDetectedHeader ? _theme.DetectedHeaderBackground : _theme.HeaderBackground;
            }
            else if (isDetectedHeader)
            {
                background = _theme.DetectedHeaderBackground;
            }
            else if (isSearchRow)
            {
                background = _theme.SearchRowBackground;
            }
            else if (inSelection)
            {
                background = _theme.SelectionBackground;
            }
            else
            {
                background = (r & 1) == 1 ? _theme.RowAltBackground : _theme.RowBackground;
            }

            dc.DrawRectangle(background, null, new Rect(clip.X, y, clip.Width, rowH));

            if (isSearchRow && !isFrozenRow && _search.Options is not null)
            {
                var hits = r == _activeRow
                    ? _activeRowHitCols
                    : SearchService.HitColumnsInRow(sheet, _search, r, maxCols: 128);
                foreach (var hc in hits)
                {
                    if (hc < firstCol || hc > lastCol)
                    {
                        continue;
                    }

                    var hx = ColLeft(hc);
                    var hw = _model.GetColumnWidth(hc);
                    dc.DrawRectangle(_theme.MatchHighlight, null, new Rect(hx + 1, y + 1, Math.Max(1, hw - 1), rowH - 1));
                }
            }

            for (var c = firstCol; c <= lastCol; c++)
            {
                if (sheet.GetFormula(r, c) != null)
                {
                    dc.PushTransform(new TranslateTransform(Math.Round(ColLeft(c)) + 1, Math.Round(y) + 1));
                    dc.DrawGeometry(_theme.FormulaMarker, null, FormulaCorner);
                    dc.Pop();
                }
                if (sheet.GetComment(r, c) != null)
                {
                    var right = ColLeft(c) + _model.GetColumnWidth(c);
                    dc.PushTransform(new TranslateTransform(Math.Round(right) - 1, Math.Round(y) + 1));
                    dc.DrawGeometry(_theme.CommentMarker, null, CommentCorner);
                    dc.Pop();
                }

                var value = sheet.GetDisplayText(r, c, ShowFormulas);
                if (value.Length == 0)
                {
                    continue;
                }

                var padding = TextPadding(r);
                var alignment = isDetectedHeader ? CellTextRenderer.AlignLeft
                    : isFrozenRow ? CellTextRenderer.AlignCenter
                    : LooksNumeric(value) ? CellTextRenderer.AlignRight : CellTextRenderer.AlignLeft;
                var renderer = isDetectedHeader ? _boldText! : _text!;
                renderer.Draw(dc, value, alignment, ColLeft(c) + padding, y,
                    _model.GetColumnWidth(c) - padding * 2, rowH, wrap: true);
            }
        }

        var linePen = new Pen(_theme.GridLine, 1);
        linePen.Freeze();
        for (var r = firstRow; r <= lastRow + 1; r++)
        {
            var y = Math.Round(r == firstRow ? RowTop(r) : RowBottom(r - 1)) + 0.5;
            if (y < clip.Y - 1 || y > clip.Bottom + 1)
            {
                continue;
            }

            dc.DrawLine(linePen, new Point(clip.X, y), new Point(clip.Right, y));
        }

        var lastLineCol = Math.Min(lastCol + 1, sheet.ColCount);
        for (var c = firstCol; c <= lastLineCol; c++)
        {
            var x = Math.Round(c == firstCol ? ColLeft(c) : ColRight(c - 1)) + 0.5;
            if (x < clip.X - 1 || x > clip.Right + 1)
            {
                continue;
            }

            dc.DrawLine(linePen, new Point(x, clip.Y), new Point(x, clip.Bottom));
        }

        if (selRight >= firstCol && selLeft <= lastCol && selBottom >= firstRow && selTop <= lastRow)
        {
            var x0 = ColLeft(selLeft);
            var x1 = ColRight(selRight);
            var y0 = RowTop(selTop);
            var y1 = RowBottom(selBottom);
            var selPen = new Pen(_theme.SelectionBorder, 1.4);
            selPen.Freeze();
            dc.DrawRectangle(null, selPen, new Rect(x0, y0, Math.Max(1, x1 - x0), Math.Max(1, y1 - y0)));
        }

        // 当前搜索命中行：整行描边，配合状态栏“第 n / m 条”定位
        if (_search.HasHits && _activeRow >= Math.Max(freezeRows, firstRow) && _activeRow <= lastRow && _search.RowIsHit(_activeRow))
        {
            var y0 = RowTop(_activeRow);
            var pen = new Pen(_theme.ActiveMatchBorder, 2);
            pen.Freeze();
            dc.DrawRectangle(null, pen, new Rect(clip.X + 1, y0 + 1, Math.Max(1, clip.Width - 2), _model.GetRowHeight(_activeRow) - 2));
        }

        dc.Pop();
    }

    private void DrawColumnHeaders(DrawingContext dc, int firstCol, int lastCol)
    {
        var h = _model.HeaderHeight;
        dc.DrawRectangle(_theme.HeaderBackground, null, new Rect(0, 0, ActualWidth, h));

        var pen = new Pen(_theme.HeaderLine, 1);
        pen.Freeze();

        // 表头与内容按同一条冻结边界裁剪，滚动列不能覆盖冻结列的文字和分隔线。
        void DrawRange(int start, int end, double left, double right)
        {
            if (start > end || right <= left)
            {
                return;
            }
            dc.PushClip(new RectangleGeometry(new Rect(left, 0, right - left, h)));
            for (var c = start; c <= end; c++)
            {
                var x = ColLeft(c);
                var w = _model.GetColumnWidth(c);
                _text!.Draw(dc, ColumnName(c), CellTextRenderer.AlignCenter, x + 2, 0, w - 4, h);
                var lineX = Math.Round(x + w) + 0.5;
                dc.DrawLine(pen, new Point(lineX, 4), new Point(lineX, h - 2));
            }
            dc.Pop();
        }

        DrawRange(0, _model.FreezeCols - 1, _model.GutterWidth, ContentLeft);
        DrawRange(firstCol, lastCol, ContentLeft, ContentRight);

        var bottomPen = new Pen(_theme.HeaderLine, 1);
        bottomPen.Freeze();
        dc.DrawLine(bottomPen, new Point(0, h - 0.5), new Point(ActualWidth, h - 0.5));
    }

    private void DrawGutter(DrawingContext dc, int firstRow, int lastRow)
    {
        if (!_model.ShowRowNumbers || lastRow < firstRow)
        {
            return;
        }

        var w = _model.GutterWidth;
        var top = Math.Max(firstRow < _model.FreezeRows ? _model.HeaderHeight : ContentTop, RowTop(firstRow));
        var bottom = Math.Min(ContentBottom, RowBottom(lastRow));
        if (bottom <= top)
        {
            return;
        }

        dc.DrawRectangle(_theme.GutterBackground, null, new Rect(0, top, w, bottom - top));
        dc.PushClip(new RectangleGeometry(new Rect(0, top, w, bottom - top)));

        var linePen = new Pen(_theme.HeaderLine, 1);
        linePen.Freeze();
        var selTop = Math.Min(_anchorRow, _activeRow);
        var selBottom = Math.Max(_anchorRow, _activeRow);
        for (var r = firstRow; r <= lastRow; r++)
        {
            var y = RowTop(r);
            var rowH = _model.GetRowHeight(r);
            if (r >= selTop && r <= selBottom)
            {
                dc.DrawRectangle(_theme.SelectionBackground, null, new Rect(0, y, w, rowH));
            }

            var lineY = Math.Round(y + rowH) - 0.5;
            dc.DrawLine(linePen, new Point(3, lineY), new Point(w, lineY));
            _text!.Draw(dc, (r + 1).ToString(), CellTextRenderer.AlignCenter, 2, y, w - 6, rowH);
        }

        dc.Pop();

        var pen = new Pen(_theme.HeaderLine, 1);
        pen.Freeze();
        dc.DrawLine(pen, new Point(w - 0.5, 0), new Point(w - 0.5, ActualHeight));
    }

    private void DrawCorner(DrawingContext dc)
    {
        if (_model.ShowRowNumbers)
        {
            dc.DrawRectangle(_theme.HeaderBackground, null, new Rect(0, 0, _model.GutterWidth, _model.HeaderHeight));
        }
    }

    private void DrawBadge(DrawingContext dc)
    {
        if (_badgeCol < 0 || _badgeText.Length == 0)
        {
            return;
        }

        var x = ColLeft(_badgeCol);
        var w = _model.GetColumnWidth(_badgeCol);
        if (x + w < _model.GutterWidth || x > ActualWidth)
        {
            return;
        }

        var typeface = new Typeface(new FontFamily("Microsoft YaHei UI, Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        var ft = new FormattedText(
            _badgeText,
            System.Globalization.CultureInfo.CurrentUICulture,
            FlowDirection.LeftToRight,
            typeface,
            12,
            Brushes.White,
            VisualTreeHelper.GetDpi(this).PixelsPerDip);

        var bw = ft.Width + 12;
        const double bh = 18;
        var bx = Math.Max(2, Math.Min(x + w, ActualWidth - bw - 2));
        var by = ActualHeight - _hBar.Height - bh - 8;
        var bg = new SolidColorBrush(Color.FromArgb(0xEE, 0x33, 0x33, 0x33));
        bg.Freeze();
        dc.DrawRoundedRectangle(bg, null, new Rect(bx, by, bw, bh), 4, 4);
        dc.DrawText(ft, new Point(bx + 6, by + ((bh - ft.Height) / 2)));
    }

    private void DrawEmptyMessage(DrawingContext dc, string message)
    {
        var typeface = new Typeface(new FontFamily("Microsoft YaHei UI, Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        var ft = new FormattedText(
            message,
            System.Globalization.CultureInfo.CurrentUICulture,
            FlowDirection.LeftToRight,
            typeface,
            14,
            _theme.MutedText,
            VisualTreeHelper.GetDpi(this).PixelsPerDip);
        dc.DrawText(ft, new Point(Math.Max(0, (ActualWidth - ft.Width) / 2), Math.Max(0, (ActualHeight - ft.Height) / 2)));
    }

    /// <summary>字号/DPI 变化后若尚未重建，保证绘制器一定存在。</summary>
    private CellTextRenderer CreateTextRendererFallback()
    {
        RebuildTextRenderer();
        return _text!;
    }

    internal void ApplyTheme(bool dark)
    {
        // 手动挂到视觉树的滚动条不自动获取应用级隐式样式，显式应用 WPF 自带模板。
        _vBar.Style = _hBar.Style = Application.Current.TryFindResource(typeof(ScrollBar)) as Style;
        var theme = dark ? GridTheme.Dark : GridTheme.Light;
        if (_theme == theme)
        {
            return;
        }

        HideComment();
        _theme = theme;
        // FormattedText 会缓存文字颜色，切换时只重建绘制器，保留选区和视口。
        RebuildTextRenderer();
        InvalidateVisual();
    }

    private void RebuildTextRenderer()
    {
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        if (dpi <= 0)
        {
            dpi = 1.0;
        }

        var family = new FontFamily("Microsoft YaHei UI, Segoe UI");
        var regular = new Typeface(family, FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        var bold = new Typeface(family, FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);

        _text = new CellTextRenderer(regular, _fontSizePt, dpi, _theme.CellText);
        _boldText = new CellTextRenderer(bold, _fontSizePt, dpi, _theme.CellText);

        // 列宽自适应复用同一个排版器，量过的宽度会被缓存
        _model.TextMeasurer = _text.Measure;
    }

    // ---------------- 鼠标交互 ----------------

    private static Geometry CreateCorner(string path)
    {
        var corner = Geometry.Parse(path);
        corner.Freeze();
        return corner;
    }

    private void TrackComment(Point point)
    {
        if (Sheet?.CommentCount is not > 0 || point.X >= ContentRight || point.Y >= ContentBottom)
        {
            HideComment();
            return;
        }

        var cell = (Row: RowAtY(point.Y), Col: ColAtX(point.X));
        if (_hoverCell == cell)
        {
            return;
        }

        HideComment();
        if (Sheet.GetComment(cell.Row, cell.Col) != null)
        {
            _hoverCell = cell;
            _commentDelay.Start();
        }
    }

    private void ShowComment()
    {
        _commentDelay.Stop();
        if (_hoverCell is not { } cell || Sheet?.GetComment(cell.Row, cell.Col) is not { } text)
        {
            return;
        }

        const int limit = 500;
        _commentTip.PlacementTarget = this;
        _commentTip.Content = new TextBlock
        {
            Text = text.Length > limit ? text[..limit] + "…\n选中单元格可查看完整批注" : text,
            TextWrapping = TextWrapping.Wrap,
            MaxWidth = 380,
            MaxHeight = 260,
            TextTrimming = TextTrimming.CharacterEllipsis,
        };
        _commentTip.IsOpen = true;
    }

    internal void HideComment()
    {
        if (_hoverCell == null)
        {
            return;
        }
        _hoverCell = null;
        _commentDelay.Stop();
        _commentTip.IsOpen = false;
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        HideComment();
        Focus();
        var p = e.GetPosition(this);

        var edge = HitEdge(p);
        if (edge is { } target)
        {
            e.Handled = true;
            _fitVersion++;
            if (e.ClickCount == 2)
            {
                if (target.IsRow)
                {
                    AutoFitRow(target.Index);
                }
                else
                {
                    _ = AutoFitColumnAsync(target.Index);
                }
            }
            else if (CaptureMouse())
            {
                _resize = (target.IsRow, target.Index, target.IsRow ? p.Y : p.X,
                    target.IsRow ? _model.GetRowHeight(target.Index) : _model.GetColumnWidth(target.Index));
            }
            return;
        }

        if (p.Y <= _model.HeaderHeight)
        {
            var headerCol = ColAtX(p.X);
            if (headerCol >= 0)
            {
                _activeRow = HeaderRowIndex;
                _anchorRow = HeaderRowIndex;
                _activeCol = headerCol;
                _anchorCol = headerCol;
                InvalidateVisual();
                RaiseActiveCellChanged();
            }

            return;
        }

        var row = RowAtY(p.Y);
        var col = ColAtX(p.X);
        if (row < 0 || col < 0)
        {
            return;
        }

        if (e.ClickCount == 2)
        {
            _ = AutoFitColumnAsync(col);
            return;
        }

        _dragging = true;
        _anchorRow = row;
        _anchorCol = col;
        SetActiveCell(row, col, ensureVisible: false);
        CaptureMouse();
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var p = e.GetPosition(this);

        if (_resize is { } drag)
        {
            if (drag.IsRow)
            {
                _model.SetRowHeight(drag.Index, drag.Size + p.Y - drag.Start);
            }
            else
            {
                _model.SetColumnWidth(drag.Index, drag.Size + p.X - drag.Start);
            }
            RefreshGeometry();
            return;
        }

        if (_dragging && e.LeftButton == MouseButtonState.Pressed)
        {
            var row = RowAtY(p.Y);
            var col = ColAtX(p.X);
            if (row >= 0 && col >= 0 && (row != _activeRow || col != _activeCol))
            {
                _activeRow = row;
                _activeCol = col;
                RefreshActiveRowHits();
                InvalidateVisual();
                RaiseActiveCellChanged();
            }

            return;
        }

        TrackComment(p);
        Cursor = HitEdge(p) switch
        {
            { IsRow: true } => Cursors.SizeNS,
            { IsRow: false } => Cursors.SizeWE,
            _ => Cursors.Arrow,
        };
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        EndDrag();
    }

    private void EndDrag()
    {
        _resize = null;
        _dragging = false;
        if (IsMouseCaptured)
        {
            ReleaseMouseCapture();
        }
    }

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        base.OnLostMouseCapture(e);
        _resize = null;
        _dragging = false;
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
        {
            ScrollHorizontal(-e.Delta * 0.5);
        }
        else
        {
            ScrollVertical(-e.Delta * 0.7);
        }

        e.Handled = true;
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        var handled = true;

        switch (e.Key)
        {
            case Key.Up:
                MoveActive(-1, 0, shift);
                break;
            case Key.Down:
                MoveActive(1, 0, shift);
                break;
            case Key.Left:
                MoveActive(0, -1, shift);
                break;
            case Key.Right:
                MoveActive(0, 1, shift);
                break;
            case Key.PageUp:
                MovePage(-1, shift);
                break;
            case Key.PageDown:
                MovePage(1, shift);
                break;
            case Key.Home:
                if (ctrl)
                {
                    GoToCell(HeaderRowIndex, 0);
                }
                else
                {
                    SetActiveCell(_activeRow, 0, ensureVisible: true);
                }

                break;
            case Key.End:
                if (Sheet is not null && ctrl)
                {
                    GoToCell(Sheet.RowCount - 1, Sheet.ColCount - 1);
                }
                else if (Sheet is not null)
                {
                    SetActiveCell(_activeRow, Sheet.ColCount - 1, ensureVisible: true);
                }

                break;
            case Key.C when ctrl:
                CopySelectionToClipboard();
                break;
            default:
                handled = false;
                break;
        }

        if (handled)
        {
            e.Handled = true;
        }
    }

    private void MovePage(int direction, bool extend)
    {
        if (_model.RowCount == 0)
        {
            return;
        }
        var y = _model.RowOffset(_activeRow) + direction * ViewportHeight;
        var target = RowAtOrLast(Math.Max(0, y));
        MoveActive(target == _activeRow ? direction : target - _activeRow, 0, extend);
    }

    private void MoveActive(int rowDelta, int colDelta, bool extendSelection)
    {
        var sheet = Sheet;
        if (sheet is null)
        {
            return;
        }

        var row = Math.Clamp(_activeRow + rowDelta, HeaderRowIndex, Math.Max(HeaderRowIndex, sheet.RowCount - 1));
        var col = Math.Clamp(_activeCol + colDelta, 0, Math.Max(0, sheet.ColCount - 1));
        if (!extendSelection)
        {
            _anchorRow = row;
            _anchorCol = col;
        }

        SetActiveCell(row, col, ensureVisible: true);
    }

    public void SetActiveCell(int row, int col, bool ensureVisible)
    {
        var changed = row != _activeRow || col != _activeCol;
        _activeRow = row;
        _activeCol = col;
        if (ensureVisible)
        {
            EnsureVisible(row, col);
        }

        if (changed)
        {
            RefreshActiveRowHits();
            InvalidateVisual();
            RaiseActiveCellChanged();
        }
    }

    /// <summary>把纵向滚动位置设到指定像素（0 = 可滚动区的第一行，冻结块始终在上面）。</summary>
    public void ScrollToRowOffset(double offset)
    {
        _vOffset = Math.Clamp(offset, 0, _vBar.Maximum);
        _vBar.Value = _vOffset;
        InvalidateVisual();
        RaiseViewportChanged();
    }

    /// <summary>显示一张"仅用于展示"的表（如改动清单）。</summary>
    public void ShowVirtualSheet(Sheet sheet)
    {
        _model.HeaderRowIndex = -1;
        SetSheet(sheet, keepScroll: false);
        DetectedHeaderRow = 0;
    }

    /// <summary>跳到指定单元格：滚动使其可见并选中（搜索结果导航用）。</summary>
    public void GoToCell(int row, int col)
    {
        var sheet = Sheet;
        if (sheet is null || sheet.RowCount == 0)
        {
            return;
        }

        row = Math.Clamp(row, HeaderRowIndex, sheet.RowCount - 1);
        col = Math.Clamp(col, 0, Math.Max(0, sheet.ColCount - 1));
        _anchorRow = row;
        _anchorCol = col;
        _activeRow = row;
        _activeCol = col;

        // 目标行落在视口上方 1/3 处，上下都留出上下文（冻结行不占可滚动区）
        var desiredTop = _model.RowOffset(row) - _model.FrozenRowsHeight - ViewportHeight / 3;
        _vOffset = Math.Clamp(desiredTop, 0, _vBar.Maximum);
        _vBar.Value = _vOffset;

        EnsureVisible(row, col);
        RefreshActiveRowHits();
        UpdateScrollBars();
        InvalidateVisual();
        RaiseViewportChanged();
        RaiseActiveCellChanged();
    }

    /// <summary>让当前选中格子保持可见（预览条展开/收起、拖分隔线后调用）。</summary>
    public void KeepActiveCellVisible()
    {
        EnsureVisible(_activeRow, _activeCol);
        InvalidateVisual();
    }

    private void EnsureVisible(int row, int col)
    {
        var viewH = ViewportHeight;

        // 冻结块里的行永远看得见，不需要滚动
        if (row >= _model.FreezeRows && row < _model.RowCount)
        {
            var rowH = _model.GetRowHeight(row);
            var top = _model.RowOffset(row) - _model.FrozenRowsHeight;
            if (top < _vOffset || rowH >= viewH)
            {
                _vOffset = top;
            }
            else if (top + rowH > _vOffset + viewH)
            {
                _vOffset = top + rowH - viewH;
            }
        }

        _vOffset = Math.Clamp(_vOffset, 0, _vBar.Maximum);
        _vBar.Value = _vOffset;

        // 横向：冻结列同理
        if (col >= _model.FreezeCols && col < _model.ColCount)
        {
            var frozenW = _model.FrozenColsWidth;
            var left = _model.ColumnLeft(col) - _model.GutterWidth - frozenW;
            var right = left + _model.GetColumnWidth(col);
            var viewW = Math.Max(40, ViewportWidth);
            if (left < _hOffset || right - left >= viewW)
            {
                _hOffset = Math.Max(0, left);
            }
            else if (right > _hOffset + viewW)
            {
                _hOffset = Math.Max(0, right - viewW + GridModel.CellPaddingX);
            }
        }

        _hOffset = Math.Clamp(_hOffset, 0, _hBar.Maximum);
        _hBar.Value = _hOffset;
    }

    private void ScrollVertical(double delta)
    {
        _vOffset = Math.Clamp(_vOffset + delta, 0, _vBar.Maximum);
        _vBar.Value = _vOffset;
        InvalidateVisual();
        RaiseViewportChanged();
    }

    private void ScrollHorizontal(double delta)
    {
        _hOffset = Math.Clamp(_hOffset + delta, 0, _hBar.Maximum);
        _hBar.Value = _hOffset;
        InvalidateVisual();
    }

    // 从分隔线前方命中对应行/列，独立检查冻结边界，避免拖到被遮挡的格子。
    internal (bool IsRow, int Index)? HitEdge(Point p)
    {
        const double tolerance = 3.5;
        if (p.Y >= 0 && p.Y <= _model.HeaderHeight && p.X >= _model.GutterWidth && p.X < ContentRight)
        {
            if (_model.FreezeCols > 0 && Math.Abs(p.X - ContentLeft) <= tolerance)
            {
                return (false, _model.FreezeCols - 1);
            }
            var col = ColAtX(p.X - tolerance);
            if (col >= 0 && Math.Abs(p.X - ColRight(col)) <= tolerance)
            {
                return (false, col);
            }
        }
        else if (p.X >= 0 && p.X < _model.GutterWidth && p.Y > _model.HeaderHeight && p.Y < ContentBottom)
        {
            if (_model.FreezeRows > 0 && Math.Abs(p.Y - ContentTop) <= tolerance)
            {
                return (true, _model.FreezeRows - 1);
            }
            var row = RowAtY(p.Y - tolerance);
            if (row >= 0 && Math.Abs(p.Y - RowBottom(row)) <= tolerance)
            {
                return (true, row);
            }
        }
        return null;
    }

    private double TextPadding(int row) =>
        row < _model.FreezeRows && row != _headerRowIndex ? 2 : GridModel.CellPaddingX;

    internal void AutoFitRow(int row)
    {
        if (Sheet is not { } sheet || (uint)row >= (uint)sheet.RowCount)
        {
            return;
        }
        var renderer = row == _headerRowIndex ? _boldText! : _text!;
        var height = GridModel.DefaultRowHeight;
        for (var c = 0; c < sheet.ColCount; c++)
        {
            var value = sheet.GetDisplayText(row, c, ShowFormulas);
            if (value.Length > 0)
            {
                var width = _model.GetColumnWidth(c) - 2 * TextPadding(row);
                height = Math.Max(height, Math.Ceiling(renderer.WrappedHeight(value, width)) + 4);
            }
        }
        _model.SetRowHeight(row, height);
        RefreshGeometry();
    }

    internal async Task AutoFitColumnAsync(int col)
    {
        // 双击时扫描整列，遇到长列分批让出 UI 线程。切表或再次拖动时丢弃旧结果。
        var version = ++_fitVersion;
        var width = GridModel.MinColumnWidth;
        const int batch = 512;
        for (var start = 0; start < _model.RowCount; start += batch)
        {
            width = Math.Max(width, _model.MeasureColumn(col, start, Math.Min(start + batch, _model.RowCount)));
            if (width >= GridModel.MaxAutoColumnWidth || start + batch >= _model.RowCount)
            {
                break;
            }
            await Dispatcher.Yield(DispatcherPriority.Background);
            if (version != _fitVersion)
            {
                return;
            }
        }
        _model.SetColumnWidth(col, width);
        RefreshGeometry();
    }

    public void AutoFitAllColumns()
    {
        _fitVersion++;
        _model.Sizes.Columns.Clear();
        _model.AutoFitColumns();
        RefreshGeometry();
    }

    private void RefreshGeometry()
    {
        UpdateScrollBars();
        InvalidateVisual();
        RaiseViewportChanged();
    }

    private void RefreshActiveRowHits()
    {
        if (_search.HasHits && _search.RowIsHit(_activeRow) && Sheet is not null)
        {
            _activeRowHitCols = SearchService.HitColumnsInRow(Sheet, _search, _activeRow, maxCols: 256);
        }
        else
        {
            _activeRowHitCols.Clear();
        }
    }

    public void ShowBadge(int col, string text)
    {
        _badgeCol = col;
        _badgeText = text;
        InvalidateVisual();
    }

    public void ClearBadge()
    {
        if (_badgeCol < 0 && _badgeText.Length == 0)
        {
            return;
        }

        _badgeCol = -1;
        _badgeText = string.Empty;
        InvalidateVisual();
    }

    public string GetActiveCellText()
    {
        var sheet = Sheet;
        return sheet is null ? string.Empty : sheet.GetDisplayText(_activeRow, _activeCol, ShowFormulas);
    }

    private void CopySelectionToClipboard()
    {
        var sheet = Sheet;
        if (sheet is null)
        {
            return;
        }

        var r0 = Math.Min(_anchorRow, _activeRow);
        var r1 = Math.Max(_anchorRow, _activeRow);
        var c0 = Math.Min(_anchorCol, _activeCol);
        var c1 = Math.Max(_anchorCol, _activeCol);

        var sb = new StringBuilder();
        for (var r = r0; r <= r1; r++)
        {
            for (var c = c0; c <= c1; c++)
            {
                if (c > c0)
                {
                    sb.Append('\t');
                }

                sb.Append(sheet.GetFlatText(r, c, ShowFormulas));
            }

            if (r < r1)
            {
                sb.AppendLine();
            }
        }

        try
        {
            Clipboard.SetText(sb.ToString());
        }
        catch (Exception)
        {
            // 剪贴板偶发被其他进程占用；只读查看器静默跳过
        }
    }

    private static bool LooksNumeric(string s)
    {
        var seenDigit = false;
        foreach (var ch in s)
        {
            if (ch is >= '0' and <= '9')
            {
                seenDigit = true;
            }
            else if (ch is not ('.' or '-' or '+' or ',' or 'e' or 'E' or ' ' or '%'))
            {
                return false;
            }
        }

        return seenDigit;
    }

    /// <summary>0 -> A, 25 -> Z, 26 -> AA</summary>
    public static string ColumnName(int index)
    {
        if (index < 0)
        {
            return string.Empty;
        }

        Span<char> buf = stackalloc char[8];
        var i = buf.Length;
        index++;
        while (index > 0 && i > 0)
        {
            index--;
            buf[--i] = (char)('A' + (index % 26));
            index /= 26;
        }

        return new string(buf[i..]);
    }

    private void RaiseViewportChanged() => ViewportChanged?.Invoke(this, EventArgs.Empty);

    private void RaiseActiveCellChanged() => ActiveCellChanged?.Invoke(this, EventArgs.Empty);
}
