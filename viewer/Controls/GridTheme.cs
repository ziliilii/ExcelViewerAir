using System.Windows.Media;

namespace ExcelViewer.Controls;

/// <summary>自绘表格直接复用冻结画刷，避免滚动时逐格查找资源。</summary>
internal sealed class GridTheme(bool dark)
{
    public static readonly GridTheme Light = new(false);
    public static readonly GridTheme Dark = new(true);

    public readonly Brush HeaderBackground = Frozen(dark ? "#2B323D" : "#F3F3F3");
    public readonly Brush DetectedHeaderBackground = Frozen(dark ? "#253F55" : "#EAF1F9");
    public readonly Brush GutterBackground = Frozen(dark ? "#282F39" : "#F3F3F3");
    public readonly Brush RowBackground = Frozen(dark ? "#191E25" : "#FFFFFF");
    public readonly Brush RowAltBackground = Frozen(dark ? "#1D232B" : "#FAFAFA");
    public readonly Brush SearchRowBackground = Frozen(dark ? "#3A3323" : "#FFF7D6");
    public readonly Brush SelectionBackground = Frozen(dark ? "#23384D" : "#EDF4FC");
    public readonly Brush SelectionBorder = Frozen(dark ? "#79C6FF" : "#005FB8");
    public readonly Brush EmptyAreaBackground = Frozen(dark ? "#161A20" : "#F3F3F3");
    public readonly Brush GridLine = Frozen(dark ? "#333B46" : "#E3E3E3");
    public readonly Brush HeaderLine = Frozen(dark ? "#4E5966" : "#CFCFCF");
    public readonly Brush CellText = Frozen(dark ? "#EBEFF4" : "#202020");
    public readonly Brush MutedText = Frozen(dark ? "#A7B1BF" : "#999999");
    public readonly Brush MatchHighlight = Frozen(dark ? "#73551A" : "#FFE96B");
    public readonly Brush ActiveMatchBorder = Frozen(dark ? "#FBC65B" : "#E8A33D");
    public readonly Brush FormulaMarker = Frozen(dark ? "#53D7AA" : "#00855B");
    public readonly Brush CommentMarker = Frozen(dark ? "#FF7474" : "#B22222");

    private static Brush Frozen(string hex)
    {
        var brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
        brush.Freeze();
        return brush;
    }
}
