using System.Windows;
using ExcelViewer.Controls;
using ExcelViewer.Model;

namespace ExcelViewer;

internal static class GridSelfTest
{
    public static int Run()
    {
        static void Check(bool ok, string label)
        {
            if (!ok)
            {
                throw new InvalidOperationException(label);
            }
        }

        try
        {
            var sheet = new Sheet("sizes", new StringPool()) { FreezeRows = 1, FreezeCols = 1 };
            for (var i = 0; i < 500; i++)
            {
                sheet.BeginRow();
                sheet.AddCell("ID");
                sheet.AddCell(i == 499 ? new string('长', 100) : "短");
                sheet.AddMultilineCell("第一行\n第二行");
                sheet.EndRow();
            }
            sheet.Finish();

            var grid = new ExcelGrid();
            grid.SetSheet(sheet, false);
            grid.Measure(new Size(800, 400));
            grid.Arrange(new Rect(0, 0, 800, 400));
            var model = grid.Model;
            model.SetColumnWidth(1, 910);
            model.SetRowHeight(0, 48);
            model.SetRowHeight(2, 72);
            grid.SetSheet(sheet, true);
            Check(model.GetColumnWidth(1) == 910 && model.GetRowHeight(2) == 72, "刷新保留尺寸");
            Check(grid.HitEdge(new Point(20, 74)) == (true, 0), "冻结行边界");
            Check(grid.HitEdge(new Point(model.ColumnRight(0), 10)) == (false, 0), "冻结列边界");
            grid.ScrollToRowOffset(32);
            Check(grid.TopVisibleRow == 2 && grid.RowAtY(73) == 0 && grid.RowAtY(74) == 2, "滚动后行号");
            Check(grid.HitEdge(new Point(20, 136)) == (true, 2), "滚动后分隔线");
            grid.AutoFitRow(1);
            Check(model.GetRowHeight(1) > 30, "单元格内换行");
            grid.AutoFitRow(2);
            Check(model.GetRowHeight(2) == model.GetRowHeight(1), "自适应缩小行高");
            var fit = grid.AutoFitColumnAsync(1);
            Check(fit.IsCompletedSuccessfully, "小表自适应同步完成");
            Check(model.GetColumnWidth(1) == GridModel.MaxAutoColumnWidth, "自适应检查第 500 行的内容并限制宽度");
            model.SetColumnWidth(1, 90);
            grid.AutoFitRow(499);
            Check(model.GetRowHeight(499) > 100, "长文本按列宽折行");
            grid.GoToCell(499, 1);
            Check(grid.TopVisibleRow <= 499 && grid.TopVisibleRow + grid.VisibleRowCount > 499, "末行定位");

            var random = new Random(53);
            var heights = Enumerable.Repeat(GridModel.DefaultRowHeight, sheet.RowCount).ToArray();
            grid.SetSheet(sheet, false);
            Check(model.GetColumnWidth(1) < 90 && model.GetRowHeight(2) == 22, "新工作表尺寸隔离");
            for (var i = 0; i < 2000; i++)
            {
                var row = random.Next(sheet.RowCount);
                var height = random.Next(1, 200);
                model.SetRowHeight(row, height);
                heights[row] = Math.Max(height, GridModel.MinRowHeight);
            }
            double y = 0;
            for (var r = 0; r < heights.Length; r++)
            {
                Check(model.RowOffset(r) == y && model.RowAt(y) == r, "上边界");
                y += heights[r];
                Check(model.RowAt(y - 0.25) == r, "下边界");
            }
            Check(model.TotalHeight == y + model.HeaderHeight && model.RowAt(y) == -1, "总高度");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }
}
