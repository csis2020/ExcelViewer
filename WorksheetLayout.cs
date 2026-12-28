namespace ExcelViewer;

internal readonly record struct MergedCellLayout(Rectangle Bounds, bool Left, bool Top, bool Right, bool Bottom);

internal static class WorksheetLayout
{
    public static int RowHeight(double points, int dpi, int minimumHeight) =>
        Math.Clamp((int)Math.Round(points * dpi / 72.0, MidpointRounding.AwayFromZero), minimumHeight, 65536);

    public static int ColumnWidth(double characters, int maxDigitWidth, int minimumWidth) =>
        Math.Clamp((int)Math.Floor((256 * characters + Math.Floor(128.0 / maxDigitWidth)) * maxDigitWidth / 256),
            minimumWidth, 65536);

    public static MergedCellLayout MergedCell(MergedRange range, int row, int column, Rectangle cellBounds,
        Func<int, int> columnWidth, Func<int, int> rowHeight)
    {
        var x = cellBounds.X;
        var y = cellBounds.Y;
        var width = 0;
        var height = 0;
        var left = true;
        var right = true;
        var top = true;
        var bottom = true;
        for (var i = range.FirstColumn; i <= range.LastColumn; i++)
        {
            var size = columnWidth(i);
            width += size;
            if (i < column) { x -= size; left &= size == 0; }
            if (i > column) right &= size == 0;
        }
        for (var i = range.FirstRow; i <= range.LastRow; i++)
        {
            var size = rowHeight(i);
            height += size;
            if (i < row) { y -= size; top &= size == 0; }
            if (i > row) bottom &= size == 0;
        }
        return new MergedCellLayout(new Rectangle(x, y, width, height), left, top, right, bottom);
    }
}
