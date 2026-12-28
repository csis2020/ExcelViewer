using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using BorderStyle = NPOI.SS.UserModel.BorderStyle;

namespace ExcelViewer;

internal sealed record CellBorder(BorderStyle Style, Color Color);
internal sealed record CellDecoration(Color? Fill, Color? Text, CellBorder Left, CellBorder Top, CellBorder Right, CellBorder Bottom);
internal sealed record MergedRange(int FirstRow, int LastRow, int FirstColumn, int LastColumn)
{
    public bool Contains(int row, int column) =>
        row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;
}

internal static class WorkbookFormatting
{
    public static void Read(string path, List<Worksheet> sheets)
    {
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var workbook = WorkbookFactory.Create(stream);
        try
        {
            for (var sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++)
            {
                var sheet = workbook.GetSheetAt(sheetIndex);
                var result = sheets[sheetIndex];
                var styleCache = new Dictionary<short, CellDecoration>();
                var maxColumn = result.ColumnCount;
                var maxRow = result.Rows.Count - 1;

                for (var index = 0; index < sheet.NumMergedRegions; index++)
                {
                    var range = sheet.GetMergedRegion(index);
                    result.MergedRanges.Add(new MergedRange(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn));
                    maxColumn = Math.Max(maxColumn, range.LastColumn + 1);
                    maxRow = Math.Max(maxRow, range.LastRow);
                }

                foreach (IRow row in sheet)
                {
                    foreach (ICell cell in row.Cells)
                    {
                        var style = cell.CellStyle;
                        if (!styleCache.TryGetValue(style.Index, out var decoration))
                        {
                            decoration = CreateDecoration(workbook, style);
                            styleCache.Add(style.Index, decoration);
                        }

                        if (decoration.Fill is null && decoration.Text is null &&
                            decoration.Left.Style == BorderStyle.None && decoration.Right.Style == BorderStyle.None &&
                            decoration.Top.Style == BorderStyle.None && decoration.Bottom.Style == BorderStyle.None)
                            continue;

                        result.Decorations[(row.RowNum, cell.ColumnIndex)] = decoration;
                        maxColumn = Math.Max(maxColumn, cell.ColumnIndex + 1);
                        maxRow = Math.Max(maxRow, row.RowNum);
                    }
                }

                while (result.Rows.Count <= maxRow)
                    result.Rows.Add(Array.Empty<object?>());
                sheets[sheetIndex] = result with { ColumnCount = maxColumn };
            }
        }
        finally
        {
            workbook.Close();
        }
    }

    private static CellDecoration CreateDecoration(IWorkbook workbook, ICellStyle style)
    {
        var xssf = style as XSSFCellStyle;
        // This library treats an omitted applyBorder as false, unlike Excel.
        if (xssf is not null && xssf.GetCoreXf().borderIdSpecified)
            xssf.GetCoreXf().applyBorder = true;
        var palette = (workbook as HSSFWorkbook)?.GetCustomPalette();
        var font = workbook.GetFontAt(style.FontIndex);
        var text = font is XSSFFont xssfFont ? Resolve(xssfFont.GetXSSFColor(), palette, font.Color) : Resolve(null, palette, font.Color);
        var fill = style.FillPattern == FillPattern.NoFill ? null :
            Resolve(xssf?.FillForegroundXSSFColor, palette, style.FillForegroundColor);
        return new CellDecoration(fill, text,
            new CellBorder(style.BorderLeft, Resolve(xssf?.LeftBorderXSSFColor, palette, style.LeftBorderColor) ?? Color.Black),
            new CellBorder(style.BorderTop, Resolve(xssf?.TopBorderXSSFColor, palette, style.TopBorderColor) ?? Color.Black),
            new CellBorder(style.BorderRight, Resolve(xssf?.RightBorderXSSFColor, palette, style.RightBorderColor) ?? Color.Black),
            new CellBorder(style.BorderBottom, Resolve(xssf?.BottomBorderXSSFColor, palette, style.BottomBorderColor) ?? Color.Black));
    }

    private static Color? Resolve(XSSFColor? color, HSSFPalette? palette, short index)
    {
        byte[]? rgb = color?.GetRgbWithTint() ?? color?.RGB;
        if (rgb is { Length: >= 3 })
            return Color.FromArgb(rgb[0], rgb[1], rgb[2]);
        HSSFColor? indexed = palette?.GetColor(index);
        var triplet = indexed?.GetTriplet();
        return triplet is { Length: >= 3 } ? Color.FromArgb(triplet[0], triplet[1], triplet[2]) : null;
    }
}
