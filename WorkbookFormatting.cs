using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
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
    public static WorkbookFont Read(string path, List<Worksheet> sheets)
    {
        using var stream = OpenFormattingStream(path);
        var workbook = WorkbookFactory.Create(stream);
        try
        {
            for (var sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++)
            {
                var sheet = workbook.GetSheetAt(sheetIndex);
                var result = sheets[sheetIndex];
                var defaultColumnWidth = sheet is XSSFSheet xssfSheet ? ReadDefaultColumnWidth(xssfSheet) : null;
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
                {
                    result.Rows.Add(Array.Empty<object?>());
                    var row = sheet.GetRow(result.RowHeights.Count);
                    result.RowHeights.Add(row is null ? sheet.DefaultRowHeightInPoints :
                        row.ZeroHeight ? 0 : row.HeightInPoints);
                }
                for (var column = 0; column < maxColumn; column++)
                {
                    var width = column < result.ColumnWidths.Count
                        ? result.ColumnWidths[column]
                        : sheet.IsColumnHidden(column) ? 0 : sheet.GetColumnWidth(column) / 256.0;
                    if (sheet is HSSFSheet hssf && hssf.Sheet.ColumnInfos.FindColumnInfo(column) is not null)
                        width = sheet.IsColumnHidden(column) ? 0 : sheet.GetColumnWidth(column) / 256.0;
                    else if (sheet is HSSFSheet hssfDefaults && hssfDefaults.DefaultColumnWidth != 8)
                        width = hssfDefaults.DefaultColumnWidth;
                    else if (sheet is XSSFSheet xssf && defaultColumnWidth is not null &&
                        !sheet.IsColumnHidden(column) &&
                        xssf.GetColumnHelper().GetColumn(column, false)?.IsSetWidth() != true)
                        width = defaultColumnWidth.Value;

                    if (column < result.ColumnWidths.Count)
                        result.ColumnWidths[column] = width;
                    else
                        result.ColumnWidths.Add(width);
                }
                sheets[sheetIndex] = result with { ColumnCount = maxColumn };
            }
            var defaultFont = workbook.GetFontAt(0);
            return new WorkbookFont(defaultFont.FontName, defaultFont.FontHeightInPoints);
        }
        finally
        {
            workbook.Close();
        }
    }

    private static Stream OpenFormattingStream(string path)
    {
        static FileStream OpenFile(string filePath) =>
            File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);

        var extension = Path.GetExtension(path);
        if (!extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) &&
            !extension.Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
            return OpenFile(path);

        using var original = OpenFile(path);
        if (original.ReadByte() != 'P' || original.ReadByte() != 'K')
            return OpenFile(path);
        original.Position = 0;
        XDocument? styles = null;
        using (var archive = new ZipArchive(original, ZipArchiveMode.Read, leaveOpen: true))
        {
            var entry = archive.GetEntry("xl/styles.xml");
            if (entry is not null)
            {
                using var input = entry.Open();
                using var xml = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
                var document = XDocument.Load(xml);
                var root = document.Root;
                if (root is not null)
                {
                    var ns = root.Name.Namespace;
                    var cellXfs = root.Element(ns + "cellXfs");
                    if (cellXfs is not null && root.Element(ns + "cellStyleXfs") is null)
                    {
                        // NPOI expects a base style even when the workbook omits it.
                        cellXfs.AddBeforeSelf(new XElement(ns + "cellStyleXfs",
                            new XAttribute("count", 1),
                            new XElement(ns + "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0),
                                new XAttribute("fillId", 0), new XAttribute("borderId", 0))));
                        styles = document;
                    }
                }
            }
        }

        if (styles is null)
            return OpenFile(path);

        var copy = new MemoryStream();
        try
        {
            original.Position = 0;
            original.CopyTo(copy);
            using (var archive = new ZipArchive(copy, ZipArchiveMode.Update, leaveOpen: true))
            {
                archive.GetEntry("xl/styles.xml")!.Delete();
                using var output = archive.CreateEntry("xl/styles.xml").Open();
                styles.Save(output);
            }
            copy.Position = 0;
            return copy;
        }
        catch
        {
            copy.Dispose();
            throw;
        }
    }

    private static double? ReadDefaultColumnWidth(XSSFSheet sheet)
    {
        using var stream = sheet.GetPackagePart().GetInputStream();
        using var xml = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        while (xml.Read())
        {
            if (xml.NodeType != XmlNodeType.Element)
                continue;
            if (xml.LocalName == "sheetFormatPr")
            {
                var value = xml.GetAttribute("defaultColWidth");
                return value is null ? null : XmlConvert.ToDouble(value);
            }
            if (xml.LocalName == "sheetData")
                break;
        }
        return null;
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
