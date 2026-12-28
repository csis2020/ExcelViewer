using System.Text;
using ExcelDataReader.Exceptions;
using System.Drawing;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using BorderStyle = NPOI.SS.UserModel.BorderStyle;

namespace ExcelViewer.Tests;

public class WorkbookReaderTests
{
    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsm")]
    public void Read_MissingBaseStyles_PreservesCellFormattingAndOriginal(string extension)
    {
        var path = Path.Combine(Path.GetTempPath(), $"ExcelViewer-{Guid.NewGuid()}{extension}");
        try
        {
            File.Copy(FixturePath("styled.xlsx"), path);
            using (var archive = ZipFile.Open(path, ZipArchiveMode.Update))
            {
                var entry = archive.GetEntry("xl/styles.xml")!;
                XDocument styles;
                using (var input = entry.Open())
                    styles = XDocument.Load(input);
                var root = styles.Root!;
                var ns = root.Name.Namespace;
                root.Element(ns + "cellStyleXfs")!.Remove();
                root.Element(ns + "cellStyles")?.Remove();
                foreach (var xf in root.Element(ns + "cellXfs")!.Elements(ns + "xf"))
                    xf.Attribute("xfId")?.Remove();
                entry.Delete();
                using var output = archive.CreateEntry("xl/styles.xml").Open();
                styles.Save(output);
            }

            var original = File.ReadAllBytes(path);
            var sheet = Assert.Single(WorkbookReader.Read(path).Sheets);
            Assert.Equal("merged", sheet.Rows[0][0]);
            Assert.Contains(new MergedRange(0, 1, 0, 2), sheet.MergedRanges);
            Assert.Equal(Color.FromArgb(255, 0, 0), sheet.Decorations[(0, 0)].Fill);
            Assert.Equal(BorderStyle.Medium, sheet.Decorations[(0, 0)].Right.Style);
            Assert.Equal(original, File.ReadAllBytes(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Read_XlsWithXlsxExtension_StillLoads()
    {
        var path = Path.Combine(Path.GetTempPath(), $"ExcelViewer-{Guid.NewGuid()}.xlsx");
        try
        {
            File.Copy(FixturePath("styled.xls"), path);
            var sheet = Assert.Single(WorkbookReader.Read(path).Sheets);
            Assert.Equal("merged", sheet.Rows[0][0]);
            Assert.Equal(Color.FromArgb(255, 0, 0), sheet.Decorations[(0, 0)].Fill);
        }
        finally
        {
            File.Delete(path);
        }
    }

    static WorkbookReaderTests()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    [Theory]
    [InlineData("fixture.xlsx")]
    [InlineData("fixture.xls")]
    public void Read_ExcelFile_PreservesSheetsAndCellPositions(string fileName)
    {
        var workbook = WorkbookReader.Read(FixturePath(fileName));

        Assert.Equal(3, workbook.Sheets.Count);
        var first = workbook.Sheets[0];
        Assert.Equal("첫번째", first.Name);
        Assert.Equal(28, first.ColumnCount);
        Assert.Equal(3, first.Rows.Count);
        Assert.Equal("한글", first.Rows[0][0]);
        Assert.Null(first.Rows[0][1]);
        Assert.Equal(42.5, first.Rows[0][2]);
        Assert.Empty(first.Rows[1]);
        Assert.True(Assert.IsType<bool>(first.Rows[2][27]));

        var second = workbook.Sheets[1];
        Assert.Equal("두번째", second.Name);
        Assert.Equal("다른 시트", second.Rows[0][0]);

        var empty = workbook.Sheets[2];
        Assert.Equal("빈 시트", empty.Name);
        Assert.Empty(empty.Rows);
        Assert.Equal(0, empty.ColumnCount);
    }

    [Theory]
    [InlineData("fixture.xlsx")]
    [InlineData("fixture.xls")]
    public void Read_ExcelFile_DoesNotChangeFile(string fileName)
    {
        var path = FixturePath(fileName);
        var original = File.ReadAllBytes(path);

        WorkbookReader.Read(path);

        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData("styled.xlsx")]
    [InlineData("styled.xls")]
    public void Read_StyledFile_PreservesColorsBordersAndMergedRange(string fileName)
    {
        var workbook = WorkbookReader.Read(FixturePath(fileName));
        var sheet = Assert.Single(workbook.Sheets);
        Assert.True(workbook.SupportsFormatting);
        Assert.Equal("merged", sheet.Rows[0][0]);
        Assert.Contains(new MergedRange(0, 1, 0, 2), sheet.MergedRanges);
        Assert.True(sheet.Rows.Count >= 4);
        Assert.True(sheet.ColumnCount >= 5);
        var style = sheet.Decorations[(0, 0)];
        Assert.Equal(Color.FromArgb(255, 0, 0), style.Fill);
        Assert.Equal(Color.FromArgb(0, 0, 255), style.Text);
        Assert.Equal(BorderStyle.Thin, style.Left.Style);
        Assert.Equal(BorderStyle.Medium, style.Right.Style);
        Assert.Equal(BorderStyle.Dashed, style.Top.Style);
        Assert.Equal(BorderStyle.Thin, style.Bottom.Style);
        Assert.Equal(Color.FromArgb(0, 255, 0), sheet.Decorations[(3, 4)].Fill);
    }

    [Fact]
    public void Read_ThemeColor_ResolvesTint()
    {
        var sheet = Assert.Single(WorkbookReader.Read(FixturePath("styled.xlsx")).Sheets);
        Assert.Equal(Color.FromArgb(149, 179, 215), sheet.Decorations[(4, 5)].Fill);
        Assert.Equal(Color.FromArgb(0, 128, 0), sheet.Decorations[(0, 0)].Left.Color);
    }

    [Theory]
    [InlineData("layout-dates.xlsx")]
    [InlineData("layout-dates-1904.xlsx")]
    [InlineData("layout-dates.xls")]
    public void Read_LayoutAndDates_PreservesSizesAndDisplayFormats(string fileName)
    {
        var oldCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            var sheet = Assert.Single(WorkbookReader.Read(FixturePath(fileName)).Sheets);
            Assert.Equal(18, sheet.ColumnWidths[0], 2);
            Assert.Equal(9, sheet.ColumnWidths[1], 2);
            Assert.Equal(0, sheet.ColumnWidths[2]);
            Assert.Equal(8.43, sheet.ColumnWidths[3], 2);
            Assert.Equal(8, sheet.ColumnWidths[5], 2);
            Assert.Equal(30, sheet.RowHeights[0], 2);
            Assert.Equal(15, sheet.RowHeights[1], 2);
            Assert.Equal(0, sheet.RowHeights[2]);
            Assert.Equal(new DateTime(2026, 3, 5, 13, 47, 0), sheet.Rows[0][0]);
            Assert.Equal("2026-03-05", sheet.DisplayValue(0, 0));
            Assert.Equal("13:47", sheet.DisplayValue(0, 1));
            Assert.Equal("2026-03-05 13:47", sheet.DisplayValue(0, 3));
            Assert.IsType<TimeSpan>(sheet.Rows[3][0]);
            Assert.Equal("26:45", sheet.DisplayValue(3, 0));
            Assert.Equal("1:47 PM", sheet.DisplayValue(3, 1));
            Assert.Contains(new MergedRange(0, 1, 3, 4), sheet.MergedRanges);
            Assert.False(sheet.HasUnsupportedDateFormats);
        }
        finally
        {
            CultureInfo.CurrentCulture = oldCulture;
        }
    }

    [Fact]
    public void WorksheetLayout_ConvertsExcelUnitsToPixels()
    {
        Assert.Equal(40, WorksheetLayout.RowHeight(30, 96, 3));
        Assert.Equal(60, WorksheetLayout.RowHeight(30, 144, 3));
        Assert.Equal(21, WorksheetLayout.RowHeight(15.375, 96, 3));
        Assert.Equal(126, WorksheetLayout.ColumnWidth(18, 7, 5));
        Assert.Equal(5, WorksheetLayout.ColumnWidth(0.1, 7, 5));
    }

    [Theory]
    [InlineData("default-width.xlsx", 12.5)]
    [InlineData("default-width.xls", 12)]
    public void Read_ColumnWidth_UsesSheetDefaultUnlessOverridden(string fileName, double expectedDefault)
    {
        var sheet = Assert.Single(WorkbookReader.Read(FixturePath(fileName)).Sheets);
        Assert.Equal(expectedDefault, sheet.ColumnWidths[0], 2);
        Assert.Equal(8, sheet.ColumnWidths[1], 2);
        Assert.Equal(24, sheet.RowHeights[0], 2);
        Assert.Equal(12, sheet.RowHeights[1], 2);
    }

    [Fact]
    public void WorksheetLayout_MergedCellsUseIndividualVisibleSizes()
    {
        var range = new MergedRange(0, 2, 0, 2);
        var widths = new[] { 110, 0, 80 };
        var heights = new[] { 40, 0, 20 };
        var layout = WorksheetLayout.MergedCell(range, 2, 2, new Rectangle(110, 40, 80, 20),
            column => widths[column], row => heights[row]);
        Assert.Equal(new Rectangle(0, 0, 190, 60), layout.Bounds);
        Assert.False(layout.Left);
        Assert.False(layout.Top);
        Assert.True(layout.Right);
        Assert.True(layout.Bottom);

        var hiddenStart = WorksheetLayout.MergedCell(range, 2, 2, new Rectangle(0, 0, 80, 20),
            column => column == 2 ? 80 : 0, row => row == 2 ? 20 : 0);
        Assert.Equal(new Rectangle(0, 0, 80, 20), hiddenStart.Bounds);
        Assert.True(hiddenStart.Left && hiddenStart.Right && hiddenStart.Top && hiddenStart.Bottom);
    }

    [Fact]
    public void Read_InvalidFile_Throws()
    {
        Assert.Throws<HeaderException>(() => WorkbookReader.Read(FixturePath("invalid.xlsx")));
    }

    [Fact]
    public void Read_MissingFile_Throws()
    {
        Assert.Throws<FileNotFoundException>(() => WorkbookReader.Read(FixturePath("missing.xlsx")));
    }

    private static string FixturePath(string name) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", name);
}
