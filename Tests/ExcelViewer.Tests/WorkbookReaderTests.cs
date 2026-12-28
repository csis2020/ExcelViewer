using System.Text;
using ExcelDataReader.Exceptions;
using System.Drawing;
using BorderStyle = NPOI.SS.UserModel.BorderStyle;

namespace ExcelViewer.Tests;

public class WorkbookReaderTests
{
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
