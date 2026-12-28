using System.Runtime.ExceptionServices;
using System.Text;
using System.Windows.Forms;

namespace ExcelViewer.Tests;

public class WorksheetDisplayTests
{
    [Theory]
    [InlineData("layout-dates.xlsx")]
    [InlineData("layout-dates.xls")]
    public void ShowWorkbook_AppliesDimensionsAndDateDisplay(string fileName)
    {
        RunInSta(() =>
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var path = Path.Combine(AppContext.BaseDirectory, "Fixtures", fileName);
            var workbook = WorkbookReader.Read(path);
            using var form = new Form1 { WindowState = FormWindowState.Normal };
            form.CreateControl();
            form.ShowWorkbook(workbook, path);
            var grid = Assert.Single(form.Controls.OfType<DataGridView>());

            Assert.Equal(WorksheetLayout.RowHeight(30, grid.DeviceDpi, grid.RowTemplate.MinimumHeight),
                grid.Rows[0].Height);
            Assert.Equal(WorksheetLayout.RowHeight(15, grid.DeviceDpi, grid.RowTemplate.MinimumHeight),
                grid.Rows[1].Height);
            Assert.False(grid.Rows[2].Visible);
            Assert.False(grid.Columns[2].Visible);
            Assert.True(grid.Columns[0].Width > grid.Columns[1].Width);
            Assert.Equal("2026-03-05", grid.Rows[0].Cells[0].FormattedValue);
            Assert.Equal("13:47", grid.Rows[0].Cells[1].FormattedValue);
        });
    }

    [Theory]
    [InlineData("default-width.xlsx")]
    [InlineData("default-width.xls")]
    public void ShowWorkbook_AppliesSheetDefaultSizes(string fileName)
    {
        RunInSta(() =>
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var path = Path.Combine(AppContext.BaseDirectory, "Fixtures", fileName);
            using var form = new Form1 { WindowState = FormWindowState.Normal };
            form.CreateControl();
            form.ShowWorkbook(WorkbookReader.Read(path), path);
            var grid = Assert.Single(form.Controls.OfType<DataGridView>());

            Assert.Equal(WorksheetLayout.RowHeight(24, grid.DeviceDpi, grid.RowTemplate.MinimumHeight),
                grid.Rows[0].Height);
            Assert.Equal(WorksheetLayout.RowHeight(12, grid.DeviceDpi, grid.RowTemplate.MinimumHeight),
                grid.Rows[1].Height);
            Assert.True(grid.Columns[0].Width > grid.Columns[1].Width);
        });
    }

    private static void RunInSta(Action action)
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try { action(); }
            catch (Exception exception) { error = exception; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null)
            ExceptionDispatchInfo.Capture(error).Throw();
    }
}
