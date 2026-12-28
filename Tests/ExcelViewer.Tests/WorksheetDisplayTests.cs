using System.Runtime.ExceptionServices;
using System.Diagnostics;
using System.Text;
using System.Windows.Forms;

namespace ExcelViewer.Tests;

public class WorksheetDisplayTests
{
    [Fact]
    public void Form_UsesApplicationIcon()
    {
        RunInSta(() =>
        {
            using var form = new Form1();
            using var expected = new Icon(typeof(Form1), "Assets.ExcelViewer.ico");
            using var actualBitmap = Assert.IsType<Icon>(form.Icon).ToBitmap();
            using var expectedBitmap = expected.ToBitmap();
            Assert.Equal(expectedBitmap.Size, actualBitmap.Size);
            for (var y = 0; y < expectedBitmap.Height; y++)
                for (var x = 0; x < expectedBitmap.Width; x++)
                    Assert.Equal(expectedBitmap.GetPixel(x, y), actualBitmap.GetPixel(x, y));
        });
    }

    [Fact]
    public void StartupPath_LoadsWorkbookAfterFormIsShown()
    {
        var path = Path.Combine(Path.GetTempPath(), $"Excel Viewer {Guid.NewGuid()}.xlsx");
        try
        {
            File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "fixture.xlsx"), path);
            RunInSta(() =>
            {
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                using var form = new Form1(path)
                {
                    WindowState = FormWindowState.Normal,
                    ShowInTaskbar = false,
                    Opacity = 0
                };
                form.Show();
                var grid = Assert.Single(form.Controls.OfType<DataGridView>());
                var timeout = Stopwatch.StartNew();
                while (grid.RowCount == 0 && timeout.Elapsed < TimeSpan.FromSeconds(10))
                {
                    Application.DoEvents();
                    Thread.Sleep(10);
                }

                Assert.Equal($"{Path.GetFileName(path)} - Excel Viewer", form.Text);
                Assert.True(grid.RowCount > 0);
                Assert.Equal("한글", grid.Rows[0].Cells[0].FormattedValue);
            });
        }
        finally
        {
            File.Delete(path);
        }
    }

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
