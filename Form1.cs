namespace ExcelViewer;

public partial class Form1 : Form
{
    private static readonly Icon AppIcon = new(typeof(Form1), "Assets.ExcelViewer.ico");
    private readonly ToolStripMenuItem openMenuItem = new("열기(&O)...");
    private readonly ToolStripComboBox sheetSelector = new();
    private readonly ToolStripStatusLabel statusLabel = new("파일 > 열기에서 Excel 파일을 선택하세요.");
    private readonly DataGridView grid = new();
    private Workbook? workbook;
    private Worksheet? currentSheet;

    public Form1()
    {
        InitializeComponent();

        Icon = AppIcon;
        Text = "Excel Viewer";
        MinimumSize = new Size(640, 400);
        WindowState = FormWindowState.Maximized;

        var menu = new MenuStrip();
        var fileMenu = new ToolStripMenuItem("파일(&F)");
        openMenuItem.ShortcutKeys = Keys.Control | Keys.O;
        openMenuItem.Click += OpenFile;
        fileMenu.DropDownItems.Add(openMenuItem);
        menu.Items.Add(fileMenu);

        var toolbar = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden };
        toolbar.Items.Add(new ToolStripLabel("시트:"));
        sheetSelector.DropDownStyle = ComboBoxStyle.DropDownList;
        sheetSelector.AutoSize = false;
        sheetSelector.Width = 220;
        sheetSelector.Enabled = false;
        sheetSelector.SelectedIndexChanged += (_, _) => ShowSelectedSheet();
        toolbar.Items.Add(sheetSelector);

        grid.Dock = DockStyle.Fill;
        grid.ReadOnly = true;
        grid.VirtualMode = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AllowUserToOrderColumns = false;
        grid.AllowUserToResizeRows = false;
        grid.RowHeadersWidth = 75;
        grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
        grid.CellValueNeeded += GridCellValueNeeded;
        grid.CellFormatting += GridCellFormatting;
        grid.CellPainting += GridCellPainting;
        grid.RowHeightInfoNeeded += GridRowHeightInfoNeeded;
        grid.RowPostPaint += GridRowPostPaint;

        var status = new StatusStrip();
        status.Items.Add(statusLabel);

        Controls.Add(grid);
        Controls.Add(toolbar);
        Controls.Add(menu);
        Controls.Add(status);
        MainMenuStrip = menu;
    }

    internal Form1(string? startupPath) : this()
    {
        if (startupPath is not null)
            Shown += async (_, _) => await LoadFileAsync(startupPath);
    }

    private async void OpenFile(object? sender, EventArgs e)
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Excel 파일 열기",
            Filter = "Excel 파일 (*.xlsx;*.xls;*.xlsm;*.xlsb)|*.xlsx;*.xls;*.xlsm;*.xlsb|모든 파일 (*.*)|*.*",
            CheckFileExists = true
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        await LoadFileAsync(dialog.FileName);
    }

    private async Task LoadFileAsync(string path)
    {
        openMenuItem.Enabled = false;
        sheetSelector.Enabled = false;
        statusLabel.Text = "파일을 읽는 중입니다...";
        UseWaitCursor = true;

        try
        {
            var loaded = await Task.Run(() => WorkbookReader.Read(path));
            if (IsDisposed) return;

            ShowWorkbook(loaded, path);
        }
        catch (Exception ex)
        {
            if (!IsDisposed)
            {
                statusLabel.Text = "파일을 열지 못했습니다.";
                MessageBox.Show(this, $"파일을 열지 못했습니다.\n\n{ex.Message}",
                    "Excel Viewer", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        finally
        {
            if (!IsDisposed)
            {
                openMenuItem.Enabled = true;
                sheetSelector.Enabled = sheetSelector.Items.Count > 0;
                UseWaitCursor = false;
            }
        }
    }

    internal void ShowWorkbook(Workbook loaded, string path)
    {
        workbook = loaded;
        currentSheet = null;
        sheetSelector.Items.Clear();
        foreach (var sheet in workbook.Sheets)
            sheetSelector.Items.Add(sheet.Name);

        Text = $"{Path.GetFileName(path)} - Excel Viewer";
        if (sheetSelector.Items.Count > 0)
            sheetSelector.SelectedIndex = 0;
        else
        {
            grid.RowCount = 0;
            grid.Columns.Clear();
            statusLabel.Text = "표시할 시트가 없습니다.";
        }
    }

    private void ShowSelectedSheet()
    {
        if (workbook is null || sheetSelector.SelectedIndex < 0)
            return;

        currentSheet = workbook.Sheets[sheetSelector.SelectedIndex];
        grid.RowCount = 0;
        grid.Columns.Clear();
        using var font = new Font(workbook.DefaultFont.Name, workbook.DefaultFont.SizeInPoints, GraphicsUnit.Point);
        using var graphics = grid.CreateGraphics();
        var maxDigitWidth = Enumerable.Range(0, 10)
            .Max(digit => TextRenderer.MeasureText(graphics, digit.ToString(), font, Size.Empty,
                TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width);
        var columnCount = Math.Max(currentSheet.ColumnCount, currentSheet.Rows.Count > 0 ? 1 : 0);
        for (var i = 0; i < columnCount; i++)
        {
            var column = new DataGridViewTextBoxColumn
            {
                Name = $"column{i}",
                HeaderText = ColumnName(i),
                SortMode = DataGridViewColumnSortMode.NotSortable
            };
            if (i < currentSheet.ColumnWidths.Count && currentSheet.ColumnWidths[i] > 0)
                column.Width = WorksheetLayout.ColumnWidth(currentSheet.ColumnWidths[i], maxDigitWidth, column.MinimumWidth);
            grid.Columns.Add(column);
        }
        grid.RowCount = currentSheet.Rows.Count;
        grid.CurrentCell = null;
        for (var i = 0; i < columnCount && i < currentSheet.ColumnWidths.Count; i++)
            if (currentSheet.ColumnWidths[i] == 0)
                grid.Columns[i].Visible = false;
        for (var i = 0; i < currentSheet.RowHeights.Count; i++)
            if (currentSheet.RowHeights[i] == 0)
                grid.Rows[i].Visible = false;

        var warning = workbook.SupportsFormatting ? "" : " — XLSB 색상, 테두리 및 병합은 표시되지 않습니다.";
        if (currentSheet.HasUnsupportedDateFormats)
            warning += " — 일부 날짜/시간 서식은 지원되지 않습니다.";
        statusLabel.Text = $"{currentSheet.Name} — {currentSheet.Rows.Count:N0}행, {currentSheet.ColumnCount:N0}열{warning}";
    }

    private void GridCellValueNeeded(object? sender, DataGridViewCellValueEventArgs e)
    {
        if (currentSheet is null || e.RowIndex < 0 || e.RowIndex >= currentSheet.Rows.Count)
            return;

        if (e.ColumnIndex >= 0)
            e.Value = currentSheet.DisplayValue(e.RowIndex, e.ColumnIndex);
    }

    private void GridRowHeightInfoNeeded(object? sender, DataGridViewRowHeightInfoNeededEventArgs e)
    {
        if (currentSheet is not null && e.RowIndex >= 0 && e.RowIndex < currentSheet.RowHeights.Count &&
            currentSheet.RowHeights[e.RowIndex] > 0)
            e.Height = WorksheetLayout.RowHeight(currentSheet.RowHeights[e.RowIndex], grid.DeviceDpi, e.MinimumHeight);
    }

    private void GridCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (currentSheet is null || e.RowIndex < 0 || e.ColumnIndex < 0)
            return;

        var range = currentSheet.MergedRanges.Find(r => r.Contains(e.RowIndex, e.ColumnIndex));
        var key = range is null ? (e.RowIndex, e.ColumnIndex) : (range.FirstRow, range.FirstColumn);
        if (!currentSheet.Decorations.TryGetValue(key, out var decoration))
            return;

        if (decoration.Fill is Color fill)
        {
            e.CellStyle.BackColor = fill;
            e.CellStyle.SelectionBackColor = fill;
        }
        if (decoration.Text is Color text)
        {
            e.CellStyle.ForeColor = text;
            e.CellStyle.SelectionForeColor = text;
        }
    }

    private void GridCellPainting(object? sender, DataGridViewCellPaintingEventArgs e)
    {
        if (currentSheet is null || e.RowIndex < 0 || e.ColumnIndex < 0 || e.Graphics is null)
            return;

        var range = currentSheet.MergedRanges.Find(r => r.Contains(e.RowIndex, e.ColumnIndex));
        currentSheet.Decorations.TryGetValue((e.RowIndex, e.ColumnIndex), out var decoration);
        if (range is null)
        {
            if (decoration is null) return;
            e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
            DrawBorders(e.Graphics, e.CellBounds, decoration, true, true, true, true);
        }
        else
        {
            e.Paint(e.ClipBounds, DataGridViewPaintParts.Background | DataGridViewPaintParts.SelectionBackground);
            var layout = WorksheetLayout.MergedCell(range, e.RowIndex, e.ColumnIndex, e.CellBounds,
                column => grid.Columns[column].Visible ? grid.Columns[column].Width : 0, RowHeight);
            var bounds = new Rectangle(layout.Bounds.X + 2, layout.Bounds.Y + 1,
                Math.Max(0, layout.Bounds.Width - 4), Math.Max(0, layout.Bounds.Height - 2));

            var value = currentSheet.DisplayValue(range.FirstRow, range.FirstColumn);
            var state = e.Graphics.Save();
            e.Graphics.SetClip(e.CellBounds, System.Drawing.Drawing2D.CombineMode.Intersect);
            TextRenderer.DrawText(e.Graphics, Convert.ToString(value), e.CellStyle?.Font ?? grid.Font, bounds,
                e.CellStyle?.ForeColor ?? grid.ForeColor, TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
                TextFormatFlags.EndEllipsis | TextFormatFlags.PreserveGraphicsClipping);
            e.Graphics.Restore(state);

            var left = layout.Left;
            var top = layout.Top;
            var right = layout.Right;
            var bottom = layout.Bottom;
            using var gridPen = new Pen(grid.GridColor);
            if (left) e.Graphics.DrawLine(gridPen, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Left, e.CellBounds.Bottom - 1);
            if (top) e.Graphics.DrawLine(gridPen, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Top);
            if (right) e.Graphics.DrawLine(gridPen, e.CellBounds.Right - 1, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            if (bottom) e.Graphics.DrawLine(gridPen, e.CellBounds.Left, e.CellBounds.Bottom - 1, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            currentSheet.Decorations.TryGetValue((range.FirstRow, range.FirstColumn), out var anchor);
            if (left) DrawMergedBorder(e.Graphics, decoration?.Left, anchor?.Left, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Left, e.CellBounds.Bottom - 1);
            if (top) DrawMergedBorder(e.Graphics, decoration?.Top, anchor?.Top, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Top);
            if (right) DrawMergedBorder(e.Graphics, decoration?.Right, anchor?.Right, e.CellBounds.Right - 1, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            if (bottom) DrawMergedBorder(e.Graphics, decoration?.Bottom, anchor?.Bottom, e.CellBounds.Left, e.CellBounds.Bottom - 1, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
        }
        e.Handled = true;
    }

    private int RowHeight(int row)
    {
        if (currentSheet is null || row >= currentSheet.RowHeights.Count)
            return grid.RowTemplate.Height;
        var points = currentSheet.RowHeights[row];
        return points == 0 ? 0 : WorksheetLayout.RowHeight(points, grid.DeviceDpi, grid.RowTemplate.MinimumHeight);
    }

    private static void DrawMergedBorder(Graphics graphics, CellBorder? edge, CellBorder? anchor,
        int x1, int y1, int x2, int y2)
    {
        var border = edge is not null && edge.Style != NPOI.SS.UserModel.BorderStyle.None ? edge : anchor;
        if (border is not null)
            DrawBorder(graphics, border, x1, y1, x2, y2);
    }

    private static void DrawBorders(Graphics graphics, Rectangle bounds, CellDecoration decoration,
        bool left, bool top, bool right, bool bottom)
    {
        if (left) DrawBorder(graphics, decoration.Left, bounds.Left, bounds.Top, bounds.Left, bounds.Bottom - 1);
        if (top) DrawBorder(graphics, decoration.Top, bounds.Left, bounds.Top, bounds.Right - 1, bounds.Top);
        if (right) DrawBorder(graphics, decoration.Right, bounds.Right - 1, bounds.Top, bounds.Right - 1, bounds.Bottom - 1);
        if (bottom) DrawBorder(graphics, decoration.Bottom, bounds.Left, bounds.Bottom - 1, bounds.Right - 1, bounds.Bottom - 1);
    }

    private static void DrawBorder(Graphics graphics, CellBorder border, int x1, int y1, int x2, int y2)
    {
        if (border.Style == NPOI.SS.UserModel.BorderStyle.None)
            return;

        var width = border.Style switch
        {
            NPOI.SS.UserModel.BorderStyle.Thick => 3,
            NPOI.SS.UserModel.BorderStyle.Medium or
            NPOI.SS.UserModel.BorderStyle.MediumDashed or
            NPOI.SS.UserModel.BorderStyle.MediumDashDot or
            NPOI.SS.UserModel.BorderStyle.MediumDashDotDot => 2,
            _ => 1
        };
        using var pen = new Pen(border.Color, width);
        pen.DashStyle = border.Style switch
        {
            NPOI.SS.UserModel.BorderStyle.Dotted => System.Drawing.Drawing2D.DashStyle.Dot,
            NPOI.SS.UserModel.BorderStyle.Dashed or
            NPOI.SS.UserModel.BorderStyle.MediumDashed => System.Drawing.Drawing2D.DashStyle.Dash,
            NPOI.SS.UserModel.BorderStyle.DashDot or
            NPOI.SS.UserModel.BorderStyle.MediumDashDot => System.Drawing.Drawing2D.DashStyle.DashDot,
            NPOI.SS.UserModel.BorderStyle.DashDotDot or
            NPOI.SS.UserModel.BorderStyle.MediumDashDotDot => System.Drawing.Drawing2D.DashStyle.DashDotDot,
            _ => System.Drawing.Drawing2D.DashStyle.Solid
        };
        graphics.DrawLine(pen, x1, y1, x2, y2);
    }

    private void GridRowPostPaint(object? sender, DataGridViewRowPostPaintEventArgs e)
    {
        var bounds = new Rectangle(e.RowBounds.Left, e.RowBounds.Top, grid.RowHeadersWidth - 8, e.RowBounds.Height);
        TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString("N0"), grid.Font, bounds,
            grid.RowHeadersDefaultCellStyle.ForeColor,
            TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
    }

    private static string ColumnName(int index)
    {
        var name = "";
        for (var number = index + 1; number > 0; number = (number - 1) / 26)
            name = (char)('A' + (number - 1) % 26) + name;
        return name;
    }
}
