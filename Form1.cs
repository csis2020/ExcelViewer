namespace ExcelViewer;

public partial class Form1 : Form
{
    private readonly ToolStripMenuItem openMenuItem = new("열기(&O)...");
    private readonly ToolStripComboBox sheetSelector = new();
    private readonly ToolStripStatusLabel statusLabel = new("파일 > 열기에서 Excel 파일을 선택하세요.");
    private readonly DataGridView grid = new();
    private Workbook? workbook;
    private Worksheet? currentSheet;

    public Form1()
    {
        InitializeComponent();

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
        grid.RowPostPaint += GridRowPostPaint;

        var status = new StatusStrip();
        status.Items.Add(statusLabel);

        Controls.Add(grid);
        Controls.Add(toolbar);
        Controls.Add(menu);
        Controls.Add(status);
        MainMenuStrip = menu;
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

        openMenuItem.Enabled = false;
        sheetSelector.Enabled = false;
        statusLabel.Text = "파일을 읽는 중입니다...";
        UseWaitCursor = true;

        try
        {
            var loaded = await Task.Run(() => WorkbookReader.Read(dialog.FileName));
            if (IsDisposed) return;

            workbook = loaded;
            currentSheet = null;
            sheetSelector.Items.Clear();
            foreach (var sheet in workbook.Sheets)
                sheetSelector.Items.Add(sheet.Name);

            Text = $"{Path.GetFileName(dialog.FileName)} - Excel Viewer";
            if (sheetSelector.Items.Count > 0)
                sheetSelector.SelectedIndex = 0;
            else
            {
                grid.RowCount = 0;
                grid.Columns.Clear();
                statusLabel.Text = "표시할 시트가 없습니다.";
            }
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

    private void ShowSelectedSheet()
    {
        if (workbook is null || sheetSelector.SelectedIndex < 0)
            return;

        currentSheet = workbook.Sheets[sheetSelector.SelectedIndex];
        grid.RowCount = 0;
        grid.Columns.Clear();
        var columnCount = Math.Max(currentSheet.ColumnCount, currentSheet.Rows.Count > 0 ? 1 : 0);
        for (var i = 0; i < columnCount; i++)
        {
            var column = new DataGridViewTextBoxColumn
            {
                Name = $"column{i}",
                HeaderText = ColumnName(i),
                SortMode = DataGridViewColumnSortMode.NotSortable
            };
            grid.Columns.Add(column);
        }
        grid.RowCount = currentSheet.Rows.Count;
        statusLabel.Text = $"{currentSheet.Name} — {currentSheet.Rows.Count:N0}행, {currentSheet.ColumnCount:N0}열";
    }

    private void GridCellValueNeeded(object? sender, DataGridViewCellValueEventArgs e)
    {
        if (currentSheet is null || e.RowIndex < 0 || e.RowIndex >= currentSheet.Rows.Count)
            return;

        var row = currentSheet.Rows[e.RowIndex];
        if (e.ColumnIndex >= 0 && e.ColumnIndex < row.Length)
            e.Value = row[e.ColumnIndex];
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
