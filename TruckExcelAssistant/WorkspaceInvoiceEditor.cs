using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

internal sealed class WorkspaceInvoiceEditor : WorkspaceDialog
{
    private readonly DataGridView _grid = InvoiceWorkspaceForm.CreateGrid();

    public WorkspaceInvoiceEditor(DatabaseService database, WorkspaceEntry company, InvoiceLayout layout,
        WorkspaceInvoice? invoice)
        : base(invoice is null ? "Tambah Angkutan" : $"Angkutan #{invoice.Id}", 1040, 680)
    {
        MinimumSize = new Size(770, 475);
        var trucks = database.GetWorkspaceTrucks();
        var plate = new ComboBox { Dock = DockStyle.Top, AccessibleName = "Nomor Polisi", MaxDropDownItems = 12 };
        plate.Items.AddRange(trucks.Cast<object>().ToArray());
        plate.AutoCompleteSource = AutoCompleteSource.ListItems;
        plate.AutoCompleteMode = AutoCompleteMode.SuggestAppend;

        if (invoice is not null)
        {
            plate.SelectedItem = trucks.Find(truck => truck.Id == invoice.TruckId);
            plate.Enabled = false;
        }

        var date = new DateTimePicker { Dock = DockStyle.Top, Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy" };
        date.Value = invoice?.Date.ToDateTime(TimeOnly.MinValue) ?? DateTime.Today;
        var cargo = new TextBox { Dock = DockStyle.Top, Text = invoice?.Cargo ?? "" };
        var fields = new TableLayoutPanel { Dock = DockStyle.Top, Height = 63, ColumnCount = 3, RowCount = 1 };
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 28));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        fields.Controls.Add(InvoiceWorkspaceForm.Section("Nomor Polisi", plate), 0, 0);
        fields.Controls.Add(InvoiceWorkspaceForm.Section("Tanggal", date), 1, 0);
        fields.Controls.Add(InvoiceWorkspaceForm.Section("Muatan", cargo), 2, 0);

        var header = new Label
        {
            Text = $"{company.Name}  ·  {layout.Name}", Dock = DockStyle.Top, Height = 29,
            BackColor = Color.FromArgb(237, 245, 240), TextAlign = ContentAlignment.MiddleLeft
        };

        for (int i = 0; i < layout.Columns.Length; i++)
        {
            var column = new DataGridViewTextBoxColumn
            {
                Name = $"Column{i}", HeaderText = layout.Columns[i], SortMode = DataGridViewColumnSortMode.NotSortable,
                Width = 145
            };
            _grid.Columns.Add(column);
        }
        if (invoice is not null)
        {
            foreach (var row in invoice.Rows)
                _grid.Rows.Add(row);
        }
        _grid.RowHeadersWidth = 56;
        _grid.RowPostPaint += (_, e) => TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(),
            _grid.Font, new Rectangle(e.RowBounds.Left, e.RowBounds.Top, _grid.RowHeadersWidth - 6, e.RowBounds.Height),
            SystemColors.ControlText, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
        _grid.KeyDown += PasteCells;
        Body.Controls.Add(_grid);
        Body.Controls.Add(new Label
        {
            Text = "Satu baris untuk satu perjalanan. Nomor polisi, tanggal, dan muatan di atas berlaku untuk semua baris.",
            Dock = DockStyle.Top, Height = 30, TextAlign = ContentAlignment.MiddleLeft
        });
        Body.Controls.Add(fields);
        Body.Controls.Add(header);

        if (invoice is not null)
        {
            var print = new Button { Text = "Cetak Invoice", AutoSize = true };
            print.Click += (_, _) =>
            {
                try
                {
                    WorkspaceInvoicePrintPreview.Show(this, invoice);
                }
                catch (Exception ex) when (ex is System.Drawing.Printing.InvalidPrinterException or System.ComponentModel.Win32Exception)
                {
                    ShowError($"Pratinjau cetak tidak tersedia. {ex.Message}");
                }
            };
            Footer.Controls.Add(print);
        }

        Save = () =>
        {
            var truck = invoice is null
                ? trucks.Find(item => item.Name.Equals(plate.Text.Trim(), StringComparison.OrdinalIgnoreCase))
                : trucks.Find(item => item.Id == invoice.TruckId);
            if (truck is null)
                throw new ArgumentException("Pilih nomor polisi dari daftar truk terdaftar.");
            if (!_grid.EndEdit())
                throw new InvalidOperationException("Periksa nilai sel yang sedang diedit.");

            var rows = _grid.Rows.Cast<DataGridViewRow>()
                .Where(row => !row.IsNewRow)
                .Select(row => row.Cells.Cast<DataGridViewCell>().Select(cell => cell.Value?.ToString() ?? "").ToArray())
                .ToList();
            while (rows.Count > 0 && rows[^1].All(string.IsNullOrWhiteSpace))
                rows.RemoveAt(rows.Count - 1);
            if (rows.Count == 0)
                throw new ArgumentException("Isi minimal satu baris angkutan.");
            database.SaveWorkspaceInvoice(invoice?.Id, company.Id, truck.Id, DateOnly.FromDateTime(date.Value),
                cargo.Text, layout, rows.ToArray());
        };
    }

    private void PasteCells(object? sender, KeyEventArgs e)
    {
        if (!e.Control || e.KeyCode != Keys.V || _grid.CurrentCell is not { } start)
            return;

        e.SuppressKeyPress = true;
        if (!Clipboard.ContainsText())
            return;
        using var reader = new StringReader(Clipboard.GetText());
        var rows = new List<string[]>();
        while (reader.ReadLine() is { } line)
            rows.Add(line.Split('\t'));

        int startRow = start.RowIndex;
        int startColumn = start.ColumnIndex;
        if (rows.Any(row => row.Length > _grid.ColumnCount - startColumn))
        {
            ShowError("Data yang ditempel melebihi kolom layout invoice.");
            return;
        }

        for (int i = 0; i < rows.Count; i++)
        {
            int rowIndex = startRow + i;
            if (rowIndex >= _grid.NewRowIndex)
                _grid.Rows.Add();
            for (int j = 0; j < rows[i].Length; j++)
                _grid.Rows[rowIndex].Cells[startColumn + j].Value = rows[i][j];
        }
    }
}
