using System.Drawing.Printing;
using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

internal sealed class CompanyInvoicePrintDialog : WorkspaceDialog
{
    private readonly DataGridView _grid = InvoiceWorkspaceForm.CreateGrid();

    public CompanyInvoicePrintDialog(DatabaseService database, WorkspaceEntry company, List<WorkspaceInvoice> invoices)
        : base($"Cetak Invoice Perusahaan — {company.Name}", 1100, 700)
    {
        MinimumSize = new Size(780, 440);
        var groups = invoices.Where(invoice => invoice.Rows.Length > 0)
            .GroupBy(invoice => (invoice.LayoutId, invoice.LayoutName, Headers: System.Text.Json.JsonSerializer.Serialize(invoice.Columns)))
            .Select(group => group.ToArray()).ToArray();
        var layout = new ComboBox { Width = 220, DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = "Layout" };
        foreach (var group in groups)
        {
            var first = group[0];
            layout.Items.Add($"{first.LayoutName} — {string.Join(", ", first.Columns)}");
        }
        layout.DropDownWidth = 620;
        var latest = invoices.Count == 0 ? DateTime.Today : invoices.Max(invoice => invoice.Date).ToDateTime(TimeOnly.MinValue);
        var start = new DateTimePicker { Format = DateTimePickerFormat.Short, Width = 120, Value = new DateTime(latest.Year, latest.Month, 1), AccessibleName = "Dari tanggal" };
        var end = new DateTimePicker { Format = DateTimePickerFormat.Short, Width = 120, Value = latest, AccessibleName = "Sampai tanggal" };
        var all = new Button { Text = "Pilih Semua", AutoSize = true };
        var none = new Button { Text = "Kosongkan Pilihan", AutoSize = true };
        var filters = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
        filters.Controls.AddRange([LabelFor("Layout"), layout, LabelFor("Dari"), start, LabelFor("Sampai"), end, all, none]);

        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.RowHeadersVisible = false;
        _grid.EditMode = DataGridViewEditMode.EditOnEnter;
        var history = new ComboBox { Width = 260, DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = "Invoice tersimpan" };
        var export = new Button { Text = "Ekspor Excel", AutoSize = true, Enabled = false };
        var historyBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
        historyBar.Controls.AddRange([LabelFor("Invoice Tersimpan"), history, export]);
        var claim = new TextBox { Width = 140, Text = "0", AccessibleName = "Potongan klaim" };
        var claimSource = new Button { Text = "Pilih Workbook Klaim", AutoSize = true };
        var sourceLabel = new Label { AutoSize = true };
        var claimBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
        claimBar.Controls.AddRange([LabelFor("Potongan Klaim"), claim, claimSource, sourceLabel]);
        claimSource.Visible = company.Name.Contains("Agrico", StringComparison.OrdinalIgnoreCase);
        string? claimWorkbook = null;
        claimSource.Click += (_, _) =>
        {
            using var picker = new OpenFileDialog { Filter = "Workbook Excel (*.xlsx)|*.xlsx" };
            if (picker.ShowDialog(this) != DialogResult.OK)
                return;
            claimWorkbook = picker.FileName;
            claim.Enabled = false;
            sourceLabel.Text = Path.GetFileName(claimWorkbook);
        };
        var clearSource = new Button { Text = "Masukkan Manual", AutoSize = true, Visible = claimSource.Visible };
        claimBar.Controls.Add(clearSource);
        clearSource.Click += (_, _) => { claimWorkbook = null; claim.Enabled = true; sourceLabel.Text = ""; };
        Body.Controls.Add(_grid);
        Body.Controls.Add(claimBar);
        Body.Controls.Add(historyBar);
        Body.Controls.Add(filters);
        SaveButton.Text = "Simpan Invoice";
        CloseOnSave = false;
        var preview = new Button { Text = "Cetak Invoice Tersimpan", AutoSize = true, Enabled = false };
        Footer.Controls.Add(preview);

        layout.SelectedIndexChanged += (_, _) => RefreshRows();
        start.ValueChanged += (_, _) => RefreshRows();
        end.ValueChanged += (_, _) => RefreshRows();
        all.Click += (_, _) => CheckRows(true);
        none.Click += (_, _) => CheckRows(false);
        history.SelectedIndexChanged += (_, _) => preview.Enabled = export.Enabled = history.SelectedItem is CompanyBill;
        history.Items.AddRange(database.GetCompanyBills(company.Id).Cast<object>().ToArray());
        if (history.Items.Count > 0)
            history.SelectedIndex = 0;

        Save = () =>
        {
            if (!_grid.EndEdit() || layout.SelectedIndex < 0)
                throw new InvalidOperationException("Pilih layout dan baris angkutan.");

            var selected = _grid.Rows.Cast<DataGridViewRow>()
                .Where(row => row.Cells[0].Value is true).Select(row => (string[])row.Tag!).ToArray();
            if (selected.Length == 0)
                throw new InvalidOperationException("Pilih minimal satu baris angkutan.");

            var sourceColumns = groups[layout.SelectedIndex][0].Columns;
            string[] columns = ["Tanggal", "NOPOL", "Muatan", .. sourceColumns];
            var subtotal = GetTotal(sourceColumns, selected);
            var (deduction, claimRows) = claimWorkbook is not null
                ? CompanyBillDocument.ReadAgricoClaims(claimWorkbook, columns, selected)
                : (CompanyBillDocument.ReadMoney(claim.Text) ?? -1, Array.Empty<string[]>());
            if (deduction < 0 || (deduction > 0 && (subtotal is null || deduction > subtotal.Value)))
                throw new InvalidOperationException("Potongan klaim harus berupa nilai yang valid dan tidak melebihi jumlah tagihan.");

            int[] visible = [0, 2, 1, .. Enumerable.Range(3, columns.Length - 3)
                .Where(i => columns[i].Trim().ToUpperInvariant() is not ("NO" or "NO." or "REFERENSI EXCEL"))];
            var document = new CompanyBillDocument(company.Name, DateOnly.FromDateTime(start.Value),
                DateOnly.FromDateTime(end.Value), visible.Select(i => columns[i]).ToArray(),
                selected.Select(row => visible.Select(i => row[i]).ToArray()).ToArray(), subtotal, deduction, claimRows);
            if (MessageBox.Show(this, document.Summary + "\n\nSimpan invoice baru?",
                "Konfirmasi Invoice", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                return;
            var saved = database.SaveCompanyBill(company.Id, document);
            history.Items.Insert(0, saved);
            history.SelectedIndex = 0;
            CheckRows(false);
        };
        preview.Click += (_, _) =>
        {
            if (history.SelectedItem is not CompanyBill bill)
                return;
            try
            {
                var document = bill.Document;
                var sections = new List<WorkspacePrintSection> { new("Rincian Angkutan", document.Columns, document.Rows) };
                if (document.ClaimRows.Length > 0)
                    sections.Add(new("Rincian Klaim", CompanyBillDocument.ClaimColumns, document.ClaimRows));
                WorkspaceInvoicePrintPreview.Show(this, $"INV-{bill.Number:D5}", BillDetails(bill), sections);
            }
            catch (Exception ex) when (ex is InvalidPrinterException or System.ComponentModel.Win32Exception)
            {
                ShowError($"Pratinjau cetak tidak tersedia. {ex.Message}");
            }
        };
        export.Click += (_, _) =>
        {
            if (history.SelectedItem is not CompanyBill bill)
                return;
            using var picker = new SaveFileDialog { Filter = "Workbook Excel (*.xlsx)|*.xlsx", FileName = $"INV-{bill.Number:D5}.xlsx" };
            if (picker.ShowDialog(this) != DialogResult.OK)
                return;
            try { new ExcelExportService().ExportCompanyBill(bill, picker.FileName); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { ShowError(ex.Message); }
        };

        if (groups.Length > 0)
            layout.SelectedIndex = 0;
        else
            RefreshRows();

        void RefreshRows()
        {
            _grid.Rows.Clear();
            _grid.Columns.Clear();
            bool hasLayout = layout.SelectedIndex >= 0;
            if (hasLayout)
            {
                var group = groups[layout.SelectedIndex];
                _grid.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Pilih", Width = 48 });
                foreach (string title in new[] { "Tanggal", "NOPOL", "Muatan" }.Concat(group[0].Columns))
                    _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = title, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });

                var from = DateOnly.FromDateTime(start.Value);
                var to = DateOnly.FromDateTime(end.Value);
                foreach (var invoice in group.Where(invoice => invoice.Date >= from && invoice.Date <= to).OrderBy(invoice => invoice.Date).ThenBy(invoice => invoice.Id))
                {
                    foreach (var row in invoice.Rows.Where(row => row.Any(value => !string.IsNullOrWhiteSpace(value))))
                    {
                        string[] cells = [invoice.Date.ToString("dd/MM/yyyy"), invoice.Plate, invoice.Cargo, .. row];
                        object[] values = [true, .. cells];
                        _grid.Rows[_grid.Rows.Add(values)].Tag = cells;
                    }
                }
            }
            SaveButton.Enabled = all.Enabled = none.Enabled = _grid.Rows.Count > 0;
        }

        void CheckRows(bool value)
        {
            _grid.EndEdit();
            foreach (DataGridViewRow row in _grid.Rows)
                row.Cells[0].Value = value;
        }
    }

    private static string BillDetails(CompanyBill bill) =>
        $"Kepada Yth. {bill.Document.Company}    Tanggal invoice {bill.IssuedOn:dd/MM/yyyy}\n" +
        $"Periode {bill.Document.From:dd/MM/yyyy} – {bill.Document.To:dd/MM/yyyy}\n{bill.Document.Summary}";

    private static Label LabelFor(string caption) => new() { Text = caption, AutoSize = true, Margin = new Padding(4, 7, 2, 0) };

    private static decimal? GetTotal(string[] columns, string[][] rows)
    {
        string[] amountHeaders = ["TOTAL", "SISA ONGK.", "SISA ONGKOS", "JUMLAH"];
        foreach (string header in amountHeaders)
        {
            int index = Array.FindIndex(columns, column => column.Trim().Equals(header, StringComparison.OrdinalIgnoreCase));
            if (index < 0)
                continue;

            decimal total = 0;
            foreach (var row in rows)
            {
                if (CompanyBillDocument.ReadMoney(row[index + 3]) is not { } amount)
                    return null;
                total += amount;
            }
            return total;
        }
        return null;
    }
}
