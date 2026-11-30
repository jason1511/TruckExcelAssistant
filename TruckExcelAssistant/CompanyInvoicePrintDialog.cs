using System.Globalization;
using System.Drawing.Printing;
using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

internal sealed class CompanyInvoicePrintDialog : WorkspaceDialog
{
    private static readonly CultureInfo Indonesian = CultureInfo.GetCultureInfo("id-ID");
    private readonly DataGridView _grid = InvoiceWorkspaceForm.CreateGrid();

    public CompanyInvoicePrintDialog(WorkspaceEntry company, List<WorkspaceInvoice> invoices)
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
        Body.Controls.Add(_grid);
        Body.Controls.Add(filters);
        SaveButton.Visible = false;
        var preview = new Button { Text = "Pratinjau Cetak", AutoSize = true };
        Footer.Controls.Add(preview);

        layout.SelectedIndexChanged += (_, _) => RefreshRows();
        start.ValueChanged += (_, _) => RefreshRows();
        end.ValueChanged += (_, _) => RefreshRows();
        all.Click += (_, _) => CheckRows(true);
        none.Click += (_, _) => CheckRows(false);
        preview.Click += (_, _) =>
        {
            if (!_grid.EndEdit() || layout.SelectedIndex < 0)
                return;

            var selected = _grid.Rows.Cast<DataGridViewRow>()
                .Where(row => row.Cells[0].Value is true)
                .Select(row => (string[])row.Tag!).ToArray();
            if (selected.Length == 0)
            {
                ShowError("Pilih minimal satu baris angkutan.");
                return;
            }

            var columns = groups[layout.SelectedIndex][0].Columns;
            string details = $"{company.Name}\nPeriode {start.Value:dd/MM/yyyy} – {end.Value:dd/MM/yyyy}";
            var total = GetTotal(columns, selected);
            if (total is not null)
                details += $"\nTotal pilihan: {total.Value.ToString("C", Indonesian)}";
            else
                details += "\nTotal tidak dihitung. Periksa kolom nilai tagihan.";

            try
            {
                WorkspaceInvoicePrintPreview.Show(this, "Invoice Perusahaan", details, ["Tanggal", "NOPOL", "Muatan", .. columns], selected);
            }
            catch (Exception ex) when (ex is InvalidPrinterException or System.ComponentModel.Win32Exception)
            {
                ShowError($"Pratinjau cetak tidak tersedia. {ex.Message}");
            }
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
            preview.Enabled = all.Enabled = none.Enabled = _grid.Rows.Count > 0;
        }

        void CheckRows(bool value)
        {
            _grid.EndEdit();
            foreach (DataGridViewRow row in _grid.Rows)
                row.Cells[0].Value = value;
        }
    }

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
                string value = row[index + 3].Trim();
                bool plainDecimal = System.Text.RegularExpressions.Regex.IsMatch(value, @"^-?\d+\.\d{1,2}$");
                var culture = plainDecimal ? CultureInfo.InvariantCulture : Indonesian;
                if (!decimal.TryParse(value, NumberStyles.Currency, culture, out decimal amount))
                    return null;
                total += amount;
            }
            return total;
        }
        return null;
    }
}
