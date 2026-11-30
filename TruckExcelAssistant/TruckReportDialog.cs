using System.Drawing.Printing;
using System.Globalization;
using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

internal sealed class TruckReportDialog : WorkspaceDialog
{
    private static readonly string[] Columns = ["Tanggal", "Perusahaan", "Muatan / Kategori", "Keterangan", "Pemasukan", "Pengeluaran"];
    private static readonly CultureInfo Indonesian = CultureInfo.GetCultureInfo("id-ID");
    private sealed record Entry(DateOnly Date, string Company, string Category, string Description,
        decimal? Income, decimal? Expense);

    public TruckReportDialog(DatabaseService database, WorkspaceEntry truck)
        : base($"Laporan Truk — {truck.Name}", 1100, 680)
    {
        MinimumSize = new Size(780, 440);
        var invoices = database.GetTruckCompanies(truck.Id)
            .SelectMany(company => database.GetWorkspaceInvoices(company.Id, truck.Id)).ToArray();
        var lastExpense = database.GetExpensesForExport(DateTime.MinValue, DateTime.MaxValue, truck.Name)
            .Select(expense => DateOnly.FromDateTime(expense.Date));
        var latest = invoices.Select(invoice => invoice.Date).Concat(lastExpense)
            .DefaultIfEmpty(DateOnly.FromDateTime(DateTime.Today)).Max().ToDateTime(TimeOnly.MinValue);
        var start = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = new DateTime(latest.Year, latest.Month, 1), AccessibleName = "Dari tanggal" };
        var end = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = latest, AccessibleName = "Sampai tanggal" };
        var expenses = new Button { Text = "Kelola Pengeluaran", AutoSize = true };
        var filters = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
        filters.Controls.AddRange([
            new Label { Text = "Dari", AutoSize = true }, start,
            new Label { Text = "Sampai", AutoSize = true }, end, expenses]);

        var grid = InvoiceWorkspaceForm.CreateGrid();
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.RowHeadersVisible = false;
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        foreach (var column in Columns)
            grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = column, Width = 120, SortMode = DataGridViewColumnSortMode.NotSortable });
        grid.Columns[3].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        var summary = new Label { Dock = DockStyle.Bottom, Height = 44, TextAlign = ContentAlignment.MiddleLeft };
        Body.Controls.Add(grid);
        Body.Controls.Add(summary);
        Body.Controls.Add(filters);
        SaveButton.Visible = false;
        var preview = new Button { Text = "Pratinjau Cetak", AutoSize = true };
        Footer.Controls.Add(preview);

        string[][] rows = [];
        start.ValueChanged += (_, _) => Reload();
        end.ValueChanged += (_, _) => Reload();
        expenses.Click += (_, _) =>
        {
            using var dialog = new Form
            {
                Text = $"Pengeluaran — {truck.Name}", Size = new Size(1100, 720),
                StartPosition = FormStartPosition.CenterParent
            };
            var editor = new ExpenseControl(database, truck.Name);
            dialog.Controls.Add(editor);
            editor.ReloadData();
            dialog.ShowDialog(this);
            Reload();
        };
        preview.Click += (_, _) =>
        {
            try
            {
                WorkspaceInvoicePrintPreview.Show(this, $"Laporan Truk — {truck.Name}",
                    $"Periode {start.Value:dd/MM/yyyy} – {end.Value:dd/MM/yyyy}\n{summary.Text}",
                    [
                        new("Pemasukan", ["Tanggal", "Perusahaan", "Muatan", "Keterangan", "Pemasukan"],
                            rows.Where(row => row[5].Length == 0).Select(row => row[..5]).ToArray()),
                        new("Pengeluaran", ["Tanggal", "Kategori", "Keterangan", "Pengeluaran"],
                            rows.Where(row => row[5].Length > 0).Select(row => new[] { row[0], row[2], row[3], row[5] }).ToArray())
                    ]);
            }
            catch (Exception ex) when (ex is InvalidPrinterException or System.ComponentModel.Win32Exception)
            {
                ShowError($"Pratinjau cetak tidak tersedia. {ex.Message}");
            }
        };
        Reload();

        void Reload()
        {
            grid.Rows.Clear();
            preview.Enabled = false;
            rows = [];
            if (start.Value.Date > end.Value.Date)
            {
                summary.Text = "Tanggal akhir harus sama dengan atau setelah tanggal awal.";
                return;
            }

            var from = DateOnly.FromDateTime(start.Value);
            var to = DateOnly.FromDateTime(end.Value);
            var entries = invoices.Where(invoice => invoice.Date >= from && invoice.Date <= to)
                .SelectMany(InvoiceEntries).ToList();
            entries.AddRange(database.GetExpensesForExport(start.Value, end.Value, truck.Name)
                .Select(expense => new Entry(DateOnly.FromDateTime(expense.Date), "", expense.Category,
                    expense.Description, null, expense.Amount)));
            rows = entries.OrderBy(entry => entry.Date).Select(entry => new[]
            {
                entry.Date.ToString("dd/MM/yyyy"), entry.Company, entry.Category, entry.Description,
                entry.Income.HasValue ? Money(entry.Income.Value) : entry.Expense.HasValue ? "" : "Belum terbaca",
                entry.Expense.HasValue ? Money(entry.Expense.Value) : ""
            }).ToArray();
            foreach (var row in rows)
                grid.Rows.Add(row);

            if (rows.Length == 0)
            {
                summary.Text = "Tidak ada transaksi dalam periode ini.";
                return;
            }

            var income = entries.Sum(entry => entry.Income ?? 0);
            var costs = entries.Sum(entry => entry.Expense ?? 0);
            int missing = entries.Count(entry => entry.Income is null && entry.Expense is null);
            summary.Text = missing == 0
                ? $"Pemasukan {Money(income)}   |   Pengeluaran {Money(costs)}   |   Selisih {Money(income - costs)}"
                : $"Pemasukan terbaca {Money(income)}   |   Pengeluaran {Money(costs)}\nSelisih belum dihitung. {missing} baris tanpa nominal pemasukan yang terbaca.";
            preview.Enabled = true;
        }
    }

    private static IEnumerable<Entry> InvoiceEntries(WorkspaceInvoice invoice)
    {
        int amount = FindColumn(invoice.Columns, "TOTAL", "JUMLAH", "SISA ONGK.", "SISA ONGKOS");
        foreach (var row in invoice.Rows.Where(row => row.Any(value => !string.IsNullOrWhiteSpace(value))))
        {
            var details = invoice.Columns.Select((column, index) => (column, index))
                .Where(cell => cell.index != amount && !string.IsNullOrWhiteSpace(row[cell.index])
                    && cell.column.Trim().ToUpperInvariant() is not ("NO" or "NO." or "REFERENSI EXCEL"))
                .Select(cell => $"{cell.column} {row[cell.index]}");
            yield return new Entry(invoice.Date, invoice.Company, invoice.Cargo,
                $"#{invoice.Id} · {string.Join(" · ", details)}",
                amount >= 0 ? ReadAmount(row[amount]) : null, null);
        }
    }

    private static int FindColumn(string[] columns, params string[] names)
    {
        foreach (var name in names)
        {
            int index = Array.FindIndex(columns, column => column.Trim().Equals(name, StringComparison.OrdinalIgnoreCase));
            if (index >= 0)
                return index;
        }
        return -1;
    }

    private static decimal? ReadAmount(string value)
    {
        value = value.Trim();
        bool plainDecimal = System.Text.RegularExpressions.Regex.IsMatch(value, @"^-?\d+\.\d{1,2}$");
        var culture = plainDecimal ? CultureInfo.InvariantCulture : Indonesian;
        return decimal.TryParse(value, NumberStyles.Currency, culture, out var amount) ? amount : null;
    }

    private static string Money(decimal amount) => $"Rp{amount.ToString("#,0.##", Indonesian)}";
}
