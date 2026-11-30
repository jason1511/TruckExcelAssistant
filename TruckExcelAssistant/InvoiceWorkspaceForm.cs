using Microsoft.Data.Sqlite;
using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

public sealed class InvoiceWorkspaceForm : Form
{
    private readonly DatabaseService _database;
    private readonly ListBox _companies = CreateList("Perusahaan");
    private readonly ListBox _layouts = CreateList("Layout invoice");
    private readonly ListBox _trucks = CreateList("Nomor polisi");
    private readonly ListBox _truckCompanies = CreateList("Perusahaan yang dilayani");
    private readonly DataGridView _companyInvoices = CreateInvoiceList();
    private readonly DataGridView _truckInvoices = CreateInvoiceList();

    public InvoiceWorkspaceForm(DatabaseService database)
    {
        _database = database;
        Text = "Truck Excel Assistant";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(960, 580);
        Size = new Size(1240, 760);
        BackColor = Color.White;
        AutoScaleMode = AutoScaleMode.Dpi;

        var tabs = new TabControl { Dock = DockStyle.Fill, Alignment = TabAlignment.Bottom };
        tabs.TabPages.Add(BuildCompanySheet());
        tabs.TabPages.Add(BuildTruckSheet());
        var menu = new MenuStrip { BackColor = AppTheme.Sidebar, ForeColor = Color.White };
        menu.Items.Add("Data Lama", null, (_, _) =>
        {
            using var legacy = new LegacyWorkspace(_database);
            legacy.ShowDialog(this);
        });
        MainMenuStrip = menu;
        Controls.Add(tabs);
        Controls.Add(menu);
        ReloadEntries(_companies, _database.GetWorkspaceCompanies());
        ReloadEntries(_trucks, _database.GetWorkspaceTrucks());
    }

    private TabPage BuildCompanySheet()
    {
        var page = new TabPage("Invoice Perusahaan");
        var addCompany = ActionButton("Daftar Perusahaan", () => RegisterEntry(false));
        var addLayout = ActionButton("Layout Baru", () => EditLayout(false));
        var editLayout = ActionButton("Ubah Layout", () => EditLayout(true));
        var addInvoice = ActionButton("Invoice Baru", () => OpenInvoice(null));
        var openInvoice = ActionButton("Buka Invoice", () => OpenSelectedInvoice(_companyInvoices));
        var toolbar = CreateToolbar(addCompany, addLayout, editLayout,
            ActionButton("Daftar Truk", () => RegisterEntry(true)), addInvoice, openInvoice);
        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        left.Controls.Add(Section("Perusahaan", _companies), 0, 0);
        left.Controls.Add(Section("Layout Invoice", _layouts), 0, 1);
        page.Controls.Add(CreateSplit(30, left, Section("Invoice Perusahaan", _companyInvoices)));
        page.Controls.Add(toolbar);

        void UpdateActions()
        {
            addLayout.Enabled = _companies.SelectedItem is WorkspaceEntry;
            editLayout.Enabled = _layouts.SelectedItem is InvoiceLayout;
            addInvoice.Enabled = editLayout.Enabled && _trucks.Items.Count > 0;
            openInvoice.Enabled = SelectedInvoice(_companyInvoices) is not null;
        }
        _companies.SelectedIndexChanged += (_, _) =>
        {
            ReloadLayouts();
            ReloadCompanyInvoices();
            UpdateActions();
        };
        _layouts.SelectedIndexChanged += (_, _) => UpdateActions();
        _trucks.SelectedIndexChanged += (_, _) => UpdateActions();
        _companyInvoices.CurrentCellChanged += (_, _) => UpdateActions();
        _companyInvoices.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
                OpenSelectedInvoice(_companyInvoices);
        };
        UpdateActions();
        return page;
    }

    private TabPage BuildTruckSheet()
    {
        var page = new TabPage("Aktivitas Truk");
        var openInvoice = ActionButton("Buka Invoice", () => OpenSelectedInvoice(_truckInvoices));
        var toolbar = CreateToolbar(ActionButton("Daftar Truk", () => RegisterEntry(true)), openInvoice);
        page.Controls.Add(CreateSplit(40,
            CreateSplit(48, Section("Nomor Polisi", _trucks), Section("Perusahaan", _truckCompanies)),
            Section("Invoice Truk", _truckInvoices)));
        page.Controls.Add(toolbar);

        _trucks.SelectedIndexChanged += (_, _) => ReloadTruckCompanies();
        _truckCompanies.SelectedIndexChanged += (_, _) => ReloadTruckInvoices();
        _truckInvoices.CurrentCellChanged += (_, _) => openInvoice.Enabled = SelectedInvoice(_truckInvoices) is not null;
        _truckInvoices.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
                OpenSelectedInvoice(_truckInvoices);
        };
        openInvoice.Enabled = false;
        return page;
    }

    private void RegisterEntry(bool truck)
    {
        string label = truck ? "Nomor Polisi" : "Nama Perusahaan";
        using var dialog = new WorkspaceDialog(truck ? "Daftar Truk" : "Daftar Perusahaan", 470, 170);
        var input = new TextBox { Dock = DockStyle.Fill };
        dialog.Body.Controls.Add(Section(label, input));
        dialog.Save = () =>
        {
            if (truck)
                _database.RegisterWorkspaceTruck(input.Text);
            else
                _database.RegisterWorkspaceCompany(input.Text);
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        if (truck)
        {
            string plate = string.Join(" ", input.Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
                .ToUpperInvariant();
            ReloadEntries(_trucks, _database.GetWorkspaceTrucks(), selectName: plate);
        }
        else
        {
            ReloadEntries(_companies, _database.GetWorkspaceCompanies(), selectName: input.Text.Trim());
        }
    }

    private void EditLayout(bool editing)
    {
        if (_companies.SelectedItem is not WorkspaceEntry company)
            return;

        var layout = editing ? _layouts.SelectedItem as InvoiceLayout : null;
        using var dialog = new WorkspaceDialog(editing ? "Ubah Layout" : "Layout Baru", 530, 390);
        var fields = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        fields.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
        fields.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var name = new TextBox { Dock = DockStyle.Top, Text = layout?.Name ?? "" };
        var columns = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical };
        columns.Lines = layout?.Columns ?? [];
        fields.Controls.Add(Section("Nama Layout", name), 0, 0);
        fields.Controls.Add(Section("Judul Kolom (satu per baris, sesuai urutan)", columns), 0, 1);
        dialog.Body.Controls.Add(fields);
        dialog.Save = () => _database.SaveInvoiceLayout(company.Id, layout?.Id, name.Text,
            columns.Lines.Select(line => line.Trim()).Where(line => line.Length > 0).ToArray());
        if (dialog.ShowDialog(this) == DialogResult.OK)
            ReloadLayouts(name.Text.Trim());
    }

    private void OpenSelectedInvoice(DataGridView grid)
    {
        if (SelectedInvoice(grid) is { } invoice)
            OpenInvoice(invoice);
    }

    private void OpenInvoice(WorkspaceInvoice? invoice)
    {
        var company = invoice is null
            ? _companies.SelectedItem as WorkspaceEntry
            : new WorkspaceEntry(invoice.CompanyId, invoice.Company);
        var layout = invoice is null
            ? _layouts.SelectedItem as InvoiceLayout
            : new InvoiceLayout(invoice.LayoutId, invoice.LayoutName, invoice.Columns);
        if (company is null || layout is null)
            return;

        using var editor = new WorkspaceInvoiceEditor(_database, company, layout, invoice);
        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        ReloadCompanyInvoices();
        ReloadTruckCompanies();
    }

    private void ReloadLayouts(string? selectName = null)
    {
        _layouts.Items.Clear();
        if (_companies.SelectedItem is not WorkspaceEntry company)
            return;

        foreach (var layout in _database.GetInvoiceLayouts(company.Id))
            _layouts.Items.Add(layout);
        if (_layouts.Items.Count > 0)
        {
            var match = _layouts.FindStringExact(selectName ?? "");
            _layouts.SelectedIndex = Math.Max(match, 0);
        }
    }

    private void ReloadCompanyInvoices() => FillInvoices(_companyInvoices,
        _companies.SelectedItem is WorkspaceEntry company ? _database.GetWorkspaceInvoices(company.Id) : []);

    private void ReloadTruckCompanies()
    {
        var companies = _trucks.SelectedItem is WorkspaceEntry truck ? _database.GetTruckCompanies(truck.Id) : [];
        ReloadEntries(_truckCompanies, companies);
        ReloadTruckInvoices();
    }

    private void ReloadTruckInvoices() => FillInvoices(_truckInvoices,
        _trucks.SelectedItem is WorkspaceEntry truck && _truckCompanies.SelectedItem is WorkspaceEntry company
            ? _database.GetWorkspaceInvoices(company.Id, truck.Id) : []);

    private static void ReloadEntries(ListBox list, List<WorkspaceEntry> entries, string? selectName = null)
    {
        var previous = list.SelectedItem as WorkspaceEntry;
        list.BeginUpdate();
        try
        {
            list.Items.Clear();
            list.Items.AddRange(entries.ToArray());
            var index = selectName is null
                ? entries.FindIndex(entry => entry.Id == previous?.Id)
                : entries.FindIndex(entry => entry.Name == selectName);
            list.SelectedIndex = entries.Count == 0 ? -1 : Math.Max(index, 0);
        }
        finally
        {
            list.EndUpdate();
        }
    }

    private static void FillInvoices(DataGridView grid, List<WorkspaceInvoice> invoices)
    {
        var previous = SelectedInvoice(grid)?.Id;
        grid.Rows.Clear();
        DataGridViewRow? selected = null;
        foreach (var invoice in invoices)
        {
            int index = grid.Rows.Add($"#{invoice.Id}", invoice.Date.ToString("dd/MM/yyyy"),
                invoice.Plate, invoice.Cargo, invoice.LayoutName);
            var row = grid.Rows[index];
            row.Tag = invoice;
            if (invoice.Id == previous)
                selected = row;
        }
        grid.CurrentCell = null;
        if (grid.Rows.Count > 0)
            grid.CurrentCell = (selected ?? grid.Rows[0]).Cells[0];
    }

    private static WorkspaceInvoice? SelectedInvoice(DataGridView grid) => grid.CurrentRow?.Tag as WorkspaceInvoice;

    private static ListBox CreateList(string name) =>
        new() { Dock = DockStyle.Fill, IntegralHeight = false, AccessibleName = name };

    private static DataGridView CreateInvoiceList()
    {
        var grid = CreateGrid();
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.RowHeadersVisible = false;
        grid.Columns.Add("Number", "Invoice");
        grid.Columns.Add("Date", "Tanggal");
        grid.Columns.Add("Plate", "Nomor Polisi");
        grid.Columns.Add("Cargo", "Muatan");
        grid.Columns.Add("Layout", "Layout");
        grid.Columns["Cargo"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        return grid;
    }

    internal static DataGridView CreateGrid() => new()
    {
        Dock = DockStyle.Fill,
        BackgroundColor = Color.White,
        BorderStyle = BorderStyle.FixedSingle,
        GridColor = Color.FromArgb(217, 226, 220),
        EnableHeadersVisualStyles = false,
        ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.FromArgb(226, 239, 230) },
        DefaultCellStyle = new DataGridViewCellStyle
        {
            SelectionBackColor = Color.FromArgb(207, 232, 216),
            SelectionForeColor = Color.Black
        }
    };

    internal static Control Section(string title, Control content)
    {
        var section = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        section.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        section.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        section.Controls.Add(new Label { Text = title, AutoSize = true, Margin = new Padding(3, 4, 3, 5) }, 0, 0);
        section.Controls.Add(content, 0, 1);
        return section;
    }

    private static TableLayoutPanel CreateSplit(float percent, Control left, Control right)
    {
        var split = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Padding = new Padding(8) };
        split.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, percent));
        split.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100 - percent));
        split.Controls.Add(left, 0, 0);
        split.Controls.Add(right, 1, 0);
        return split;
    }

    private static FlowLayoutPanel CreateToolbar(params Control[] buttons)
    {
        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(9, 6, 9, 6),
            BackColor = Color.FromArgb(237, 245, 240)
        };
        toolbar.Controls.AddRange(buttons);
        return toolbar;
    }

    private static Button ActionButton(string text, Action action)
    {
        var button = new Button { Text = text, AutoSize = true, Height = 30 };
        button.Click += (_, _) =>
        {
            try { action(); }
            catch (SqliteException ex) { MessageBox.Show(ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        };
        return button;
    }
}
