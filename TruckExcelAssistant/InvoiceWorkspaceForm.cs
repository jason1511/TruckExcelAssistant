using Microsoft.Data.Sqlite;
using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

public sealed class InvoiceWorkspaceForm : Form
{
    private readonly Panel _contentHost = new();
    private readonly Label _pageTitle = new();
    private readonly Label _databaseStatus = new();
    private readonly Dictionary<string, Button> _navigationButtons = new(StringComparer.OrdinalIgnoreCase);
    private readonly DatabaseService _database;
    private readonly ListBox _companies = CreateList("Perusahaan");
    private readonly ComboBox _layouts = new() { Width = 180, AccessibleName = "Layout invoice", DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly ListBox _trucks = CreateList("Nomor polisi");
    private readonly ListBox _truckCompanies = CreateList("Perusahaan yang dilayani");
    private readonly TextBox _companySearch = new() { PlaceholderText = "Cari perusahaan", AccessibleName = "Cari perusahaan" };
    private readonly TextBox _plateSearch = new() { PlaceholderText = "Cari nomor polisi", AccessibleName = "Cari nomor polisi" };
    private event EventHandler? _truckRegistryChanged;
    private List<WorkspaceEntry> _allCompanies = [];
    private List<WorkspaceEntry> _allTrucks = [];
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

        BuildLayout();
        _contentHost.Controls.Add(BuildCompanySheet());
        _contentHost.Controls.Add(BuildTruckSheet());
        ShowPage("Invoice Perusahaan");
        _companySearch.TextChanged += (_, _) => FilterCompanies();
        _plateSearch.TextChanged += (_, _) => FilterTrucks();
        ReloadTrucks();
        ReloadCompanies();
    }

    private void BuildLayout()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.WindowBackground,
            ColumnCount = 2,
            RowCount = 1,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220F));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        Controls.Add(root);

        root.Controls.Add(BuildSidebar(), 0, 0);
        root.Controls.Add(BuildMainArea(), 1, 0);
    }

    private Control BuildSidebar()
    {
        var sidebar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Sidebar,
            Padding = new Padding(12, 14, 12, 14),
            Margin = Padding.Empty,
            ColumnCount = 1,
            RowCount = 3
        };
        sidebar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        sidebar.RowStyles.Add(new RowStyle(SizeType.Absolute, 88F));
        sidebar.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        sidebar.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));

        var brand = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Sidebar,
            Margin = Padding.Empty
        };
        brand.Controls.Add(new Label
        {
            AutoSize = true,
            Text = "TRUCK EXCEL\r\nASSISTANT",
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 10F, FontStyle.Bold),
            Location = new Point(10, 5)
        });
        brand.Controls.Add(new Label
        {
            AutoSize = true,
            Text = "Pembukuan & invoice",
            ForeColor = Color.FromArgb(174, 202, 196),
            Font = new Font("Segoe UI", 8F),
            Location = new Point(10, 51)
        });
        _databaseStatus.Dock = DockStyle.Fill;
        _databaseStatus.ForeColor = Color.FromArgb(196, 211, 208);
        _databaseStatus.BackColor = Color.FromArgb(31, 73, 65);
        _databaseStatus.Font = new Font("Segoe UI", 8F);
        _databaseStatus.Padding = new Padding(10, 7, 6, 6);
        _databaseStatus.TextAlign = ContentAlignment.MiddleLeft;
        var navigation = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = false,
            Padding = new Padding(0, 12, 0, 0),
            Margin = Padding.Empty
        };

        AddNavigationButton(navigation, "Invoice Perusahaan");
        AddNavigationButton(navigation, "Aktivitas Truk");
        _databaseStatus.Text = "DATABASE LOKAL";
        _databaseStatus.AccessibleDescription = _database.DatabasePath;
        sidebar.Controls.Add(brand, 0, 0);
        sidebar.Controls.Add(navigation, 0, 1);
        sidebar.Controls.Add(_databaseStatus, 0, 2);

        return sidebar;
    }

    private void AddNavigationButton(FlowLayoutPanel navigation, string pageName)
    {
        var button = new Button
        {
            Text = pageName,
            Width = 196,
            Height = 42,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(12, 0, 0, 0),
            Margin = new Padding(0, 0, 0, 4),
            FlatStyle = FlatStyle.Flat,
            BackColor = AppTheme.Sidebar,
            ForeColor = Color.FromArgb(219, 231, 228),
            Cursor = Cursors.Hand,
            TabStop = true,
            UseVisualStyleBackColor = false
        };
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.MouseOverBackColor = AppTheme.SidebarHover;
        button.Click += (_, _) => ShowPage(pageName);
        _navigationButtons[pageName] = button;
        navigation.Controls.Add(button);
    }

    private Control BuildMainArea()
    {
        var main = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            BackColor = AppTheme.WindowBackground
        };
        main.RowStyles.Add(new RowStyle(SizeType.Absolute, 60F));
        main.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        var header = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Surface,
            Padding = new Padding(24, 0, 24, 0),
            Margin = Padding.Empty
        };

        _pageTitle.AutoSize = true;
        _pageTitle.Font = new Font("Segoe UI", 12F, FontStyle.Bold);
        _pageTitle.ForeColor = AppTheme.TextPrimary;
        _pageTitle.Location = new Point(24, 19);
        header.Controls.Add(_pageTitle);

        var state = new Label
        {
            AutoSize = true,
            Anchor = AnchorStyles.Top | AnchorStyles.Right,
            Text = "Data tersimpan secara lokal",
            ForeColor = AppTheme.TextSecondary,
            Font = new Font("Segoe UI", 8.5F),
            Location = new Point(header.Width - 190, 21)
        };
        header.Controls.Add(state);
        header.Resize += (_, _) => state.Left = Math.Max(24, header.ClientSize.Width - state.Width - 24);

        _contentHost.Dock = DockStyle.Fill;
        _contentHost.BackColor = AppTheme.WindowBackground;
        _contentHost.Padding = Padding.Empty;
        _contentHost.Margin = Padding.Empty;

        main.Controls.Add(header, 0, 0);
        main.Controls.Add(_contentHost, 0, 1);
        return main;
    }

    private void ShowPage(string pageName)
    {
        _pageTitle.Text = pageName;
        foreach (Control page in _contentHost.Controls)
            page.Visible = page.Name == pageName;
        foreach (var (name, button) in _navigationButtons)
            button.BackColor = name == pageName ? AppTheme.SidebarHover : AppTheme.Sidebar;
    }

    private Panel BuildCompanySheet()
    {
        var page = new Panel { Name = "Invoice Perusahaan", Dock = DockStyle.Fill };
        var manage = new ToolStripDropDownButton("Kelola");
        manage.DropDownItems.Add("Impor Excel Asli", null, (_, _) => ImportOriginalWorkbooks());
        manage.DropDownItems.Add("Daftar Perusahaan", null, (_, _) => RegisterEntry(false));
        manage.DropDownItems.Add("Daftar Truk", null, (_, _) => RegisterEntry(true));
        var addLayout = ActionButton("Layout Baru", () => EditLayout(false));
        var editLayout = manage.DropDownItems.Add("Ubah Layout", null, (_, _) => EditLayout(true));
        var menu = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden, Dock = DockStyle.None };
        menu.Items.Add(manage);
        var addHaul = ActionButton("Tambah Angkutan", () => OpenInvoice(null));
        var printCompany = ActionButton("Buat Invoice Perusahaan", () =>
        {
            if (_companies.SelectedItem is WorkspaceEntry company)
            {
                using var dialog = new CompanyInvoicePrintDialog(_database, company, _database.GetWorkspaceInvoices(company.Id));
                dialog.ShowDialog(this);
            }
        });
        var toolbar = CreateToolbar(menu, new Label { Text = "Layout", AutoSize = true, Margin = new Padding(12, 8, 3, 3) },
            _layouts, addLayout, addHaul, printCompany);
        page.Controls.Add(CreateSplit(23, SearchableSection("Perusahaan", _companySearch, _companies), Section("Angkutan Perusahaan", _companyInvoices)));
        page.Controls.Add(toolbar);

        void UpdateActions()
        {
            addLayout.Enabled = _companies.SelectedItem is WorkspaceEntry;
            printCompany.Enabled = addLayout.Enabled;
            editLayout.Enabled = _layouts.SelectedItem is InvoiceLayout;
            addHaul.Enabled = editLayout.Enabled && _allTrucks.Count > 0;
        }
        _companies.SelectedIndexChanged += (_, _) =>
        {
            ReloadLayouts();
            ReloadCompanyInvoices();
            UpdateActions();
        };
        _layouts.SelectedIndexChanged += (_, _) => UpdateActions();
        _truckRegistryChanged += (_, _) => UpdateActions();
        BindInvoiceLinks(_companyInvoices);
        UpdateActions();
        return page;
    }

    private Panel BuildTruckSheet()
    {
        var page = new Panel { Name = "Aktivitas Truk", Dock = DockStyle.Fill };
        var report = ActionButton("Laporan Truk", () =>
        {
            if (_trucks.SelectedItem is WorkspaceEntry truck)
            {
                using var dialog = new TruckReportDialog(_database, truck);
                dialog.ShowDialog(this);
            }
        });
        report.Enabled = false;
        var toolbar = CreateToolbar(ActionButton("Daftar Truk", () => RegisterEntry(true)), report);
        page.Controls.Add(CreateSplit(40,
            CreateSplit(48, SearchableSection("Nomor Polisi", _plateSearch, _trucks), Section("Perusahaan", _truckCompanies)),
            Section("Angkutan Truk", _truckInvoices)));
        page.Controls.Add(toolbar);

        _trucks.SelectedIndexChanged += (_, _) =>
        {
            report.Enabled = _trucks.SelectedItem is WorkspaceEntry;
            ReloadTruckCompanies();
        };
        _truckCompanies.SelectedIndexChanged += (_, _) => ReloadTruckInvoices();
        BindInvoiceLinks(_truckInvoices);
        return page;
    }

    private void ImportOriginalWorkbooks()
    {
        using var picker = new OpenFileDialog { Filter = "Workbook Excel (*.xlsx)|*.xlsx", Multiselect = true };
        if (picker.ShowDialog(this) != DialogResult.OK)
            return;
        try
        {
            var result = _database.ImportWorkspaceWorkbooks(picker.FileNames);
            ReloadCompanies();
            ReloadTrucks();
            MessageBox.Show(this, $"{result.Invoices} invoice dan {result.Expenses} pengeluaran ditambahkan.",
                "Impor Excel Asli", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Impor Excel gagal", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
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
            _plateSearch.Clear();
            ReloadTrucks(plate);
        }
        else
        {
            _companySearch.Clear();
            ReloadCompanies(input.Text.Trim());
        }
    }

    private void EditLayout(bool editing)
    {
        if (_companies.SelectedItem is not WorkspaceEntry company)
            return;

        var layout = editing ? _layouts.SelectedItem as InvoiceLayout : null;
        using var dialog = new InvoiceLayoutEditor(_database, company, layout);
        if (dialog.ShowDialog(this) == DialogResult.OK)
            ReloadLayouts(dialog.LayoutName);
    }

    private void BindInvoiceLinks(DataGridView grid)
    {
        grid.CellContentClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex == 0 && grid.Rows[e.RowIndex].Tag is WorkspaceInvoice invoice)
                OpenInvoice(invoice);
        };
        grid.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter && SelectedInvoice(grid) is { } invoice)
            {
                e.SuppressKeyPress = true;
                OpenInvoice(invoice);
            }
        };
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

    private void ReloadCompanies(string? selectName = null)
    {
        _allCompanies = _database.GetWorkspaceCompanies();
        FilterCompanies(selectName);
    }

    private void ReloadTrucks(string? selectName = null)
    {
        _allTrucks = _database.GetWorkspaceTrucks();
        FilterTrucks(selectName);
        _truckRegistryChanged?.Invoke(this, EventArgs.Empty);
    }

    private void FilterCompanies(string? selectName = null) =>
        ReloadEntries(_companies, _allCompanies.Where(entry =>
            entry.Name.Contains(_companySearch.Text.Trim(), StringComparison.OrdinalIgnoreCase)).ToList(), selectName);

    private void FilterTrucks(string? selectName = null)
    {
        static string PlateKey(string value) => new(value.Where(char.IsLetterOrDigit).ToArray());
        var query = PlateKey(_plateSearch.Text);
        ReloadEntries(_trucks, _allTrucks.Where(entry =>
            PlateKey(entry.Name).Contains(query, StringComparison.OrdinalIgnoreCase)).ToList(), selectName);
    }

    private static Control SearchableSection(string title, TextBox search, ListBox list)
    {
        var panel = new Panel { Dock = DockStyle.Fill };
        search.Dock = DockStyle.Top;
        panel.Controls.Add(list);
        panel.Controls.Add(search);
        return Section(title, panel);
    }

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
        grid.Columns.Add(new DataGridViewLinkColumn { Name = "Number", HeaderText = "Angkutan", TrackVisitedState = false });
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
