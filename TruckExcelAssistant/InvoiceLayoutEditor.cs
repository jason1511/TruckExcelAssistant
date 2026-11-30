using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

internal sealed class InvoiceLayoutEditor : WorkspaceDialog
{
    private readonly TextBox _name = new() { Dock = DockStyle.Top, PlaceholderText = "Contoh: Angkutan per Kg" };
    private readonly FlowLayoutPanel _columns = new()
    {
        Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = false,
        AutoScroll = true, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle
    };

    internal string LayoutName => _name.Text.Trim();

    public InvoiceLayoutEditor(DatabaseService database, WorkspaceEntry company, InvoiceLayout? layout)
        : base($"{(layout is null ? "Layout Baru" : "Ubah Layout")} — {company.Name}", 840, 420)
    {
        MinimumSize = new Size(590, 400);
        var fields = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        fields.RowStyles.Add(new RowStyle(SizeType.Absolute, 60));
        fields.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        fields.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Body.Controls.Add(fields);

        _name.Text = layout?.Name ?? "";
        fields.Controls.Add(InvoiceWorkspaceForm.Section("Nama Layout", _name), 0, 0);
        var choices = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
        foreach (var title in new[] { "No. Surat Jalan", "Asal", "Tujuan", "Berat (kg)", "Tarif", "Jumlah" })
            choices.Controls.Add(ButtonFor(title, () => AddColumn(title, true)));
        choices.Controls.Add(ButtonFor("+ Kolom Sendiri", () => AddColumn("", true)));

        var picker = new Panel { Dock = DockStyle.Top, AutoSize = true };
        picker.Controls.Add(choices);
        picker.Controls.Add(new Label { Text = "Klik untuk menambahkan kolom", Dock = DockStyle.Top, Height = 24 });
        fields.Controls.Add(picker, 0, 1);
        fields.Controls.Add(InvoiceWorkspaceForm.Section("Kolom invoice • urutan dari kiri ke kanan", _columns), 0, 2);

        foreach (var title in layout?.Columns ?? [])
            AddColumn(title, false);

        Save = () =>
        {
            var headings = _columns.Controls.Cast<Control>()
                .Select(card => card.Controls.OfType<TextBox>().Single().Text.Trim()).ToArray();
            if (headings.Length == 0)
                throw new ArgumentException("Pilih kolom atau klik + Kolom Sendiri.");
            database.SaveInvoiceLayout(company.Id, layout?.Id, LayoutName, headings);
        };
    }

    private void AddColumn(string title, bool focus)
    {
        var card = new Panel { Width = 185, Height = 78, Padding = new Padding(3) };
        var heading = new TextBox { Dock = DockStyle.Top, Text = title, PlaceholderText = "Nama kolom", AccessibleName = "Nama kolom" };
        var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 36, WrapContents = false };
        actions.Controls.Add(ButtonFor("←", () => MoveColumn(card, -1), "Geser ke kiri"));
        actions.Controls.Add(ButtonFor("→", () => MoveColumn(card, 1), "Geser ke kanan"));
        actions.Controls.Add(ButtonFor("Hapus", () => card.Dispose()));
        card.Controls.Add(heading);
        card.Controls.Add(actions);
        _columns.Controls.Add(card);
        if (focus)
        {
            _columns.ScrollControlIntoView(card);
            heading.Focus();
            heading.SelectAll();
        }
    }

    private void MoveColumn(Control card, int offset)
    {
        int index = _columns.Controls.GetChildIndex(card);
        int target = Math.Clamp(index + offset, 0, _columns.Controls.Count - 1);
        _columns.Controls.SetChildIndex(card, target);
        _columns.ScrollControlIntoView(card);
    }

    private static Button ButtonFor(string text, Action action, string? accessibleName = null)
    {
        var button = new Button { Text = text, AccessibleName = accessibleName ?? text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
        button.Click += (_, _) => action();
        return button;
    }
}
