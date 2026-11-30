using System.ComponentModel;
using Microsoft.Data.Sqlite;

namespace TruckExcelAssistant;

internal class WorkspaceDialog : Form
{
    protected readonly Button SaveButton = new() { Text = "Simpan", AutoSize = true };

    protected FlowLayoutPanel Footer { get; } = new();

    protected bool CloseOnSave { get; init; } = true;

    public Panel Body { get; } = new() { Dock = DockStyle.Fill, Padding = new Padding(10) };
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public Action? Save { get; set; }

    public WorkspaceDialog(string title, int width, int height)
    {
        Text = title;
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(width, height);
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Dpi;

        var cancel = new Button { Text = "Batal", AutoSize = true, DialogResult = DialogResult.Cancel };
        Footer.Dock = DockStyle.Bottom;
        Footer.AutoSize = true;
        Footer.Padding = new Padding(8);
        Footer.FlowDirection = FlowDirection.RightToLeft;
        Footer.WrapContents = false;
        Footer.Controls.Add(cancel);
        Footer.Controls.Add(SaveButton);
        Controls.Add(Body);
        Controls.Add(Footer);
        CancelButton = cancel;
        SaveButton.Click += (_, _) =>
        {
            try
            {
                Save?.Invoke();
                if (CloseOnSave)
                    DialogResult = DialogResult.OK;
            }
            catch (SqliteException ex) when (ex.SqliteExtendedErrorCode == 2067)
            {
                ShowError("Nama atau nomor polisi tersebut sudah terdaftar.");
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or SqliteException or IOException or UnauthorizedAccessException)
            {
                ShowError(ex.Message);
            }
        };
    }

    protected void ShowError(string message) =>
        MessageBox.Show(this, message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
}
