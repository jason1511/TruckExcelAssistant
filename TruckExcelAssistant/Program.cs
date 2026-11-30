namespace TruckExcelAssistant;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        if (args.Contains("--excel-smoke-test", StringComparer.OrdinalIgnoreCase))
        {
            Services.ExcelExportSmokeTest.Run();
            return;
        }

        ApplicationConfiguration.Initialize();
        Application.SetDefaultFont(new Font("Segoe UI", 9F));
        try
        {
            var database = new Services.DatabaseService();
            database.Initialize();
            if (args.Contains("--sample-data", StringComparer.OrdinalIgnoreCase))
                database.LoadWorkspaceSample();
            Application.Run(new InvoiceWorkspaceForm(database));
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Truck Excel Assistant tidak dapat membuka database lokal.\n\n{ex.Message}",
                "Database tidak tersedia",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
}
