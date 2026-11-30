using System.Globalization;
using System.Text.Json;
using Microsoft.Data.Sqlite;

namespace TruckExcelAssistant.Services;

public sealed record WorkspaceEntry(long Id, string Name)
{
    public override string ToString() => Name;
}

public sealed record InvoiceLayout(long Id, string Name, string[] Columns)
{
    public override string ToString() => Name;
}

public sealed record WorkspaceInvoice(
    long Id, long CompanyId, long TruckId, string Company, string Plate,
    DateOnly Date, string Cargo, long LayoutId, string LayoutName, string[] Columns, string[][] Rows);

public sealed partial class DatabaseService
{
    internal void LoadWorkspaceSample()
    {
        using var connection = OpenConnection();
        using var transaction = connection.BeginTransaction();
        using var command = connection.CreateCommand();
        command.Transaction = transaction;
        using var source = typeof(DatabaseService).Assembly.GetManifestResourceStream("WorkspaceSample.sql")!;
        using var reader = new StreamReader(source);
        command.CommandText = reader.ReadToEnd();
        command.ExecuteNonQuery();
        transaction.Commit();
    }

    private static void InitializeInvoiceWorkspace(SqliteConnection connection)
    {
        using var command = connection.CreateCommand();
        command.CommandText = """
            CREATE TABLE IF NOT EXISTS workspace_companies (
                id INTEGER PRIMARY KEY,
                name TEXT NOT NULL COLLATE NOCASE UNIQUE
            );
            CREATE TABLE IF NOT EXISTS workspace_trucks (
                id INTEGER PRIMARY KEY,
                plate TEXT NOT NULL COLLATE NOCASE UNIQUE
            );
            CREATE TABLE IF NOT EXISTS workspace_layouts (
                id INTEGER PRIMARY KEY,
                company_id INTEGER NOT NULL REFERENCES workspace_companies(id),
                name TEXT NOT NULL COLLATE NOCASE,
                columns_json TEXT NOT NULL,
                UNIQUE (company_id, name),
                UNIQUE (company_id, id)
            );
            CREATE TABLE IF NOT EXISTS workspace_invoices (
                id INTEGER PRIMARY KEY,
                company_id INTEGER NOT NULL REFERENCES workspace_companies(id),
                truck_id INTEGER NOT NULL REFERENCES workspace_trucks(id),
                invoice_date TEXT NOT NULL,
                cargo TEXT NOT NULL,
                layout_id INTEGER NOT NULL,
                layout_name TEXT NOT NULL,
                columns_json TEXT NOT NULL,
                rows_json TEXT NOT NULL,
                FOREIGN KEY (company_id, layout_id) REFERENCES workspace_layouts(company_id, id)
            );
            CREATE TABLE IF NOT EXISTS workspace_company_bills (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_id INTEGER NOT NULL REFERENCES workspace_companies(id),
                issued_on TEXT NOT NULL,
                document_json TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS ix_workspace_company_bills ON workspace_company_bills(company_id,id DESC);
            CREATE INDEX IF NOT EXISTS ix_workspace_invoice_company
                ON workspace_invoices(company_id, invoice_date DESC, id DESC);
            CREATE INDEX IF NOT EXISTS ix_workspace_invoice_truck
                ON workspace_invoices(truck_id, company_id, invoice_date DESC, id DESC);
            """;
        command.ExecuteNonQuery();
    }

    public List<WorkspaceEntry> GetWorkspaceCompanies() => ReadWorkspaceEntries(
        "SELECT id, name FROM workspace_companies ORDER BY name");

    public List<WorkspaceEntry> GetWorkspaceTrucks() => ReadWorkspaceEntries(
        "SELECT id, plate FROM workspace_trucks ORDER BY plate");

    public List<WorkspaceEntry> GetTruckCompanies(long truckId) => ReadWorkspaceEntries("""
        SELECT DISTINCT c.id, c.name FROM workspace_companies c
        JOIN workspace_invoices i ON c.id = i.company_id
        WHERE i.truck_id = $truck ORDER BY c.name
        """, truckId);

    private List<WorkspaceEntry> ReadWorkspaceEntries(string sql, long? truckId = null)
    {
        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = sql;
        if (truckId.HasValue)
            command.Parameters.AddWithValue("$truck", truckId.Value);
        using var reader = command.ExecuteReader();
        var entries = new List<WorkspaceEntry>();
        while (reader.Read())
            entries.Add(new WorkspaceEntry(reader.GetInt64(0), reader.GetString(1)));
        return entries;
    }

    public void RegisterWorkspaceCompany(string name) => RegisterWorkspaceEntry(
        "INSERT INTO workspace_companies (name) VALUES ($name)", name.Trim());

    public void RegisterWorkspaceTruck(string plate) => RegisterWorkspaceEntry(
        "INSERT INTO workspace_trucks (plate) VALUES ($name)",
        string.Join(" ", plate.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).ToUpperInvariant());

    private void RegisterWorkspaceEntry(string sql, string name)
    {
        if (string.IsNullOrWhiteSpace(name))
            throw new ArgumentException("Nama atau nomor polisi wajib diisi.");
        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = sql;
        command.Parameters.AddWithValue("$name", name);
        command.ExecuteNonQuery();
    }

    public List<InvoiceLayout> GetInvoiceLayouts(long companyId)
    {
        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = """
            SELECT id, name, columns_json FROM workspace_layouts
            WHERE company_id = $company ORDER BY name
            """;
        command.Parameters.AddWithValue("$company", companyId);
        using var reader = command.ExecuteReader();
        var layouts = new List<InvoiceLayout>();
        while (reader.Read())
            layouts.Add(new InvoiceLayout(reader.GetInt64(0), reader.GetString(1),
                JsonSerializer.Deserialize<string[]>(reader.GetString(2))!));
        return layouts;
    }

    public void SaveInvoiceLayout(long companyId, long? layoutId, string name, string[] columns)
    {
        name = name.Trim();
        if (name.Length == 0 || columns.Length == 0 || columns.Any(string.IsNullOrWhiteSpace)
            || columns.Distinct(StringComparer.OrdinalIgnoreCase).Count() != columns.Length)
            throw new ArgumentException("Isi nama layout dan minimal satu judul kolom. Judul kolom harus unik.");

        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = layoutId.HasValue
            ? "UPDATE workspace_layouts SET name = $name, columns_json = $columns WHERE id = $id AND company_id = $company"
            : "INSERT INTO workspace_layouts (company_id, name, columns_json) VALUES ($company, $name, $columns)";
        command.Parameters.AddWithValue("$company", companyId);
        command.Parameters.AddWithValue("$name", name);
        command.Parameters.AddWithValue("$columns", JsonSerializer.Serialize(columns));
        if (layoutId.HasValue)
            command.Parameters.AddWithValue("$id", layoutId.Value);
        if (command.ExecuteNonQuery() != 1)
            throw new InvalidOperationException("Layout perusahaan tidak ditemukan.");
    }

    public List<WorkspaceInvoice> GetWorkspaceInvoices(long companyId, long? truckId = null)
    {
        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = """
            SELECT i.id, i.company_id, i.truck_id, c.name, t.plate, i.invoice_date,
                   i.cargo, i.layout_id, i.layout_name, i.columns_json, i.rows_json
            FROM workspace_invoices i
            JOIN workspace_companies c ON c.id = i.company_id
            JOIN workspace_trucks t ON t.id = i.truck_id
            WHERE i.company_id = $company
            """;
        if (truckId.HasValue)
        {
            command.CommandText += " AND i.truck_id = $truck";
            command.Parameters.AddWithValue("$truck", truckId.Value);
        }
        command.CommandText += " ORDER BY i.invoice_date DESC, i.id DESC";
        command.Parameters.AddWithValue("$company", companyId);
        using var reader = command.ExecuteReader();
        var invoices = new List<WorkspaceInvoice>();
        while (reader.Read())
            invoices.Add(new WorkspaceInvoice(reader.GetInt64(0), reader.GetInt64(1), reader.GetInt64(2),
                reader.GetString(3), reader.GetString(4),
                DateOnly.ParseExact(reader.GetString(5), "yyyy-MM-dd", CultureInfo.InvariantCulture),
                reader.GetString(6), reader.GetInt64(7), reader.GetString(8),
                JsonSerializer.Deserialize<string[]>(reader.GetString(9))!,
                JsonSerializer.Deserialize<string[][]>(reader.GetString(10))!));
        return invoices;
    }

    public void SaveWorkspaceInvoice(long? invoiceId, long companyId, long truckId, DateOnly date,
        string cargo, InvoiceLayout layout, string[][] rows)
    {
        cargo = cargo.Trim();
        if (cargo.Length == 0 || rows.Any(row => row.Length != layout.Columns.Length))
            throw new ArgumentException("Isi jenis muatan dan sesuaikan baris dengan kolom invoice.");

        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = invoiceId.HasValue
            ? """
                UPDATE workspace_invoices SET invoice_date = $date, cargo = $cargo, rows_json = $rows
                WHERE id = $id AND company_id = $company AND truck_id = $truck AND layout_id = $layout
                """
            : """
                INSERT INTO workspace_invoices
                    (company_id, truck_id, invoice_date, cargo, layout_id, layout_name, columns_json, rows_json)
                VALUES ($company, $truck, $date, $cargo, $layout, $layoutName, $columns, $rows)
                """;
        command.Parameters.AddWithValue("$company", companyId);
        command.Parameters.AddWithValue("$truck", truckId);
        command.Parameters.AddWithValue("$date", date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        command.Parameters.AddWithValue("$cargo", cargo);
        command.Parameters.AddWithValue("$layout", layout.Id);
        command.Parameters.AddWithValue("$rows", JsonSerializer.Serialize(rows));
        if (invoiceId.HasValue)
        {
            command.Parameters.AddWithValue("$id", invoiceId.Value);
        }
        else
        {
            command.Parameters.AddWithValue("$layoutName", layout.Name);
            command.Parameters.AddWithValue("$columns", JsonSerializer.Serialize(layout.Columns));
        }
        if (command.ExecuteNonQuery() != 1)
            throw new InvalidOperationException("Invoice tidak ditemukan.");
    }
}
