using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace TruckExcelAssistant.Services;

public sealed partial class DatabaseService
{
    internal (int Invoices, int Expenses) ImportWorkspaceWorkbooks(IEnumerable<string> paths)
    {
        using var connection = OpenConnection();
        using var transaction = connection.BeginTransaction();
        using var command = connection.CreateCommand();
        command.Transaction = transaction;
        int invoices = 0, expenses = 0;

        foreach (var path in paths)
        {
            using var workbook = new XLWorkbook(path);
            foreach (var sheet in workbook.Worksheets)
            {
                var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
                var lastColumn = sheet.LastColumnUsed()?.ColumnNumber() ?? 0;
                if (Text(sheet.Cell(2, 2)).Equals("PEMASUKAN", StringComparison.OrdinalIgnoreCase)
                    && Text(sheet.Cell(2, 8)).Equals("PENGELUARAN", StringComparison.OrdinalIgnoreCase))
                {
                    string plate = RegisterPlate(sheet.Name);
                    DateTime? date = null;
                    for (int row = 5; row <= lastRow; row++)
                    {
                        date = ReadWorkbookDate(sheet.Cell(row, 1)) ?? date;
                        if (date is null)
                            continue;
                        ImportExpense(row, 9, "Uang jalan tambahan", "Uang jalan sopir", date.Value, plate);
                        ImportExpense(row, 10, "Lainnya", Text(sheet.Cell(row, 8)), date.Value, plate);
                    }
                    continue;
                }

                if (!sheet.Name.StartsWith("INV", StringComparison.OrdinalIgnoreCase))
                    continue;
                int header = Enumerable.Range(1, Math.Min(lastRow, 12)).FirstOrDefault(row =>
                    Enumerable.Range(1, lastColumn).Any(col => Header(sheet.Cell(row, col)) is "NOPOL" or "NOMOR POLISI"));
                if (header == 0)
                    continue;

                var columns = Enumerable.Range(1, lastColumn)
                    .Select(index => (Index: index, Name: Header(sheet.Cell(header, index)))).ToArray();
                int plateColumn = Find("NOPOL", "NOMOR POLISI");
                int dateColumn = Find("TGL", "TANGGAL", "TANGGAL BONGKAR");
                int cargoColumn = Find("JENIS", "JENIS MUATAN", "MUATAN");
                int numberColumn = Find("NO", "NO.");
                if (dateColumn == 0 || cargoColumn == 0 || numberColumn == 0)
                    continue;

                var fields = columns.Where(col => col.Name.Length > 0 &&
                    col.Index != plateColumn && col.Index != dateColumn && col.Index != cargoColumn).ToArray();
                var headers = fields.Select(col =>
                {
                    if (columns.Count(other => other.Name == col.Name) == 1)
                        return col.Name;
                    string qualifier = Header(sheet.Cell(header + 1, col.Index));
                    return qualifier.Length > 0 ? $"{col.Name} {qualifier}" : $"{col.Name} {col.Index}";
                }).Append("Referensi Excel").ToArray();
                var lines = new List<(int Row, string Plate, DateTime Date, string Cargo, string[] Values)>();
                for (int row = header + 1; row <= lastRow; row++)
                {
                    if (!sheet.Cell(row, numberColumn).TryGetValue<int>(out int number) || number <= 0
                        || ReadWorkbookDate(sheet.Cell(row, dateColumn)) is not { } date)
                        continue;
                    string plate = Text(sheet.Cell(row, plateColumn));
                    string cargo = Text(sheet.Cell(row, cargoColumn));
                    if (plate.Length == 0 || cargo.Length == 0)
                        continue;
                    string[] values = [.. fields.Select(field => Text(sheet.Cell(row, field.Index))), sheet.Name];
                    lines.Add((row, NormalizePlate(plate), date, cargo, values));
                }
                if (lines.Count == 0)
                    continue;
                string companyName = Regex.Replace(Text(sheet.Cell(1, 1)), @"^\s*Kepada\s+Yth\.?\s*:?\s*", "", RegexOptions.IgnoreCase);
                if (string.IsNullOrWhiteSpace(companyName))
                    companyName = Path.GetFileNameWithoutExtension(path);
                long company = Convert.ToInt64(Execute("""
                    INSERT OR IGNORE INTO workspace_companies(name)
                    SELECT $name WHERE NOT EXISTS (SELECT 1 FROM workspace_companies WHERE name=$alias);
                    SELECT id FROM workspace_companies WHERE name=$name OR name=$alias
                    ORDER BY (name=$name) DESC LIMIT 1;
                    """, ("$name", companyName), ("$alias", CompanyAlias(companyName))));
                string columnsJson = JsonSerializer.Serialize(headers);
                string signature = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                    System.Text.Encoding.UTF8.GetBytes(columnsJson)))[..8];
                string layoutName = $"Excel {signature}";
                long layout = Convert.ToInt64(Execute("""
                    INSERT INTO workspace_layouts(company_id,name,columns_json) VALUES ($company,$name,$columns)
                    ON CONFLICT(company_id,name) DO NOTHING;
                    SELECT id FROM workspace_layouts WHERE company_id=$company AND name=$name;
                    """, ("$company", company), ("$name", layoutName), ("$columns", columnsJson)));

                foreach (var group in lines.GroupBy(line => (line.Plate, line.Date, line.Cargo)))
                {
                    int firstRow = group.First().Row;
                    string key = Key(firstRow, "invoice");
                    if (Imported(key))
                        continue;
                    long truck = Convert.ToInt64(Execute("""
                        INSERT INTO workspace_trucks(plate) VALUES ($plate) ON CONFLICT(plate) DO NOTHING;
                        SELECT id FROM workspace_trucks WHERE plate=$plate;
                        """, ("$plate", group.Key.Plate)));
                    long id = Convert.ToInt64(Execute("""
                        INSERT INTO workspace_invoices
                        (company_id,truck_id,invoice_date,cargo,layout_id,layout_name,columns_json,rows_json)
                        VALUES ($company,$truck,$date,$cargo,$layout,$name,$columns,$rows);
                        SELECT last_insert_rowid();
                        """, ("$company", company), ("$truck", truck), ("$date", IsoDate(group.Key.Date)),
                        ("$cargo", group.Key.Cargo), ("$layout", layout), ("$name", layoutName),
                        ("$columns", columnsJson), ("$rows", JsonSerializer.Serialize(group.Select(line => line.Values)))));
                    Mark(key, firstRow, "workspace-invoice", id);
                    invoices++;
                }

                int Find(params string[] names) => columns.FirstOrDefault(col => names.Contains(col.Name)).Index;

                string Key(int row, string kind) =>
                    $"WORKSPACE|{Path.GetFileName(path).ToUpperInvariant()}|{sheet.Name.ToUpperInvariant()}|{row}|{kind}";

                void Mark(string key, int row, string kind, long id) => Execute("""
                    INSERT INTO legacy_import_rows(source_key,source_path,source_sheet,source_row,record_type,record_id,imported_at)
                    VALUES ($key,$path,$sheet,$row,$kind,$id,$now);
                    """, ("$key", key), ("$path", path), ("$sheet", sheet.Name), ("$row", row), ("$kind", kind),
                    ("$id", id), ("$now", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture)));

                void ImportExpense(int row, int col, string category, string description, DateTime date, string plate)
                {
                    if (!sheet.Cell(row, col).TryGetValue<double>(out double amount) || amount <= 0)
                        return;
                    string key = Key(row, $"expense-{col}");
                    if (Imported(key))
                        return;
                    long id = Convert.ToInt64(Execute("""
                        INSERT INTO expenses(expense_date,licence_plate,category,description,amount,created_at,updated_at)
                        VALUES ($date,$plate,$category,$description,$amount,$now,$now);
                        SELECT last_insert_rowid();
                        """, ("$date", IsoDate(date)), ("$plate", plate), ("$category", category), ("$description", description),
                        ("$amount", amount), ("$now", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture))));
                    Mark(key, row, "workspace-expense", id);
                    expenses++;
                }
            }
        }
        transaction.Commit();
        return (invoices, expenses);

        string RegisterPlate(string value)
        {
            string plate = NormalizePlate(value);
            Execute("INSERT INTO workspace_trucks(plate) VALUES ($plate) ON CONFLICT(plate) DO NOTHING;", ("$plate", plate));
            return plate;
        }

        bool Imported(string key) => Execute("SELECT 1 FROM legacy_import_rows WHERE source_key=$key;", ("$key", key)) is not null;

        object? Execute(string sql, params (string Name, object Value)[] parameters)
        {
            command.CommandText = sql;
            command.Parameters.Clear();
            foreach (var parameter in parameters)
                command.Parameters.AddWithValue(parameter.Name, parameter.Value);
            return command.ExecuteScalar();
        }
    }

    private static string CompanyAlias(string name) => name.ToUpperInvariant() switch
    {
        "PT. AGRICO INTERNATIONAL" or "PT AGRICO INTERNATIONAL" => "Agrico",
        "PT MIGUNO JAYA SEJAHTERA" => "Miguno",
        "PT SUMBER PANGAN" => "Sumber Pangan",
        _ => name
    };

    private static string Text(IXLCell cell)
    {
        if (cell.CachedValue.IsNumber)
            return cell.CachedValue.GetNumber().ToString("0.################", CultureInfo.GetCultureInfo("id-ID"));
        return cell.CachedValue.ToString(CultureInfo.InvariantCulture).Trim();
    }

    private static string Header(IXLCell cell) => Regex.Replace(Text(cell), @"\s+", " ").ToUpperInvariant();
    private static string NormalizePlate(string plate) => Regex.Replace(plate.Trim().ToUpperInvariant(), @"[\s-]+", "-");
    private static string IsoDate(DateTime date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    private static DateTime? ReadWorkbookDate(IXLCell cell)
    {
        var value = cell.CachedValue;
        if (value.IsDateTime)
            return value.GetDateTime().Date;
        return value.IsNumber && value.GetNumber() is >= 30000 and <= 60000
            ? DateTime.FromOADate(value.GetNumber()).Date : null;
    }
}
