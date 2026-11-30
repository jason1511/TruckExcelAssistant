using System.Globalization;
using System.Text.Json;
using ClosedXML.Excel;

namespace TruckExcelAssistant.Services;

internal sealed record CompanyBill(long Number, DateOnly IssuedOn, CompanyBillDocument Document)
{
    public override string ToString() => $"INV-{Number:D5} · {IssuedOn:dd/MM/yyyy} · {Document.Rows.Length} baris";
}

internal sealed record CompanyBillDocument(string Company, DateOnly From, DateOnly To,
    string[] Columns, string[][] Rows, decimal? Subtotal, decimal Claim, string[][] ClaimRows)
{
    internal static readonly string[] ClaimColumns =
        ["Tanggal", "NOPOL", "Berat Muat", "Berat Diterima", "Susut", "Klaim (kg)", "Harga", "Jumlah"];

    public string Summary => Subtotal.HasValue
        ? $"Jumlah {Subtotal.Value.ToString("C", Culture)}   |   Klaim {Claim.ToString("C", Culture)}   |   Total {(Subtotal.Value - Claim).ToString("C", Culture)}"
        : "Total tidak tersedia. Periksa nominal tagihan pada data angkutan.";

    private static readonly CultureInfo Culture = CultureInfo.GetCultureInfo("id-ID");

    internal static decimal? ReadMoney(string value)
    {
        value = value.Trim();
        bool plainDecimal = System.Text.RegularExpressions.Regex.IsMatch(value, @"^-?\d+\.\d{1,2}$");
        var culture = plainDecimal ? CultureInfo.InvariantCulture : Culture;
        return decimal.TryParse(value, NumberStyles.Currency, culture, out var number) ? number : null;
    }

    internal static (decimal Amount, string[][] Rows) ReadAgricoClaims(string path, string[] columns, string[][] selected)
    {
        int reference = Index("REFERENSI EXCEL");
        int loaded = Index("BERAT MUAT");
        int received = Index("BERAT DITERIMA");
        if (reference < 0 || loaded < 0 || received < 0)
            throw new InvalidOperationException("Klaim Excel memerlukan referensi sheet dan kedua kolom berat dari impor invoice Agrico.");

        using var workbook = new XLWorkbook(path);
        var claims = workbook.Worksheets.Where(sheet => sheet.Name.StartsWith("KLAIM", StringComparison.OrdinalIgnoreCase))
            .SelectMany(sheet => sheet.RowsUsed().Where(row => row.RowNumber() >= 5)
                .Select(row => (Reference: SheetNumber(sheet.Name), Date: ClaimDate(row.Cell(2)),
                    Plate: row.Cell(3).GetString(), Loaded: Numeric(row.Cell(4)), Received: Numeric(row.Cell(5)),
                    Shrinkage: Numeric(row.Cell(6)), Weight: Numeric(row.Cell(7)), Rate: Numeric(row.Cell(8)),
                    Amount: Numeric(row.Cell(9)))))
            .Where(claim => claim.Reference.Length > 0 && claim.Date is not null && claim.Plate.Length > 0
                && claim.Loaded.HasValue && claim.Received.HasValue && claim.Amount.HasValue)
            .ToLookup(claim => (claim.Reference, claim.Date!.Value, PlateKey(claim.Plate), claim.Loaded, claim.Received));
        var matched = new List<string[]>();
        decimal total = 0;
        var used = new HashSet<(string, DateOnly, string, decimal?, decimal?)>();
        foreach (var row in selected)
        {
            if (!DateOnly.TryParseExact(row[0], "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
                continue;
            var key = (SheetNumber(row[reference]), date, PlateKey(row[1]), ReadMoney(row[loaded]), ReadMoney(row[received]));
            var candidates = claims[key].ToArray();
            if (candidates.Length == 0)
                continue;
            if (candidates.Length > 1 || !used.Add(key))
                throw new InvalidOperationException("Ada beberapa baris klaim dengan tanggal, plat, dan berat yang sama. Periksa workbook dan masukkan total klaim secara manual.");
            var claim = candidates[0];
            if (claim.Amount is not > 0)
                continue;
            total += claim.Amount.Value;
            matched.Add([row[0], row[1], Display(claim.Loaded), Display(claim.Received), Display(claim.Shrinkage),
                Display(claim.Weight), Display(claim.Rate), Display(claim.Amount)]);
        }
        if (used.Count == 0)
            throw new InvalidOperationException("Tidak ada baris klaim yang cocok. Pilih workbook Agrico yang sesuai atau masukkan potongan secara manual.");
        return (total, matched.ToArray());

        int Index(string heading) => Array.FindIndex(columns, column => column.Trim().Equals(heading, StringComparison.OrdinalIgnoreCase));
        static string SheetNumber(string value) => new(value.Where(char.IsAsciiDigit).ToArray());
        static string PlateKey(string value) => new(value.ToUpperInvariant().Where(char.IsLetterOrDigit).ToArray());
        static decimal? Numeric(IXLCell cell) => cell.CachedValue.IsNumber ? (decimal)cell.CachedValue.GetNumber() : null;
        static DateOnly? ClaimDate(IXLCell cell) => cell.CachedValue.IsDateTime
            ? DateOnly.FromDateTime(cell.CachedValue.GetDateTime())
            : cell.CachedValue.IsNumber && cell.CachedValue.GetNumber() is >= 30000 and <= 60000
                ? DateOnly.FromDateTime(DateTime.FromOADate(cell.CachedValue.GetNumber())) : null;
        static string Display(decimal? amount) => amount?.ToString("0.################", Culture) ?? "";
    }
}

public sealed partial class DatabaseService
{
    internal CompanyBill SaveCompanyBill(long companyId, CompanyBillDocument document)
    {
        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        var issued = DateOnly.FromDateTime(DateTime.Today);
        command.CommandText = """
            INSERT INTO workspace_company_bills(company_id, issued_on, document_json)
            VALUES ($company,$issued,$document) RETURNING id;
            """;
        command.Parameters.AddWithValue("$company", companyId);
        command.Parameters.AddWithValue("$issued", issued.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        command.Parameters.AddWithValue("$document", JsonSerializer.Serialize(document));
        return new CompanyBill(Convert.ToInt64(command.ExecuteScalar(), CultureInfo.InvariantCulture), issued, document);
    }

    internal List<CompanyBill> GetCompanyBills(long companyId)
    {
        using var connection = OpenConnection();
        using var command = connection.CreateCommand();
        command.CommandText = "SELECT id,issued_on,document_json FROM workspace_company_bills WHERE company_id=$company ORDER BY id DESC;";
        command.Parameters.AddWithValue("$company", companyId);
        using var reader = command.ExecuteReader();
        var bills = new List<CompanyBill>();
        while (reader.Read())
            bills.Add(new CompanyBill(reader.GetInt64(0), DateOnly.ParseExact(reader.GetString(1), "yyyy-MM-dd", CultureInfo.InvariantCulture),
                JsonSerializer.Deserialize<CompanyBillDocument>(reader.GetString(2))!));
        return bills;
    }
}
