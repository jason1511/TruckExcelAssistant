using System.Drawing.Printing;
using TruckExcelAssistant.Services;

namespace TruckExcelAssistant;

internal sealed record WorkspacePrintSection(string Title, string[] Columns, string[][] Rows);

internal static class WorkspaceInvoicePrintPreview
{
    public static void Show(Form owner, WorkspaceInvoice invoice)
    {
        var details = $"{invoice.Company}\nTanggal {invoice.Date:dd/MM/yyyy}    Nomor Polisi {invoice.Plate}\nMuatan {invoice.Cargo}";
        Show(owner, $"Invoice #{invoice.Id}", details, invoice.Columns, invoice.Rows);
    }

    internal static void Show(Form owner, string documentTitle, string details, string[] columns, string[][] rows)
        => Show(owner, documentTitle, details, [new("", columns, rows)]);

    internal static void Show(Form owner, string documentTitle, string details, IReadOnlyList<WorkspacePrintSection> sections)
    {
        using var document = new PrintDocument { DocumentName = documentTitle };
        document.DefaultPageSettings.Landscape = sections.Any(section => section.Columns.Length > 5);
        document.DefaultPageSettings.Margins = new Margins(45, 45, 45, 45);
        using var title = new Font("Segoe UI", 17, FontStyle.Bold);
        using var body = new Font("Segoe UI", 9);
        using var heading = new Font(body, FontStyle.Bold);
        using var format = new StringFormat { Trimming = StringTrimming.EllipsisCharacter };

        int row = 0;
        int column = 0;
        int sectionIndex = 0;
        document.BeginPrint += (_, _) => { row = 0; column = 0; sectionIndex = 0; };
        document.PrintPage += (_, page) =>
        {
            var section = sections[sectionIndex];
            var columns = section.Columns;
            var rows = section.Rows;
            var graphics = page.Graphics!;
            var bounds = page.MarginBounds;
            float y = bounds.Top;
            graphics.DrawString(documentTitle, title, Brushes.Black, bounds.Left, y);
            y += 34;
            float detailsHeight = graphics.MeasureString(details, body, bounds.Width).Height;
            graphics.DrawString(details, body, Brushes.Black, new RectangleF(bounds.Left, y, bounds.Width, detailsHeight));
            y += detailsHeight + 14;
            if (section.Title.Length > 0)
            {
                graphics.DrawString(section.Title, heading, Brushes.Black, bounds.Left, y);
                y += 22;
            }

            int count = section.Title.Length > 0
                ? columns.Length
                : Math.Min(Math.Max(1, (bounds.Width - 34) / 90), columns.Length - column);
            const float rowNumberWidth = 34;
            float width = (bounds.Width - rowNumberWidth) / count;
            string[] headings = columns[column..(column + count)];
            float height = Measure(headings, heading, 64);
            DrawRow("No.", headings, heading, height, true);
            int firstRow = row;
            while (row < rows.Length)
            {
                string[] cells = rows[row][column..(column + count)];
                height = Measure(cells, body, 110);
                if (y + height > bounds.Bottom && row != firstRow)
                    break;
                DrawRow((row + 1).ToString(), cells, body, height, false);
                row++;
                if (y >= bounds.Bottom)
                    break;
            }

            if (row == rows.Length)
            {
                row = 0;
                column += count;
            }
            if (column >= columns.Length)
            {
                column = 0;
                sectionIndex++;
            }
            page.HasMorePages = sectionIndex < sections.Count;

            float Measure(string[] cells, Font font, float maximum) =>
                Math.Clamp(cells.Max(cell => graphics.MeasureString(cell, font, Math.Max(1, (int)width - 8)).Height) + 8, 24, maximum);

            void DrawRow(string number, string[] cells, Font font, float height, bool shaded)
            {
                if (shaded)
                    graphics.FillRectangle(Brushes.Gainsboro, bounds.Left, y, bounds.Width, height);
                DrawCell(number, bounds.Left, rowNumberWidth);
                for (int i = 0; i < cells.Length; i++)
                    DrawCell(cells[i], bounds.Left + rowNumberWidth + i * width, width);
                y += height;

                void DrawCell(string text, float x, float cellWidth)
                {
                    graphics.DrawRectangle(Pens.Gray, x, y, cellWidth, height);
                    graphics.DrawString(text, font, Brushes.Black, new RectangleF(x + 4, y + 4, cellWidth - 8, height - 8), format);
                }
            }
        };

        using var preview = new PrintPreviewDialog { Document = document, Width = 1050, Height = 750 };
        preview.ShowDialog(owner);
    }
}
