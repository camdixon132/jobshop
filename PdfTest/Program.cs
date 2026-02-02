using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

QuestPDF.Settings.License = LicenseType.Community;

// --- Sample data matching the reference PDF ---
var poNumber = "22877";
var woParent = "W113";
var date = new DateTime(2026, 1, 27);
var lines = new[]
{
    new { WO = "W113-1", Qty = 3, ToolCode = "P24807WD", DieType = "Bell Die", SG = (int?)6, Rev = "A1" },
    new { WO = "W113-2", Qty = 3, ToolCode = "P24808WD", DieType = "Insert Die", SG = (int?)null, Rev = "A1" },
    new { WO = "W113-3", Qty = 4, ToolCode = "P24597WK", DieType = "KO Pin", SG = (int?)3, Rev = "B1" },
};

var logoPath = Path.Combine("..", "CncJobShop.Web", "wwwroot", "images", "bt-logo.jpeg");
if (!File.Exists(logoPath))
    logoPath = Path.Combine("..", "BTC Logo 1.2.jpeg");

const int TotalTableRows = 22;

var document = Document.Create(container =>
{
    container.Page(page =>
    {
        page.Size(PageSizes.Letter);
        page.MarginTop(0.5f, Unit.Inch);
        page.MarginBottom(0.4f, Unit.Inch);
        page.MarginLeft(0.6f, Unit.Inch);
        page.MarginRight(0.6f, Unit.Inch);
        page.DefaultTextStyle(x => x.FontSize(10).FontFamily("Arial"));

        page.Content().Column(col =>
        {
            // === HEADER ===
            col.Item().Row(row =>
            {
                row.RelativeItem().AlignBottom().Text("BUCKINGHAM TOOL")
                    .FontSize(24).Bold().FontFamily("Old English Text MT");

                if (File.Exists(logoPath))
                {
                    row.ConstantItem(70).AlignRight().AlignTop()
                        .Image(logoPath).FitArea();
                }
            });

            // Red horizontal line
            col.Item().PaddingTop(2).PaddingBottom(2)
                .LineHorizontal(2).LineColor(Colors.Red.Medium);

            // "Designers & Manufacturers" italic centered
            col.Item().AlignCenter().Text("Designers & Manufacturers")
                .FontSize(14).Italic().Bold().FontFamily("Script MT Bold");

            // Tagline
            col.Item().AlignCenter().PaddingBottom(4).Text(
                "Tools ~ Gages ~ Jigs ~ Fixtures ~ Details ~ Special Machinery and Experimental ~ Prototypes")
                .FontSize(8).Italic();

            // "PURCHASE ORDER" large bold centered
            col.Item().AlignCenter().PaddingTop(8).PaddingBottom(14)
                .Text("PURCHASE ORDER")
                .FontSize(20).Bold().FontFamily("Copperplate Gothic Bold");

            // === ADDRESS / INFO BOX ===
            col.Item().PaddingBottom(10).Border(1).Row(row =>
            {
                // Left: Vendor address
                row.RelativeItem(3).Padding(8).Column(vendor =>
                {
                    vendor.Item().Text("Blades Tool").FontSize(11);
                    vendor.Item().Text("47570 Avante Dr").FontSize(11);
                    vendor.Item().Text("Wixom, MI 48393").FontSize(11);
                    vendor.Item().Text("Attn: Dan").FontSize(11);
                });

                // Right: PO info
                row.RelativeItem(2).Padding(8).Column(info =>
                {
                    info.Item().Row(r =>
                    {
                        r.AutoItem().Text("PO #: ").FontSize(12).Bold();
                        r.AutoItem().Text(poNumber).FontSize(12).Underline();
                    });
                    info.Item().PaddingTop(4).Row(r =>
                    {
                        r.AutoItem().Text("Date: ").FontSize(12).Bold();
                        r.AutoItem().Text(date.ToString("M/d/yyyy")).FontSize(12).Underline();
                    });
                    info.Item().PaddingTop(4).Row(r =>
                    {
                        r.AutoItem().Text("Terms: ").FontSize(12).Bold();
                        r.AutoItem().Text("Net 30").FontSize(12).Underline();
                    });
                });
            });

            // === TABLE (bordered grid) ===
            col.Item().Table(table =>
            {
                table.ColumnsDefinition(columns =>
                {
                    columns.ConstantColumn(65);   // Received
                    columns.ConstantColumn(65);   // ITEM/Part
                    columns.ConstantColumn(35);   // QTY
                    columns.RelativeColumn(3);    // DESCRIPTION
                    columns.ConstantColumn(40);   // Rev
                });

                // Helper: style every cell with full grid borders
                static IContainer CellStyle(IContainer c) =>
                    c.Border(0.5f).BorderColor(Colors.Grey.Medium).PaddingVertical(3).PaddingHorizontal(5);

                static IContainer HeaderStyle(IContainer c) =>
                    c.Border(0.5f).BorderColor(Colors.Black).Background(Colors.Grey.Lighten3)
                     .PaddingVertical(4).PaddingHorizontal(5);

                // Header row
                table.Header(header =>
                {
                    header.Cell().Element(HeaderStyle).Text("Received").Bold().FontSize(9);
                    header.Cell().Element(HeaderStyle).Text("ITEM/Part").Bold().FontSize(9);
                    header.Cell().Element(HeaderStyle).Text("QTY").Bold().FontSize(9);
                    header.Cell().Element(HeaderStyle).Text("DESCRIPTION").Bold().FontSize(9);
                    header.Cell().Element(HeaderStyle).Text("Rev").Bold().FontSize(9);
                });

                // Data rows + empty fill rows
                for (int i = 0; i < TotalTableRows; i++)
                {
                    if (i < lines.Length)
                    {
                        var line = lines[i];

                        // Build description: "ToolCode   DieType   SG: N"
                        var desc = line.ToolCode;
                        if (!string.IsNullOrEmpty(line.DieType))
                            desc += $"   {line.DieType}";
                        if (line.SG.HasValue && line.SG.Value > 0)
                            desc += $"   SG: {line.SG.Value}";

                        table.Cell().Element(CellStyle).Text("").FontSize(9);                          // Received (empty)
                        table.Cell().Element(CellStyle).Text(line.WO).FontSize(9);                     // ITEM/Part
                        table.Cell().Element(CellStyle).Text(line.Qty.ToString()).FontSize(9);          // QTY
                        table.Cell().Element(CellStyle).Text(desc).FontSize(9);                         // DESCRIPTION
                        table.Cell().Element(CellStyle).Text(line.Rev).FontSize(9);                     // Rev
                    }
                    else
                    {
                        // Empty grid rows
                        for (int c = 0; c < 5; c++)
                            table.Cell().Element(CellStyle).Text(" ").FontSize(9);
                    }
                }
            });

            // Push footer to bottom
            col.Item().ExtendVertical();
        });

        // === FOOTER ===
        page.Footer().Column(footer =>
        {
            footer.Item().LineHorizontal(1.5f).LineColor(Colors.Black);
            footer.Item().PaddingTop(4).Row(row =>
            {
                row.RelativeItem().Column(left =>
                {
                    left.Item().Text("11915 Market Street").Italic().FontSize(10);
                    left.Item().Text("Livonia, MI 48150").Italic().FontSize(10);
                });
                row.RelativeItem().AlignRight().Column(right =>
                {
                    right.Item().AlignRight().Text("Phone: 734-591-2333").Italic().FontSize(10);
                    right.Item().AlignRight().Text("Fax: 734-591-9047").Italic().FontSize(10);
                });
            });
        });
    });
});

var outputPath = Path.GetFullPath(Path.Combine("..", "TestBladesPO.pdf"));
document.GeneratePdf(outputPath);
Console.WriteLine($"Blades PDF saved to: {outputPath}");

// ============================
// SBSM Order Sheet test
// ============================
var sbsmDoc = Document.Create(container =>
{
    container.Page(page =>
    {
        page.Size(PageSizes.Letter);
        page.MarginTop(0.5f, Unit.Inch);
        page.MarginBottom(0.5f, Unit.Inch);
        page.MarginLeft(0.75f, Unit.Inch);
        page.MarginRight(0.75f, Unit.Inch);
        page.DefaultTextStyle(x => x.FontSize(11).FontFamily("Arial"));

        page.Content().Column(col =>
        {
            // Title
            col.Item().AlignCenter().PaddingBottom(20)
                .Text("SBSM Order Sheet").FontSize(12);

            // Header: address left, delivery right
            col.Item().PaddingBottom(6).Row(row =>
            {
                row.RelativeItem().Column(left =>
                {
                    left.Item().Text("Buckingham Tool").FontSize(11);
                    left.Item().Text("11915 Market St").FontSize(11);
                    left.Item().Text("Livonia, MI 48150").FontSize(11);
                    left.Item().Text("Phone: 734-591-2333").FontSize(11);
                });
                row.RelativeItem().AlignRight().Column(right =>
                {
                    right.Item().AlignRight().Row(r =>
                    {
                        r.AutoItem().Text("Please confirm delivery for:   ").FontSize(11);
                        r.AutoItem().Text("1/27/2025").FontSize(11);
                    });
                });
            });

            // PO# and WO#
            col.Item().PaddingTop(10).AlignCenter().Row(r =>
            {
                r.AutoItem().Text("PO#  ").FontSize(11).Bold();
                r.AutoItem().Text("22874").FontSize(11);
            });
            col.Item().PaddingBottom(6).AlignCenter().Row(r =>
            {
                r.AutoItem().Text("WO#  ").FontSize(11).Bold();
                r.AutoItem().Text("120").FontSize(11);
            });

            // Date and From
            col.Item().Row(r =>
            {
                r.AutoItem().Text("Date:    ").FontSize(11).Bold();
                r.AutoItem().Text("1/21/2026").FontSize(11);
            });
            col.Item().PaddingBottom(12).Row(r =>
            {
                r.AutoItem().Text("From:   ").FontSize(11).Bold();
                r.AutoItem().Text("Cam Dixon").FontSize(11);
            });

            // Table
            var sbsmLines = new[]
            {
                new { Pieces = 3, WO = "120-1", Grade = "H13", Size = "4.5\" Dia.", Length = "8.5\"" },
                new { Pieces = 3, WO = "120-2", Grade = "H13", Size = "5.5\" Dia.", Length = "8.5\"" },
            };

            col.Item().Table(table =>
            {
                table.ColumnsDefinition(columns =>
                {
                    columns.ConstantColumn(55);
                    columns.ConstantColumn(65);
                    columns.ConstantColumn(55);
                    columns.RelativeColumn(2);
                    columns.RelativeColumn(2);
                    columns.RelativeColumn(2);
                });

                static IContainer SbCellStyle(IContainer c) =>
                    c.Border(0.5f).BorderColor(Colors.Grey.Medium).PaddingVertical(3).PaddingHorizontal(5);

                static IContainer SbHeaderStyle(IContainer c) =>
                    c.Border(0.5f).BorderColor(Colors.Black).Background(Colors.Grey.Lighten3)
                     .PaddingVertical(4).PaddingHorizontal(5);

                table.Header(header =>
                {
                    header.Cell().Element(SbHeaderStyle).Text("Pieces").Bold().FontSize(10);
                    header.Cell().Element(SbHeaderStyle).Text("WO #").Bold().FontSize(10);
                    header.Cell().Element(SbHeaderStyle).Text("Grade").Bold().FontSize(10);
                    header.Cell().Element(SbHeaderStyle).Text("Size").Bold().FontSize(10);
                    header.Cell().Element(SbHeaderStyle).Text("Length").Bold().FontSize(10);
                    header.Cell().Element(SbHeaderStyle).Text("Delivery").Bold().FontSize(10);
                });

                const int SbTotalRows = 10;
                for (int i = 0; i < SbTotalRows; i++)
                {
                    if (i < sbsmLines.Length)
                    {
                        var sl = sbsmLines[i];
                        table.Cell().Element(SbCellStyle).Text(sl.Pieces.ToString()).FontSize(10);
                        table.Cell().Element(SbCellStyle).Text(sl.WO).FontSize(10);
                        table.Cell().Element(SbCellStyle).Text(sl.Grade).FontSize(10);
                        table.Cell().Element(SbCellStyle).Text(sl.Size).FontSize(10);
                        table.Cell().Element(SbCellStyle).Text(sl.Length).FontSize(10);
                        table.Cell().Element(SbCellStyle).Text("").FontSize(10);
                    }
                    else
                    {
                        for (int c = 0; c < 6; c++)
                            table.Cell().Element(SbCellStyle).Text(" ").FontSize(10);
                    }
                }
            });

            col.Item().ExtendVertical();
        });
    });
});

var sbsmPath = Path.GetFullPath(Path.Combine("..", "TestSBSM_PO.pdf"));
sbsmDoc.GeneratePdf(sbsmPath);
Console.WriteLine($"SBSM PDF saved to: {sbsmPath}");
