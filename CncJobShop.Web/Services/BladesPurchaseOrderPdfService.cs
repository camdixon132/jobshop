using CncJobShop.Web.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace CncJobShop.Web.Services
{
    public static class BladesPurchaseOrderPdfService
    {
        private const int TotalTableRows = 22;

        public static byte[] GeneratePdf(BladesPurchaseOrderModel model, string? logoPath = null)
        {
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

                            if (!string.IsNullOrEmpty(logoPath) && File.Exists(logoPath))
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
                                    r.AutoItem().Text(model.PoNumber).FontSize(12).Underline();
                                });
                                info.Item().PaddingTop(4).Row(r =>
                                {
                                    r.AutoItem().Text("Date: ").FontSize(12).Bold();
                                    r.AutoItem().Text(model.Date.ToString("M/d/yyyy")).FontSize(12).Underline();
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
                                if (i < model.Lines.Count)
                                {
                                    var line = model.Lines[i];

                                    // Build description: "ToolCode   DieType   SG: N"
                                    var desc = line.ToolCode;
                                    if (!string.IsNullOrEmpty(line.DieType))
                                        desc += $"   {line.DieType}";
                                    if (line.SteamGrooveCount.HasValue && line.SteamGrooveCount.Value > 0)
                                        desc += $"   SG: {line.SteamGrooveCount.Value}";

                                    table.Cell().Element(CellStyle).Text("").FontSize(9);
                                    table.Cell().Element(CellStyle).Text(line.WorkOrderNumber).FontSize(9);
                                    table.Cell().Element(CellStyle).Text(line.Quantity.ToString()).FontSize(9);
                                    table.Cell().Element(CellStyle).Text(desc).FontSize(9);
                                    table.Cell().Element(CellStyle).Text(line.Revision).FontSize(9);
                                }
                                else
                                {
                                    for (int c = 0; c < 5; c++)
                                        table.Cell().Element(CellStyle).Text(" ").FontSize(9);
                                }
                            }
                        });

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

            return document.GeneratePdf();
        }
    }
}
