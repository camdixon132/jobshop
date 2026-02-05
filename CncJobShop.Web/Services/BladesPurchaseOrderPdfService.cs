using CncJobShop.Domain.Entities;
using CncJobShop.Web.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace CncJobShop.Web.Services
{
    public static class BladesPurchaseOrderPdfService
    {
        private const int TotalTableRows = 22;

        public static byte[] GeneratePdf(BladesPurchaseOrderModel model, PdfTemplate? template = null, string? logoPath = null)
        {
            // Use template values or defaults
            var t = template ?? GetDefaultTemplate();

            var document = Document.Create(container =>
            {
                container.Page(page =>
                {
                    page.Size(PageSizes.Letter);
                    page.MarginTop(t.MarginTop, Unit.Inch);
                    page.MarginBottom(t.MarginBottom, Unit.Inch);
                    page.MarginLeft(t.MarginLeft, Unit.Inch);
                    page.MarginRight(t.MarginRight, Unit.Inch);
                    page.DefaultTextStyle(x => x.FontSize(t.BodyFontSize).FontFamily(t.BodyFontFamily));

                    page.Content().Column(col =>
                    {
                        // === HEADER ===
                        col.Item().Row(row =>
                        {
                            row.RelativeItem().AlignBottom().Text(t.CompanyName)
                                .FontSize(t.CompanyNameFontSize).Bold().FontFamily(t.CompanyNameFontFamily);

                            if (!string.IsNullOrEmpty(logoPath) && File.Exists(logoPath))
                            {
                                row.ConstantItem(70).AlignRight().AlignTop()
                                    .Image(logoPath).FitArea();
                            }
                        });

                        // Header line
                        col.Item().PaddingTop(2).PaddingBottom(2)
                            .LineHorizontal(t.HeaderLineThickness).LineColor(ParseHexColor(t.HeaderLineColor));

                        // Tagline (Designers & Manufacturers)
                        if (!string.IsNullOrEmpty(t.Tagline))
                        {
                            col.Item().AlignCenter().Text(t.Tagline)
                                .FontSize(14).Italic().Bold().FontFamily("Script MT Bold");
                        }

                        // Subtitle
                        if (!string.IsNullOrEmpty(t.Subtitle))
                        {
                            col.Item().AlignCenter().PaddingBottom(4).Text(t.Subtitle)
                                .FontSize(8).Italic();
                        }

                        // "PURCHASE ORDER" large bold centered
                        col.Item().AlignCenter().PaddingTop(8).PaddingBottom(14)
                            .Text("PURCHASE ORDER")
                            .FontSize(t.TitleFontSize).Bold().FontFamily(t.TitleFontFamily);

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
                                    r.AutoItem().Text(t.DefaultPaymentTerms).FontSize(12).Underline();
                                });
                            });
                        });

                        // === TABLE (bordered grid) ===
                        var headerBgColor = ParseHexColor(t.TableHeaderBackground);

                        col.Item().Table(table =>
                        {
                            table.ColumnsDefinition(columns =>
                            {
                                columns.ConstantColumn(65);   // Received
                                columns.ConstantColumn(100);  // ITEM/Part
                                columns.ConstantColumn(35);   // QTY
                                columns.RelativeColumn(3);    // DESCRIPTION
                                columns.ConstantColumn(40);   // Rev
                            });

                            IContainer CellStyle(IContainer c) =>
                                c.Border(0.5f).BorderColor(Colors.Grey.Medium).PaddingVertical(3).PaddingHorizontal(5);

                            IContainer HeaderStyle(IContainer c) =>
                                c.Border(0.5f).BorderColor(Colors.Black).Background(headerBgColor)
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
                        footer.Item().LineHorizontal(t.FooterLineThickness).LineColor(ParseHexColor(t.FooterLineColor));
                        footer.Item().PaddingTop(4).Row(row =>
                        {
                            row.RelativeItem().Column(left =>
                            {
                                left.Item().Text(t.FooterAddressLine1).Italic().FontSize(10);
                                left.Item().Text(t.FooterAddressLine2).Italic().FontSize(10);
                            });
                            row.RelativeItem().AlignRight().Column(right =>
                            {
                                right.Item().AlignRight().Text($"Phone: {t.FooterPhone}").Italic().FontSize(10);
                                if (!string.IsNullOrEmpty(t.FooterFax))
                                {
                                    right.Item().AlignRight().Text($"Fax: {t.FooterFax}").Italic().FontSize(10);
                                }
                            });
                        });
                    });
                });
            });

            return document.GeneratePdf();
        }

        private static PdfTemplate GetDefaultTemplate()
        {
            return new PdfTemplate
            {
                MarginTop = 0.5f,
                MarginBottom = 0.4f,
                MarginLeft = 0.6f,
                MarginRight = 0.6f,
                CompanyName = "BUCKINGHAM TOOL",
                CompanyNameFontFamily = "Old English Text MT",
                CompanyNameFontSize = 24,
                Tagline = "Designers & Manufacturers",
                Subtitle = "Tools ~ Gages ~ Jigs ~ Fixtures ~ Details ~ Special Machinery and Experimental ~ Prototypes",
                TitleFontFamily = "Copperplate Gothic Bold",
                TitleFontSize = 20,
                BodyFontFamily = "Arial",
                BodyFontSize = 10,
                HeaderLineColor = "#F44336",
                HeaderLineThickness = 2f,
                FooterLineColor = "#000000",
                FooterLineThickness = 1.5f,
                TableHeaderBackground = "#E0E0E0",
                FooterAddressLine1 = "11915 Market Street",
                FooterAddressLine2 = "Livonia, MI 48150",
                FooterPhone = "734-591-2333",
                FooterFax = "734-591-9047",
                DefaultPaymentTerms = "Net 30"
            };
        }

        private static Color ParseHexColor(string? hex)
        {
            if (string.IsNullOrEmpty(hex))
                return Colors.Black;

            try
            {
                hex = hex.TrimStart('#');

                if (hex.Length == 6)
                {
                    var r = Convert.ToByte(hex.Substring(0, 2), 16);
                    var g = Convert.ToByte(hex.Substring(2, 2), 16);
                    var b = Convert.ToByte(hex.Substring(4, 2), 16);
                    return Color.FromRGB(r, g, b);
                }
            }
            catch { }

            return Colors.Black;
        }
    }
}
