using CncJobShop.Domain.Entities;
using CncJobShop.Web.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace CncJobShop.Web.Services
{
    public static class SbsmOrderPdfService
    {
        private const int TotalTableRows = 10;

        public static byte[] GeneratePdf(SbsmOrderModel model, PdfTemplate? template = null)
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
                        // Title
                        col.Item().AlignCenter().PaddingBottom(20)
                            .Text("SBSM Order Sheet").FontSize(t.TitleFontSize).FontFamily(t.TitleFontFamily);

                        // Header section: address left, delivery confirmation right
                        col.Item().PaddingBottom(6).Row(row =>
                        {
                            row.RelativeItem().Column(left =>
                            {
                                left.Item().Text(t.CompanyName).FontSize(t.BodyFontSize);
                                left.Item().Text(t.FooterAddressLine1).FontSize(t.BodyFontSize);
                                left.Item().Text(t.FooterAddressLine2).FontSize(t.BodyFontSize);
                                left.Item().Text($"Phone: {t.FooterPhone}").FontSize(t.BodyFontSize);
                            });

                            row.RelativeItem().AlignRight().Column(right =>
                            {
                                right.Item().AlignRight().Row(r =>
                                {
                                    r.AutoItem().Text("Please confirm delivery for:   ").FontSize(t.BodyFontSize);
                                    r.AutoItem().Text(model.DeliveryDate?.ToString("M/d/yyyy") ?? "")
                                        .FontSize(t.BodyFontSize);
                                });
                            });
                        });

                        // PO# centered
                        col.Item().PaddingTop(10).PaddingBottom(6).AlignCenter().Row(r =>
                        {
                            r.AutoItem().Text("PO#  ").FontSize(t.BodyFontSize).Bold();
                            r.AutoItem().Text(model.PoNumber).FontSize(t.BodyFontSize);
                        });

                        // Date and From on the left
                        col.Item().Row(r =>
                        {
                            r.AutoItem().Text("Date:    ").FontSize(t.BodyFontSize).Bold();
                            r.AutoItem().Text(model.Date.ToString("M/d/yyyy")).FontSize(t.BodyFontSize);
                        });
                        col.Item().PaddingBottom(12).Row(r =>
                        {
                            r.AutoItem().Text("From:   ").FontSize(t.BodyFontSize).Bold();
                            r.AutoItem().Text(model.From).FontSize(t.BodyFontSize);
                        });

                        // === TABLE (bordered grid) ===
                        var headerBgColor = ParseHexColor(t.TableHeaderBackground);

                        col.Item().Table(table =>
                        {
                            table.ColumnsDefinition(columns =>
                            {
                                columns.RelativeColumn(2);    // Delivery
                                columns.ConstantColumn(100);  // WO #
                                columns.ConstantColumn(55);   // Pieces
                                columns.ConstantColumn(55);   // Grade
                                columns.RelativeColumn(2);    // Size
                                columns.RelativeColumn(2);    // Length
                            });

                            IContainer CellStyle(IContainer c) =>
                                c.Border(0.5f).BorderColor(Colors.Grey.Medium)
                                 .PaddingVertical(3).PaddingHorizontal(5);

                            IContainer HeaderStyle(IContainer c) =>
                                c.Border(0.5f).BorderColor(Colors.Black)
                                 .Background(headerBgColor)
                                 .PaddingVertical(4).PaddingHorizontal(5);

                            // Header row
                            table.Header(header =>
                            {
                                header.Cell().Element(HeaderStyle).Text("Delivery").Bold().FontSize(10);
                                header.Cell().Element(HeaderStyle).Text("WO #").Bold().FontSize(10);
                                header.Cell().Element(HeaderStyle).Text("Pieces").Bold().FontSize(10);
                                header.Cell().Element(HeaderStyle).Text("Grade").Bold().FontSize(10);
                                header.Cell().Element(HeaderStyle).Text("Size").Bold().FontSize(10);
                                header.Cell().Element(HeaderStyle).Text("Length").Bold().FontSize(10);
                            });

                            // Data rows + empty fill rows
                            for (int i = 0; i < TotalTableRows; i++)
                            {
                                if (i < model.Lines.Count)
                                {
                                    var line = model.Lines[i];
                                    table.Cell().Element(CellStyle).Text("").FontSize(10); // Delivery (empty)
                                    table.Cell().Element(CellStyle).Text(line.WoLineNumber).FontSize(10);
                                    table.Cell().Element(CellStyle).Text(line.Pieces.ToString()).FontSize(10);
                                    table.Cell().Element(CellStyle).Text(line.Grade).FontSize(10);
                                    table.Cell().Element(CellStyle).Text(line.Size).FontSize(10);
                                    table.Cell().Element(CellStyle).Text(line.Length).FontSize(10);
                                }
                                else
                                {
                                    for (int c = 0; c < 6; c++)
                                        table.Cell().Element(CellStyle).Text(" ").FontSize(10);
                                }
                            }
                        });

                        col.Item().ExtendVertical();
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
                MarginBottom = 0.5f,
                MarginLeft = 0.75f,
                MarginRight = 0.75f,
                CompanyName = "Buckingham Tool",
                CompanyNameFontFamily = "Arial",
                CompanyNameFontSize = 11,
                Tagline = null,
                Subtitle = null,
                TitleFontFamily = "Arial",
                TitleFontSize = 12,
                BodyFontFamily = "Arial",
                BodyFontSize = 11,
                HeaderLineColor = "#000000",
                HeaderLineThickness = 1f,
                FooterLineColor = "#000000",
                FooterLineThickness = 1f,
                TableHeaderBackground = "#E0E0E0",
                FooterAddressLine1 = "11915 Market St",
                FooterAddressLine2 = "Livonia, MI 48150",
                FooterPhone = "734-591-2333",
                FooterFax = "",
                ExwLocation = "",
                DefaultPaymentTerms = ""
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
