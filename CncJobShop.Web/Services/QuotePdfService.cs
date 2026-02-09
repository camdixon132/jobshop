using CncJobShop.Domain.Entities;
using CncJobShop.Web.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace CncJobShop.Web.Services
{
    public static class QuotePdfService
    {
        public static byte[] GeneratePdf(QuotePdfModel model, PdfTemplate? template = null, string? logoPath = null)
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

                    page.Header().Column(header =>
                    {
                        // === TOP HEADER ROW: Company name + Logo ===
                        header.Item().Row(row =>
                        {
                            // Left: Company name
                            row.RelativeItem().AlignBottom()
                                .Text(t.CompanyName)
                                .FontSize(t.CompanyNameFontSize).Bold().FontFamily(t.CompanyNameFontFamily);

                            // Right: Logo
                            if (!string.IsNullOrEmpty(logoPath) && File.Exists(logoPath))
                            {
                                row.ConstantItem(65).AlignRight().AlignTop()
                                    .Image(logoPath).FitArea();
                            }
                        });

                        // Header underline
                        header.Item().PaddingTop(-2).LineHorizontal(t.HeaderLineThickness).LineColor(ParseHexColor(t.HeaderLineColor));

                        // Tagline (Designers & Manufacturers)
                        if (!string.IsNullOrEmpty(t.Tagline))
                        {
                            header.Item().AlignCenter().PaddingTop(4)
                                .Text(t.Tagline)
                                .FontSize(14).Italic().Bold();
                        }

                        // Subtitle
                        if (!string.IsNullOrEmpty(t.Subtitle))
                        {
                            header.Item().AlignCenter().PaddingTop(2).PaddingBottom(6)
                                .Text(t.Subtitle)
                                .FontSize(9).Italic();
                        }

                        // "QUOTATION" title
                        header.Item().AlignCenter().PaddingBottom(10)
                            .Text("QUOTATION")
                            .FontSize(t.TitleFontSize).Bold().FontFamily(t.TitleFontFamily);
                    });

                    page.Content().Column(col =>
                    {
                        // === INFO BOX (Two columns) ===
                        col.Item().PaddingBottom(8).Row(row =>
                        {
                            // Left column
                            row.RelativeItem().Column(left =>
                            {
                                left.Item().Row(r =>
                                {
                                    r.ConstantItem(70).Text("To:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.CustomerName).FontSize(11);
                                });
                                left.Item().PaddingTop(4).Row(r =>
                                {
                                    r.ConstantItem(70).Text("Attn:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.AttentionTo ?? "").FontSize(11);
                                });
                                left.Item().PaddingTop(4).Row(r =>
                                {
                                    r.ConstantItem(70).Text("Date:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.QuoteDate.ToString("MMMM d, yyyy")).FontSize(11);
                                });
                                left.Item().PaddingTop(4).Row(r =>
                                {
                                    r.ConstantItem(70).Text("Reference:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.Reference ?? "").FontSize(11);
                                });
                            });

                            row.ConstantItem(30); // Spacer

                            // Right column
                            row.RelativeItem().Column(right =>
                            {
                                right.Item().Row(r =>
                                {
                                    r.ConstantItem(70).Text("Quote #:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.QuoteNumber).FontSize(11);
                                });
                                right.Item().PaddingTop(4).Row(r =>
                                {
                                    r.ConstantItem(70).Text("EXW:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(t.ExwLocation).FontSize(11);
                                });
                                right.Item().PaddingTop(4).Row(r =>
                                {
                                    r.ConstantItem(70).Text("Terms:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.PaymentTerms).FontSize(11);
                                });
                                if (!string.IsNullOrEmpty(t.CreditCardNote))
                                {
                                    right.Item().PaddingTop(4).Row(r =>
                                    {
                                        r.ConstantItem(70).Text("").FontSize(11);
                                        r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                            .Text(t.CreditCardNote).FontSize(11);
                                    });
                                }
                            });
                        });

                        // === STP FILE NOTE ===
                        if (!string.IsNullOrEmpty(t.StpFileNote))
                        {
                            col.Item().AlignCenter().PaddingBottom(6)
                                .Text(t.StpFileNote)
                                .FontSize(10).Bold().FontColor(ParseHexColor(t.HeaderLineColor));
                        }

                        // === TABLE ===
                        var headerBgColor = ParseHexColor(t.TableHeaderBackground);

                        col.Item().Table(table =>
                        {
                            table.ColumnsDefinition(columns =>
                            {
                                columns.ConstantColumn(75);   // Part #
                                columns.RelativeColumn(3);    // Description
                                columns.ConstantColumn(40);   // Qty
                                columns.ConstantColumn(70);   // Unit Price
                                columns.ConstantColumn(65);   // Extended Price
                                columns.ConstantColumn(80);   // COMMENTS
                            });

                            IContainer CellStyle(IContainer c) =>
                                c.Border(0.5f).BorderColor(Colors.Black).PaddingVertical(4).PaddingHorizontal(4);

                            IContainer HeaderStyle(IContainer c) =>
                                c.Border(0.5f).BorderColor(Colors.Black).Background(headerBgColor)
                                 .PaddingVertical(4).PaddingHorizontal(4);

                            // Header row
                            table.Header(header =>
                            {
                                header.Cell().Element(HeaderStyle).AlignCenter().Text("Part #").Bold().FontSize(9);
                                header.Cell().Element(HeaderStyle).AlignCenter().Text("Description").Bold().FontSize(9);
                                header.Cell().Element(HeaderStyle).AlignCenter().Text("Qty").Bold().FontSize(9);
                                header.Cell().Element(HeaderStyle).AlignCenter().Column(c =>
                                {
                                    c.Item().AlignCenter().Text("Unit Price").Bold().FontSize(9);
                                    c.Item().AlignCenter().Text("($ / each)").Bold().FontSize(8);
                                });
                                header.Cell().Element(HeaderStyle).AlignCenter().Column(c =>
                                {
                                    c.Item().AlignCenter().Text("Extended").Bold().FontSize(9);
                                    c.Item().AlignCenter().Text("Price").Bold().FontSize(9);
                                });
                                header.Cell().Element(HeaderStyle).AlignCenter().Text("COMMENTS").Bold().FontSize(9);
                            });

                            // Data rows - each tool group with its price tiers
                            foreach (var toolGroup in model.ToolGroups)
                            {
                                bool isFirstTier = true;
                                foreach (var tier in toolGroup.PriceTiers)
                                {
                                    if (isFirstTier)
                                    {
                                        // First tier: show Part #, Description, and Comments
                                        var tierCount = toolGroup.PriceTiers.Count;

                                        // Part # cell - span rows if multiple tiers
                                        table.Cell().RowSpan((uint)tierCount).Element(CellStyle)
                                            .AlignMiddle().Text(toolGroup.ToolCode).FontSize(9);

                                        // Description cell - span rows if multiple tiers
                                        table.Cell().RowSpan((uint)tierCount).Element(CellStyle)
                                            .AlignMiddle().Text(toolGroup.Description).FontSize(9);

                                        // Qty
                                        table.Cell().Element(CellStyle).AlignCenter()
                                            .Text(tier.QuantityDisplay).FontSize(9);

                                        // Unit Price
                                        table.Cell().Element(CellStyle).AlignCenter()
                                            .Text(tier.UnitPrice.ToString("C0")).FontSize(9);

                                        // Extended Price (only first tier)
                                        table.Cell().Element(CellStyle).AlignCenter()
                                            .Text(tier.ExtendedPrice?.ToString("C0") ?? "").FontSize(9);

                                        // Comments cell - span rows if multiple tiers
                                        table.Cell().RowSpan((uint)tierCount).Element(CellStyle)
                                            .AlignMiddle().AlignCenter().Text($"DEL: {toolGroup.LeadTime}\nARO").FontSize(9);

                                        isFirstTier = false;
                                    }
                                    else
                                    {
                                        // Subsequent tiers: only Qty and Unit Price
                                        table.Cell().Element(CellStyle).AlignCenter()
                                            .Text(tier.QuantityDisplay).FontSize(9);

                                        table.Cell().Element(CellStyle).AlignCenter()
                                            .Text(tier.UnitPrice.ToString("C0")).FontSize(9);

                                        // Extended Price (empty for additional tiers)
                                        table.Cell().Element(CellStyle).Text("").FontSize(9);
                                    }
                                }
                            }
                        });

                        // === BIDDER SECTION (right-aligned below table) ===
                        col.Item().PaddingTop(20).Row(bidderRow =>
                        {
                            bidderRow.RelativeItem(); // Spacer to push content right
                            bidderRow.ConstantItem(230).Column(bidder =>
                            {
                                bidder.Item().Row(r =>
                                {
                                    r.ConstantItem(80).Text("BIDDER:").FontSize(11);
                                    r.RelativeItem().Text("Buckingham Tool").FontSize(11);
                                });
                                bidder.Item().PaddingTop(4).Row(r =>
                                {
                                    r.ConstantItem(80).Text("By:").FontSize(11);
                                    r.RelativeItem().BorderBottom(1).BorderColor(Colors.Black)
                                        .Text(model.QuotedBy).FontSize(11);
                                });
                            });
                        });
                    });

                    // === FOOTER ===
                    page.Footer().Column(footer =>
                    {
                        footer.Item().LineHorizontal(t.FooterLineThickness).LineColor(ParseHexColor(t.FooterLineColor));
                        footer.Item().PaddingTop(4).Row(row =>
                        {
                            row.RelativeItem().Column(left =>
                            {
                                left.Item().Text(t.FooterAddressLine1).FontSize(10);
                                left.Item().Text(t.FooterAddressLine2).FontSize(10);
                            });
                            row.RelativeItem().AlignRight().Column(right =>
                            {
                                right.Item().AlignRight().Text($"Phone: {t.FooterPhone}").FontSize(10);
                                if (!string.IsNullOrEmpty(t.FooterFax))
                                {
                                    right.Item().AlignRight().Text($"Fax: {t.FooterFax}").FontSize(10);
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
                MarginTop = 0.4f,
                MarginBottom = 0.5f,
                MarginLeft = 0.5f,
                MarginRight = 0.5f,
                CompanyName = "BUCKINGHAM TOOL",
                CompanyNameFontFamily = "Old English Text MT",
                CompanyNameFontSize = 26,
                Tagline = "Designers & Manufacturers",
                Subtitle = "Tools ~ Gages ~ Jigs ~ Fixtures ~ Details ~ Special Machinery and Experimental ~ Prototypes",
                TitleFontFamily = "Copperplate Gothic Bold",
                TitleFontSize = 22,
                BodyFontFamily = "Arial",
                BodyFontSize = 10,
                HeaderLineColor = "#F44336",
                HeaderLineThickness = 3f,
                FooterLineColor = "#000000",
                FooterLineThickness = 2f,
                TableHeaderBackground = "#E0E0E0",
                FooterAddressLine1 = "11915 Market Street",
                FooterAddressLine2 = "Livonia, MI 48150",
                FooterPhone = "734-591-2333",
                FooterFax = "734-591-9047",
                ExwLocation = "BTC, Livonia, Michigan",
                DefaultPaymentTerms = "NET 45 Days",
                CreditCardNote = "Credit card Fee + 4%",
                StpFileNote = "**Model file in .stp format required w/PO release**"
            };
        }

        private static Color ParseHexColor(string? hex)
        {
            if (string.IsNullOrEmpty(hex))
                return Colors.Black;

            try
            {
                // Remove # if present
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

        /// <summary>
        /// Builds the description string in the format:
        /// "[Type] - Supply [Material] Material - Machine & Heat Treat complete w/[SteamGrooves] Steam Grooves per print - Rev [Revision]"
        /// Steam grooves are only shown for Bottle Die and Bell Die types.
        /// </summary>
        public static string BuildDescription(string? type, string? material, string? dieType, int? steamGrooveCount, string? revision)
        {
            var parts = new List<string>();

            if (!string.IsNullOrEmpty(type))
                parts.Add(type);

            parts.Add($"Supply {material ?? "H13"} Material");

            // Build the "Machine & Heat Treat complete" part with optional steam grooves
            var machineHeatTreat = "Machine & Heat Treat complete";

            // Only add steam grooves for Bottle Die and Bell Die
            var isBottleOrBellDie = !string.IsNullOrEmpty(dieType) &&
                (dieType.Contains("Bottle", StringComparison.OrdinalIgnoreCase) ||
                 dieType.Contains("Bell", StringComparison.OrdinalIgnoreCase));

            if (isBottleOrBellDie && steamGrooveCount.HasValue && steamGrooveCount.Value > 0)
            {
                machineHeatTreat += $" w/{steamGrooveCount.Value} Steam Grooves";
            }

            machineHeatTreat += " per print";
            parts.Add(machineHeatTreat);

            if (!string.IsNullOrEmpty(revision))
                parts.Add($"Rev {revision}");

            return string.Join(" - ", parts);
        }
    }
}
