namespace CncJobShop.Web.Models
{
    /// <summary>
    /// In-memory model for a part extracted from a quote ZIP file.
    /// Used for preview/editing before committing to the database.
    /// </summary>
    public class QuotePartExtraction
    {
        // File info
        public string RawFileName { get; set; } = string.Empty;
        public string FullPartNumber { get; set; } = string.Empty;
        public string ToolCode { get; set; } = string.Empty;

        // Extracted title block data
        public string Type { get; set; } = string.Empty; // From NAME field (e.g., "DIE, K1 FOR")
        public string Material { get; set; } = "H13";
        public string Revision { get; set; } = string.Empty;
        public string GknDrawingNumber { get; set; } = string.Empty;
        public string InferredDieType { get; set; } = string.Empty;

        // Dimensions (to be entered manually)
        public decimal? FinishOdMm { get; set; }
        public decimal? FinishLengthMm { get; set; }

        // Steam grooves and features
        public int? SteamGrooveCount { get; set; }
        public string? AdditionalFeatures { get; set; }

        // Quote line item data (for backwards compatibility, the first price break is reflected here)
        public int Quantity { get; set; } = 1;
        public decimal UnitPrice { get; set; }
        public decimal? TotalMaterialCost { get; set; }

        // Multiple price breaks for this quote
        public List<PriceBreakInfo> QuotePriceBreaks { get; set; } = new() { new PriceBreakInfo { Quantity = 1, Price = 0 } };

        // Associated files
        public string? PdfFileName { get; set; }
        public string? StpFileName { get; set; }
        public string? SatFileName { get; set; }

        // Database match info
        public bool ExistsInDatabase { get; set; }
        public int? ExistingToolId { get; set; }
        public string? ExistingToolCode { get; set; }

        // Past quote info for existing tools
        public string? PastQuoteNumber { get; set; }
        public DateTime? PastQuoteDate { get; set; }
        public List<PriceBreakInfo> PastPriceBreaks { get; set; } = new();

        // User selection
        public bool Include { get; set; } = true;
    }

    public class PriceBreakInfo
    {
        public int Quantity { get; set; }
        public decimal Price { get; set; }
    }

    /// <summary>
    /// Data extracted from a PDF title block.
    /// </summary>
    public class TitleBlockData
    {
        public string PartNumber { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty; // The "NAME" field becomes Type
        public string Material { get; set; } = string.Empty;
        public string Revision { get; set; } = string.Empty;
        public string GknDrawingNumber { get; set; } = string.Empty; // From "WHERE USED"
    }
}
