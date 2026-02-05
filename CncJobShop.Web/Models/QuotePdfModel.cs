namespace CncJobShop.Web.Models
{
    public class QuotePdfModel
    {
        public string QuoteNumber { get; set; } = string.Empty;
        public DateTime QuoteDate { get; set; } = DateTime.Now;
        public string QuotedBy { get; set; } = string.Empty;
        public string CustomerName { get; set; } = "GKN Driveline Americas";
        public string? AttentionTo { get; set; }
        public string? Reference { get; set; }
        public string PaymentTerms { get; set; } = "NET 45 Days";
        public string LeadTime { get; set; } = "6 weeks";
        public string? Notes { get; set; }
        public List<QuotePdfToolGroup> ToolGroups { get; set; } = new();
    }

    /// <summary>
    /// Represents a tool with its price breaks in the quote PDF.
    /// Each tool can have multiple quantity/price tiers.
    /// </summary>
    public class QuotePdfToolGroup
    {
        public string ToolCode { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string LeadTime { get; set; } = string.Empty;
        public List<QuotePdfPriceTier> PriceTiers { get; set; } = new();
    }

    /// <summary>
    /// Represents a single quantity/price tier for a tool.
    /// </summary>
    public class QuotePdfPriceTier
    {
        public string QuantityDisplay { get; set; } = string.Empty; // e.g., "2" or "4 - 8"
        public int? Quantity { get; set; } // For calculating extended price (null for ranges)
        public decimal UnitPrice { get; set; }
        public decimal? ExtendedPrice { get; set; } // Only shown on first tier
        public bool IsFirstTier { get; set; } // True for the primary price row
    }
}
