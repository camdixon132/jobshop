using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class QuoteLineItem
    {
        [Key]
        public int Id { get; set; }

        public int QuoteId { get; set; }

        public int ToolId { get; set; }

        public int Quantity { get; set; } = 1;

        public decimal UnitPrice { get; set; }

        public decimal? TotalMaterialCost { get; set; }

        [MaxLength(500)]
        public string? Notes { get; set; }

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation
        public virtual Quote Quote { get; set; } = null!;
        public virtual Tool Tool { get; set; } = null!;
        public virtual ICollection<QuoteLineItemPriceBreak> PriceBreaks { get; set; } = new List<QuoteLineItemPriceBreak>();
    }
}
