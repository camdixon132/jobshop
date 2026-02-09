using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class QuoteLineItemPriceBreak
    {
        [Key]
        public int Id { get; set; }

        public int QuoteLineItemId { get; set; }

        public int Quantity { get; set; }

        public decimal UnitPrice { get; set; }

        // Navigation
        public virtual QuoteLineItem QuoteLineItem { get; set; } = null!;
    }
}
