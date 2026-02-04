using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class ToolPriceBreak
    {
        [Key]
        public int Id { get; set; }

        public int ToolId { get; set; }

        public int Quantity { get; set; }

        public decimal Price { get; set; }

        // Navigation
        public virtual Tool Tool { get; set; } = null!;
    }
}
