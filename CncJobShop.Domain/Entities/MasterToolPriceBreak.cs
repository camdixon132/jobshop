using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class MasterToolPriceBreak
    {
        [Key]
        public int Id { get; set; }

        public int MasterToolId { get; set; }

        public int Quantity { get; set; }

        public decimal Price { get; set; }

        // Navigation
        public virtual MasterTool MasterTool { get; set; } = null!;
    }
}
