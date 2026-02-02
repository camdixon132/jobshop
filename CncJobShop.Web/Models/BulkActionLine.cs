using CncJobShop.Domain.Entities;

namespace CncJobShop.Web.Models
{
    public class BulkActionLine
    {
        public WorkOrder WorkOrder { get; set; } = null!;
        public int MaxQuantity { get; set; }
        public int Quantity { get; set; }
    }
}
