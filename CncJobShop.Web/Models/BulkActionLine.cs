using CncJobShop.Domain.Entities;

namespace CncJobShop.Web.Models
{
    public class BulkActionLine
    {
        public WorkOrder? WorkOrder { get; set; }
        public InventoryLine? InventoryLine { get; set; }
        public string DisplayLabel { get; set; } = "";
        public string DisplayToolCode { get; set; } = "";
        public int MaxQuantity { get; set; }
        public int Quantity { get; set; }
    }
}
