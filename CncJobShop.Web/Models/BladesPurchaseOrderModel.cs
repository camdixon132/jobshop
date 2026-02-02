namespace CncJobShop.Web.Models
{
    public class BladesPurchaseOrderModel
    {
        public string PoNumber { get; set; } = string.Empty;
        public string WoParent { get; set; } = string.Empty;
        public DateTime Date { get; set; } = DateTime.Now;
        public List<BladesPurchaseOrderLine> Lines { get; set; } = new();
    }

    public class BladesPurchaseOrderLine
    {
        public string WorkOrderNumber { get; set; } = string.Empty;
        public int Quantity { get; set; }
        public string ToolCode { get; set; } = string.Empty;
        public string DieType { get; set; } = string.Empty;
        public int? SteamGrooveCount { get; set; }
        public string Revision { get; set; } = string.Empty;
    }
}
