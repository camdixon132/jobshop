namespace CncJobShop.Web.Models
{
    public class SbsmOrderModel
    {
        public string PoNumber { get; set; } = string.Empty;
        public string WoNumber { get; set; } = string.Empty;
        public DateTime Date { get; set; } = DateTime.Now;
        public DateTime? DeliveryDate { get; set; }
        public string From { get; set; } = "Cam Dixon";
        public List<SbsmOrderLine> Lines { get; set; } = new();
    }

    public class SbsmOrderLine
    {
        public int Pieces { get; set; }
        public string WoLineNumber { get; set; } = string.Empty;
        public string Grade { get; set; } = "H13";
        public string Size { get; set; } = string.Empty;
        public string Length { get; set; } = string.Empty;
    }
}
