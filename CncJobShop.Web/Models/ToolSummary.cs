namespace CncJobShop.Web.Models
{
    public class ToolSummary
    {
        public int InProcess { get; set; }
        public int Inventory { get; set; }
        public int MilkRun { get; set; }
        public int Released { get; set; }
        public int InHouse => InProcess + Inventory + MilkRun;
        public int Shipped { get; set; }
    }
}
