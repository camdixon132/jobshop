using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    public class OutboundPurchaseOrderLine
    {
        [Key]
        public int Id { get; set; }

        [Required]
        public int OutboundPurchaseOrderId { get; set; }

        [Required]
        public int WorkOrderId { get; set; }

        [MaxLength(50)]
        public string WorkOrderNumber { get; set; } = string.Empty;

        [Required]
        public int ToolId { get; set; }

        [MaxLength(50)]
        public string ToolCode { get; set; } = string.Empty;

        public int Quantity { get; set; }

        [MaxLength(500)]
        public string? Description { get; set; }

        public int LineNumber { get; set; }

        public int ReceivedQuantity { get; set; }
        public DateTime? ReceivedDate { get; set; }

        // Snapshot fields for PDF regeneration (immutable after PO creation)
        [MaxLength(50)]
        public string? DieType { get; set; }

        public int? SteamGrooveCount { get; set; }

        [MaxLength(20)]
        public string? Revision { get; set; }

        [MaxLength(50)]
        public string? MaterialType { get; set; }

        [Column(TypeName = "decimal(10,4)")]
        public decimal? StockOd { get; set; }

        [Column(TypeName = "decimal(10,4)")]
        public decimal? StockLength { get; set; }

        [ForeignKey("OutboundPurchaseOrderId")]
        public virtual OutboundPurchaseOrder OutboundPurchaseOrder { get; set; } = null!;

        [ForeignKey("WorkOrderId")]
        public virtual WorkOrder WorkOrder { get; set; } = null!;

        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;
    }
}
