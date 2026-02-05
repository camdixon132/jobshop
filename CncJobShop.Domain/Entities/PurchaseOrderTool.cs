using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents a tool on a blanket Purchase Order (QB Job) with its ordered quantity.
    /// This is the quantity the customer has ordered on the blanket PO for this tool.
    /// Releases are then made against this ordered quantity over time.
    /// </summary>
    public class PurchaseOrderTool
    {
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Foreign key to the Purchase Order (QB Job)
        /// </summary>
        [Required]
        public int PurchaseOrderId { get; set; }

        /// <summary>
        /// Foreign key to the Tool
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// The quantity ordered on the blanket PO for this tool
        /// </summary>
        [Required]
        public int QuantityOrdered { get; set; }

        /// <summary>
        /// Optional notes about this tool on the PO
        /// </summary>
        public string? Notes { get; set; }

        /// <summary>
        /// When this record was created
        /// </summary>
        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation properties

        [ForeignKey("PurchaseOrderId")]
        public virtual PurchaseOrder PurchaseOrder { get; set; } = null!;

        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;
    }
}
