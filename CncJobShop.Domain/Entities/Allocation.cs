using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents a hard reservation/allocation of supply to demand.
    /// Links a specific quantity from a source (WIP or Inventory) to a Release line item.
    /// Once allocated, that supply is committed and cannot be used for other releases.
    /// Corresponds to tblAllocations in your Excel system.
    /// </summary>
    public class Allocation
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Foreign key to the ReleaseLineItem this allocation fulfills
        /// This is the DEMAND side
        /// </summary>
        [Required]
        public int ReleaseLineItemId { get; set; }

        /// <summary>
        /// Work Order Number this allocation is from
        /// Can be:
        /// - Actual WO number (e.g., "W213-1") = allocated from WIP
        /// - "INV" = allocated from Inventory
        /// This is the SUPPLY side
        /// </summary>
        [Required]
        [MaxLength(50)]
        public string WorkOrderNumber { get; set; } = string.Empty;

        /// <summary>
        /// Foreign key to the Tool (redundant with ReleaseLineItem, but keeps data clean)
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// Quantity allocated
        /// </summary>
        [Required]
        public int Quantity { get; set; }

        /// <summary>
        /// Source type: WIP or INVENTORY
        /// WIP = allocated from a Work Order
        /// INVENTORY = allocated from finished inventory
        /// </summary>
        [Required]
        [MaxLength(20)]
        public string SourceType { get; set; } = "WIP"; // "WIP" or "INVENTORY"

        /// <summary>
        /// When this allocation was created
        /// Helps with FIFO ordering and audit trail
        /// </summary>
        public DateTime AllocatedDate { get; set; } = DateTime.UtcNow;

        /// <summary>
        /// Optional notes about this allocation
        /// </summary>
        public string? Notes { get; set; }

        // Navigation properties

        /// <summary>
        /// The Release Line Item this allocation fulfills (DEMAND)
        /// </summary>
        [ForeignKey("ReleaseLineItemId")]
        public virtual ReleaseLineItem ReleaseLineItem { get; set; } = null!;

        /// <summary>
        /// The Tool being allocated
        /// </summary>
        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;

        /// <summary>
        /// Foreign key to the Work Order (nullable - only set if SourceType = WIP)
        /// </summary>
        public int? WorkOrderId { get; set; }

        /// <summary>
        /// The Work Order this allocation is from (if SourceType = WIP)
        /// Null if allocated from Inventory
        /// </summary>
        [ForeignKey("WorkOrderId")]
        public virtual WorkOrder? WorkOrder { get; set; }

        /// <summary>
        /// Foreign key to the Inventory Line (nullable - only set if SourceType = INVENTORY)
        /// </summary>
        public int? InventoryLineId { get; set; }

        /// <summary>
        /// The Inventory Line this allocation is from (if SourceType = INVENTORY)
        /// Null if allocated from WIP
        /// </summary>
        [ForeignKey("InventoryLineId")]
        public virtual InventoryLine? InventoryLine { get; set; }

        // Computed property for Excel compatibility

        /// <summary>
        /// Composite key matching your Excel RelToolKey format
        /// Format: "ReleaseNumber|ToolCode"
        /// NOT stored in database
        /// </summary>
        [NotMapped]
        public string RelToolKey
        {
            get
            {
                var releaseNumber = ReleaseLineItem?.Release?.ReleaseNumber ?? "";
                var toolCode = Tool?.ToolCode ?? "";
                return $"{releaseNumber}|{toolCode}";
            }
        }

        /// <summary>
        /// Helper method to check if this allocation is from WIP
        /// </summary>
        public bool IsFromWIP()
        {
            return SourceType == "WIP" && WorkOrderNumber != "INV";
        }

        /// <summary>
        /// Helper method to check if this allocation is from Inventory
        /// </summary>
        public bool IsFromInventory()
        {
            return SourceType == "INVENTORY" || WorkOrderNumber == "INV";
        }
    }
}