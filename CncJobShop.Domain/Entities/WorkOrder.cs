using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents an internal Work Order - a batch we're building.
    /// This is our WIP (Work In Process) supply.
    /// Example: "W213-1" for 10 pieces of Tool P26160WD
    /// Corresponds to tblWorkOrders in your Excel system.
    /// </summary>
    public class WorkOrder
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Work Order number in your format (W213-1, W213-2, etc.)
        /// This is unique and what everyone on the shop floor uses
        /// </summary>
        [Required]
        [MaxLength(50)]
        public string WorkOrderNumber { get; set; } = string.Empty;

        /// <summary>
        /// Foreign key to the Tool being manufactured
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// Original quantity planned for this work order
        /// This is the target quantity we're building
        /// </summary>
        [Required]
        public int QuantityPlanned { get; set; }

        /// <summary>
        /// Date this work order was created
        /// Used for FIFO allocation (oldest WO gets allocated first)
        /// </summary>
        public DateTime CreatedDate { get; set; }

        /// <summary>
        /// Current status of the work order
        /// ACTIVE = still in production or has remaining quantity
        /// COMPLETED = all quantity has been moved to inventory or shipped
        /// CANCELLED = work order was cancelled
        /// </summary>
        [MaxLength(20)]
        public string Status { get; set; } = "ACTIVE";

        /// <summary>
        /// Parent work order group (e.g., "W002")
        /// Multiple WO lines share a parent
        /// </summary>
        [MaxLength(50)]
        public string? WoParent { get; set; }

        /// <summary>
        /// Line number within the parent WO (e.g., 1, 2, 3)
        /// </summary>
        public int? LineNumber { get; set; }

        /// <summary>
        /// Order type: "Kanban" or "Spot Buy"
        /// </summary>
        [MaxLength(50)]
        public string? OrderType { get; set; }

        /// <summary>
        /// Due date for this work order
        /// </summary>
        public DateTime? DueDate { get; set; }

        /// <summary>
        /// Alternate/customer part number (e.g., "22874-1")
        /// </summary>
        [MaxLength(100)]
        public string? AltNumber { get; set; }

        /// <summary>
        /// QuickBooks Job number (e.g., "22874")
        /// </summary>
        [MaxLength(50)]
        public string? QbJobNumber { get; set; }

        /// <summary>
        /// Current manufacturing stage (e.g., "Finishing", "Soft Turning(Blades)", "Material Ordered")
        /// </summary>
        [MaxLength(100)]
        public string? Stage { get; set; }

        /// <summary>
        /// Date the current stage was set
        /// </summary>
        public DateTime? StageDate { get; set; }

        /// <summary>
        /// Notes about the current stage
        /// </summary>
        public string? StageNotes { get; set; }

        /// <summary>
        /// Outside vendor name if sent out for processing
        /// </summary>
        [MaxLength(200)]
        public string? OutsideVendor { get; set; }

        /// <summary>
        /// How the work order was completed (e.g., "Inventory", "Shipped")
        /// </summary>
        [MaxLength(100)]
        public string? DoneDisposition { get; set; }

        /// <summary>
        /// Date the work order was completed
        /// </summary>
        public DateTime? DoneDate { get; set; }

        /// <summary>
        /// Optional notes about this work order
        /// </summary>
        public string? Notes { get; set; }

        /// <summary>
        /// When this WO record was created in the system
        /// </summary>
        public DateTime CreatedTimestamp { get; set; } = DateTime.UtcNow;

        // Navigation properties

        /// <summary>
        /// The Tool being manufactured
        /// </summary>
        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;

        /// <summary>
        /// All allocations from this work order
        /// These are reservations of this WO's quantity for specific releases
        /// </summary>
        public virtual ICollection<Allocation> Allocations { get; set; } = new List<Allocation>();

        /// <summary>
        /// All WOFlow events for this work order
        /// These record when parts move to Inventory or get Shipped
        /// </summary>
        public virtual ICollection<WOFlowEvent> WOFlowEvents { get; set; } = new List<WOFlowEvent>();

        /// <summary>
        /// All milk run items sourced from this work order
        /// </summary>
        public virtual ICollection<MilkRunItem> MilkRunItems { get; set; } = new List<MilkRunItem>();

        /// <summary>
        /// Stage change audit log for this work order
        /// </summary>
        public virtual ICollection<WorkOrderStageLog> StageLogs { get; set; } = new List<WorkOrderStageLog>();

        /// <summary>
        /// Outbound purchase order lines referencing this work order
        /// </summary>
        public virtual ICollection<OutboundPurchaseOrderLine> OutboundPoLines { get; set; }
            = new List<OutboundPurchaseOrderLine>();

        // Derived/Calculated Properties
        // These are calculated by the Engine based on WOFlowEvents and Allocations
        // NOT stored in database - marked as NotMapped

        /// <summary>
        /// Quantity shipped from this WO (from WOFlowEvents where Event='Ship')
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityShipped { get; set; }

        /// <summary>
        /// Quantity moved to Inventory (from WOFlowEvents where Event='Inventory')
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityToInventory { get; set; }

        /// <summary>
        /// Quantity still remaining in WIP
        /// = QuantityPlanned - QuantityShipped - QuantityToInventory
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityRemaining { get; set; }

        /// <summary>
        /// Quantity allocated from this WO to releases
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityAllocated { get; set; }

        /// <summary>
        /// Quantity available for new allocations
        /// = QuantityRemaining - QuantityAllocated
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityAvailable { get; set; }

        /// <summary>
        /// Quantity currently queued on milk run (from MilkRunItems where Status='QUEUED')
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityOnMilkRun { get; set; }

        /// <summary>
        /// Helper method to check if this WO is fully consumed
        /// (all quantity has been shipped or moved to inventory)
        /// </summary>
        public bool IsFullyConsumed()
        {
            return QuantityRemaining <= 0;
        }

        /// <summary>
        /// Helper method to get completion percentage
        /// </summary>
        public double GetCompletionPercentage()
        {
            if (QuantityPlanned == 0) return 0;
            int consumed = QuantityShipped + QuantityToInventory;
            return (double)consumed / QuantityPlanned * 100.0;
        }
    }
}