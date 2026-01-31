using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Immutable audit log of events that change WIP/Inventory quantities.
    /// Two main event types:
    /// 1) "Inventory" - WO parts moved from WIP to finished Inventory
    /// 2) "Ship" - Parts shipped to customer (reduces supply)
    /// 
    /// This is the source of truth for calculating derived quantities like:
    /// - Work Order Qty Remaining (WO Qty - sum of Ship/Inventory events)
    /// - Release Shipped Qty (sum of Ship events for that release)
    /// 
    /// Corresponds to tblWOFlow in your Excel system.
    /// </summary>
    public class WOFlowEvent
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Event type
        /// "Ship" = parts shipped to customer
        /// "Inventory" = parts moved from WIP to finished inventory
        /// </summary>
        [Required]
        [MaxLength(20)]
        public string EventType { get; set; } = string.Empty; // "Ship" or "Inventory"

        /// <summary>
        /// Work Order Number these parts came from
        /// </summary>
        [Required]
        [MaxLength(50)]
        public string WorkOrderNumber { get; set; } = string.Empty;

        /// <summary>
        /// Foreign key to Tool
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// Foreign key to Release (nullable - only for Ship events)
        /// For Inventory events, this is null (not yet linked to a release)
        /// </summary>
        public int? ReleaseId { get; set; }

        /// <summary>
        /// Release number (denormalized for easy querying)
        /// Blank for Inventory events
        /// </summary>
        [MaxLength(50)]
        public string? ReleaseNumber { get; set; }

        /// <summary>
        /// Quantity moved/shipped in this event
        /// </summary>
        [Required]
        public int Quantity { get; set; }

        /// <summary>
        /// Shipment method (for Ship events)
        /// MILK_RUN, UPS_NDA, or blank for Inventory events
        /// </summary>
        [MaxLength(20)]
        public string? Method { get; set; }

        /// <summary>
        /// When this event occurred
        /// For Ship events, this is the ship date
        /// For Inventory events, this is when parts were received
        /// </summary>
        public DateTime Timestamp { get; set; } = DateTime.UtcNow;

        /// <summary>
        /// User who performed this action
        /// Could be username or user ID
        /// </summary>
        [MaxLength(100)]
        public string? UserId { get; set; }

        /// <summary>
        /// Tracking number (for Ship events via UPS)
        /// </summary>
        [MaxLength(100)]
        public string? TrackingNumber { get; set; }

        /// <summary>
        /// Optional notes about this event
        /// </summary>
        public string? Notes { get; set; }

        // Navigation properties

        /// <summary>
        /// The Tool involved in this event
        /// </summary>
        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;

        /// <summary>
        /// The Release this event is for (Ship events only)
        /// </summary>
        [ForeignKey("ReleaseId")]
        public virtual Release? Release { get; set; }

        /// <summary>
        /// Foreign key to Work Order (nullable)
        /// </summary>
        public int? WorkOrderId { get; set; }

        /// <summary>
        /// The Work Order these parts came from
        /// </summary>
        [ForeignKey("WorkOrderId")]
        public virtual WorkOrder? WorkOrder { get; set; }

        /// <summary>
        /// Helper method to check if this is a Ship event
        /// </summary>
        public bool IsShipEvent()
        {
            return EventType?.ToUpper() == "SHIP";
        }

        /// <summary>
        /// Helper method to check if this is an Inventory event
        /// </summary>
        public bool IsInventoryEvent()
        {
            return EventType?.ToUpper() == "INVENTORY";
        }
    }
}