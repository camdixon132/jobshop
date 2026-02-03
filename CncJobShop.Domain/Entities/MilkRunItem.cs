using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents items staged in the Milk Run (or UPS Next Day Air) area.
    /// These are parts that are:
    /// 1) Already allocated to a release
    /// 2) Physically moved to the staging/shipping area
    /// 3) Waiting to be shipped
    /// 
    /// CRITICAL RULE: Once in Milk Run, these parts are NOT available supply.
    /// They don't count toward "available" inventory or WIP.
    /// Corresponds to tblMilkRun in your Excel system.
    /// </summary>
    public class MilkRunItem
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Foreign key to the ReleaseLineItem this staged item is for.
        /// Nullable for spot buy / prototype work orders that have no release.
        /// </summary>
        public int? ReleaseLineItemId { get; set; }

        /// <summary>
        /// Work Order Number these parts came from
        /// Can be "INV" if from inventory
        /// </summary>
        [Required]
        [MaxLength(50)]
        public string WorkOrderNumber { get; set; } = string.Empty;

        /// <summary>
        /// Foreign key to the Tool
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// Quantity staged in Milk Run
        /// </summary>
        [Required]
        public int Quantity { get; set; }

        /// <summary>
        /// Shipment method
        /// MILK_RUN = goes on weekly pallet shipment
        /// UPS_NDA = ships via UPS Next Day Air
        /// </summary>
        [Required]
        [MaxLength(20)]
        public string Method { get; set; } = "MILK_RUN"; // "MILK_RUN" or "UPS_NDA"

        /// <summary>
        /// Status of this milk run item
        /// QUEUED = staged and waiting to ship
        /// SHIPPED = already shipped (normally these get deleted after shipping)
        /// </summary>
        [MaxLength(20)]
        public string Status { get; set; } = "QUEUED";

        /// <summary>
        /// When this item was staged/queued
        /// </summary>
        public DateTime StagedDate { get; set; } = DateTime.UtcNow;

        /// <summary>
        /// Optional notes
        /// </summary>
        public string? Notes { get; set; }

        // Navigation properties

        /// <summary>
        /// The Release Line Item this staged item fulfills (null for spot buy/prototype)
        /// </summary>
        [ForeignKey("ReleaseLineItemId")]
        public virtual ReleaseLineItem? ReleaseLineItem { get; set; }

        /// <summary>
        /// The Tool being staged
        /// </summary>
        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;

        /// <summary>
        /// Foreign key to Work Order (nullable - only if from WIP)
        /// </summary>
        public int? WorkOrderId { get; set; }

        /// <summary>
        /// The Work Order these parts came from (if from WIP)
        /// </summary>
        [ForeignKey("WorkOrderId")]
        public virtual WorkOrder? WorkOrder { get; set; }

        /// <summary>
        /// Foreign key to InventoryLine (nullable - only if sourced from inventory)
        /// </summary>
        public int? InventoryLineId { get; set; }

        /// <summary>
        /// The Inventory Line these parts came from (if from inventory)
        /// </summary>
        [ForeignKey("InventoryLineId")]
        public virtual InventoryLine? InventoryLine { get; set; }

        /// <summary>
        /// Helper method to check if this is for Milk Run (vs UPS)
        /// </summary>
        public bool IsMilkRun()
        {
            return Method == "MILK_RUN";
        }

        /// <summary>
        /// Helper method to check if queued and ready to ship
        /// </summary>
        public bool IsReadyToShip()
        {
            return Status == "QUEUED";
        }
    }
}