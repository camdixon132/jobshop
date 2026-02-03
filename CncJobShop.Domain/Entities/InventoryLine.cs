using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents a line of inventory - finished parts on the shelf ready to ship.
    /// Each row tracks which WO produced these parts, the tool, quantity, and when received.
    /// Corresponds to tblInvMaster in your Excel system.
    /// </summary>
    public class InventoryLine
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Foreign key to the Tool
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// Which Work Order produced these parts
        /// Can be "INV" for purchased/manual inventory adds
        /// </summary>
        [MaxLength(50)]
        public string SourceWorkOrderNumber { get; set; } = "INV";

        /// <summary>
        /// Quantity of parts in this inventory line
        /// This is the physical count on the shelf
        /// </summary>
        [Required]
        public int Quantity { get; set; }

        /// <summary>
        /// When these parts were received into inventory
        /// Used for FIFO allocation (oldest inventory allocated first)
        /// </summary>
        public DateTime InvTimestamp { get; set; } = DateTime.UtcNow;

        /// <summary>
        /// Optional notes about this inventory line
        /// </summary>
        public string? Notes { get; set; }

        /// <summary>
        /// When this record was created
        /// </summary>
        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation properties

        /// <summary>
        /// The Tool this inventory is for
        /// </summary>
        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;

        /// <summary>
        /// Allocations made from this inventory line
        /// These are reservations for specific releases
        /// </summary>
        public virtual ICollection<Allocation> Allocations { get; set; } = new List<Allocation>();

        /// <summary>
        /// Milk run items sourced from this inventory line
        /// </summary>
        public virtual ICollection<MilkRunItem> MilkRunItems { get; set; } = new List<MilkRunItem>();

        // Derived/Calculated Properties
        // These are calculated by the Engine, not stored in database

        /// <summary>
        /// Quantity allocated from this inventory line
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityAllocated { get; set; }

        /// <summary>
        /// Quantity queued in milk run from this inventory line
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityOnMilkRun { get; set; }

        /// <summary>
        /// Quantity available for new allocations
        /// = Quantity - QuantityAllocated
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityAvailable { get; set; }

        /// <summary>
        /// Helper method to check if this inventory line is fully allocated
        /// </summary>
        public bool IsFullyAllocated()
        {
            return QuantityAllocated >= Quantity;
        }

        /// <summary>
        /// Helper method to check if this inventory line is depleted
        /// </summary>
        public bool IsDepleted()
        {
            return Quantity <= 0;
        }
    }
}