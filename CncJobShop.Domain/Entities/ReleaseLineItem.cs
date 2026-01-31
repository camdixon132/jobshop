using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents a single line item within a Release.
    /// Each line is a specific tool + quantity the customer wants.
    /// Example: "4 pieces of Tool P26160WD"
    /// </summary>
    public class ReleaseLineItem
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Foreign key to the Release this line belongs to
        /// </summary>
        [Required]
        public int ReleaseId { get; set; }

        /// <summary>
        /// Foreign key to the Tool being requested
        /// </summary>
        [Required]
        public int ToolId { get; set; }

        /// <summary>
        /// Quantity ordered by customer for this tool
        /// </summary>
        [Required]
        public int QuantityOrdered { get; set; }

        /// <summary>
        /// When this line item was created
        /// </summary>
        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation properties

        /// <summary>
        /// The Release this line belongs to
        /// </summary>
        [ForeignKey("ReleaseId")]
        public virtual Release Release { get; set; } = null!;

        /// <summary>
        /// The Tool being requested
        /// </summary>
        [ForeignKey("ToolId")]
        public virtual Tool Tool { get; set; } = null!;

        /// <summary>
        /// All allocations made to fulfill this line item
        /// Allocations are hard reservations of supply (Inventory or WIP)
        /// </summary>
        public virtual ICollection<Allocation> Allocations { get; set; } = new List<Allocation>();

        /// <summary>
        /// All milk run (staging) items for this line
        /// </summary>
        public virtual ICollection<MilkRunItem> MilkRunItems { get; set; } = new List<MilkRunItem>();

        // Derived/Calculated Properties
        // These will be calculated by the Engine, not stored in database
        // We'll add them as NotMapped properties

        /// <summary>
        /// Total quantity shipped for this line (calculated from WOFlowEvents)
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityShipped { get; set; }

        /// <summary>
        /// Total quantity allocated (reserved) for this line
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityAllocated { get; set; }

        /// <summary>
        /// Total quantity staged in Milk Run for this line
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityStaged { get; set; }

        /// <summary>
        /// Quantity still needed (Ordered - Shipped)
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityRemaining
        {
            get { return QuantityOrdered - QuantityShipped; }
        }

        /// <summary>
        /// Quantity not yet covered by allocations
        /// NOT stored in database - calculated by Engine
        /// </summary>
        [NotMapped]
        public int QuantityShort
        {
            get { return QuantityRemaining - QuantityAllocated; }
        }

        /// <summary>
        /// Composite key for matching (Release ID + Tool) - used in your Excel RelToolKey
        /// NOT stored in database
        /// </summary>
        [NotMapped]
        public string RelToolKey
        {
            get { return $"{Release?.ReleaseNumber ?? ""}|{Tool?.ToolCode ?? ""}"; }
        }

        /// <summary>
        /// Helper method to check if this line is fully shipped
        /// </summary>
        public bool IsFullyShipped()
        {
            return QuantityShipped >= QuantityOrdered;
        }

        /// <summary>
        /// Helper method to check if this line is fully allocated
        /// </summary>
        public bool IsFullyAllocated()
        {
            return QuantityAllocated >= QuantityRemaining;
        }
    }
}