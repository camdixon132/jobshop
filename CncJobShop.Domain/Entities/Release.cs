using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents a Release from the customer - a specific demand event.
    /// Customer sends releases periodically against a blanket PO.
    /// Example: "Ship us 4 of Tool A and 2 of Tool B within 8 weeks"
    /// Corresponds to tblReleases in your Excel system.
    /// </summary>
    public class Release
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// Foreign key to the blanket PO this release is against
        /// </summary>
        [Required]
        public int PurchaseOrderId { get; set; }

        /// <summary>
        /// Release number/ID from customer
        /// Example: "R-2024-0015"
        /// This should be unique within a PO
        /// </summary>
        [Required]
        [MaxLength(50)]
        public string ReleaseNumber { get; set; } = string.Empty;

        /// <summary>
        /// Date the customer sent us this release
        /// </summary>
        public DateTime ReleaseDate { get; set; }

        /// <summary>
        /// Due date - when customer needs these parts
        /// Typically ReleaseDate + 8 weeks
        /// </summary>
        public DateTime DueDate { get; set; }

        /// <summary>
        /// Current status of this release
        /// OPEN = still working on it
        /// PARTIAL = some items shipped, some remaining
        /// FULFILLED = everything shipped
        /// CANCELLED = customer cancelled this release
        /// </summary>
        [MaxLength(20)]
        public string Status { get; set; } = "OPEN";

        /// <summary>
        /// Optional notes about this release
        /// </summary>
        public string? Notes { get; set; }

        /// <summary>
        /// When this release was entered into our system
        /// </summary>
        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        /// <summary>
        /// When this release was last modified
        /// </summary>
        public DateTime? LastModifiedDate { get; set; }

        // Navigation properties

        /// <summary>
        /// The blanket PO this release is against
        /// </summary>
        [ForeignKey("PurchaseOrderId")]
        public virtual PurchaseOrder PurchaseOrder { get; set; } = null!;

        /// <summary>
        /// The line items in this release (one per tool)
        /// Example: Release R-001 might have:
        ///   - Line 1: Tool P26160WD, Qty 4
        ///   - Line 2: Tool P15280AB, Qty 2
        /// </summary>
        public virtual ICollection<ReleaseLineItem> LineItems { get; set; } = new List<ReleaseLineItem>();

        /// <summary>
        /// WOFlow events related to this release (shipments)
        /// </summary>
        public virtual ICollection<WOFlowEvent> WOFlowEvents { get; set; } = new List<WOFlowEvent>();

        /// <summary>
        /// Helper method to check if release is overdue
        /// </summary>
        public bool IsOverdue()
        {
            return DateTime.UtcNow > DueDate && Status != "FULFILLED" && Status != "CANCELLED";
        }

        /// <summary>
        /// Helper method to get days until due (negative if overdue)
        /// </summary>
        public int DaysUntilDue()
        {
            return (DueDate - DateTime.UtcNow).Days;
        }
    }
}