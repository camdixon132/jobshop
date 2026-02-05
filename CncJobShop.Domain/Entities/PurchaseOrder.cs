using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Represents a blanket Purchase Order from the customer.
    /// A PO covers multiple tools and is valid for 1-2 years.
    /// Customer sends "releases" against this PO over time.
    /// </summary>
    public class PurchaseOrder
    {
        /// <summary>
        /// Primary key
        /// </summary>
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// QB Number (e.g., "22873")
        /// This is the QuickBooks job number and is unique
        /// </summary>
        [Required]
        [MaxLength(50)]
        public string QbNumber { get; set; } = string.Empty;

        /// <summary>
        /// Customer name (e.g., "GKN Automotive")
        /// </summary>
        [Required]
        [MaxLength(200)]
        public string CustomerName { get; set; } = string.Empty;

        /// <summary>
        /// When this PO becomes active/valid
        /// </summary>
        public DateTime ValidFrom { get; set; }

        /// <summary>
        /// When this PO expires
        /// Typically 1-2 years from ValidFrom
        /// </summary>
        public DateTime ValidUntil { get; set; }

        /// <summary>
        /// Current status of the PO
        /// ACTIVE = currently taking releases
        /// EXPIRED = past ValidUntil date
        /// CANCELLED = customer cancelled it early
        /// </summary>
        [MaxLength(20)]
        public string Status { get; set; } = "ACTIVE";

        /// <summary>
        /// Job type classification
        /// Kanban = regular kanban replenishment job
        /// Spot Buy = one-time order
        /// Prototype = prototype/development job
        /// </summary>
        [MaxLength(20)]
        public string JobType { get; set; } = "Kanban";

        /// <summary>
        /// Customer's PO number (their reference number for this blanket order)
        /// </summary>
        [MaxLength(100)]
        public string? CustomerPoNumber { get; set; }

        /// <summary>
        /// Optional notes about this PO
        /// </summary>
        public string? Notes { get; set; }

        /// <summary>
        /// When this PO was entered into our system
        /// </summary>
        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation properties

        /// <summary>
        /// All releases that have come in against this PO
        /// One PO can have many releases over its lifetime
        /// </summary>
        public virtual ICollection<Release> Releases { get; set; } = new List<Release>();

        /// <summary>
        /// Tools and their ordered quantities on this blanket PO
        /// </summary>
        public virtual ICollection<PurchaseOrderTool> PurchaseOrderTools { get; set; } = new List<PurchaseOrderTool>();

        /// <summary>
        /// Helper method to check if PO is currently valid
        /// </summary>
        public bool IsCurrentlyValid()
        {
            var now = DateTime.UtcNow;
            return Status == "ACTIVE" && now >= ValidFrom && now <= ValidUntil;
        }

        /// <summary>
        /// Helper method to get number of days until PO expires
        /// </summary>
        public int DaysUntilExpiration()
        {
            return (ValidUntil - DateTime.UtcNow).Days;
        }
    }
}