using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Immutable audit log of work order stage transitions.
    /// One row per stage change.
    /// </summary>
    public class WorkOrderStageLog
    {
        [Key]
        public int Id { get; set; }

        [Required]
        public int WorkOrderId { get; set; }

        [Required]
        [MaxLength(100)]
        public string Stage { get; set; } = string.Empty;

        public DateTime Timestamp { get; set; } = DateTime.UtcNow;

        public string? Notes { get; set; }

        [ForeignKey("WorkOrderId")]
        public virtual WorkOrder WorkOrder { get; set; } = null!;
    }
}
