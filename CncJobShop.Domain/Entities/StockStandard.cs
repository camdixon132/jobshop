using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Defines a stock calculation preset (OD rounding rules and length offset).
    /// </summary>
    public class StockStandard
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(100)]
        public string Name { get; set; } = string.Empty;

        [MaxLength(500)]
        public string? Description { get; set; }

        /// <summary>
        /// OD threshold in inches. Above this, use OdRoundingAboveIncrement; below, use OdRoundingBelowIncrement.
        /// Default: 3.0"
        /// </summary>
        public decimal OdRoundingThreshold { get; set; } = 3.0m;

        /// <summary>
        /// OD rounding increment for OD >= threshold (in inches). Default: 0.25 (1/4")
        /// </summary>
        public decimal OdRoundingAboveIncrement { get; set; } = 0.25m;

        /// <summary>
        /// OD rounding increment for OD < threshold (in inches). Default: 0.125 (1/8")
        /// </summary>
        public decimal OdRoundingBelowIncrement { get; set; } = 0.125m;

        /// <summary>
        /// OD rounding direction: "Up", "Down", or "Nearest". Default: Up (for safety)
        /// </summary>
        public string OdRoundingDirection { get; set; } = "Up";

        /// <summary>
        /// Length rounding increment (in inches). Default: 0.125 (1/8")
        /// </summary>
        public decimal LengthRoundingIncrement { get; set; } = 0.125m;

        /// <summary>
        /// Length rounding direction: "Up", "Down", or "Nearest". Default: Nearest
        /// </summary>
        public string LengthRoundingDirection { get; set; } = "Nearest";

        /// <summary>
        /// Length offset added to rounded finish length (in inches).
        /// </summary>
        public decimal LengthOffset { get; set; }

        /// <summary>
        /// If true, this is a system-provided standard that cannot be deleted.
        /// </summary>
        public bool IsSystem { get; set; }

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation
        public virtual ICollection<DieTypeMapping> DieTypeMappings { get; set; } = new List<DieTypeMapping>();
    }
}
