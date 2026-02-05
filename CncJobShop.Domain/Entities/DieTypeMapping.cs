using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    /// <summary>
    /// Maps a die type name to a stock calculation standard.
    /// </summary>
    public class DieTypeMapping
    {
        [Key]
        public int Id { get; set; }

        /// <summary>
        /// The die type name (e.g., "Bottle Die", "KO Pin", "Insert").
        /// </summary>
        [Required]
        [MaxLength(100)]
        public string DieTypeName { get; set; } = string.Empty;

        /// <summary>
        /// The stock standard to use for this die type.
        /// </summary>
        public int StockStandardId { get; set; }

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        // Navigation
        public virtual StockStandard StockStandard { get; set; } = null!;
    }
}
