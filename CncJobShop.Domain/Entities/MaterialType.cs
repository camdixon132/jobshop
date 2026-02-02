using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class MaterialType
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(50)]
        public string Name { get; set; } = string.Empty;

        public decimal StockCostPerLb { get; set; }

        public decimal HeatTreatCostPerLb { get; set; }

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        public DateTime? LastModifiedDate { get; set; }
    }
}
