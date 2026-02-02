using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    public class MasterTool
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(50)]
        public string PartNumber { get; set; } = string.Empty;

        [MaxLength(10)]
        public string? Revision { get; set; }

        [MaxLength(50)]
        public string? DieType { get; set; }

        public decimal? FinishOdMm { get; set; }

        public decimal? FinishLengthMm { get; set; }

        public int? SteamGrooveCount { get; set; }

        [MaxLength(200)]
        public string? AdditionalFeatures { get; set; }

        public decimal? BladesCost { get; set; }

        [MaxLength(50)]
        public string? QuoteNumber { get; set; }

        public DateTime? QuoteDate { get; set; }

        [MaxLength(100)]
        public string? QuotedBy { get; set; }

        public bool PoReceived { get; set; }

        [MaxLength(100)]
        public string? Type { get; set; }

        [MaxLength(50)]
        public string MaterialType { get; set; } = "H13";

        public bool IsActive { get; set; } = true;

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        public DateTime? LastModifiedDate { get; set; }

        // Navigation
        public virtual ICollection<MasterToolPriceBreak> PriceBreaks { get; set; } = new List<MasterToolPriceBreak>();
        public virtual ICollection<MasterToolDocument> Documents { get; set; } = new List<MasterToolDocument>();

        // --- Computed properties ---

        [NotMapped]
        public decimal? FinishOdIn => FinishOdMm.HasValue ? FinishOdMm.Value / 25.4m : null;

        [NotMapped]
        public decimal? FinishLengthIn => FinishLengthMm.HasValue ? FinishLengthMm.Value / 25.4m : null;

        [NotMapped]
        public decimal? StockOd => CalculateStockOd();

        [NotMapped]
        public decimal? StockLength => CalculateStockLength();

        [NotMapped]
        public decimal? StockWeight =>
            StockOd.HasValue && StockLength.HasValue
                ? Math.Round(StockOd.Value * StockOd.Value * StockLength.Value * 0.223m, 0)
                : null;

        // --- Die types that support stock length calculation ---

        private static readonly HashSet<string> BottleBellTypes = new(StringComparer.OrdinalIgnoreCase)
            { "Bottle Die", "Bell Die" };

        private static readonly HashSet<string> KoPinTypes = new(StringComparer.OrdinalIgnoreCase)
            { "KO Pin" };

        private static readonly HashSet<string> InsertPunchTypes = new(StringComparer.OrdinalIgnoreCase)
            { "Insert", "Punch", "Insert Sleeve" };

        private decimal? CalculateStockOd()
        {
            var odIn = FinishOdIn;
            if (!odIn.HasValue || odIn.Value <= 0)
                return null;

            // Exception: ~140.48mm (5.5307") always uses 5.5" stock
            if (FinishOdMm.HasValue &&
                Math.Abs(FinishOdMm.Value - 140.48m) < 0.1m)
                return 5.5m;

            if (odIn.Value >= 3m)
            {
                // Round UP to nearest 1/4"
                return Math.Ceiling(odIn.Value * 4m) / 4m;
            }
            else
            {
                // Round UP to nearest 1/8"
                return Math.Ceiling(odIn.Value * 8m) / 8m;
            }
        }

        private decimal? CalculateStockLength()
        {
            var lenIn = FinishLengthIn;
            if (!lenIn.HasValue || lenIn.Value <= 0 || string.IsNullOrWhiteSpace(DieType))
                return null;

            // Round to NEAREST 1/8" (regular rounding)
            var rounded = Math.Round(lenIn.Value * 8m, MidpointRounding.AwayFromZero) / 8m;

            if (BottleBellTypes.Contains(DieType))
                return rounded + 0.25m;

            if (KoPinTypes.Contains(DieType))
                return rounded + 2.0m;

            if (InsertPunchTypes.Contains(DieType))
                return rounded + 1.5m;

            // Other die types: no stock length calculation
            return null;
        }
    }
}
