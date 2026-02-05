using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using Microsoft.EntityFrameworkCore;

namespace CncJobShop.Web.Services
{
    /// <summary>
    /// Static cache for stock standards and die type mappings.
    /// Populated at app startup and used by Tool entity for stock calculations.
    /// </summary>
    public static class StockCalculationCache
    {
        private static Dictionary<string, StockStandard> _dieTypeMappings = new(StringComparer.OrdinalIgnoreCase);
        private static List<StockStandard> _standards = new();
        private static bool _isLoaded = false;

        public static bool IsLoaded => _isLoaded;

        /// <summary>
        /// Load stock standards and mappings from database.
        /// Call this at app startup.
        /// </summary>
        public static async Task LoadAsync(ApplicationDbContext db)
        {
            var standards = await db.StockStandards
                .Include(s => s.DieTypeMappings)
                .ToListAsync();

            _standards = standards;
            _dieTypeMappings = standards
                .SelectMany(s => s.DieTypeMappings.Select(m => new { m.DieTypeName, Standard = s }))
                .ToDictionary(x => x.DieTypeName, x => x.Standard, StringComparer.OrdinalIgnoreCase);

            _isLoaded = true;

            // Wire up the Tool entity's static calculators
            Tool.StockOdCalculator = CalculateStockOd;
            Tool.StockLengthCalculator = (finishLengthMm, dieType) => CalculateStockLength(finishLengthMm, dieType, null);
            Tool.GetStandardForDieType = GetStandardForDieType;
        }

        /// <summary>
        /// Reload the cache (call after standards are modified).
        /// </summary>
        public static async Task ReloadAsync(ApplicationDbContext db)
        {
            await LoadAsync(db);
        }

        /// <summary>
        /// Get the stock standard for a die type name.
        /// Returns null if no mapping exists.
        /// </summary>
        public static StockStandard? GetStandardForDieType(string? dieType)
        {
            if (string.IsNullOrWhiteSpace(dieType) || !_isLoaded)
                return null;

            _dieTypeMappings.TryGetValue(dieType, out var standard);
            return standard;
        }

        /// <summary>
        /// Get all loaded standards.
        /// </summary>
        public static IReadOnlyList<StockStandard> GetAllStandards() => _standards;

        /// <summary>
        /// Calculate stock OD using a standard's rules.
        /// </summary>
        public static decimal? CalculateStockOd(decimal? finishOdMm, StockStandard? standard = null)
        {
            if (!finishOdMm.HasValue || finishOdMm.Value <= 0)
                return null;

            var odIn = finishOdMm.Value / 25.4m;

            // Exception: ~140.48mm (5.5307") always uses 5.5" stock
            if (Math.Abs(finishOdMm.Value - 140.48m) < 0.1m)
                return 5.5m;

            // Use standard if provided, else use defaults
            var threshold = standard?.OdRoundingThreshold ?? 3.0m;
            var aboveIncrement = standard?.OdRoundingAboveIncrement ?? 0.25m;
            var belowIncrement = standard?.OdRoundingBelowIncrement ?? 0.125m;
            var direction = standard?.OdRoundingDirection ?? "Up";

            var increment = odIn >= threshold ? aboveIncrement : belowIncrement;
            return RoundValue(odIn, increment, direction);
        }

        /// <summary>
        /// Calculate stock length using a standard's rules.
        /// </summary>
        public static decimal? CalculateStockLength(decimal? finishLengthMm, string? dieType, StockStandard? standardOverride = null)
        {
            if (!finishLengthMm.HasValue || finishLengthMm.Value <= 0)
                return null;

            var standard = standardOverride ?? GetStandardForDieType(dieType);
            if (standard == null)
                return null;

            var lenIn = finishLengthMm.Value / 25.4m;

            var increment = standard.LengthRoundingIncrement > 0 ? standard.LengthRoundingIncrement : 0.125m;
            var direction = standard.LengthRoundingDirection ?? "Nearest";

            var rounded = RoundValue(lenIn, increment, direction);

            return rounded + standard.LengthOffset;
        }

        /// <summary>
        /// Round a value to the given increment using the specified direction.
        /// </summary>
        private static decimal RoundValue(decimal value, decimal increment, string direction)
        {
            return direction switch
            {
                "Up" => Math.Ceiling(value / increment) * increment,
                "Down" => Math.Floor(value / increment) * increment,
                "Nearest" => Math.Round(value / increment, MidpointRounding.AwayFromZero) * increment,
                _ => Math.Ceiling(value / increment) * increment // Default to Up for safety
            };
        }

        /// <summary>
        /// Calculate stock weight.
        /// </summary>
        public static decimal? CalculateStockWeight(decimal? stockOd, decimal? stockLength)
        {
            if (!stockOd.HasValue || !stockLength.HasValue)
                return null;

            return Math.Round(stockOd.Value * stockOd.Value * stockLength.Value * 0.223m, 0);
        }
    }
}
