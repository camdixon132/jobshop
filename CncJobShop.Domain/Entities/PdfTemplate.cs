using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace CncJobShop.Domain.Entities
{
    public class PdfTemplate
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(100)]
        public string Name { get; set; } = string.Empty;

        [Required]
        [MaxLength(50)]
        public string TemplateType { get; set; } = string.Empty; // "Quote", "PurchaseOrder", "SbsmOrder"

        public bool IsDefault { get; set; } = false;

        public bool IsSystemTemplate { get; set; } = false;

        // === Page Layout (inches) ===
        public float MarginTop { get; set; } = 0.5f;
        public float MarginBottom { get; set; } = 0.5f;
        public float MarginLeft { get; set; } = 0.5f;
        public float MarginRight { get; set; } = 0.5f;

        // === Company Header ===
        [MaxLength(200)]
        public string CompanyName { get; set; } = "BUCKINGHAM TOOL";

        [MaxLength(100)]
        public string CompanyNameFontFamily { get; set; } = "Old English Text MT";

        public int CompanyNameFontSize { get; set; } = 26;

        [MaxLength(300)]
        public string? Tagline { get; set; } = "Designers & Manufacturers";

        [MaxLength(500)]
        public string? Subtitle { get; set; } = "Tools ~ Gages ~ Jigs ~ Fixtures ~ Details ~ Special Machinery and Experimental ~ Prototypes";

        // === Document Title ===
        [MaxLength(100)]
        public string TitleFontFamily { get; set; } = "Copperplate Gothic Bold";

        public int TitleFontSize { get; set; } = 22;

        // === Body Text ===
        [MaxLength(100)]
        public string BodyFontFamily { get; set; } = "Arial";

        public int BodyFontSize { get; set; } = 10;

        // === Colors (stored as hex) ===
        [MaxLength(9)]
        public string HeaderLineColor { get; set; } = "#F44336";

        public float HeaderLineThickness { get; set; } = 3f;

        [MaxLength(9)]
        public string FooterLineColor { get; set; } = "#000000";

        public float FooterLineThickness { get; set; } = 2f;

        [MaxLength(9)]
        public string TableHeaderBackground { get; set; } = "#E0E0E0";

        // === Footer Content ===
        [MaxLength(200)]
        public string FooterAddressLine1 { get; set; } = "11915 Market Street";

        [MaxLength(200)]
        public string FooterAddressLine2 { get; set; } = "Livonia, MI 48150";

        [MaxLength(50)]
        public string FooterPhone { get; set; } = "734-591-2333";

        [MaxLength(50)]
        public string FooterFax { get; set; } = "734-591-9047";

        [MaxLength(200)]
        public string? FooterWebsite { get; set; }

        [MaxLength(200)]
        public string? FooterEmail { get; set; }

        // === Fixed Text Content ===
        [MaxLength(200)]
        public string ExwLocation { get; set; } = "BTC, Livonia, Michigan";

        [MaxLength(100)]
        public string DefaultPaymentTerms { get; set; } = "Net 30";

        [MaxLength(500)]
        public string? CreditCardNote { get; set; } = "Credit card Fee + 4%";

        [MaxLength(500)]
        public string? StpFileNote { get; set; } = "**Model file in .stp format required w/PO release**";

        // === Extensible Properties (JSON for future use) ===
        [Column(TypeName = "jsonb")]
        public string? ExtendedProperties { get; set; }

        // === Audit Fields ===
        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;
        public DateTime? LastModifiedDate { get; set; }
    }
}
