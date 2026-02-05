using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class Quote
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(50)]
        public string QuoteNumber { get; set; } = string.Empty;

        public DateTime QuoteDate { get; set; } = DateTime.UtcNow;

        [MaxLength(100)]
        public string? QuotedBy { get; set; }

        [MaxLength(100)]
        public string? CustomerName { get; set; } = "GKN Driveline Americas";

        [MaxLength(100)]
        public string? AttentionTo { get; set; }

        [MaxLength(200)]
        public string? Reference { get; set; }

        [MaxLength(50)]
        public string PaymentTerms { get; set; } = "NET 45 Days";

        [MaxLength(50)]
        public string LeadTime { get; set; } = "6 weeks";

        [MaxLength(50)]
        public string? GknDrawingNumber { get; set; }

        [MaxLength(20)]
        public string Status { get; set; } = "DRAFT"; // DRAFT, SENT, ACCEPTED, REJECTED

        public bool PoReceived { get; set; }

        [MaxLength(50)]
        public string? PoNumber { get; set; }

        public DateTime? PoReceivedDate { get; set; }

        [MaxLength(1000)]
        public string? Notes { get; set; }

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        public DateTime? LastModifiedDate { get; set; }

        // Navigation
        public virtual ICollection<QuoteLineItem> LineItems { get; set; } = new List<QuoteLineItem>();
    }
}
