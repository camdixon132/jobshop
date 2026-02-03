using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class OutboundPurchaseOrder
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(50)]
        public string PoNumber { get; set; } = string.Empty;

        [Required]
        [MaxLength(20)]
        public string VendorType { get; set; } = string.Empty;

        [Required]
        [MaxLength(100)]
        public string VendorName { get; set; } = string.Empty;

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        [Required]
        [MaxLength(20)]
        public string Status { get; set; } = "OPEN";

        public byte[]? PdfData { get; set; }

        [MaxLength(200)]
        public string? PdfFileName { get; set; }

        public string? Notes { get; set; }

        public virtual ICollection<OutboundPurchaseOrderLine> Lines { get; set; }
            = new List<OutboundPurchaseOrderLine>();
    }
}
