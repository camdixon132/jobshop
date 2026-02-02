using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public class MasterToolDocument
    {
        [Key]
        public int Id { get; set; }

        public int MasterToolId { get; set; }

        [Required]
        [MaxLength(255)]
        public string FileName { get; set; } = string.Empty;

        [Required]
        [MaxLength(1000)]
        public string FilePath { get; set; } = string.Empty;

        [MaxLength(50)]
        public string DocumentType { get; set; } = "Other";

        [MaxLength(500)]
        public string? Description { get; set; }

        public DateTime UploadDate { get; set; } = DateTime.UtcNow;

        // Navigation
        public virtual MasterTool MasterTool { get; set; } = null!;
    }
}
