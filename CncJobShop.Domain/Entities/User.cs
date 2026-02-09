using System.ComponentModel.DataAnnotations;

namespace CncJobShop.Domain.Entities
{
    public enum AuthorizationLevel
    {
        ADMIN = 100
    }

    public class User
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(50)]
        public string FirstName { get; set; } = string.Empty;

        [Required]
        [MaxLength(50)]
        public string LastName { get; set; } = string.Empty;

        [Required]
        [MaxLength(100)]
        public string Email { get; set; } = string.Empty;

        [Required]
        public string PasswordHash { get; set; } = string.Empty;

        public AuthorizationLevel AuthorizationLevel { get; set; } = AuthorizationLevel.ADMIN;

        public bool IsActive { get; set; } = true;

        public DateTime CreatedDate { get; set; } = DateTime.UtcNow;

        public DateTime? LastLoginDate { get; set; }

        // Helper to get display name like "I. Johnson"
        public string DisplayName => $"{FirstName[0]}. {LastName}";

        // Helper to get full name
        public string FullName => $"{FirstName} {LastName}";
    }
}
