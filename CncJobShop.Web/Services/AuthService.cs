using System.Security.Cryptography;
using CncJobShop.Domain.Entities;
using CncJobShop.Infrastructure.Data;
using Microsoft.AspNetCore.Components.Server.ProtectedBrowserStorage;
using Microsoft.EntityFrameworkCore;

namespace CncJobShop.Web.Services
{
    public class AuthService
    {
        private readonly ApplicationDbContext _db;
        private readonly ProtectedSessionStorage _sessionStorage;
        private const string UserSessionKey = "CurrentUserId";

        public AuthService(ApplicationDbContext db, ProtectedSessionStorage sessionStorage)
        {
            _db = db;
            _sessionStorage = sessionStorage;
        }

        public async Task<(bool Success, string Message, User? User)> LoginAsync(string email, string password)
        {
            var user = await _db.Users.FirstOrDefaultAsync(u =>
                u.Email.ToLower() == email.ToLower() && u.IsActive);

            if (user == null)
            {
                return (false, "Invalid email or password.", null);
            }

            if (!VerifyPassword(password, user.PasswordHash))
            {
                return (false, "Invalid email or password.", null);
            }

            // Update last login date
            user.LastLoginDate = DateTime.UtcNow;
            await _db.SaveChangesAsync();

            // Store user ID in session (may fail during prerendering)
            try
            {
                await _sessionStorage.SetAsync(UserSessionKey, user.Id);
            }
            catch
            {
                // Session storage not available, will rely on UserStateService
            }

            return (true, "Login successful.", user);
        }

        public async Task LogoutAsync()
        {
            try
            {
                await _sessionStorage.DeleteAsync(UserSessionKey);
            }
            catch
            {
                // Session storage not available
            }
        }

        public async Task<User?> GetCurrentUserAsync()
        {
            try
            {
                var result = await _sessionStorage.GetAsync<int>(UserSessionKey);
                if (result.Success && result.Value > 0)
                {
                    return await _db.Users.FirstOrDefaultAsync(u => u.Id == result.Value && u.IsActive);
                }
            }
            catch
            {
                // Session storage may throw during prerendering
            }
            return null;
        }

        public async Task<bool> IsAuthenticatedAsync()
        {
            var user = await GetCurrentUserAsync();
            return user != null;
        }

        public async Task<User?> CreateUserAsync(string firstName, string lastName, string email,
            string password, AuthorizationLevel level = AuthorizationLevel.ADMIN)
        {
            // Check if email already exists
            var existing = await _db.Users.FirstOrDefaultAsync(u => u.Email.ToLower() == email.ToLower());
            if (existing != null)
            {
                return null;
            }

            var user = new User
            {
                FirstName = firstName,
                LastName = lastName,
                Email = email,
                PasswordHash = HashPassword(password),
                AuthorizationLevel = level,
                IsActive = true,
                CreatedDate = DateTime.UtcNow
            };

            _db.Users.Add(user);
            await _db.SaveChangesAsync();

            return user;
        }

        public async Task<bool> ChangePasswordAsync(int userId, string currentPassword, string newPassword)
        {
            var user = await _db.Users.FindAsync(userId);
            if (user == null) return false;

            if (!VerifyPassword(currentPassword, user.PasswordHash))
            {
                return false;
            }

            user.PasswordHash = HashPassword(newPassword);
            await _db.SaveChangesAsync();
            return true;
        }

        public async Task<bool> ResetPasswordAsync(int userId, string newPassword)
        {
            var user = await _db.Users.FindAsync(userId);
            if (user == null) return false;

            user.PasswordHash = HashPassword(newPassword);
            await _db.SaveChangesAsync();
            return true;
        }

        private static string HashPassword(string password)
        {
            // Use PBKDF2 with SHA256
            byte[] salt = RandomNumberGenerator.GetBytes(16);
            byte[] hash = Rfc2898DeriveBytes.Pbkdf2(password, salt, 100000, HashAlgorithmName.SHA256, 32);

            // Combine salt and hash
            byte[] combined = new byte[48];
            Buffer.BlockCopy(salt, 0, combined, 0, 16);
            Buffer.BlockCopy(hash, 0, combined, 16, 32);

            return Convert.ToBase64String(combined);
        }

        private static bool VerifyPassword(string password, string storedHash)
        {
            try
            {
                byte[] combined = Convert.FromBase64String(storedHash);
                if (combined.Length != 48) return false;

                byte[] salt = new byte[16];
                byte[] storedHashBytes = new byte[32];
                Buffer.BlockCopy(combined, 0, salt, 0, 16);
                Buffer.BlockCopy(combined, 16, storedHashBytes, 0, 32);

                byte[] computedHash = Rfc2898DeriveBytes.Pbkdf2(password, salt, 100000, HashAlgorithmName.SHA256, 32);

                return CryptographicOperations.FixedTimeEquals(computedHash, storedHashBytes);
            }
            catch
            {
                return false;
            }
        }
    }
}
