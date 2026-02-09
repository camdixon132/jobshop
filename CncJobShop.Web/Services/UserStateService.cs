using CncJobShop.Domain.Entities;

namespace CncJobShop.Web.Services
{
    public class UserStateService
    {
        public User? CurrentUser { get; private set; }

        public event Action? OnChange;

        public void SetUser(User? user)
        {
            CurrentUser = user;
            NotifyStateChanged();
        }

        public bool IsAuthenticated => CurrentUser != null;

        public string? DisplayName => CurrentUser?.DisplayName;

        public AuthorizationLevel? AuthLevel => CurrentUser?.AuthorizationLevel;

        private void NotifyStateChanged() => OnChange?.Invoke();
    }
}
