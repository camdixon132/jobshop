namespace CncJobShop.Web.Services
{
    public record TabInfo(
        Guid Id,
        string Title,
        string Icon,
        Type ComponentType,
        Dictionary<string, object>? Parameters = null,
        bool IsCloseable = true);

    public class TabManager
    {
        public List<TabInfo> OpenTabs { get; } = new();
        public int ActiveTabIndex { get; private set; }
        public event Action? OnStateChanged;

        public void OpenTab(string title, string icon, Type componentType,
            Dictionary<string, object>? parameters = null, bool isCloseable = true,
            bool singleton = true)
        {
            if (singleton)
            {
                var existing = OpenTabs.FindIndex(t => t.ComponentType == componentType);
                if (existing >= 0)
                {
                    ActiveTabIndex = existing;
                    NotifyStateChanged();
                    return;
                }
            }

            var tab = new TabInfo(Guid.NewGuid(), title, icon, componentType, parameters, isCloseable);
            OpenTabs.Add(tab);
            ActiveTabIndex = OpenTabs.Count - 1;
            NotifyStateChanged();
        }

        public void CloseTab(Guid tabId)
        {
            var index = OpenTabs.FindIndex(t => t.Id == tabId);
            if (index < 0) return;

            OpenTabs.RemoveAt(index);

            if (OpenTabs.Count == 0)
            {
                ActiveTabIndex = 0;
            }
            else if (ActiveTabIndex >= OpenTabs.Count)
            {
                ActiveTabIndex = OpenTabs.Count - 1;
            }
            else if (ActiveTabIndex > index)
            {
                ActiveTabIndex--;
            }

            NotifyStateChanged();
        }

        public void ActivateTab(int index)
        {
            if (index >= 0 && index < OpenTabs.Count)
            {
                ActiveTabIndex = index;
                NotifyStateChanged();
            }
        }

        public void ActivateTab(Guid tabId)
        {
            var index = OpenTabs.FindIndex(t => t.Id == tabId);
            if (index >= 0)
                ActivateTab(index);
        }

        public TabInfo? ActiveTab =>
            OpenTabs.Count > 0 && ActiveTabIndex < OpenTabs.Count
                ? OpenTabs[ActiveTabIndex]
                : null;

        public bool IsActiveComponentType(Type componentType) =>
            ActiveTab?.ComponentType == componentType;

        private void NotifyStateChanged() => OnStateChanged?.Invoke();
    }
}
