using Microsoft.Win32;
using SharePointSmartCopy.Localization;

namespace SharePointSmartCopy.Services;

// Limits an administrator sets for every user of a PC, with Group Policy or Intune, in the registry key
// SOFTWARE\Policies\SharePointSmartCopy (HKEY_LOCAL_MACHINE first, then HKEY_CURRENT_USER; users cannot write to either):
//   AllowedClientIds     text or multi-text: only these app registrations can sign in
//   AllowedTenants       text or multi-text: only sites of these tenants ("contoso" or "contoso.sharepoint.com")
//   BlockOverwrite       1 = "Overwrite" cannot be chosen
//   BlockPermissionCopy  1 = permissions cannot be copied
//   AuditFolder          text: every run is also written to the audit log in this folder
// They hold in the window and in scheduled runs. Read once per start.
public sealed class AdminPolicy
{
    public const string KeyPath = @"SOFTWARE\Policies\SharePointSmartCopy";

    public static AdminPolicy Current { get; internal set; } = Load(Registry.LocalMachine, Registry.CurrentUser);

    public IReadOnlyList<string> AllowedClientIds { get; init; } = [];
    public IReadOnlyList<string> AllowedTenants { get; init; } = [];
    public bool BlockOverwrite { get; init; }
    public bool BlockPermissionCopy { get; init; }
    public string AuditFolder { get; init; } = string.Empty;

    internal static AdminPolicy Load(params RegistryKey[] roots)
    {
        var keys = roots.Select(r => r.OpenSubKey(KeyPath)).OfType<RegistryKey>().ToList();
        try
        {
            object? Read(string name) => keys.Select(k => k.GetValue(name)).FirstOrDefault(v => v != null);
            List<string> List(string name) => (Read(name) switch
            {
                string[] many => many,
                string one    => one.Split([';', ',', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries),
                _             => Array.Empty<string>(),
            }).Select(v => v.Trim()).Where(v => v.Length > 0).ToList();
            bool Flag(string name) => Read(name) switch { int n => n != 0, long n => n != 0, string s => s.Trim() is not ("" or "0"), _ => false };
            return new AdminPolicy
            {
                AllowedClientIds    = List("AllowedClientIds"),
                AllowedTenants      = List("AllowedTenants").Select(TenantName).ToList(),
                BlockOverwrite      = Flag("BlockOverwrite"),
                BlockPermissionCopy = Flag("BlockPermissionCopy"),
                AuditFolder         = (Read("AuditFolder") as string)?.Trim() ?? string.Empty,
            };
        }
        finally { foreach (var key in keys) key.Dispose(); }
    }

    // "contoso" from contoso, contoso.sharepoint.com, contoso-my.sharepoint.com or a full address.
    internal static string TenantName(string text)
    {
        var host = Uri.TryCreate(text.Trim(), UriKind.Absolute, out var u) && u.Host.Length > 0 ? u.Host : text.Trim().Split('/')[0];
        var name = host.Split('.')[0].ToLowerInvariant();
        return name.EndsWith("-my", StringComparison.Ordinal) ? name[..^3] : name;
    }

    public bool LimitsTenants => AllowedTenants.Count > 0;
    public bool AllowsTenant(string tenantOrAddress) => !LimitsTenants || AllowedTenants.Contains(TenantName(tenantOrAddress));
    public bool AllowsClient(string clientId) => AllowedClientIds.Count == 0 || AllowedClientIds.Contains(clientId.Trim(), StringComparer.OrdinalIgnoreCase);

    // Why a run with these choices is not allowed; null when it is.
    public string? Problem(bool overwrites, bool copiesPermissions)
    {
        var problems = new List<string>();
        if (overwrites && BlockOverwrite) problems.Add(Loc.T("Policy_OverwriteBlocked"));
        if (copiesPermissions && BlockPermissionCopy) problems.Add(Loc.T("Policy_PermissionsBlocked"));
        return problems.Count == 0 ? null : string.Join(" ", problems);
    }

    public static string TenantBlockedText(string tenantOrAddress) => Loc.T("Policy_TenantBlocked", TenantName(tenantOrAddress));
}
