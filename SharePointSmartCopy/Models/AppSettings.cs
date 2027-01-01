using SharePointSmartCopy.Localization;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using CommunityToolkit.Mvvm.ComponentModel;

namespace SharePointSmartCopy.Models;

public partial class AzureRegistration : ObservableObject
{
    [ObservableProperty] private string _name = string.Empty;
    [ObservableProperty] private string _clientId = string.Empty;
    [ObservableProperty] private string _tenantId = string.Empty;

    // Unattended sign-in as the APP (no user): the thumbprint of a certificate in the Windows certificate store (Current User or Local Machine,
    // "Personal") whose public key is uploaded to this app registration, which then needs APPLICATION permissions (not delegated ones). Empty =
    // the usual sign-in as a person. See AuthService.
    [ObservableProperty] private string _certificateThumbprint = string.Empty;

    // Optional client secret, used only by the Teams tool's message import (Microsoft allows that API as application-only).
    // Stored encrypted for the current Windows user (DPAPI), never as text; it cannot be decrypted on another PC or account.
    public string ProtectedClientSecret { get; set; } = string.Empty;

    [JsonIgnore]
    public bool HasClientSecret => ProtectedClientSecret.Length > 0;

    public void SetClientSecret(string? secret)
    {
        secret = secret?.Trim();   // a pasted secret often carries a trailing space or line break, which Entra rejects
        ProtectedClientSecret = string.IsNullOrEmpty(secret)
            ? string.Empty
            : Convert.ToBase64String(System.Security.Cryptography.ProtectedData.Protect(
                System.Text.Encoding.UTF8.GetBytes(secret), null, System.Security.Cryptography.DataProtectionScope.CurrentUser));
    }

    // Null when there is none or it cannot be decrypted (copied from another account or PC): the user re-enters it.
    public string? GetClientSecret()
    {
        if (ProtectedClientSecret.Length == 0) return null;
        try
        {
            return System.Text.Encoding.UTF8.GetString(System.Security.Cryptography.ProtectedData.Unprotect(
                Convert.FromBase64String(ProtectedClientSecret), null, System.Security.Cryptography.DataProtectionScope.CurrentUser));
        }
        catch (Exception ex) when (ex is System.Security.Cryptography.CryptographicException or FormatException) { return null; }
    }

    [JsonIgnore]
    public string DisplayName => string.IsNullOrWhiteSpace(Name) ? Loc.T("VM_Unnamed") : Name;
    public override string ToString() => DisplayName;   // what a screen reader calls the row
}

public enum CopyMode { MigrationApi, EnhancedRest }

// What to do when a file already exists at the target:
// Skip — leave it; Overwrite — always replace; IfNewer — replace only when the
// source was modified more recently (incremental re-copy for staged cutovers);
// KeepBoth — copy the incoming file under a new name ("name (1).ext") and leave the existing one alone.
public enum OverwriteMode { Skip, Overwrite, IfNewer, KeepBoth }

// Version history for list ITEMS (files follow CopyVersions/CopyAllVersions/MaxVersions):
// SameAsFiles — follow the file version options; All — every version; Off — current values only.

public enum AppTheme { System, Light, Dark }

// SingleTenant: source and target share one sign-in (the original behavior).
// MultiTenant: source and target each sign in with their own app registration and account.
public enum ConnectionMode { SingleTenant, MultiTenant }

// One "this source identity is that target identity" mapping. Source is a user's email (or a group's
// name); Target is the matching email or group name in the other tenant.
public class IdentityPair
{
    public string Source { get; set; } = string.Empty;
    public string Target { get; set; } = string.Empty;
}

// Cross-tenant identity mapping (multi-tenant mode only). See IdentityMapper.
public class IdentityMappingSettings
{
    // user@SourceDomain is written to the target as user@TargetDomain unless a pair says otherwise.
    public string SourceDomain { get; set; } = string.Empty;
    public string TargetDomain { get; set; } = string.Empty;

    // Explicit pairs. They win over the domain swap and are the only way to remap groups (e.g. an Entra
    // group's name) and users whose names differ between tenants.
    public List<IdentityPair> Pairs { get; set; } = [];

    // LEGACY: an earlier build kept the pairs as "source,target" text lines. It is only ever READ — once,
    // by MigrateLegacyOverrides — and then cleared, so it is no longer written back (null is omitted).
    public string? Overrides { get; set; }

    // Converts the legacy text into Pairs (if there are no Pairs yet) and clears it. Idempotent.
    public void MigrateLegacyOverrides()
    {
        if (string.IsNullOrWhiteSpace(Overrides)) { Overrides = null; return; }
        if (Pairs.Count == 0)
        {
            foreach (var raw in Overrides.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
            {
                var line = raw.Trim();
                if (line.Length == 0 || line.StartsWith('#')) continue;
                var parts = line.Split([',', ';', '\t'], 2, StringSplitOptions.TrimEntries);
                if (parts.Length == 2 && parts[0].Length > 0 && parts[1].Length > 0)
                    Pairs.Add(new IdentityPair { Source = parts[0], Target = parts[1] });
            }
        }
        Overrides = null;
    }
}

public class AppSettings
{
    public List<AzureRegistration> Registrations { get; set; } = [];
    public int ActiveRegistrationIndex { get; set; } = 0;
    public ConnectionMode ConnectionMode { get; set; } = ConnectionMode.SingleTenant;
    // Multi-tenant only. The source side uses ActiveRegistrationIndex; the target side uses this.
    // Null (or out of range) means the target falls back to the active registration.
    public int? TargetRegistrationIndex { get; set; }
    public IdentityMappingSettings IdentityMapping { get; set; } = new();
    public string SourceUrl { get; set; } = string.Empty;
    public string TargetUrl { get; set; } = string.Empty;
    public CopyMode PreferredCopyMode    { get; set; } = CopyMode.MigrationApi;
    // Legacy two-state setting; superseded by OverwriteMode but kept so old
    // settings.json files migrate cleanly (see Load).
    public bool     OverwriteFiles       { get; set; } = false;
    public OverwriteMode? OverwriteMode  { get; set; }
    public bool     CopyVersions         { get; set; } = true;
    public bool     CopyAllVersions      { get; set; } = true;
    public int      MaxVersions          { get; set; } = 10;
    public int      MaxParallelCopies    { get; set; } = 8;
    public CopyScope Scope                { get; set; } = CopyScope.Files;
    public bool      CopyCustomColumns    { get; set; } = true;
    public bool      CopyLibraryContent   { get; set; } = true;
    public bool      RemapPageWebPartUrls { get; set; } = true;
    public bool      PreserveMetadata     { get; set; } = true;
    // When true (default), folder Created/Modified dates and Author/Editor are re-applied for EVERY
    // selected folder on every run — needed to repair folder metadata on an already-copied target
    // without re-transferring files, but it costs a per-folder Graph fetch that does not shrink with
    // the skip rate. When false, only folders that actually receive a copied file this run are dated,
    // so repeated "mostly skipped" incremental runs skip that whole phase. Only has any effect while
    // PreserveMetadata is on. See MigrationJobService's folder-metadata fetch.
    public bool      ReapplyFolderMetadataEveryRun { get; set; } = true;
    // Keep a published file at its version label (1.0) when the copy writes the original Editor/Modified: minor versions are turned off on
    // the target library for that one write. See SharePointService.VersionLabels.
    public bool      KeepVersionLabels    { get; set; } = true;
    // Repair names and paths SharePoint would refuse at the destination (spaces at the ends, a trailing period, illegal characters,
    // reserved names, over-long names) instead of skipping those items. See NameSanitizer.
    public bool      AutoFixNames         { get; set; } = false;
    // Point links to copied content at the copy (Office files, list item hyperlink and rich-text columns). Opt-in. See LinkFixing.
    public bool      FixLinks             { get; set; } = false;
    // Site scope with Copy permissions: also copy the members of the site's groups, custom permission levels and site collection administrators
    // (SitePermissionSetupService). Off by default: it grants access.
    public bool      CopySiteGroupMembers { get; set; } = false;
    public bool      MatchSourcePermissions { get; set; } = false;
    // Site scope: also copy the site logo and hub association (SiteAppearanceService).
    public bool      CopySiteAppearance   { get; set; } = false;
    // Copy only what changed since the last run (Files scope): see DeltaState.
    public bool      IncrementalChanges   { get; set; } = false;
    public bool      CopyNavigation       { get; set; } = true;
    public bool      CopyLookupDependencies { get; set; } = true;
    public bool      CopyTermSets         { get; set; } = false;
    public bool      CopyViews { get; set; } = true;
    public bool      CopyListSettings { get; set; } = true;
    public bool      CopyContentTypes { get; set; } = true;
    public bool      CopyColumnRules { get; set; } = true;
    public bool      CopyTemplates { get; set; } = true;
    public bool      UpdateExistingStructure { get; set; } = false;
    public bool      CopySiteDefinitions { get; set; } = true;
    public bool      CopySiteSettings { get; set; } = true;
    public bool      CopyPermissions      { get; set; } = false;
    public AppTheme  Theme                { get; set; } = AppTheme.System;
    // UI language code (e.g. "de-DE"); empty = follow the Windows display language. Applied at next launch.
    public string    Language             { get; set; } = string.Empty;

    // Deep verify: opt-in, off by default — see SharePointSmartCopy/Docs/DEEP-VERIFY-PLAN.md.
    // The checkbox in each Verify UI is seeded from this value and persists the user's last choice,
    // but the LIVE checkbox state (not a re-read of this setting) is what gates any given run.
    // No candidate-count cap or time budget — a run always deep-verifies every candidate (removed
    // 2026-07-10 at the user's request; a per-file size cap still exists in
    // VerificationReportService to avoid downloading pathologically large single files).
    public bool DeepVerifyOfficeFiles    { get; set; } = false;

    // Prefixes default report filenames with "{SourceSite}-{TargetSite}-", e.g.
    // "Marketing-Archive-CopyReport_Files_....csv" — see SiteUrlHelper.
    public bool PrefixReportFilenamesWithSiteNames { get; set; } = true;
    // Keep the Microsoft sign-in between runs (encrypted for this Windows account) so a scheduled job can sign in without a browser. See TokenCacheStore.
    public bool RememberSignIn { get; set; } = false;

    // What is kept on this PC (0 = no limit), and a second folder for the audit log (see AuditLog; empty = this PC only).
    public int    ReportsToKeep  { get; set; } = 50;
    public int    LogDaysToKeep  { get; set; } = 60;
    public int    LogFilesToKeep { get; set; } = 200;
    public string AuditFolder    { get; set; } = string.Empty;

    // Hands the values above to the services that use them: at startup and when Settings are saved.
    public void ApplyRetention()
    {
        Services.ReportHistoryService.Keep         = Math.Max(0, ReportsToKeep);
        Services.DiagnosticsLog.KeepDays           = Math.Clamp(LogDaysToKeep, 0, 36500);
        Services.DiagnosticsLog.KeepFiles          = Math.Max(0, LogFilesToKeep);
        Services.AuditLog.FolderFromSettings       = AuditFolder ?? string.Empty;
    }

    private static readonly JsonSerializerOptions _jsonOptions = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Converters = { new JsonStringEnumConverter() }
    };

    // SPSC_SETTINGS_DIR redirects the file (a check of the windows uses it, so the real settings are never touched). Unset in normal use.
    private static readonly string SettingsPath = Path.Combine(
        Environment.GetEnvironmentVariable("SPSC_SETTINGS_DIR") is { Length: > 0 } overrideDir
            ? overrideDir
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SharePointSmartCopy"),
        "settings.json");

    public static AppSettings Load()
    {
        try
        {
            if (File.Exists(SettingsPath))
            {
                var json = File.ReadAllText(SettingsPath);
                var settings = JsonSerializer.Deserialize<AppSettings>(json, _jsonOptions) ?? new AppSettings();
                // Migrate pre-OverwriteMode settings from the legacy bool.
                settings.OverwriteMode ??= settings.OverwriteFiles
                    ? Models.OverwriteMode.Overwrite
                    : Models.OverwriteMode.Skip;
                // Older builds stored identity pairs as text — convert them to the structured form.
                settings.IdentityMapping ??= new IdentityMappingSettings();
                settings.IdentityMapping.MigrateLegacyOverrides();
                return settings;
            }
        }
        catch
        {
            // Preserve the corrupt file before falling back to defaults: the next Save() would
            // otherwise overwrite the evidence and the user's registrations would be lost with
            // no way to recover them by hand.
            try { File.Copy(SettingsPath, SettingsPath + ".corrupt", overwrite: true); } catch { }
        }
        return new AppSettings();
    }

    // Set for a run without a window: a saved job applies its own sites, registrations and options, which must not become the window's.
    public static bool ReadOnly { get; set; }

    public void Save()
    {
        if (ReadOnly) return;
        Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
        // Write-then-move so a crash mid-write can't corrupt the settings file
        // (Load silently resets to defaults on corrupt JSON, losing all registrations).
        // A second window of the app can save at the same moment: each writes a file of its own, and a busy settings file is tried again.
        var tempPath = $"{SettingsPath}.{Environment.ProcessId}.tmp";
        File.WriteAllText(tempPath, JsonSerializer.Serialize(this, _jsonOptions));
        for (var attempt = 1; ; attempt++)
        {
            try { File.Move(tempPath, SettingsPath, overwrite: true); return; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 8) { Thread.Sleep(40 * attempt); }
            catch { try { File.Delete(tempPath); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { } throw; }
        }
    }

    public AzureRegistration? ActiveRegistration =>
        Registrations.Count > 0
        && ActiveRegistrationIndex >= 0
        && ActiveRegistrationIndex < Registrations.Count
            ? Registrations[ActiveRegistrationIndex]
            : null;

    public AzureRegistration? TargetRegistration =>
        TargetRegistrationIndex is { } i && i >= 0 && i < Registrations.Count
            ? Registrations[i]
            : ActiveRegistration;

    // The registration a saved job was set up with, by what identifies it (its position in the list can change). -1 when it is gone.
    public int IndexOfRegistration(SavedJobRegistration wanted)
    {
        bool SameApp(AzureRegistration r) => r.ClientId.Trim().Equals(wanted.ClientId.Trim(), StringComparison.OrdinalIgnoreCase)
                                             && r.TenantId.Trim().Equals(wanted.TenantId.Trim(), StringComparison.OrdinalIgnoreCase);
        var exact = Registrations.FindIndex(r => SameApp(r) && r.Name == wanted.Name);   // the same app can be listed twice, with and without a certificate
        return exact >= 0 ? exact : Registrations.FindIndex(SameApp);
    }

    public bool IsConfigured => !string.IsNullOrWhiteSpace(ActiveRegistration?.ClientId);
}
