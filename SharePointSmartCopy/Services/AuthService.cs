using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using SharePointSmartCopy.Localization;
using Microsoft.Identity.Client;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// A sign-in window would be needed, but this run must not show one (see AuthService.AllowPrompts).
public sealed class SignInRequiredException() : InvalidOperationException(Loc.T("Svc_Auth_SignInRequired"));

public class AuthService
{
    // False for a run nobody is watching (HeadlessRunner): a sign-in window would wait forever, so whatever needs one fails with a clear message.
    public static bool AllowPrompts { get; set; } = true;

    private static void ThrowIfPromptsOff() { if (!AllowPrompts) throw new SignInRequiredException(); }

    // Signs in to work with a site of this tenant ("contoso" for contoso.sharepoint.com). With "Remember sign-in" on, the account used for that
    // tenant last time is reused without asking. It is looked up per tenant because one remembered cache can hold both sides' accounts (source and
    // target on the same app registration), and taking the first one could sign in to the target as the source's user.
    public async Task SignInForTenantAsync(string tenant, CancellationToken ct = default)
    {
        // said before a sign-in window opens; the token itself is checked too (AllowedAsync)
        if (tenant.Length > 0 && !AdminPolicy.Current.AllowsTenant(tenant)) throw new InvalidOperationException(AdminPolicy.TenantBlockedText(tenant));
        if (!IsAuthenticated && _app != null && TokenCacheStore.FindAccount(_clientId, _tenantIdForCache, tenant) is { } remembered)
        {
            _pinnedAccountId = remembered;
            await GetAccessTokenAsync(cancellationToken: ct);
            return;
        }
        await GetAccessTokenAsync(forceInteractive: !IsAuthenticated, cancellationToken: ct);
    }

    // Called once a site of the tenant answered with this sign-in, so the next start can reuse it. Does nothing unless "Remember sign-in" is on.
    public async Task RememberAccountForTenantAsync(string tenant)
    {
        if (!TokenCacheStore.Enabled || _app == null || _pinnedAccountId == null) return;
        await _app.GetAccountsAsync();   // reads the cache, which writes the file when the setting was turned on after signing in
        TokenCacheStore.RememberAccount(_clientId, _tenantIdForCache, tenant, _pinnedAccountId);
    }

    private IPublicClientApplication? _app;
    private AuthenticationResult? _authResult;

    // In-memory access-token cache keyed by scope-set. MSAL's own cache makes AcquireTokenSilent
    // a no-network call, but GetAccountsAsync + AcquireTokenSilent still do real work (cache
    // deserialization, account enumeration, internal locking) on EVERY call — and at 23k files ×
    // many requests/file under high parallelism that lock contention serializes the workers.
    // Returning a still-valid cached token collapses the hot path to a dictionary read.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, AuthenticationResult> _tokenCache = new();
    private static readonly TimeSpan TokenRefreshSkew = TimeSpan.FromMinutes(5);

    // Single-flight gate for the cache-miss path. Every Graph/REST request funnels through the
    // token getters; at the 5-minute expiry boundary dozens of workers used to miss the cache
    // simultaneously and each run its own GetAccountsAsync + AcquireTokenSilent — and if silent
    // refresh failed mid-job (CA policy, revoked session), each one fell through to
    // AcquireTokenInteractive, spawning multiple browser prompts and MSAL concurrent-interactive
    // exceptions. One refresher runs; the rest wait and pick up its cached result.
    private readonly SemaphoreSlim _refreshLock = new(1, 1);

    private bool TryGetCachedToken(string key, out string accessToken)
    {
        if (_tokenCache.TryGetValue(key, out var r) && r.ExpiresOn > DateTimeOffset.UtcNow + TokenRefreshSkew)
        {
            accessToken = r.AccessToken;
            return true;
        }
        accessToken = string.Empty;
        return false;
    }

    // The account that completed interactive sign-in. Silent acquisition is pinned to it so a second
    // account in the MSAL cache can never be picked by accident (matters once two tenants sign in).
    private string? _pinnedAccountId;

    // App-only mode (a certificate, no user): see Configure. The people-based features (Forms, Flows, the Teams import) do not work in it.
    private IConfidentialClientApplication? _cca;
    private string? _configError;
    private bool _appOnlyAuthenticated;
    public bool IsAppOnly => _cca != null;

    // The token for a resource when signing in as the app: always the resource's /.default (everything the app was granted, nothing per scope).
    private async Task<string> AppOnlyTokenAsync(string resourceDefaultScope, CancellationToken cancellationToken, bool forceRefresh = false)
    {
        if (_configError != null) throw new InvalidOperationException(_configError);
        if (!forceRefresh && TryGetCachedToken(resourceDefaultScope, out var fast)) return fast;
        var result = await AllowedAsync(await _cca!.AcquireTokenForClient([resourceDefaultScope]).WithForceRefresh(forceRefresh).ExecuteAsync(cancellationToken), cancellationToken);
        _tokenCache[resourceDefaultScope] = result;
        _appOnlyAuthenticated = true;
        return result.AccessToken;
    }

    private void ThrowIfAppOnly()
    {
        if (_configError != null) throw new InvalidOperationException(_configError);
        if (_cca != null) throw new NotSupportedException(Loc.T("Svc_Auth_AppOnlyNotSupported"));
    }
    private string _clientId = string.Empty;
    private string _tenantIdForCache = string.Empty;

    // The administrator can limit which tenants the app works with (AdminPolicy.AllowedTenants). Every token passes through here before it is
    // used: the tenant that issued it is asked once for its SharePoint address, whichever tool or site the sign-in was for.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, byte> _allowedTenantIds = new();
    private async Task<AuthenticationResult> AllowedAsync(AuthenticationResult result, CancellationToken cancellationToken)
    {
        var policy = AdminPolicy.Current;
        var tenantId = string.IsNullOrEmpty(result.TenantId) ? _tenantIdForCache : result.TenantId;
        if (!policy.LimitsTenants || _allowedTenantIds.ContainsKey(tenantId)) return result;
        string root;
        try
        {
            var graph = _cca != null
                ? await _cca.AcquireTokenForClient(["https://graph.microsoft.com/.default"]).ExecuteAsync(cancellationToken)
                : await _app!.AcquireTokenSilent(_scopes, result.Account).WithTenantId(tenantId).ExecuteAsync(cancellationToken);
            root = await ReadRootSiteUrlAsync(graph.AccessToken, cancellationToken);
        }
        catch (Exception ex) when (ex is not OperationCanceledException || !cancellationToken.IsCancellationRequested)
        {
            throw new InvalidOperationException(Loc.T("Policy_TenantUnknown", ex.Message), ex);
        }
        if (!policy.AllowsTenant(root)) throw new InvalidOperationException(AdminPolicy.TenantBlockedText(root));
        _allowedTenantIds[tenantId] = 0;
        return result;
    }

    private async Task<IAccount?> GetPinnedAccountAsync()
    {
        var accounts = (await _app!.GetAccountsAsync()).ToList();
        if (_pinnedAccountId != null)
            return accounts.FirstOrDefault(a => a.HomeAccountId.Identifier == _pinnedAccountId);
        return accounts.FirstOrDefault();
    }

    // The account the Forms tool's "Sign in again" chose. Forms tokens refresh from it, not from the pinned (SharePoint)
    // account, so a copy that runs long enough for a refresh keeps creating forms in the chosen account. Null = the pinned one.
    private string? _formsAccountId;
    private async Task<IAccount?> GetFormsAccountAsync()
    {
        if (_formsAccountId is null) return await GetPinnedAccountAsync();
        var accounts = (await _app!.GetAccountsAsync()).ToList();
        return accounts.FirstOrDefault(a => a.HomeAccountId.Identifier == _formsAccountId) ?? await GetPinnedAccountAsync();
    }

    private readonly string[] _scopes =
    [
        "Sites.ReadWrite.All",
        "Files.ReadWrite.All",
        "offline_access"
    ];

    public void Configure(AppSettings settings)
    {
        var reg = settings.ActiveRegistration;
        if (reg == null) return;
        Configure(reg);
    }

    public void Configure(AzureRegistration registration)
    {
        _cca = null;
        _configError = null;
        _appOnlyAuthenticated = false;
        _allowedTenantIds.Clear();
        if (!AdminPolicy.Current.AllowsClient(registration.ClientId))
        {
            _app = null;
            _authResult = null; _pinnedAccountId = null; _formsAccountId = null; FormsUserName = null; _tokenCache.Clear();
            _configError = Loc.T("Policy_ClientBlocked", registration.DisplayName);
            return;
        }
        if (!string.IsNullOrWhiteSpace(registration.CertificateThumbprint))
        {
            _app = null;
            _clientId = registration.ClientId;
            _tenantIdForCache = registration.TenantId ?? string.Empty;
            _authResult = null; _pinnedAccountId = null; _formsAccountId = null; FormsUserName = null; _tokenCache.Clear();
            var tenant = registration.TenantId?.Trim() ?? string.Empty;
            if (tenant.Length == 0 || tenant.Equals("common", StringComparison.OrdinalIgnoreCase) || tenant.Equals("organizations", StringComparison.OrdinalIgnoreCase))
                _configError = Loc.T("Svc_Auth_AppOnlyNeedsTenant");
            else if (CertificateCheck.Find(registration.CertificateThumbprint) is not { } certificate)
                _configError = Loc.T("Svc_Auth_CertNotFound", registration.CertificateThumbprint.Trim());
            else if (certificate.NotAfter <= DateTime.Now)
                _configError = Loc.T("Cert_Expired", registration.DisplayName, certificate.NotAfter.ToString("d"));
            else
            {
                try
                {
                    _cca = ConfidentialClientApplicationBuilder.Create(registration.ClientId)
                        .WithAuthority($"https://login.microsoftonline.com/{tenant}")
                        .WithCertificate(certificate)
                        .Build();
                }
                // A certificate installed without its private key, or a client or tenant id that is not valid: said when signing in. This runs
                // while the window is made, so throwing here would keep the app from starting at all.
                catch (Exception ex) when (ex is MsalException or ArgumentException) { _configError = ex.Message; }
            }
            return;
        }
        _app = PublicClientApplicationBuilder
            .Create(registration.ClientId)
            .WithAuthority($"https://login.microsoftonline.com/{(string.IsNullOrWhiteSpace(registration.TenantId) ? "common" : registration.TenantId)}")
            .WithRedirectUri("http://localhost")
            .Build();
        _clientId = registration.ClientId;
        _tenantIdForCache = registration.TenantId ?? string.Empty;
        TokenCacheStore.Attach(_app.UserTokenCache, registration.ClientId, _tenantIdForCache);
        TestHooks.ConfigureTokenCache?.Invoke(_app.UserTokenCache);
        _authResult = null;
        _pinnedAccountId = null;
        _formsAccountId = null;
        FormsUserName = null;
        _tokenCache.Clear();
    }

    public async Task<string> GetAccessTokenAsync(bool forceInteractive = false, CancellationToken cancellationToken = default)
    {
        if (_cca != null || _configError != null) return await AppOnlyTokenAsync("https://graph.microsoft.com/.default", cancellationToken, forceRefresh: forceInteractive);
        if (_app == null)
            throw new InvalidOperationException(Loc.T("Svc_Auth_NotConfiguredClientId"));

        var cacheKey = string.Join(' ', _scopes);
        if (!forceInteractive && TryGetCachedToken(cacheKey, out var fastToken))
            return fastToken;

        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            if (!forceInteractive)
            {
                // Re-check after acquiring: another waiter may have refreshed while we queued.
                if (TryGetCachedToken(cacheKey, out var cachedToken))
                    return cachedToken;

                var account = await GetPinnedAccountAsync();
                if (account != null)
                {
                    try
                    {
                        _authResult = await AllowedAsync(await _app.AcquireTokenSilent(_scopes, account).ExecuteAsync(cancellationToken), cancellationToken);
                        _tokenCache[cacheKey] = _authResult;
                        return _authResult.AccessToken;
                    }
                    catch (MsalUiRequiredException) { /* fall through to interactive */ }
                }
            }

            ThrowIfPromptsOff();
            _authResult = await AllowedAsync(await _app.AcquireTokenInteractive(_scopes)
                .WithPrompt(Prompt.SelectAccount)
                .ExecuteAsync(cancellationToken), cancellationToken);
            var signedIn = _authResult.Account?.HomeAccountId?.Identifier;
            // Another account: the tokens held for the other APIs (SharePoint, Power Automate, Dataverse, Forms) belong to the
            // previous one and would keep showing its tenant until they expire.
            if (signedIn != _pinnedAccountId) { _formsAccountId = null; FormsUserName = null; }
            _tokenCache.Clear();
            _pinnedAccountId = signedIn;
            _tokenCache[cacheKey] = _authResult;
            return _authResult.AccessToken;
        }
        finally { _refreshLock.Release(); }
    }

    // Returns a token scoped for the SharePoint REST API (audience = tenant.sharepoint.com).
    // The Graph token from GetAccessTokenAsync cannot be used for /_api/ endpoints.
    // spScope: SharePoint-specific permission name, e.g. "Sites.ReadWrite.All" or "AllSites.FullControl".
    // The Azure AD app must have the requested permission registered and admin-consented.
    public async Task<string> GetSharePointTokenAsync(string siteUrl, string spScope = "Sites.ReadWrite.All", CancellationToken cancellationToken = default, bool forceRefresh = false)
    {
        if (_cca != null || _configError != null) return await AppOnlyTokenAsync($"https://{new Uri(siteUrl.TrimEnd('/')).Host}/.default", cancellationToken, forceRefresh);
        if (_app == null)
            throw new InvalidOperationException(Loc.T("Svc_Auth_NotConfiguredSignIn"));

        var uri    = new Uri(siteUrl.TrimEnd('/'));
        // Always https: the scheme of a typed http:// address made every SharePoint call fail with AADSTS500011.
        var scopes = new[] { $"https://{uri.Host}/{spScope}" };
        var cacheKey = scopes[0];

        if (!forceRefresh && TryGetCachedToken(cacheKey, out var fastToken))
            return fastToken;

        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            // Re-check after acquiring: another waiter may have refreshed while we queued.
            if (!forceRefresh && TryGetCachedToken(cacheKey, out var cachedToken))
                return cachedToken;

            var account = await GetPinnedAccountAsync();
            if (account != null)
            {
                try
                {
                    var result = await AllowedAsync(await _app.AcquireTokenSilent(scopes, account)
                        .WithForceRefresh(forceRefresh)
                        .ExecuteAsync(cancellationToken), cancellationToken);
                    _tokenCache[cacheKey] = result;
                    return result.AccessToken;
                }
                catch (MsalUiRequiredException) { /* fall through to interactive */ }
            }

            ThrowIfPromptsOff();
            var authResult = await AllowedAsync(await _app.AcquireTokenInteractive(scopes)
                .WithPrompt(Prompt.SelectAccount)
                .ExecuteAsync(cancellationToken), cancellationToken);
            // Re-pin to whoever just signed in (same as the Graph path) so a stale or removed pinned
            // account can't make every later refresh fall back to an interactive prompt.
            _pinnedAccountId = authResult.Account?.HomeAccountId?.Identifier ?? _pinnedAccountId;
            _tokenCache[cacheKey] = authResult;
            return authResult.AccessToken;
        }
        finally { _refreshLock.Release(); }
    }

    // Token for the (unofficial) Microsoft Forms web API, audience forms.office.com. Delegated only: the
    // API rejects app-only tokens. The app registration needs the Microsoft Forms delegated permissions (Forms.Read and Responses.Read.All on the source, Forms.ReadWrite on the target)
    // consented; without it MSAL surfaces a consent error that
    // the Forms dialog translates for the user. Same single-flight / pinned-account behavior as the other
    // token getters; the access token is an encrypted JWE, so its claims can't be read client-side.
    private const string FormsScope = "https://forms.office.com/.default";

    // The account the Forms token was issued to (shown on the Forms target step); null until a token is acquired.
    public string? FormsUserName { get; private set; }

    public async Task<string> GetFormsTokenAsync(CancellationToken cancellationToken = default, bool forceRefresh = false)
    {
        ThrowIfAppOnly();
        if (_app == null)
            throw new InvalidOperationException(Loc.T("Svc_Auth_NotConfiguredSignIn"));

        var scopes   = new[] { FormsScope };
        var cacheKey = FormsScope;

        if (!forceRefresh && TryGetCachedToken(cacheKey, out var fastToken))
            return fastToken;

        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            if (!forceRefresh && TryGetCachedToken(cacheKey, out var cachedToken))
                return cachedToken;

            var account = await GetFormsAccountAsync();
            if (account != null)
            {
                try
                {
                    var result = await AllowedAsync(await _app.AcquireTokenSilent(scopes, account)
                        .WithForceRefresh(forceRefresh)
                        .ExecuteAsync(cancellationToken), cancellationToken);
                    _tokenCache[cacheKey] = result;
                    FormsUserName = result.Account?.Username ?? FormsUserName;
                    return result.AccessToken;
                }
                catch (MsalUiRequiredException) { /* fall through to interactive */ }
            }

            // Silent acquisition fails the first time (new resource = new consent). Reuse the account already
            // signed in so the user sees at most a consent screen, not the account picker again.
            ThrowIfPromptsOff();
            var interactive = _app.AcquireTokenInteractive(scopes);
            interactive = account != null
                ? interactive.WithAccount(account)
                : interactive.WithPrompt(Prompt.SelectAccount);
            var authResult = await AllowedAsync(await interactive.ExecuteAsync(cancellationToken), cancellationToken);
            // Pin only when nothing is pinned yet. Re-pinning here would let an account picked on this prompt
            // silently replace the one the SharePoint/Graph sign-in uses (the same AuthService in single-tenant mode).
            _pinnedAccountId ??= authResult.Account?.HomeAccountId?.Identifier;
            _tokenCache[cacheKey] = authResult;
            FormsUserName = authResult.Account?.Username ?? FormsUserName;
            return authResult.AccessToken;
        }
        finally { _refreshLock.Release(); }
    }

    // The Forms tool's "Sign in again": always opens the account picker (so another account can be chosen), replaces the
    // cached Forms token with the new account's, and remembers its name.
    public async Task<string> SignInFormsAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfAppOnly();
        if (_app == null)
            throw new InvalidOperationException(Loc.T("Svc_Auth_NotConfiguredSignIn"));
        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            _tokenCache.TryRemove(FormsScope, out _);
            ThrowIfPromptsOff();
            var result = await AllowedAsync(await _app.AcquireTokenInteractive(new[] { FormsScope })
                .WithPrompt(Prompt.SelectAccount)
                .ExecuteAsync(cancellationToken), cancellationToken);
            _pinnedAccountId ??= result.Account?.HomeAccountId?.Identifier;
            _formsAccountId = result.Account?.HomeAccountId?.Identifier;   // later Forms refreshes come from this account
            _tokenCache[FormsScope] = result;
            FormsUserName = result.Account?.Username ?? FormsUserName;
            return result.AccessToken;
        }
        finally { _refreshLock.Release(); }
    }

    // What a silent, no-prompt check found out about one API the app registration may or may not have been given.
    public enum ResourceAccess
    {
        Ready,               // a token was issued silently: the permission is added and consented
        NeedsConsent,        // the permission is on the registration but this user has not consented yet (first use prompts)
        NotInRegistration,   // Entra says the registration does not list this API at all: the tool cannot work until it is added
        Unknown,             // not signed in, offline, or an error that says nothing about the permission
    }

    // Checks the Microsoft Forms permission without ever showing UI. Only NotInRegistration is a definite "this can't
    // work"; NeedsConsent is normal before first use (the tool's first click shows the consent screen), so callers must
    // not block on it.
    public Task<ResourceAccess> ProbeFormsAccessAsync(CancellationToken cancellationToken = default) =>
        ProbeResourceAccessAsync([FormsScope], cancellationToken);

    // Same check for the Power Automate live-copy APIs (Flow service and PowerApps service).
    public async Task<ResourceAccess> ProbeFlowAccessAsync(CancellationToken cancellationToken = default)
    {
        var flow = await ProbeResourceAccessAsync([FlowScope], cancellationToken);
        var apps = await ProbeResourceAccessAsync([PowerAppsScope], cancellationToken);
        return flow == ResourceAccess.NotInRegistration || apps == ResourceAccess.NotInRegistration
            ? ResourceAccess.NotInRegistration
            : flow == ResourceAccess.Ready && apps == ResourceAccess.Ready ? ResourceAccess.Ready : flow;
    }

    // The delegated Microsoft Graph permissions actually granted to this app for the signed-in user, read from the "scp"
    // claim of a silent token for Graph's .default scope (which carries everything consented, nothing more). Null when it
    // cannot be told (not signed in, offline, an error): callers must then leave the tool enabled. Never shows UI.
    // Entra gives no "not on the registration" answer for a Graph scope (it asks for consent instead), so this is how
    // a missing Graph permission is detected; it cannot tell "not added" from "added but not yet consented".
    // forceRefresh asks Entra for a NEW token instead of reusing the cached one (valid for about an hour and issued before a permission
    // was added or consented, so it would not list it yet).
    public async Task<HashSet<string>?> GetGrantedGraphScopesAsync(CancellationToken cancellationToken = default, bool forceRefresh = false)
    {
        if (_app == null || !IsAuthenticated) return null;
        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            var account = await GetPinnedAccountAsync();
            if (account == null) return null;
            var result = await _app.AcquireTokenSilent(["https://graph.microsoft.com/.default"], account).WithForceRefresh(forceRefresh).ExecuteAsync(cancellationToken);
            var parts = result.AccessToken.Split('.');
            if (parts.Length < 2) return null;
            var payload = parts[1].Replace('-', '+').Replace('_', '/');
            payload = payload.PadRight(payload.Length + (4 - payload.Length % 4) % 4, '=');
            using var doc = System.Text.Json.JsonDocument.Parse(Convert.FromBase64String(payload));
            if (!doc.RootElement.TryGetProperty("scp", out var scp) || scp.GetString() is not { } text) return null;
            return new HashSet<string>(text.Split(' ', StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);
        }
        catch (OperationCanceledException) { throw; }
        catch { return null; }
        finally { _refreshLock.Release(); }
    }

    private async Task<ResourceAccess> ProbeResourceAccessAsync(string[] scopes, CancellationToken cancellationToken)
    {
        if (_app == null || !IsAuthenticated) return ResourceAccess.Unknown;
        await _refreshLock.WaitAsync(cancellationToken);   // never overlap an interactive sign-in or refresh
        try
        {
            var account = await GetPinnedAccountAsync();
            if (account == null) return ResourceAccess.Unknown;
            await _app.AcquireTokenSilent(scopes, account).ExecuteAsync(cancellationToken);
            return ResourceAccess.Ready;
        }
        catch (MsalUiRequiredException) { return ResourceAccess.NeedsConsent; }   // subclass of MsalServiceException: keep first
        catch (MsalServiceException ex) when (
            ex.ErrorCode is "invalid_resource" or "invalid_scope" ||
            ex.Message.Contains("AADSTS650057", StringComparison.Ordinal) ||    // invalid resource: not in the requested permissions
            ex.Message.Contains("AADSTS70011", StringComparison.Ordinal) ||     // invalid scope
            ex.Message.Contains("AADSTS500011", StringComparison.Ordinal))      // resource principal not found in the tenant
        {
            return ResourceAccess.NotInRegistration;
        }
        catch (OperationCanceledException) { throw; }
        catch { return ResourceAccess.Unknown; }
        finally { _refreshLock.Release(); }
    }

    // Tokens for the Power Automate flow-copy feature. Each is a separate resource, so the app registration needs
    // the matching delegated permission consented: "Power Automate Service" (Flows.Read.All, Flows.Manage.All) for the
    // Flow management API, "PowerApps Service" (User) for connection listings, and "Dataverse" (user_impersonation)
    // for reading solution-aware flows. Without it MSAL throws MsalServiceException (AADSTS650057); callers translate it.
    private const string FlowScope = "https://service.flow.microsoft.com/.default";
    private const string PowerAppsScope = "https://service.powerapps.com/.default";

    public Task<string> GetFlowTokenAsync(CancellationToken cancellationToken = default, bool forceRefresh = false) =>
        GetResourceTokenAsync(FlowScope, cancellationToken, forceRefresh);

    public Task<string> GetPowerAppsTokenAsync(CancellationToken cancellationToken = default, bool forceRefresh = false) =>
        GetResourceTokenAsync(PowerAppsScope, cancellationToken, forceRefresh);

    // orgUrl is the environment's Dataverse API address, e.g. https://org123.api.crm.dynamics.com
    public Task<string> GetDataverseTokenAsync(string orgUrl, CancellationToken cancellationToken = default, bool forceRefresh = false) =>
        GetResourceTokenAsync(orgUrl.TrimEnd('/') + "/.default", cancellationToken, forceRefresh);

    // Same single-flight / pinned-account / silent-then-interactive behavior as GetFormsTokenAsync, for any resource scope.
    private async Task<string> GetResourceTokenAsync(string scope, CancellationToken cancellationToken, bool forceRefresh)
    {
        ThrowIfAppOnly();
        if (_app == null)
            throw new InvalidOperationException(Loc.T("Svc_Auth_NotConfiguredSignIn"));

        var scopes = new[] { scope };
        if (!forceRefresh && TryGetCachedToken(scope, out var fastToken))
            return fastToken;

        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            if (!forceRefresh && TryGetCachedToken(scope, out var cachedToken))
                return cachedToken;

            var account = await GetPinnedAccountAsync();
            if (account != null)
            {
                try
                {
                    var result = await AllowedAsync(await _app.AcquireTokenSilent(scopes, account)
                        .WithForceRefresh(forceRefresh)
                        .ExecuteAsync(cancellationToken), cancellationToken);
                    _tokenCache[scope] = result;
                    return result.AccessToken;
                }
                catch (MsalUiRequiredException) { /* fall through to interactive (first use of a resource shows consent) */ }
            }

            ThrowIfPromptsOff();
            var interactive = _app.AcquireTokenInteractive(scopes);
            interactive = account != null
                ? interactive.WithAccount(account)
                : interactive.WithPrompt(Prompt.SelectAccount);
            var authResult = await AllowedAsync(await interactive.ExecuteAsync(cancellationToken), cancellationToken);
            _pinnedAccountId ??= authResult.Account?.HomeAccountId?.Identifier;
            _tokenCache[scope] = authResult;
            return authResult.AccessToken;
        }
        finally { _refreshLock.Release(); }
    }

    // Token for Microsoft Graph with extra delegated scopes (e.g. "TermStore.ReadWrite.All") that the normal
    // sign-in does not request. Same single-flight / pinned-account behavior as the Forms token: the first call
    // may show a consent screen, later calls are silent. Throws MsalServiceException when the registration has
    // not been granted the permission; callers translate that for the user.
    public async Task<string> GetGraphTokenAsync(string[] extraScopes, CancellationToken cancellationToken = default, bool forceRefresh = false)
    {
        if (_cca != null || _configError != null) return await AppOnlyTokenAsync("https://graph.microsoft.com/.default", cancellationToken, forceRefresh);
        if (_app == null)
            throw new InvalidOperationException(Loc.T("Svc_Auth_NotConfiguredSignIn"));

        var scopes   = extraScopes.Select(s => s.StartsWith("http", StringComparison.OrdinalIgnoreCase) ? s : $"https://graph.microsoft.com/{s}").ToArray();
        var cacheKey = string.Join(' ', scopes);

        if (!forceRefresh && TryGetCachedToken(cacheKey, out var fastToken))
            return fastToken;

        await _refreshLock.WaitAsync(cancellationToken);
        try
        {
            if (!forceRefresh && TryGetCachedToken(cacheKey, out var cachedToken))
                return cachedToken;

            var account = await GetPinnedAccountAsync();
            if (account != null)
            {
                try
                {
                    var result = await AllowedAsync(await _app.AcquireTokenSilent(scopes, account)
                        .WithForceRefresh(forceRefresh)
                        .ExecuteAsync(cancellationToken), cancellationToken);
                    _tokenCache[cacheKey] = result;
                    return result.AccessToken;
                }
                catch (MsalUiRequiredException) { /* new scope = new consent: fall through to interactive */ }
            }

            ThrowIfPromptsOff();
            var interactive = _app.AcquireTokenInteractive(scopes);
            interactive = account != null
                ? interactive.WithAccount(account)
                : interactive.WithPrompt(Prompt.SelectAccount);
            var authResult = await AllowedAsync(await interactive.ExecuteAsync(cancellationToken), cancellationToken);
            _pinnedAccountId ??= authResult.Account?.HomeAccountId?.Identifier;
            _tokenCache[cacheKey] = authResult;
            return authResult.AccessToken;
        }
        finally { _refreshLock.Release(); }
    }

    public async Task SignOutAsync()
    {
        if (_cca != null) { _tokenCache.Clear(); _appOnlyAuthenticated = false; return; }
        if (_app == null) return;
        foreach (var account in await _app.GetAccountsAsync())
            await _app.RemoveAsync(account);
        _authResult = null;
        _pinnedAccountId = null;
        _formsAccountId = null;
        FormsUserName = null;
        _tokenCache.Clear();
        if (_clientId.Length > 0) TokenCacheStore.Delete(_clientId, _tenantIdForCache);   // a remembered sign-in goes with the sign-out
    }

    public bool IsAuthenticated => _authResult != null || _appOnlyAuthenticated;
    public bool IsConfigured => _app != null || _cca != null || _configError != null;
    public string? UserName => _authResult?.Account?.Username ?? (_cca != null ? Loc.T("Svc_Auth_AppOnlyName", _clientId) : null);

    // The tenant (directory) ID of the signed-in account, as reported by Microsoft Entra ID; null before sign-in. Used to
    // fill in the target tenant ID in the Flows tool.
    private static readonly HttpClient GraphHttp = new() { BaseAddress = new Uri("https://graph.microsoft.com/") };

    // The address of the signed-in tenant's root SharePoint site (for example https://fabrikam.sharepoint.com), read from
    // Microsoft Graph. This is how the Flows tool learns the new tenant's address from the target sign-in instead of asking
    // for it. Throws with the HTTP status when Graph refuses.
    public async Task<string> GetRootSiteUrlAsync(CancellationToken cancellationToken = default) =>
        await ReadRootSiteUrlAsync(await GetAccessTokenAsync(cancellationToken: cancellationToken), cancellationToken);

    private static async Task<string> ReadRootSiteUrlAsync(string token, CancellationToken cancellationToken)
    {
        using var req = new HttpRequestMessage(HttpMethod.Get, "v1.0/sites/root?$select=webUrl");
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var resp = await GraphHttp.SendAsync(req, cancellationToken);
        var body = await resp.Content.ReadAsStringAsync(cancellationToken);
        if (!resp.IsSuccessStatusCode)
            throw new HttpRequestException($"Could not read the tenant's SharePoint address ({(int)resp.StatusCode}). {(body.Length > 200 ? body[..200] : body)}", null, resp.StatusCode);
        using var doc = JsonDocument.Parse(body);
        var url = doc.RootElement.TryGetProperty("webUrl", out var w) ? w.GetString() : null;
        return string.IsNullOrWhiteSpace(url) ? throw new InvalidOperationException("Microsoft Graph returned no SharePoint address for this tenant.") : url.TrimEnd('/');
    }
    public string? TenantId =>
        _authResult?.TenantId is { Length: > 0 } t ? t
        : _tokenCache.Values.Select(r => r.TenantId).FirstOrDefault(id => !string.IsNullOrEmpty(id));
}
