using SharePointSmartCopy.Localization;
using Microsoft.Graph;
using Microsoft.Graph.Models;

namespace SharePointSmartCopy.Services;

// Partial class SharePointService: finding the sites of a tenant (for the multi-site picker).
public partial class SharePointService
{
    // The sites to offer for a multi-site run, on one SharePoint host (a tenant): what Graph search returns for the signed-in user, the
    // sites the user follows, and the subsites of the connected site. Search is not exhaustive (it misses sites the user cannot see or
    // that are not indexed), which is why a site can also be added by its URL. OneDrive sites live on a different host ("-my"), so
    // filtering by host leaves them out. Each source is tried on its own: Problems says which one failed and why, instead of the
    // list silently coming back short.
    public async Task<(List<(string Title, string Url)> Sites, List<string> Problems)> FindSitesAsync(
        string host, string connectedSiteId, CancellationToken ct = default)
    {
        var result = new List<(string Title, string Url)>();
        var problems = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(Site s)
        {
            if (string.IsNullOrEmpty(s.WebUrl) || !Uri.TryCreate(s.WebUrl, UriKind.Absolute, out var u)) return;
            if (!u.Host.Equals(host, StringComparison.OrdinalIgnoreCase)) return;
            var url = u.GetLeftPart(UriPartial.Path).TrimEnd('/');
            if (seen.Add(url)) result.Add((string.IsNullOrWhiteSpace(s.DisplayName) ? s.Name ?? url : s.DisplayName!, url));
        }

        try
        {
            var page = await Graph.Sites.GetAsync(cfg => cfg.QueryParameters.Search = "*", ct);
            while (page != null)
            {
                foreach (var s in page.Value ?? []) Add(s);
                if (page.OdataNextLink == null) break;
                ct.ThrowIfCancellationRequested();
                page = await Graph.Sites.WithUrl(page.OdataNextLink).GetAsync(cancellationToken: ct);
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { problems.Add(Loc.T("Svc_Sites_ProblemSearch", ex.Message)); }

        try
        {
            var followed = await Graph.Me.FollowedSites.GetAsync(cancellationToken: ct);
            foreach (var s in followed?.Value ?? []) Add(s);
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) { problems.Add(Loc.T("Svc_Sites_ProblemFollowed", ex.Message)); }

        if (!string.IsNullOrEmpty(connectedSiteId))
        {
            try
            {
                var subs = await Graph.Sites[connectedSiteId].Sites.GetAsync(cancellationToken: ct);
                while (subs != null)
                {
                    foreach (var s in subs.Value ?? []) Add(s);
                    if (subs.OdataNextLink == null) break;
                    subs = await Graph.Sites[connectedSiteId].Sites.WithUrl(subs.OdataNextLink).GetAsync(cancellationToken: ct);
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex) { problems.Add(Loc.T("Svc_Sites_ProblemSubsites", ex.Message)); }
        }
        return (result.OrderBy(r => r.Title, StringComparer.CurrentCultureIgnoreCase).ToList(), problems);
    }
}
