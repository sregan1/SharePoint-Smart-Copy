using System.Net.Http;

namespace SharePointSmartCopy.Services;

// A hook for the live test harness (Tools/AppHarness): it can make chosen requests fail (a timeout, a 429) to check how the app
// handles them. Null in the app itself, where each request pays one read of this field.
public static class TestHooks
{
    // Returns a response to use instead of sending the request, or null to send it normally. May throw (for example a
    // TaskCanceledException to look like a timeout).
    public static Func<HttpRequestMessage, HttpResponseMessage?>? Intercept;

    // Called with every request and the answer it got (the harness counts throttles per area with it).
    public static Action<HttpRequestMessage, HttpResponseMessage>? Observe;

    // Lets the test tools keep their sign-in between runs: called with each new sign-in cache so it can be saved and reloaded.
    // Null in the app itself, which keeps its sign-in in memory only.
    public static Action<Microsoft.Identity.Client.ITokenCache>? ConfigureTokenCache;

    internal sealed class InterceptHandler(HttpMessageHandler inner) : DelegatingHandler(inner)
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = Intercept?.Invoke(request) ?? await base.SendAsync(request, cancellationToken);
            Observe?.Invoke(request, response);
            return response;
        }
    }
}
