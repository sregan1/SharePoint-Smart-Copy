using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// The certificates app registrations sign in with (see AzureRegistration.CertificateThumbprint): finding one, and warning before it expires.
public static class CertificateCheck
{
    public sealed record Expiring(string Registration, string Thumbprint, DateTime Expires)
    {
        public int DaysLeft => (int)Math.Floor((Expires - DateTime.Now).TotalDays);
        // The step the warning is at: 60, 30, 7 or 0 (expired).
        public int Step => Expires <= DateTime.Now ? 0 : DaysLeft < 7 ? 7 : DaysLeft < 30 ? 30 : 60;
        public string Text => Step == 0 ? Loc.T("Cert_Expired", Registration, Expires.ToString("d")) : Loc.T("Cert_Expires", Registration, Expires.ToString("d"), DaysLeft);
    }

    private static string Clean(string thumbprint) => new(thumbprint.Where(Uri.IsHexDigit).ToArray());   // a pasted thumbprint often carries spaces or an invisible mark

    public static X509Certificate2? Find(string thumbprint)
    {
        var wanted = Clean(thumbprint);
        if (wanted.Length == 0) return null;
        foreach (var location in new[] { StoreLocation.CurrentUser, StoreLocation.LocalMachine })
        {
            using var store = new X509Store(StoreName.My, location);
            try { store.Open(OpenFlags.ReadOnly); }
            catch (CryptographicException) { continue; }
            var hit = store.Certificates.Find(X509FindType.FindByThumbprint, wanted, validOnly: false);
            if (hit.Count > 0) return hit[0];
        }
        return null;
    }

    // The registrations whose certificate has expired or does so within 60 days, soonest first.
    public static List<Expiring> Soon(IEnumerable<AzureRegistration?> registrations)
    {
        var soon = new List<Expiring>();
        foreach (var r in registrations.OfType<AzureRegistration>().DistinctBy(r => (r.ClientId, Clean(r.CertificateThumbprint))))
        {
            if (string.IsNullOrWhiteSpace(r.CertificateThumbprint)) continue;
            using var certificate = Find(r.CertificateThumbprint);
            if (certificate != null && certificate.NotAfter < DateTime.Now.AddDays(60)) soon.Add(new Expiring(r.DisplayName, Clean(r.CertificateThumbprint), certificate.NotAfter));
        }
        return [.. soon.OrderBy(s => s.Expires)];
    }
}
