using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using Microsoft.Graph.Models;
using SharePointSmartCopy.Models;

namespace SharePointSmartCopy.Services;

// Builds the SPMI XML manifest package in memory for a batch of files.
// All blobs are AES-256-CBC encrypted with the SP-provided encryption key.
// Format per blob: 16-byte random IV prepended to the ciphertext.
// All XML elements in the migration package use xmlns="urn:deployment-manifest-schema".
public class MigrationPackageBuilder
{
    public record VersionEntry(
        string StreamId,
        string FileId,
        string VersionLabel,
        bool IsCurrentVersion,
        DateTimeOffset LastModified,
        DateTimeOffset? Created,
        string? AuthorEmail,
        string? ModifiedByEmail,
        long Size)
    {
        // Mutable so callers can free the blob bytes after upload — keeping every
        // encrypted version of every file in RAM for the whole batch causes OOM
        // on large libraries. Null after the blob is uploaded.
        // In-memory form: [16-byte IV][ciphertext]. Used for every version below the spill threshold.
        public byte[]? EncryptedContent { get; set; }

        // Streamed form, used instead of EncryptedContent for very large versions: the ciphertext
        // (WITHOUT the IV) lives in a delete-on-close temp file, so a multi-GB version never has to be
        // held in memory — nor fit in a byte[] (2 GB). The IV and the blob's MD5 (SPMI requires one for
        // every content blob) are computed while encrypting and kept alongside.
        public Stream? EncryptedStream { get; set; }
        public byte[]? Iv { get; set; }
        public byte[]? ContentMd5 { get; set; }

        // Frees whichever form this version holds. Safe to call more than once. Disposing the temp-file
        // stream deletes the file (FileOptions.DeleteOnClose).
        public void ReleaseContent()
        {
            EncryptedContent = null;
            var stream = EncryptedStream;
            EncryptedStream = null;
            try { stream?.Dispose(); } catch { /* best effort */ }
        }
    }

    public record FileEntry(
        string FileId,
        string FileName,
        string FolderRelativePath,
        string ListItemId,
        DateTimeOffset Created,
        string? CreatedByEmail,
        List<VersionEntry> Versions,
        Dictionary<string, string>? CustomFieldValues = null,
        int? ModerationStatus = null,
        string? ModerationComments = null)
    {
        // Set true if this file's blob upload failed. BuildManifest skips failed entries so the
        // manifest never references blobs that weren't fully uploaded. Uploads now run in parallel
        // across files, so RemoveLastFile (which assumes serial order) can't be used for upload
        // failures — this flag handles them instead.
        public bool Failed { get; set; }
    }

    // Each manifest file uses its own schema namespace per SP Content Deployment format.
    private static readonly XNamespace NsManifest     = "urn:deployment-manifest-schema";
    private static readonly XNamespace NsExport       = "urn:deployment-exportsettings-schema";
    private static readonly XNamespace NsSystemData   = "urn:deployment-systemdata-schema";
    private static readonly XNamespace NsUserGroup    = "urn:deployment-usergroupmap-schema";
    private static readonly XNamespace NsRequirements = "urn:deployment-requirements-schema";
    private static readonly XNamespace NsRootObjMap   = "urn:deployment-rootobjectmap-schema";
    private static readonly XNamespace NsViewForms    = "urn:deployment-viewformslist-schema";

    private readonly byte[] _encryptionKey;
    private readonly List<FileEntry> _files = [];

    // Integer user IDs required by the MS-PRIMEPF schema for Author/ModifiedBy attributes.
    // Claims strings belong only inside <Fields>/<Field> value attributes.
    // ID 1 is reserved for the System Account (used when an author email is missing) —
    // real users start at 2 so a missing email is never attributed to a real person.
    private readonly Dictionary<string, int> _userIdMap = new(StringComparer.OrdinalIgnoreCase);
    private int _nextUserId = 2;

    // Cross-tenant identity translation for every user written into the package (UserGroup.xml, the
    // Author/Editor claims on each file). Inactive by default, so single-tenant packages are unchanged.
    private readonly IdentityMapper _identity;

    public MigrationPackageBuilder(byte[] encryptionKey, IdentityMapper? identity = null)
    {
        _encryptionKey = encryptionKey;
        _identity      = identity ?? IdentityMapper.None;
    }

    public IReadOnlyList<FileEntry> Files => _files;

    // Whether to emit a standalone SPListItem object alongside each SPFile. For document libraries this
    // is REDUNDANT: importing the SPFile auto-creates the library list row (verified — files land with
    // correct metadata even though the SPListItem import fails). The standalone SPListItem has never
    // resolved its file link and always fails "Missing file info for list item", which also trips the
    // 100-error job-cancel threshold. So default OFF. (Re-enable only once the list-item↔file linkage is
    // genuinely fixed — needed only if copying custom column values, which ride on the list item.)
    public bool EmitStandaloneListItems { get; set; }

    // Removes the most recently added file — used when its blob upload fails so the
    // manifest never references streams that were not uploaded.
    public void RemoveLastFile()
    {
        if (_files.Count == 0) return;
        foreach (var v in _files[^1].Versions) v.ReleaseContent();
        _files.RemoveAt(_files.Count - 1);
    }

    // Adds a file with all its versions to the package.
    // versions must be ordered oldest-first; the last entry is IsCurrentVersion.
    public async Task AddFileAsync(
        string fileName,
        string folderRelativePath,
        FileMetadata fileMetadata,
        List<(DriveItemVersion version, Stream content)> versionStreams,
        string? existingFileId = null,
        Dictionary<string, string>? customFields = null,
        CancellationToken cancellationToken = default)
    {
        var fileId = !string.IsNullOrEmpty(existingFileId)
            ? existingFileId.ToUpperInvariant()
            : Guid.NewGuid().ToString("D").ToUpperInvariant();
        // In SharePoint's content database, a document's AllDocs GUID == its SPListItem GUID.
        // SPMI (especially in overwrite mode) looks up file info by the outer SPObject.Id of the
        // SPListItem, which must equal the SPFile's SPObject.Id or the lookup fails.
        var listItemId = fileId;
        var entries    = new List<VersionEntry>();

        try
        {
        for (int i = 0; i < versionStreams.Count; i++)
        {
            var (version, content) = versionStreams[i];
            bool isLast = i == versionStreams.Count - 1;

            var streamId = Guid.NewGuid().ToString("D").ToUpperInvariant();
            byte[]? encrypted = null;
            Stream? encryptedStream = null;
            byte[]? iv = null, md5 = null;
            long origSize;
            if (content is FileStream)
            {
                // A spilled large version (see MigrationJobService): stream it through AES into a temp
                // file instead of materializing plaintext + ciphertext as two giant arrays.
                (encryptedStream, iv, md5, origSize) =
                    await EncryptStreamToTempFileAsync(content, _encryptionKey, cancellationToken);
                // Only the ciphertext is needed from here — free the plaintext spill file right away
                // instead of holding it until the whole file's other versions are done.
                await content.DisposeAsync();
            }
            else
            {
                (encrypted, origSize) = await EncryptStreamAsync(content, _encryptionKey);
            }
            var rawId = version.Id ?? (i + 1).ToString();
            var label = rawId.Contains('.') ? rawId : rawId + ".0";
            var modified  = version.LastModifiedDateTime ?? fileMetadata.ModifiedDateTime ?? DateTimeOffset.UtcNow;
            // Older versions take their own editor. The CURRENT version takes the item's own Created By / Modified By (what the file
            // list shows): the version record's editor can differ from it (content an earlier migration tool moved, or an item
            // stamped after its last save), and using it replaced the file's real author with whoever saved the last version.
            var versionEditor = SharePointService.GetIdentityEmail(version.LastModifiedBy?.User);
            var author    = isLast ? fileMetadata.CreatedByEmail  ?? versionEditor : versionEditor ?? fileMetadata.CreatedByEmail;
            var editor    = isLast ? fileMetadata.ModifiedByEmail ?? versionEditor : versionEditor ?? fileMetadata.ModifiedByEmail;

            entries.Add(new VersionEntry(
                StreamId:          streamId,
                FileId:            Guid.NewGuid().ToString("D").ToUpperInvariant(),
                VersionLabel:      label,
                IsCurrentVersion:  isLast,
                LastModified:      modified,
                Created:           isLast ? fileMetadata.CreatedDateTime : null,
                AuthorEmail:       author,
                ModifiedByEmail:   editor,
                Size:              origSize)
            { EncryptedContent = encrypted, EncryptedStream = encryptedStream, Iv = iv, ContentMd5 = md5 });
        }
        }
        catch
        {
            // A later version failed — free the temp files already produced for earlier ones.
            foreach (var e in entries) e.ReleaseContent();
            throw;
        }

        // Pre-register all user emails so UserGroup.xml is fully populated before Manifest.xml is built
        GetUserId(fileMetadata.CreatedByEmail);
        foreach (var entry in entries)
        {
            GetUserId(entry.AuthorEmail);
            GetUserId(entry.ModifiedByEmail);
        }

        _files.Add(new FileEntry(
            FileId:             fileId,
            FileName:           fileName,
            FolderRelativePath: folderRelativePath,
            ListItemId:         listItemId,
            Created:            fileMetadata.CreatedDateTime ?? DateTimeOffset.UtcNow,
            CreatedByEmail:     fileMetadata.CreatedByEmail,
            Versions:           entries,
            CustomFieldValues:  customFields,
            ModerationStatus:   fileMetadata.ModerationStatus,
            ModerationComments: fileMetadata.ModerationComments));
    }

    // The sign-in name the target site itself uses for a person, by (mapped) email. Filled by ResolveLoginsAsync before the manifest is built.
    private readonly Dictionary<string, string> _logins = new(StringComparer.OrdinalIgnoreCase);

    // Looks up everyone the package names. Without this a guest, or anyone whose email is not their sign-in name, went into the package under
    // a sign-in name that does not exist, and the import then CHANGED that person's entry on the target site to it. Someone the target does
    // not know (an account deleted since, say) keeps the email form, so their name still shows on the copy.
    public async Task ResolveLoginsAsync(IEnumerable<FileMetadata>? folderMetadata, Func<string, Task<string?>> resolve)
    {
        foreach (var f in folderMetadata ?? []) { GetUserId(f.CreatedByEmail); GetUserId(f.ModifiedByEmail); }
        var found = new System.Collections.Concurrent.ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        await Parallel.ForEachAsync(_userIdMap.Keys.Where(e => !_logins.ContainsKey(e)).ToList(), new ParallelOptions { MaxDegreeOfParallelism = 4 },
            async (email, _) => { if (await resolve(email) is { Length: > 0 } login) found[email] = login; });
        foreach (var (email, login) in found) _logins[email] = login;
    }

    private string LoginOf(string email) => _logins.GetValueOrDefault(email) ?? $"i:0#.f|membership|{email}";

    private int GetUserId(string? email)
    {
        email = _identity.MapEmail(email);
        if (string.IsNullOrEmpty(email)) return 1;
        if (!_userIdMap.TryGetValue(email, out var id))
            _userIdMap[email] = id = _nextUserId++;
        return id;
    }

    // Builds all required XML manifest files and returns them as name→encrypted-bytes pairs
    // ready for upload to the metadata container.
    public Dictionary<string, byte[]> BuildManifestXml(
        string siteId, string webId, string listId,
        string siteUrl, string webServerRelativeUrl, string libraryTitle, string libraryServerRelativeUrl,
        bool overwrite = false, string? rootFolderGuid = null,
        Dictionary<string, string>? folderGuids = null,
        IReadOnlyDictionary<string, FileMetadata>? folderMetadata = null)
    {
        var manifest = new Dictionary<string, byte[]>();

#if DEBUG
        var debugDir = Path.Combine(Path.GetTempPath(), $"SPMigDebug_{DateTime.Now:yyyyMMdd_HHmmss}");
        Directory.CreateDirectory(debugDir);
        System.Diagnostics.Debug.WriteLine($"[Migration] Debug XMLs → {debugDir}");
#endif

        void Add(string name, XDocument doc)
        {
#if DEBUG
            var xml = doc.ToString(SaveOptions.None);
            // Write plaintext XML to disk for easy inspection (avoid Debug.WriteLine for large docs —
            // a multi-MB Manifest.xml dumped to the debugger can stall or crash the app).
            File.WriteAllText(Path.Combine(debugDir, name), xml, Encoding.UTF8);

            // Scan every attribute for Int32.Parse failures — skip for large documents because the
            // per-attribute Debug.WriteLine calls (tens of thousands for a big manifest) can crash the
            // app under memory pressure in Debug mode.
            if (_files.Count <= 100)
                DebugScanAttributes(name, doc);
#endif

            manifest[name] = EncryptXml(doc);
        }

        // BUG FIX (2026-07-07): BuildManifest() below calls GetUserId() for every folder's
        // Author/ModifiedBy (see FolderTimeAndAuthor) — the ONLY registration for those emails,
        // since (unlike files, which are pre-registered per-file in AddFileAsync above, well
        // before this method runs) folders have no separate pre-registration step. UserGroup.xml
        // must therefore be built AFTER Manifest.xml's construction runs, not before: building it
        // first (as originally written, with UserGroup.xml added ahead of Manifest.xml below)
        // meant any user who appears ONLY as a folder's Author/ModifiedBy — never as any file's
        // Author/Editor in the same batch — got a numeric ID with no corresponding UserGroup.xml
        // entry. SharePoint can't resolve that reference and silently attributes the folder to
        // whichever account is running the import instead. Confirmed via a real run: a targeted
        // single-file re-copy (very few users registered in that batch) showed every affected
        // folder's Modified By as the importing user rather than the real source author — the bug
        // is general, just far more likely to bite a small batch than a large, author-diverse one.
        var manifestXml = BuildManifest(
            siteId, webId, listId, siteUrl, webServerRelativeUrl, libraryTitle, libraryServerRelativeUrl,
            rootFolderGuid, folderGuids, folderMetadata);

        Add("ExportSettings.xml",              BuildExportSettings(siteUrl, overwrite));
        Add("LookupOrAddUserNamesFromSourceSite.xml", BuildUserNames());
        Add("Requirements.xml",               BuildRequirements());
        Add("RootObjectMap.xml",               BuildRootObjectMap(siteId, webId, webServerRelativeUrl));
        Add("SystemData.xml",                  BuildSystemData());
        Add("UserGroup.xml",                   BuildUserGroupMap());
        Add("ViewFormsList.xml",               BuildViewFormsList());
        Add("Manifest.xml",                    manifestXml);

        return manifest;
    }

    // ── XML builders ──────────────────────────────────────────────────────────

    private XDocument BuildExportSettings(string siteUrl, bool overwrite) =>
        new(new XDeclaration("1.0", "utf-8", null),
            new XElement(NsExport + "ExportSettings",
                new XAttribute("SiteUrl", siteUrl),
                new XAttribute("FileLocation", ""),
                new XAttribute("IncludeVersions", "All"),
                new XAttribute("ExportMethod", "ExportAll"),
                overwrite ? new XAttribute("OverwriteExistingFiles", "true") : null));

    // LookupOrAddUserNamesFromSourceSite.xml is SPMI-specific with no Content Deployment schema.
    private XDocument BuildUserNames() =>
        new(new XDeclaration("1.0", "utf-8", null),
            new XElement("UserNames"));

    private XDocument BuildRequirements() =>
        new(new XDeclaration("1.0", "utf-8", null),
            new XElement(NsRequirements + "Requirements"));

    private XDocument BuildRootObjectMap(string siteId, string webId, string webRelUrl) =>
        new(new XDeclaration("1.0", "utf-8", null),
            new XElement(NsRootObjMap + "RootObjectMap",
                new XAttribute("Id", webId),
                new XAttribute("Type", "SPWeb"),
                new XAttribute("ParentId", siteId),
                new XAttribute("WebUrl", webRelUrl),
                new XAttribute("Url", webRelUrl),
                new XAttribute("IsDependency", "false")));

    // SystemData.xml: SchemaVersion must be a child element with a Version attribute,
    // not an attribute of the root. SP throws "Invalid schema version XML" if it's an attribute.
    private XDocument BuildSystemData() =>
        new(new XDeclaration("1.0", "utf-8", null),
            new XElement(NsSystemData + "SystemData",
                new XElement(NsSystemData + "SchemaVersion",
                    new XAttribute("Version", "15.0.0.0"),
                    new XAttribute("Build", "16.0.3111.1200"),
                    new XAttribute("DatabaseVersion", "11552"),
                    new XAttribute("SiteVersion", "15")),
                new XElement(NsSystemData + "ManifestFiles",
                    new XElement(NsSystemData + "ManifestFile",
                        new XAttribute("Name", "Manifest.xml"))),
                new XElement(NsSystemData + "SystemObjects"),
                new XElement(NsSystemData + "RootWebOnlyLists")));

    private XDocument BuildUserGroupMap()
    {
        var usersEl = new XElement(NsUserGroup + "Users");
        // Reserved ID 1: System Account fallback for versions with no author email.
        usersEl.Add(new XElement(NsUserGroup + "User",
            new XAttribute("Id", "1"),
            new XAttribute("Name", "System Account"),
            new XAttribute("Login", "SHAREPOINT\\system"),
            new XAttribute("Email", ""),
            new XAttribute("IsDomainGroup", "false"),
            new XAttribute("IsSiteAdmin", "false"),
            new XAttribute("SystemId", Convert.ToBase64String(Guid.NewGuid().ToByteArray())),
            new XAttribute("IsDeleted", "false")));
        foreach (var (email, id) in _userIdMap.OrderBy(kv => kv.Value))
        {
            usersEl.Add(new XElement(NsUserGroup + "User",
                new XAttribute("Id", id.ToString()),
                new XAttribute("Name", email),
                new XAttribute("Login", LoginOf(email)),
                new XAttribute("Email", email),
                new XAttribute("IsDomainGroup", "false"),
                new XAttribute("IsSiteAdmin", "false"),
                new XAttribute("SystemId", Convert.ToBase64String(Guid.NewGuid().ToByteArray())),
                new XAttribute("IsDeleted", "false")));
        }
        return new XDocument(
            new XDeclaration("1.0", "utf-8", null),
            new XElement(NsUserGroup + "UserGroupMap",
                usersEl,
                new XElement(NsUserGroup + "Groups")));
    }

    private XDocument BuildViewFormsList() =>
        new(new XDeclaration("1.0", "utf-8", null),
            new XElement(NsViewForms + "ViewFormsList"));

    private XDocument BuildManifest(
        string siteId, string webId, string listId,
        string siteUrl, string webRelUrl, string libraryTitle, string libraryRelUrl,
        string? rootFolderGuid = null,
        Dictionary<string, string>? folderGuids = null,
        IReadOnlyDictionary<string, FileMetadata>? folderMetadata = null)
    {
        XElement E(string name, params object[] content) => new XElement(NsManifest + name, content);

        // Real source folder dates/authors when we have them (keyed by relative path; "" = root),
        // else fall back to the schema placeholder so the import still validates. Folders we couldn't
        // read keep the placeholder rather than failing the import.
        const string FolderDatePlaceholder = "2000-01-01T00:00:00Z";
        object[] FolderTimeAndAuthor(string relKey)
        {
            FileMetadata? m = folderMetadata != null && folderMetadata.TryGetValue(relKey, out var fm) ? fm : null;
            var created  = m?.CreatedDateTime  is { } c ? FormatDate(c) : FolderDatePlaceholder;
            var modified = m?.ModifiedDateTime is { } md ? FormatDate(md) : FolderDatePlaceholder;
            var attrs = new List<object>
            {
                new XAttribute("TimeCreated", created),
                new XAttribute("TimeLastModified", modified),
            };
            if (!string.IsNullOrEmpty(m?.CreatedByEmail))
                attrs.Add(new XAttribute("Author", GetUserId(m!.CreatedByEmail)));
            if (!string.IsNullOrEmpty(m?.ModifiedByEmail))
                attrs.Add(new XAttribute("ModifiedBy", GetUserId(m!.ModifiedByEmail)));
            return attrs.ToArray();
        }

        // Real ProgId when we have one (e.g. "OneNote.Notebook" for OneNote notebook folders) —
        // without it every migrated folder loses whatever special-container association it had on
        // the source (SPMI's <Folder> element may not even honor this on import; the definitive fix
        // is the post-import REST correction pass in MigrationJobService, this is best-effort only).
        string FolderProgId(string relKey) =>
            folderMetadata != null && folderMetadata.TryGetValue(relKey, out var fm) ? fm.ProgId ?? "" : "";

        XElement BuildFields(FileEntry file, VersionEntry currentVersion)
        {
            var fields = new List<object>
            {
                E("Field", new XAttribute("Name", "Author"),             new XAttribute("Value", Claims(file.CreatedByEmail))),
                E("Field", new XAttribute("Name", "Editor"),             new XAttribute("Value", Claims(currentVersion.ModifiedByEmail))),
                E("Field", new XAttribute("Name", "Created_x0020_Date"), new XAttribute("Value", FormatDate(file.Created))),
                E("Field", new XAttribute("Name", "Last_x0020_Modified"),new XAttribute("Value", FormatDate(currentVersion.LastModified))),
            };
            if (!string.IsNullOrEmpty(file.ModerationComments))
                fields.Add(E("Field", new XAttribute("Name", "_ModerationComments"), new XAttribute("Value", file.ModerationComments)));
            if (file.CustomFieldValues != null)
                foreach (var (name, value) in file.CustomFieldValues)
                    fields.Add(E("Field", new XAttribute("Name", name), new XAttribute("Value", value)));
            return E("Fields", fields.ToArray());
        }

        var objects = E("SPObjects");

        objects.Add(E("SPObject",
            new XAttribute("Id", listId),
            new XAttribute("ObjectType", "SPDocumentLibrary"),
            new XAttribute("ParentId", webId),
            new XAttribute("ParentWebId", webId),
            E("DocumentLibrary",
                new XAttribute("Id", listId),
                new XAttribute("ParentWebId", webId),
                new XAttribute("Title", libraryTitle),
                new XAttribute("BaseTemplate", "101"),
                new XAttribute("BaseType", "DocumentLibrary"),
                new XAttribute("RootFolderUrl", libraryRelUrl))));

        // Url attributes must be web-relative (no leading site path).
        // SP prepends the target web's server-relative URL when computing the destination path,
        // so including the full server-relative URL causes doubling (e.g. /sites/x/sites/x/...).
        // Case-insensitive: the two URLs come from different APIs (Graph webUrl vs SP REST
        // server-relative URL) and can differ in casing — an ordinal miss here silently leaves
        // the full server-relative URL in place, producing exactly the /sites/x/sites/x doubling
        // described above.
        var webPrefix = webRelUrl.TrimEnd('/');
        var libraryWebRelUrl = libraryRelUrl.StartsWith(webPrefix + "/", StringComparison.OrdinalIgnoreCase)
            ? libraryRelUrl[(webPrefix.Length + 1)..]
            : libraryRelUrl.TrimStart('/');

        // Include the root folder explicitly so SPMI can resolve parent-folder references for
        // newly created empty libraries (without it, SPMI throws "Missing file info for list item").
        if (!string.IsNullOrEmpty(rootFolderGuid))
        {
            System.Diagnostics.Debug.WriteLine(
                $"[Migration] SPFolder: Id={rootFolderGuid} Url={libraryWebRelUrl} Name={libraryTitle}" +
                $" ParentWebId={webId} ParentFolderId={listId}");
            objects.Add(E("SPObject",
                new XAttribute("Id", rootFolderGuid),
                new XAttribute("ObjectType", "SPFolder"),
                new XAttribute("ParentId", listId),
                new XAttribute("ParentWebId", webId),
                E("Folder",
                    new XAttribute("Id", rootFolderGuid),
                    new XAttribute("Url", libraryWebRelUrl),
                    // The root folder's name is the library's URL name, which differs from its title when the title has
                    // spaces or hyphens ("Project Files" lives at /ProjectFiles).
                    new XAttribute("Name", libraryRelUrl.TrimEnd('/').Split('/').Last()),
                    new XAttribute("ParentWebId", webId),
                    new XAttribute("ParentFolderId", listId),
                    new XAttribute("ProgId", FolderProgId(string.Empty)),
                    FolderTimeAndAuthor(string.Empty))));
        }

        var rootParentId = !string.IsNullOrEmpty(rootFolderGuid) ? rootFolderGuid : listId;

        // Resolves the GUID of the folder that directly contains a file. SP requires every SPFile to
        // be preceded by its parent SPFolder; without an SPFolder object for each nested subfolder the
        // list item cannot resolve its parent and import fails with "Missing file info for list item".
        // Root-level files keep the historical listId parent (proven path); nested files point at the
        // real target folder GUID supplied in folderGuids.
        string ContainingFolderId(FileEntry f)
        {
            if (string.IsNullOrEmpty(f.FolderRelativePath)) return listId;
            if (folderGuids != null && folderGuids.TryGetValue(f.FolderRelativePath, out var g)) return g;
            return rootParentId;
        }

        // Emit an SPFolder object for every nested subfolder, ordered parents-before-children so each
        // folder is preceded by its parent. The parent of a top-level subfolder is the library root
        // folder (rootFolderGuid); deeper folders chain to their immediate parent's GUID.
        if (folderGuids != null)
        {
            foreach (var (relPath, guid) in folderGuids.OrderBy(kv => kv.Key.Count(c => c == '/')))
            {
                var segments      = relPath.Split('/');
                var name          = segments[^1];
                var parentRelPath = segments.Length > 1 ? string.Join('/', segments[..^1]) : string.Empty;
                var parentGuid    = parentRelPath.Length == 0
                    ? rootParentId
                    : (folderGuids.TryGetValue(parentRelPath, out var pg) ? pg : rootParentId);

                objects.Add(E("SPObject",
                    new XAttribute("Id", guid),
                    new XAttribute("ObjectType", "SPFolder"),
                    new XAttribute("ParentId", parentGuid),
                    new XAttribute("ParentWebId", webId),
                    E("Folder",
                        new XAttribute("Id", guid),
                        new XAttribute("Url", $"{libraryWebRelUrl}/{relPath}"),
                        new XAttribute("Name", name),
                        new XAttribute("ParentWebId", webId),
                        new XAttribute("ParentFolderId", parentGuid),
                        new XAttribute("ProgId", FolderProgId(relPath)),
                        FolderTimeAndAuthor(relPath))));
            }
        }

        foreach (var file in _files)
        {
            if (file.Failed) continue; // blob upload failed — exclude so the manifest doesn't reference missing blobs
            var currentVersion = file.Versions[^1];
            var folderId = ContainingFolderId(file);
            // DirName: web-relative directory the item lives in (no leading/trailing slash),
            // e.g. "Shared Documents/Projects/Reports". The migration schema's
            // File and ListItem elements both carry it; without it SP cannot locate the file a
            // nested list item refers to and fails with "Missing file info for list item".
            var dirName = string.IsNullOrEmpty(file.FolderRelativePath)
                ? libraryWebRelUrl
                : $"{libraryWebRelUrl}/{file.FolderRelativePath}";
            var fileUrl = string.IsNullOrEmpty(file.FolderRelativePath)
                ? $"{libraryWebRelUrl}/{file.FileName}"
                : $"{libraryWebRelUrl}/{file.FolderRelativePath}/{file.FileName}";

            var fileEl = E("File",
                new XAttribute("Url", fileUrl),
                new XAttribute("Id", file.FileId),
                new XAttribute("Name", file.FileName),
                new XAttribute("DirName", dirName),
                new XAttribute("Version", currentVersion.VersionLabel),
                new XAttribute("ParentId", folderId),
                new XAttribute("ParentWebId", webId),
                new XAttribute("StreamId", currentVersion.StreamId),
                new XAttribute("FileValue", currentVersion.StreamId),
                new XAttribute("Level", "1"),
                new XAttribute("IsCurrentVersion", "1"),
                new XAttribute("HasWebParts", "0"),
                new XAttribute("CheckOutType", "2"),
                new XAttribute("CheckOutUserId", "0"),
                new XAttribute("VirusStatus", "0"),
                new XAttribute("VirusVendorID", "0"),
                new XAttribute("DocFlags", "0"),
                new XAttribute("SetupPathVersion", "15"),
                new XAttribute("UIVersion", UiVersion(currentVersion.VersionLabel)),
                new XAttribute("MajorVersion", MajorVersion(currentVersion.VersionLabel)),
                new XAttribute("MinorVersion", MinorVersion(currentVersion.VersionLabel)),
                new XAttribute("TemplateFileType", "0"),
                new XAttribute("MetaInfo", ""),
                new XAttribute("MetaInfoSize", "0"),
                new XAttribute("InternalVersion", "0"),
                new XAttribute("BumpVersion", "0"),
                new XAttribute("ContentVersion", "0"),
                new XAttribute("CharSet", "0"),
                new XAttribute("AuditFlags", "0"),
                new XAttribute("DraftOwnerId", "0"),
                new XAttribute("Size", currentVersion.Size.ToString()),
                new XAttribute("FileSize", currentVersion.Size.ToString()),
                new XAttribute("ListItemIntId", "0"),
                new XAttribute("TimeCreated", FormatDate(file.Created)),
                new XAttribute("TimeLastModified", FormatDate(currentVersion.LastModified)),
                new XAttribute("Author", GetUserId(file.CreatedByEmail)),
                new XAttribute("ModifiedBy", GetUserId(currentVersion.ModifiedByEmail)));

            if (file.Versions.Count > 1)
            {
                var versionsEl = E("Versions");
                foreach (var v in file.Versions)
                {
                    bool isCurr = v == currentVersion;
                    versionsEl.Add(E("File",
                        new XAttribute("Url", fileUrl),
                        new XAttribute("Id", v.FileId),
                        new XAttribute("DirName", dirName),
                        new XAttribute("Version", v.VersionLabel),
                        new XAttribute("ParentId", folderId),
                        new XAttribute("ParentWebId", webId),
                        new XAttribute("IsCurrentVersion", isCurr ? "1" : "0"),
                        new XAttribute("HasWebParts", "0"),
                        new XAttribute("StreamId", v.StreamId),
                        new XAttribute("FileValue", v.StreamId),
                        new XAttribute("Level", "1"),
                        new XAttribute("CheckOutType", "2"),
                        new XAttribute("CheckOutUserId", "0"),
                        new XAttribute("VirusStatus", "0"),
                        new XAttribute("VirusVendorID", "0"),
                        new XAttribute("DocFlags", "0"),
                        new XAttribute("SetupPathVersion", "15"),
                        new XAttribute("UIVersion", UiVersion(v.VersionLabel)),
                        new XAttribute("MajorVersion", MajorVersion(v.VersionLabel)),
                        new XAttribute("MinorVersion", MinorVersion(v.VersionLabel)),
                        new XAttribute("TemplateFileType", "0"),
                        new XAttribute("MetaInfo", ""),
                        new XAttribute("MetaInfoSize", "0"),
                        new XAttribute("InternalVersion", "0"),
                        new XAttribute("BumpVersion", "0"),
                        new XAttribute("ContentVersion", "0"),
                        new XAttribute("CharSet", "0"),
                        new XAttribute("AuditFlags", "0"),
                        new XAttribute("DraftOwnerId", "0"),
                        new XAttribute("Size", v.Size.ToString()),
                        new XAttribute("FileSize", v.Size.ToString()),
                        new XAttribute("ListItemIntId", "0"),
                        new XAttribute("TimeLastModified", FormatDate(v.LastModified)),
                        new XAttribute("Author", GetUserId(v.AuthorEmail)),
                        new XAttribute("ModifiedBy", GetUserId(v.ModifiedByEmail))));
                }
                fileEl.Add(versionsEl);
            }

            objects.Add(E("SPObject",
                new XAttribute("Id", file.FileId),
                new XAttribute("ObjectType", "SPFile"),
                new XAttribute("ParentId", folderId),
                new XAttribute("ParentWebId", webId),
                fileEl));

            if (EmitStandaloneListItems)
            objects.Add(E("SPObject",
                new XAttribute("Id", file.ListItemId),
                new XAttribute("ObjectType", "SPListItem"),
                new XAttribute("ParentId", folderId),
                new XAttribute("ParentWebId", webId),
                E("ListItem",
                    new XAttribute("Id", file.ListItemId),
                    new XAttribute("IntId", "0"),
                    new XAttribute("ObjectType", "0"),
                    new XAttribute("FSObjType", "0"),
                    new XAttribute("DirName", dirName),
                    new XAttribute("ContentTypeId", "0x0101"),
                    new XAttribute("DocType", "File"),
                    new XAttribute("HasAttachments", "0"),
                    new XAttribute("ParentId", folderId),
                    new XAttribute("ParentWebId", webId),
                    new XAttribute("ParentFolderId", folderId),
                    new XAttribute("Order", "100"),
                    new XAttribute("Version", "1"),
                    new XAttribute("UIVersion", UiVersion(currentVersion.VersionLabel)),
                    new XAttribute("MajorVersion", MajorVersion(currentVersion.VersionLabel)),
                    new XAttribute("MinorVersion", MinorVersion(currentVersion.VersionLabel)),
                    new XAttribute("Level", "1"),
                    new XAttribute("WorkflowVersion", "1"),
                    new XAttribute("ThreadIndex", "0"),
                    new XAttribute("ModerationStatus", file.ModerationStatus switch { 1 => "Denied", 2 => "Pending", 3 => "Draft", _ => "Approved" }),
                    new XAttribute("Name", file.FileName),
                    new XAttribute("DocId", file.FileId),
                    new XAttribute("ParentListId", listId),
                    new XAttribute("FileUrl", fileUrl),
                    new XAttribute("FileId", file.FileId),
                    BuildFields(file, currentVersion))));
        }

        return new XDocument(
            new XDeclaration("1.0", "utf-8", null),
            objects);
    }

    // ── Debug helpers ─────────────────────────────────────────────────────────

    // Integer attributes SP reads via GetInt32() on <File> elements.
    private static readonly HashSet<string> _fileIntAttrs = new(StringComparer.OrdinalIgnoreCase)
    {
        "Level", "IsCurrentVersion", "HasWebParts", "CheckOutType", "CheckOutUserId",
        "VirusStatus", "VirusVendorID", "DocFlags", "SetupPathVersion", "UIVersion",
        "TemplateFileType", "MetaInfoSize", "InternalVersion", "BumpVersion",
        "ContentVersion", "CharSet", "AuditFlags", "DraftOwnerId", "Size", "FileSize",
        "ListItemIntId", "Version", "MajorVersion", "MinorVersion",
        "Author", "ModifiedBy",
    };

    // Integer attributes SP reads via GetInt32() on <ListItem> elements.
    // ModerationStatus is SPModerationStatusType: 0=Approved, 1=Denied, 2=Pending.
    // DocType is ListItemDocType: 0=File, 1=Folder — XSD requires the string name so NOT listed here.
    private static readonly HashSet<string> _listItemIntAttrs = new(StringComparer.OrdinalIgnoreCase)
    {
        "IntId", "ObjectType", "FSObjType", "Order", "Version", "UIVersion",
        "MajorVersion", "MinorVersion", "Level", "WorkflowVersion", "ThreadIndex",
        "HasAttachments", "ModerationStatus",
    };

    private static void DebugScanAttributes(string docName, XDocument doc)
    {
        bool anyIntFail = false;
        bool anyEmpty   = false;

        foreach (var elem in doc.Descendants())
        {
            var localElem = elem.Name.LocalName;

            // Per-element int-attr set — only check File/ListItem to avoid false positives
            // from <SPObject ObjectType="SPFile"> or <SchemaVersion Version="15.0.0.0">.
            HashSet<string>? intAttrs = localElem switch
            {
                "File"     => _fileIntAttrs,
                "ListItem" => _listItemIntAttrs,
                _          => null,
            };

            // Log every attribute on ListItem for full visibility
            if (localElem == "ListItem")
            {
                foreach (var a in elem.Attributes())
                    System.Diagnostics.Debug.WriteLine(
                        $"[LISTITEM-ATTR] @{a.Name.LocalName}=\"{a.Value}\"  int-ok={int.TryParse(a.Value, out _)}");
            }

            foreach (var attr in elem.Attributes())
            {
                var localAttr = attr.Name.LocalName;

                if (intAttrs != null && intAttrs.Contains(localAttr) && !int.TryParse(attr.Value, out _))
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"[INT-PARSE-FAIL] {docName} <{localElem}> @{localAttr}=\"{attr.Value}\"");
                    anyIntFail = true;
                }

                // Flag empty-string attributes (GetString("x") returns "" → ParseInt32("") throws)
                if (attr.Value.Length == 0 && localAttr != "MetaInfo" && localAttr != "FileLocation")
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"[EMPTY-ATTR] {docName} <{localElem}> @{localAttr}=\"\"");
                    anyEmpty = true;
                }
            }
        }

        if (!anyIntFail)
            System.Diagnostics.Debug.WriteLine($"[INT-SCAN-OK] {docName}: all known-int attributes are valid");
        if (!anyEmpty)
            System.Diagnostics.Debug.WriteLine($"[EMPTY-SCAN-OK] {docName}: no unexpected empty attributes");
    }

    // ── Encryption ────────────────────────────────────────────────────────────

    private static async Task<(byte[] Encrypted, long Size)> EncryptStreamAsync(Stream plaintext, byte[] key)
    {
        // The download pipeline always hands us an already-buffered MemoryStream — encrypt straight
        // out of its internal buffer. The old unconditional CopyToAsync duplicated the ENTIRE
        // plaintext into a second (un-pre-sized, doubling-growth) MemoryStream first, which for
        // multi-hundred-MB scan files meant every version transiently cost ~2× its size here
        // alone, on top of the ciphertext (observed 2026-07-18: heap floor ratcheting to 15+ GB).
        if (plaintext is MemoryStream direct && direct.TryGetBuffer(out var buf) && buf.Offset == 0)
            return (AesEncrypt(buf.Array!, buf.Count, key), buf.Count);

        using var ms = plaintext.CanSeek && plaintext.Length > 0 && plaintext.Length <= int.MaxValue
            ? new MemoryStream((int)plaintext.Length)
            : new MemoryStream();
        await plaintext.CopyToAsync(ms);
        long size = ms.Length;
        // GetBuffer() returns the internal array without copying it; ToArray() would allocate a second
        // full-size copy of the plaintext, doubling peak memory per version (an OOM risk on large files).
        return (AesEncrypt(ms.GetBuffer(), (int)size, key), size);
    }

    // Streams plaintext through AES-256-CBC (PKCS7, random IV — identical parameters to AesEncrypt) into
    // a delete-on-close temp file, computing the MD5 of the CIPHERTEXT as it is written. That is exactly
    // what the in-memory path hashes (MD5 over the bytes after the 16-byte IV prefix), so SPMI validates
    // the blob the same way. Peak memory is one 1 MB buffer however large the version is.
    // The returned stream holds ciphertext only (no IV prefix), is positioned at 0, and owns the temp
    // file — disposing it deletes the file.
    private static async Task<(FileStream Stream, byte[] Iv, byte[] Md5, long PlainSize)> EncryptStreamToTempFileAsync(
        Stream plaintext, byte[] key, CancellationToken ct)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        aes.GenerateIV();
        var iv = aes.IV;

        var temp = new FileStream(
            Path.Combine(Path.GetTempPath(), $"smartcopy-{Guid.NewGuid():N}.enc"),
            FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 16,
            FileOptions.DeleteOnClose | FileOptions.Asynchronous);
        try
        {
            using var md5 = System.Security.Cryptography.IncrementalHash.CreateHash(System.Security.Cryptography.HashAlgorithmName.MD5);
            var sink = new HashingWriteStream(temp, md5);
            long plainSize = 0;
            if (plaintext.CanSeek) plaintext.Position = 0;

            using (var crypto = new CryptoStream(sink, aes.CreateEncryptor(), CryptoStreamMode.Write, leaveOpen: true))
            {
                var buffer = System.Buffers.ArrayPool<byte>.Shared.Rent(1 << 20);
                try
                {
                    int read;
                    while ((read = await plaintext.ReadAsync(buffer.AsMemory(), ct)) > 0)
                    {
                        await crypto.WriteAsync(buffer.AsMemory(0, read), ct);
                        plainSize += read;
                    }
                }
                finally { System.Buffers.ArrayPool<byte>.Shared.Return(buffer); }
                await crypto.FlushFinalBlockAsync(ct);
            }
            await temp.FlushAsync(ct);

            // The file must hold exactly the ciphertext length AES-CBC/PKCS7 defines for this input —
            // anything else means a short write, and SPMI would reject the blob.
            // (Computed in long arithmetic: PKCS7 always pads to the NEXT multiple of 16, so a multiple
            // of 16 still gains a full block. GetCiphertextLengthCbc takes an int — the very limit
            // this path exists to lift.)
            long expectedCipherLength = (plainSize / 16 + 1) * 16;
            if (temp.Length != expectedCipherLength)
                throw new CryptographicException("Streamed CBC encryption wrote an unexpected number of bytes.");

            var hash = md5.GetHashAndReset();
            temp.Position = 0;
            return (temp, iv, hash, plainSize);
        }
        catch
        {
            temp.Dispose(); // deletes the partial file
            throw;
        }
    }

    // Write-only pass-through that feeds every byte to a hash on its way to the inner stream. Does NOT
    // own the inner stream (the encrypted temp file is kept and uploaded from afterwards).
    private sealed class HashingWriteStream(Stream inner, System.Security.Cryptography.IncrementalHash hash) : Stream
    {
        public override bool CanRead  => false;
        public override bool CanSeek  => false;
        public override bool CanWrite => true;
        public override long Length   => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => inner.Flush();
        public override Task FlushAsync(CancellationToken cancellationToken) => inner.FlushAsync(cancellationToken);
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count)
        {
            hash.AppendData(buffer, offset, count);
            inner.Write(buffer, offset, count);
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            hash.AppendData(buffer);
            inner.Write(buffer);
        }

        public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            hash.AppendData(buffer.Span);
            await inner.WriteAsync(buffer, cancellationToken);
        }

        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
            => WriteAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    private byte[] EncryptXml(XDocument doc)
    {
        using var ms = new MemoryStream();
        var settings = new System.Xml.XmlWriterSettings
        {
            Encoding        = new System.Text.UTF8Encoding(false),
            Indent          = false,
            OmitXmlDeclaration = false,
        };
        using (var writer = System.Xml.XmlWriter.Create(ms, settings))
            doc.Save(writer);
        var bytes = ms.ToArray();
        System.Diagnostics.Debug.WriteLine($"[XML-bytes] first4={BitConverter.ToString(bytes, 0, Math.Min(4, bytes.Length))} len={bytes.Length}");
        return AesEncrypt(bytes, _encryptionKey);
    }

    // AES-256-CBC with a random per-blob IV. Output format: [16-byte IV][ciphertext].
    // SP reads the first 16 bytes as the IV when decrypting.
    // length: number of bytes to encrypt from plaintext (lets callers pass an oversized GetBuffer()
    // array without copying it down to the exact content length first).
    // Writes [IV][ciphertext] into a single exactly-sized array via the one-shot CBC API. The old
    // CryptoStream-over-MemoryStream version grew the ciphertext through doubling reallocations and
    // then ToArray()'d a full second copy of it — for a multi-GB version that transient double was
    // a large slice of the observed memory blowups on scan-heavy libraries.
    private static byte[] AesEncrypt(byte[] plaintext, int length, byte[] key)
    {
        using var aes = Aes.Create();
        aes.Key = key;

        int cipherLen = aes.GetCiphertextLengthCbc(length, PaddingMode.PKCS7);
        var result    = new byte[16 + cipherLen];
        System.Security.Cryptography.RandomNumberGenerator.Fill(result.AsSpan(0, 16)); // IV prefix
        if (!aes.TryEncryptCbc(plaintext.AsSpan(0, length), result.AsSpan(0, 16),
                result.AsSpan(16), out int written, PaddingMode.PKCS7) || written != cipherLen)
            throw new CryptographicException("CBC encryption did not fill the pre-sized buffer.");
        return result;
    }

    private static byte[] AesEncrypt(byte[] plaintext, byte[] key) =>
        AesEncrypt(plaintext, plaintext.Length, key);

    // ── Helpers ───────────────────────────────────────────────────────────────

    // UIVersion = MajorVersion * 512 + MinorVersion. Graph returns labels like "1", "2", "1.0", "2.0".
    private static (int Major, int Minor) ParseVersionLabel(string versionLabel)
    {
        var parts = versionLabel.Split('.');
        var major = int.TryParse(parts[0], out var maj) ? maj : 1;
        var minor = parts.Length > 1 && int.TryParse(parts[1], out var min) ? min : 0;
        return (major, minor);
    }

    private static string UiVersion(string versionLabel)
    {
        var (major, minor) = ParseVersionLabel(versionLabel);
        return (major * 512 + minor).ToString();
    }

    private static string MajorVersion(string versionLabel) => ParseVersionLabel(versionLabel).Major.ToString();
    private static string MinorVersion(string versionLabel) => ParseVersionLabel(versionLabel).Minor.ToString();

    private static string FormatDate(DateTimeOffset dt) =>
        dt.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ", System.Globalization.CultureInfo.InvariantCulture);

    private string Claims(string? email) =>
        string.IsNullOrEmpty(email) ? "" : LoginOf(_identity.MapEmail(email) ?? email);

    private static XElement Field(string name, string value) =>
        new XElement("Field",
            new XAttribute("Name", name),
            new XAttribute("Value", value));

}
