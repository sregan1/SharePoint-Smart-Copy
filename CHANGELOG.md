# Changelog

All notable changes to SharePoint Smart Copy are documented here.

---

## 4.5.0 — 2026-12-31

### Added

- **Import saved jobs** — **Saved jobs → Import...** creates several jobs from one JSON file that names source and target paths.  Only Files jobs can be written by hand; Library and Site jobs can be moved with Export.
- **Export, check and run several saved jobs** — select more than one job to run them one after another, export them to a file or delete them.  **Check** signs in and looks up every site, library and folder of a job without copying.  On the command line: `--run-jobs` and `--check-job`.
- **Make permissions match the source** — an option under **Copy permissions**, off by default because it takes access away.  A copy otherwise only adds access.
- **List item attachments** are copied.
- **Teams: add to an earlier copy** — an option brings files, messages, replies and members added since the first copy into that copy.
- **Teams window** — filter boxes for teams and chats, **Save report...** on the Results step, and people without a match are shown on the Review step for chats too.
- **Site assessment can be canceled**, and a warning shows when several sources go into the same target site.
- **Keyboard and screen readers** — buttons and options have Alt+letter keys, and controls, lists and rows have names a screen reader can read.

### Changed

- **A filter, speed limit or time window that cannot be read now stops the copy.**  Before, it was ignored with a warning, so a mistyped date copied everything.  A saved job with such a value ends with exit code 2 and says why.
- **A library or folder can no longer be copied into itself.**  A scheduled job set up that way nested one level deeper on every run.
- **New libraries follow the source's versioning** — one without version history no longer gets it, where the tenant allows that, and the limit for minor versions is copied.
- **Faster** — dates and people who have left are looked up once, list items and approval statuses are written several at a time, the Teams list opens without reading every channel first, copying a few folders of a large library reads only their columns, and saving a large report no longer freezes the window.

### Fixed

- **The app did not start in Arabic or Hebrew**, whether chosen in Settings or taken from Windows.  This affected every release from 3.6.0 to 4.4.0: the handler that lays windows out right to left had the wrong type.
- **Folders in lists were flattened** — a copied list kept its folders but left them empty, with their items at the top level.  Items now go into their folders.  Items an earlier version copied to the top level stay there.
- **Stopping a Migration API copy could permanently delete target files** — with **Overwrite** or **If newer**, the files of batches still waiting were removed before they were sent.  They now stay until their batch is on its way.
- **Library and Site jobs could end before their last step** — content approval, required check-out, draft visibility and approval statuses are now applied before the job ends, and problems with them are in the saved report.
- **Values emptied at the source** stayed at the target when an item was copied again, and in the version history of new items.
- **Document Sets, OneNote notebooks and pages** are put back if the copy that was to replace them fails.
- **A library whose files could not be read** showed as Success or Skipped; it now fails.  A Site Pages library that is missing or cannot be read gets a row.
- **A download that stops sending data** is tried again after two minutes instead of waiting forever.
- **Flows that take their site or list from an environment variable** can now be mapped, and steps that run a flow that is not moved with them are listed.
- **Empty folders** that a filter had left out were created when permissions were copied in Migration API mode.
- **Dates written without the target site's time zone** are now mentioned in the report.
- **Fix invalid names** left the original name on repaired Document Sets and notebooks.
- **Teams** — one team that could not be read stopped the whole list; a second run did not try again to add members of private and shared channels; and the account that copied could leave a team that had no other owner.
- **Several addresses in a job's notification box** were treated as one, so the email was not sent.
- **Settings saved by two windows at the same moment** showed an error.
- **Keep version labels with two copies at once** — two copies writing to the same library on one PC could turn its minor versions on or off under each other, which could change version labels and publish drafts.
- **False "Interrupted" entries** — opening the app while a job ran in the background marked that job as interrupted in History and in the audit log.
- **Two runs starting in the same second** overwrote each other's report and shared an activity log.
- **Deleting a saved job** right after opening the list could leave its Windows schedule behind.
- **Replacing a saved job** with **Save as job** dropped who is notified.  To remove notifications, use **Saved jobs → Notifications...**.
- **Exporting from History** while the CSV was open in Excel showed an unexpected error; it now says the file is in use.

---

## 4.4.0 — 2026-12-28

### Before you upgrade: scheduled and command-line jobs

A saved job that runs without a window no longer opens a browser window to sign in.  In 4.3.1 each such run with a personal sign-in asked for one; now the run ends with exit code 2 and says why.  Before these jobs run again:

1. Turn on **Remember sign-in for scheduled jobs** in Settings.
2. Click **Connect** once for each site the job uses, even if the setting was already on.

Jobs that sign in with a certificate need no change.  Existing schedules and saved jobs keep working otherwise.  To give a schedule the new settings below, create it again; to have a job keep all its options, save it again.

### Added

- **Saved and scheduled library jobs** — Library scope can be saved as a job.  Libraries and lists are found again by ID.  One that is gone gets a failed row and the rest is copied; ones added at the source later are not included.
- **Jobs keep all their settings** — options, app registrations, connection mode, user mapping and column mappings are saved with the job, so later changes in the window do not affect it.  **Saved jobs → Notifications...** changes who is told without opening the job.
- **More in notifications** — the reason a run broke off, and optionally the first 10 failed items and the report as an email attachment (off by default, because file names then leave the PC).
- **Audit log** — one line per run with who, when, from where to where, the options and the result, without file names.  **History → Export audit log** saves it; an audit log folder, such as a network share, can collect the lines of several PCs.
- **Retention settings** — how many reports and activity logs are kept.
- **Windows Event Log entries** for jobs that run without a window: start, finish, problems, crash and certificate expiry.
- **Certificate expiry warnings** from 60 days ahead, on the first screen, in Settings and in job notifications.
- **Policies for administrators** — Group Policy or Intune registry values limit app registrations and tenants, block Overwrite and permission copying, and set the audit log folder.
- **Source changes in the report** — with **Copy only what changed**, items deleted, renamed or moved at the source get a skipped row with their old path at the target.  The target is not changed.
- **Releases** include SHA256 checksums and a list of the packages in the app (SBOM).

### Changed

- **Scheduled jobs** have no time limit, run on battery, catch up a missed run, and skip a new start while the job is still running.  A job that signs in only with certificates can run while you are signed out of Windows.
- **A run is no longer reported as clean when something was missed.**  A run that breaks off, unreadable libraries, lists, pages, permissions or site administrators, failed folder corrections, a permission failure on a copied file and unfinished folder metadata now show in the report, and a saved job exits with 1.
- **List items are matched by the item they created**, not only by title, so repeated or changed titles update the right item.
- **Interface** — an app icon, clearer status marks, Settings in three tabs, shorter paths without the site address, more room for the source tree, a simpler Start Copy summary, and many smaller layout and wording fixes.
- **Flows window wording** — the window is now **Copy Flows to the Target**, and copying live has its own heading, instead of text that spoke only of exported packages.
- **Wizard step lines are all the same length** — each step was only as wide as its label, so long labels stretched the lines beside them.
- **Detailed Forms copy log is off by default**, because it holds the questions and choices of the copied forms.
- **Packages updated**, including the Microsoft sign-in library (MSAL) and the Kiota HTTP library (GHSA-7j59-v9qr-6fq9).

### Fixed

- **Changing account now changes the tenant the other services see** — after signing in with a different account, the Flows tool could keep listing the previous account's Power Automate environments for up to an hour, because tokens already issued for the other services (SharePoint, Power Automate, Dataverse, Microsoft Forms) were reused.  They are now discarded on every sign-in.
- **Flows live copy: environment lists follow the sign-in** — changing the source or target account reloads that side's environments, and an empty target list is grayed out instead of looking like a list that will not open.
- **Flows live copy shows a card for each side** — the Flows tool opens before the wizard's Target step, so the target list was blank with nothing saying which tenant or account it meant.  Each card is headed by the app registration chosen on the first screen and shows the account and environment; a side already signed in loads by itself, and the browser opens only when you press **Sign in to** *registration*.
- **Security: sign-in tokens could be sent to an outside server** when a site logo or an image in a Teams message pointed to one.  Tokens now go only to the site's own host or Microsoft Graph.
- **Files added to the target during a Migration API run are left alone** — in a narrow case (a folder that already had files, and a file of the same name added after the run had listed it), "Skip" and "If newer" could mistake the new file for the leftover of an interrupted import and remove it permanently.  It is now treated like any other existing file.
- **Overwrite with versions in Enhanced REST mode** removed the target file before reading the source; if the copy then failed, the file was gone.  The old file is now kept until the copy is under way and put back if it fails.
- **Numbers were saved wrong** on sites with a comma as the decimal sign (42.5 became 425), and percentages on every site (25% became 0.25%).
- **Migration API mode could replace a guest's user entry** on the target with a sign-in name that does not exist.
- **Site Pages:** pages in subfolders were left out of a site copy without a message; a copied page could get a file name made from its title instead of its own; a page that could not be read blanked the existing target page.
- **Filters** were ignored for files ticked one by one (date and author) and for Site Pages (date, author and size).
- **Copy only what changed** missed a folder moved into the selected folder, moved its bookmark past files that were never copied, and did not compare again after a filter was loosened.
- **Permissions:** a missing group needed by several files could lose grants, and sharing-link groups were recreated as empty groups.
- **"Remember sign-in for scheduled jobs" did not use the remembered sign-in.**
- **Teams:** an interrupted import could leave a channel or chat locked, a rerun could skip unshared chat history or create a second team, and one channel whose files could not be opened stopped the whole team.
- **Settings:** saving erased the certificate thumbprint, a certificate without its private key stopped the app from starting, and changing only the certificate had no effect.
- **The link report could not be saved** from its dialog.
- **One timeout or one unreadable library could stop a whole site copy**, and a canceled read of content types could affect later copies to that list.
- **Deep verify** could use very large amounts of memory.

---

## 4.3.1 — 2026-12-07

### Fixed

- **"Copy only what changed" after the target library was emptied** — when the target is a library root and everything in it has been deleted, the next run now reads the whole source again (and says so in the log) instead of finishing with 0 files copied and moving the bookmark on. Before, only a missing target folder was noticed.
- **An empty folder in the first run broke every later "Copy only what changed" run** — the scan reports an empty folder twice, so the saved bookmark held the same item twice and the next run stopped right after "Scanning source". The bookmark is now saved without duplicates, and a bookmark saved by an earlier version with duplicates is read correctly, so it needs no editing.
- **Folders that already exist at the target showed 2000-01-01 as Created and Modified** after a delta run in Migration API mode, or after copying a folder into an existing target folder. The copy reads such a folder's current dates so the import restates them; that read was refused by SharePoint for some folders (HTTP 400, "The $expand query is not valid for field 'Author'") and the placeholder date was written. It now falls back to a read of the dates alone, and a folder whose dates still cannot be read is named in the log.
- **Libraries with content approval** — in Migration API mode, pending and rejected files arrived as drafts, the approver's comment was lost, and (with "Don't add an extra minor version" on) every approved file got a new pending major version, so it showed up in the approvers' queue. Now:
  - a library that uses content approval is left as it is by "Don't add an extra minor version" (the option does not switch minor versions off there);
  - the approval status (approved, pending, rejected, draft) and the approver's comment of each source file are carried to the target. Pending and rejected statuses are written once content approval is on at the target; for a library or site copy that is at the end of the run, when the held-back list settings are applied. Costs one extra read per file, only when the source library uses content approval. Enhanced REST mode does not carry the status yet.
- **Who saved an older version** — the person of each older version came from Microsoft Graph, which is not always what the version history shows: after a "Copy to" within the same site it can be the account that saved last, and for content made by an app, a flow or an earlier migration tool it has no email, so the current editor was put on every version. The person of each older version is now read from SharePoint's own version list (SharePoint REST, one extra read per file with more than one version, at most four at a time). A version SharePoint gives no email for keeps the Graph value, as before.
- **A large file whose upload was interrupted blocked the next run** — a cancelled or failed upload left an empty placeholder file at the target, so the rerun failed with "name already exists" (HTTP 409) for that file. The unfinished upload is now cancelled, which removes the placeholder, so a resumed copy writes the file normally.

---

## 4.3.0 — 2026-12-02

### Added

- **Copy only what changed since the last run** — a checkbox in Copy options (Files scope; saved with a job). For a copy you repeat, such as a staged cutover or a nightly sync. The first run copies everything as usual and keeps a change bookmark of the source library (Microsoft Graph change tracking on the library root, plus a small saved tree of what was under the selected item). Later runs ask SharePoint only what changed after the bookmark, so they no longer read the whole source, and they copy just the new and edited files (the option switches Skip to If newer, so an edited file updates). The log says how many files changed since when. The bookmark moves forward only when a run ends with nothing failed or canceled; otherwise the next run lists the same changes again. Not applied at the target: items deleted at the source, and folders renamed or moved at the source (both are listed in the log). If the bookmark is refused (expired), or the target folder is gone, it reads everything again and keeps a new bookmark. If you change or delete things at the target, run once without the option to bring it back in line.
- **Update links in copied files to point at the copies** (opt-in, off by default) — a checkbox in Copy options. A link that leads to something this run copied is pointed at the copy, so it keeps working once the source is gone. It looks at Word, Excel and PowerPoint files (hyperlinks, linked pictures and objects, `HYPERLINK` field codes in Word, `HYPERLINK()` formulas in Excel; `.docx .docm .dotx .dotm .xlsx .xlsm .xltx .xltm .pptx .pptm .potx .potm .ppsx .ppsm`) and at the hyperlink and rich-text columns of copied list items. Only the current version of a file is changed; older versions keep their links. A link is rewritten only when its target is known to be part of the copy: the exact file or folder that was copied (matched by address, so renamed and relocated items are found), or, for a Site or Library copy, the site it came from. Links to anything not copied, sharing links (`/:w:/s/...`), relative links, links to other websites, signed packages, password-protected files, old `.doc/.xls/.ppt` files and files over 100 MB are left as they are.
  - **Full reporting.** Every link the run looked at is written down: the item, the place inside it (for example `word/_rels/document.xml.rels (hyperlink)` or `column "Website"`), the result (Fixed, Left: not part of this copy, Left: sharing link, File not changed), the original link, the new link, and the reason. The report step has a **Link report** button, History keeps the report with the run, and the summary line says how many links were fixed and how many left. Each file whose links changed says how many on its row.
  - **Verify.** A file whose links were fixed no longer matches the source byte for byte; the Verification Report lists it as Unverified with a note instead of a mismatch.
  - The option is kept with a saved job.
  - Link and rich-text columns of copied library files are updated too, not only those of list items.
- **Pause, speed limit and time window** — a running copy now has a **Pause** button (it becomes **Resume**): no new file is started and no more of a download is read until Resume, while a file already being sent finishes. The Options step has a collapsible "Speed limit and time window" card: a limit in MB per second on how fast the copy reads from the source (which paces the whole copy, in both copy modes), and/or "only copy between" two times of day (it may cross midnight): outside the window the copy waits by itself, says so, and carries on when the window opens. Both apply to the run being prepared and are kept with a saved job, so a scheduled job can run only overnight. A long pause holds the connections of downloads in progress; if the server drops one, it resumes where it stopped.
- **Saved jobs, command line, schedule and notifications** — a copy can now be set up once and run again without anyone at the keyboard.
  - **Save as job** (Options step, Files and Site scope) keeps where you copy from and to, what is selected (the chosen items, or the site pairs) and all the options, including the filter. **Saved jobs** (top bar) lists them: *Open in wizard* connects both sites and loads the job so you can review it and press Start Copy; *Run in background now* starts it without a window; *Schedule* creates a Windows Task Scheduler task (once, daily or weekly) that runs it; *Delete* removes the job and its schedule. Library scope (ticking libraries and lists) cannot be saved yet.
  - **Command line.** `SharePointSmartCopy.exe --run-job "name"` runs a saved job without showing the window, prints progress, and exits with 0 (done, nothing failed), 1 (done, some items failed or were canceled), 2 (could not run) or 3 (command line not understood); `--list-jobs` lists the jobs; `--no-notify` skips the notification. Items the pre-copy check flags are left out and the run goes on. The report and History entry are the ones a run from the window makes.
  - **Notifications.** A job can tell a Microsoft Teams or Slack incoming webhook (nothing to register) and/or an email address (sent from the signed-in account with Microsoft Graph, which needs the optional delegated permission Mail.Send) when an unattended run ends, or only when something failed.
  - **Remember sign-in for scheduled jobs** (Settings, off by default) keeps the Microsoft sign-in between runs in a file encrypted for your Windows account (DPAPI), so a scheduled job does not need a browser. Signing out, or turning the setting off, deletes it. Anyone who can run programs as the same Windows user can use it, like a browser's saved session.
  - **Sign in as the app with a certificate** (Settings, per app registration, optional): enter the thumbprint of a certificate in the Windows certificate store whose public key is uploaded to the app registration, and the app signs in with it instead of as a person, for runs where nobody is signed in. The registration then needs Application permissions with admin consent (Microsoft Graph `Sites.FullControl.All` and SharePoint `Sites.FullControl.All`) and a real tenant ID. Forms, Flows, the Teams import, the followed-sites list and email notifications need a person and are not available in this mode; people and dates written onto copied items by the copy attribute to the app unless mapped.
- **Fix invalid names automatically** — an option on the Options step (off by default). Names and paths SharePoint would refuse used to be flagged by the pre-copy check and skipped. With the option on they are copied under a repaired name instead: spaces at the start or end and a trailing period are removed, characters SharePoint does not allow (`" * : < > ? | \ /`) become `_`, reserved names (CON, PRN, AUX, NUL, COM1-9, LPT1-9, `.lock`, a `~$` prefix, `_vti_`) get a `_`, a name over 255 characters is shortened, and when the whole destination path would pass 400 characters the file name is shortened (its extension is kept). Folders are repaired the same way, so a file always lands in the repaired folder, and each renamed item's row says what it was called. Names that cannot be repaired (for example folders so deep that the path is too long whatever the file is called) are still flagged. The Verification Report of a run that repaired names (from the report or History) matches each source item to its repaired copy (a name that was shortened only because the whole path was too long is not matched, and shows as missing).
- **Only copy files that match** — a filter card on the Options step: modified on or after / on or before a date, only these file types, leave out these types, at least / at most a size in MB, created by. Every rule that is set must match. Files that do not match are left out (the log says how many), and a folder that no matching file goes into is not created. The rules are not saved between sessions, and the Start Copy summary names them.
- **Keep both** — a fourth choice for what to do when a file already exists at the target, next to Skip, Overwrite and If newer: the incoming file is copied as `name (1).ext` (then `(2)` and so on) and the existing file is left alone. A Document Set or other container that already exists is walked like a folder, and list items that already exist are left alone.
- **"Run pre-copy check" shows what a copy would do** — besides the names and paths it flags, it counts how many files are new at the target, how many would be replaced and how many left alone (by the overwrite mode), and how many names Fix invalid names and Keep both would change or the filter would leave out. It still writes nothing.
- **"Run pre-copy check" button**  — on the Options step in Files scope, next to Start Copy. It scans the selection and checks every name and path at the destination (the same check each copy runs after its source scan), shows the items SharePoint would reject (with Save list), and writes nothing, so names can be fixed before a long copy is started. Start Copy still runs the check again before it writes, because the first scan is not kept.
- **Site size in the site picker** — each site in the Site-scope list shows the storage its site collection uses (files, versions and the recycle bin), read in the background while the list is usable, and the line under the list shows the total for the ticked sites, so a run is not started on a bigger chunk of data than meant. A site whose size cannot be read shows "size unknown"; a subsite shows the size of its site collection.
- **"Don't add an extra minor version" option (formerly "Keep version labels")** — writing the original Modified By and Modified Date on a published file makes SharePoint save a new minor version (1.0 becomes 1.1). With this option on (Copy options, on by default; it only acts in Migration API mode with Preserve metadata, on a target library that uses minor versions), minor versions are turned off on the target library for that one write and back on right after, so the file keeps its label; drafts are written with minor versions on, so they stay drafts. It applies to Migration API mode (in Enhanced REST mode the copy's own uploads would run while the library is switched off). It needs permission to change library settings on the target (without it the copy continues as before), and while a library is switched off anyone else saving in it creates a major version. If a run is stopped while a library is switched off, the next copy turns it back on.
- **Create the target site** — in Site scope, when **Check targets** finds that a target site does not exist, the row offers **Create this site** (so does the target connect screen when its address is not found). It makes the site from the source: title, description, language and kind (a group-connected Microsoft 365 site keeps its public or private setting, a communication site, a team site without a group, or a subsite when the address is under another site). The logo, theme, regional settings and hub link are not copied. A group-connected site is created through its Microsoft 365 group, so its address follows the group's mail nickname.
- **Copy site groups, members, permission levels and administrators** — an opt-in checkbox under Copy permissions in Site scope. The target gets the custom permission levels it does not have, the people in the source site's groups (Owners, Members, Visitors and custom groups, matched with the user mapping) and the same site collection administrators. People the target cannot find, security groups from another tenant and "everyone" claims are skipped and listed on the report. Sharing links and external guests are not recreated.
- **Logo and hub copy** — an opt-in checkbox in Site scope: the target gets the source's site logo (and, for a group-connected site, the group picture) and joins the same hub site. The hub is joined within one tenant only and needs a SharePoint administrator; the site theme is not copied. Each step is reported on its own row.
- **Expand all and Collapse all** — links next to Select all / Deselect all on the source tree. Expand all opens every folder three levels below each library; deeper folders open when clicked.
- **Choose what to copy in Site scope** — each ticked site in the site list has a "Choose what to copy" row that opens the site's libraries and lists as a tree, all ticked. Untick a library to leave it out, or open it and untick (or tick) folders and files: a library with some of its content chosen copies only that, with its structure. Nothing changes unless you open the row. The choice is kept in saved jobs. Custom lists are listed with the libraries, each all or nothing; pages and site settings still follow the options as before.

### Changed
- **Copy custom column values is on by default** — files copied in Files scope used to arrive without their column data (tags, statuses) unless the box was found and ticked. It adds a read and a write per file, so a very large copy runs faster with it off; a saved choice is kept.
- **"Don't add an extra minor version" is on by default** — it only acts in Migration API mode with Preserve metadata, on a target library that uses minor versions, and the run log says when a library was switched off and back on. A library an earlier run left switched off is turned back on when the target connects.
- **A ticked folder goes to a dash when something inside it is unticked** — the folder no longer copies the item that was just unticked. Select all and Deselect all now reach everything already loaded under each library, even one that was already ticked.
- **Each site's "Choose what to copy" has its own Select all and Deselect all**, and a ticked site with nothing chosen in its tree blocks Next on the Browse step.
- **The target of every site in "Target for each site" can be edited**, including the site connected first.
- **Layout and wording** — the first screen's column keeps one width whatever the address typed, the Target step says what the box is for when several sites are picked, the Copy Preview rows and the filter and speed boxes are tighter, and the Fix links option says what it changes and that the source is never touched.
- **Translations for the new options and messages** — the 473 strings added in this release (saved jobs, filters, Fix links, Create this site, Choose what to copy, the new messages and tooltips) are translated into all 29 other languages instead of showing English. They are machine translations: wording for technical terms may differ from your organization's own, and a correction is a one-line edit in the language's `Strings.<culture>.resx` file.
- **The site picker marks sites that cannot be opened** — the site search can still list a deleted site for a while. A site whose size cannot be read is now opened once in the background; one that is not found shows "not reachable", is unticked and cannot be picked or ticked by Select all.
- **Select all ticks what is inside folders** — a ticked folder or library used to show its contents unticked when opened later (the copy took them anyway); the contents now show as ticked.
- **An admin center address is refused with a clear message** — typing the SharePoint admin center (`https://contoso-admin.sharepoint.com/...`) or the Microsoft 365 admin center as the source or target used to end in a sign-in or "site not found" error that did not say why. Connect now stops before signing in and says the address is the admin center, not a site, with an example site address built from the tenant that was typed. The same check applies to the two sides of Compare.

### Fixed
- **Assess no longer lists a Site Pages library's HTML system columns as columns that cannot be recreated** — the page copy already carries a page's content and layout.
- **Enhanced REST left published files as drafts in a library with minor versions** — every upload in such a library is saved as a draft, so a published source file (1.0) arrived as an unpublished 0.2. After the file is copied, a target library with minor versions gets the file published when the source's current version is published; a draft stays a draft. The version number can differ from the source (a file published once is 1.0).
- **Two names that repair to the same name no longer overwrite each other** — with Fix invalid names on, the second one gets " (1)", " (2)" ... in its folder.
- **A logo copy from a group-connected site failed** — its logo is the group's picture, which SharePoint's own address for it does not give to this sign-in. It is now read and set through Microsoft Graph.
- **Every copied page reported "Additions to this Web site have been blocked"** — after a page was created, Smart Copy wrote its content type ("Site Page") onto it with its custom column values, and SharePoint refuses that on a page item (HTTP 500). The page itself had copied, but its custom column values never landed. The modern page types are now treated like the built-in ones and are not written again.

---

## 4.2.3 — 2026-11-29

### Added

- **Copy several sites in one run** — in Site scope the Browse step lists the sites you can reach (followed sites, subsites and a search; a site can also be added by its address), and you tick as many as you want. A **Target for each site** table gives each one its target site, filled in from the same path on the target and editable where the sites are named differently; **Check targets** confirms each before Next is enabled. **Import CSV / Export CSV** read and write the list of source and target addresses, so a migration plan can be prepared in a spreadsheet. One migration of ten sites used to mean ten runs, each with its own report.
- **Per-site results** — the copy log and the report have a **Site** column and a site filter, each site shows Copying / Done / Failed / Canceled while the run goes, and the saved report, the CSV export and History list the sites of the run. A site that fails is recorded and the next site still copies.
- **Links between the copied sites point at the copies** — navigation links, page web part addresses and lookups into another site of the same run are rewritten to the target site that replaced it, instead of pointing back at the source.
- **Assess** — reads the ticked sites without writing anything and saves a CSV of what could get in the way: lists over the 5,000-item threshold, versioning and approval settings the target must match, lists with their own permissions, lookup and managed-metadata columns, and columns of a type that cannot be recreated.
- **The CSV format for sites is explained in the window** — an **ⓘ** button next to **Import CSV** shows the two columns (Source, Target), what each must contain and an example, and **Save template** writes a starting file. A first-time user had no way to tell what the import expected.
- **Teams: choosing teams and chats are two separate steps** — the wizard is now Connect, Teams, Chats, Options, Review, Copy, Results. The Teams step lists the teams and their channels; the Chats step starts on **Don't copy any chats** (the default) and only shows the chat list, and in the administrator view the two numbered steps for finding people and adding their chats, once you choose **Copy chats**. Choosing no team goes straight to copying chats only. Both on one screen, with seven near-identical buttons (two of them labeled Select all), did not say what to do or in what order.
- **Retry failed** on the report screen goes back to Start with *Copy if newer*, so what was copied is skipped as up to date and only what failed or is missing is copied again.
- **Site groups** — a permission copy now maps the source's Owners, Members and Visitors to the target's own associated groups, and creates a group that does not exist at the target instead of dropping the people in it.
- **Add a shared form by link or ID (Forms)** — forms shared with you are not in your own list; pasting the address of its edit or response page, or the form ID, adds it to the list so it can be copied.
- **Teams: @mentions in copied chats stay mentions** when the mentioned person has a match in the target (in a channel they remain bold text); a card's text is written into the message; **Remove me as owner when the copy is done** removes the account that ran the copy from the new team when another owner remains; the copy shows real progress (channels and messages done).
- **Flows: environment variables of a solution are scanned and rewritten** — a flow that reads its site or list from an environment variable has no address in the flow file, so the old copy left it pointing at the source. Sovereign-cloud SharePoint addresses (`.us`, `.cn`, `.de`) are recognized, and an option turns the copied flows on after a live copy.
- **Throttle summary in the report** — how often SharePoint or Graph asked the run to slow down, per phase.

### Changed

- **Permission copy plans before it breaks inheritance** — a folder or list used to lose inheritance first and then find that none of its role assignments could be applied, leaving it open to nobody. Grants are resolved first, and inheritance is broken only when at least one applies. Built-in roles are matched by their role type as well as by name, so a target in another language works.
- **A library or list keeps the URL name of the source** and a custom list gets the source's versioning settings; content types are created under their parent type, and columns are recreated from the source's own definition, so required, number range, date-only, maximum length, rich text and default value settings are kept.
- **Fewer calls on large runs** — source metadata read once is reused instead of read per file, the custom-column pass no longer rewrites files that were skipped as up to date (unless re-applying metadata every run is on), empty folders are created in parallel, downloads are resumable, and the managed-metadata copy reads a whole term set in one paged call.
- **Dates are written the same way on every machine** — a Windows region that uses another date format no longer changes the timestamps in a migration package or a Teams import.
- **Diagnostics are redacted more thoroughly** — the exported bundle no longer includes the protected client secret, and tenant addresses and email addresses are removed from crash text.
- **A Teams chat's history is shared only with its own people** — the imported messages are visible to the original, mapped members of the chat; the account that ran the copy sees them only if it was one of them.
- **The Forms permission is named** — the setup text said only "the Microsoft Forms permission", which does not say what to pick when the portal lists several. The README, User Guide, PERMISSIONS file and the in-app hints now say: add **Microsoft Forms** under *APIs my organization uses* as a delegated permission, `Forms.Read` and `Responses.Read.All` (for exporting responses) on the source registration and `Forms.ReadWrite` on the target registration (`Forms.ReadWrite` and `Responses.Read.All` when one registration serves both sides). `Responses.ReadWrite` is not needed. None of them requires admin consent by default.
- **All text uses American English** — Canceled, Canceling, and similar.
- **The report says how the run ended** — a banner at the top (green, amber or red) states "N of M items failed" or "All M items were copied or were already up to date" and what to do next. **Retry failed** is the highlighted button when something failed, **Start New Copy** is highlighted when nothing did, and the other actions are grouped under "Export and verify" and "Review" instead of six identical buttons in a row.
- **The copy options say what they mean where you choose** — Migration API and Enhanced REST each have a visible one-line description (what is kept, what permission is needed), Skip is marked as the default, choosing Overwrite shows a warning that existing target files and their versions are replaced, and a line beside **Start Copy** reads "Ready to copy 6 selected items from A to B. If a file already exists: skip it." The reason Next is disabled is larger, has a warning icon, and names the fix ("Enter the target site address and click Connect to continue").
- **Settings is grouped** — the window is titled Settings, the general options (report file names, theme, language with "restart required") sit together above one "Account and support" row (Sign Out, Export diagnostics), the registration form scrolls instead of clipping its help text, and the two "Remove" buttons are now "Remove registration" and "Clear secret".
- **One highlighted button per screen** — in Forms, Compare, Flows and History a single button is the obvious next action: the Forms Reload button and the Compare Connect buttons step back to secondary, the Compare Connect buttons say which side they connect, History has a "Selected run:" caption with Verify highlighted and tooltips that say why a button is disabled, and every Forms, Flows and Teams result page ends with the same **Copy another** button.
- **Compare shows what is selected** — a line under each tree names the selected library or folder with its full path and says whether the whole library or just that folder is compared, the instructions say a folder can be picked, and a selected row stays clearly highlighted when the tree does not have the keyboard focus (it was nearly white in the light theme).
- **Compare can check several files and folders in one report** — a second mode, **Several files and folders into one target folder**, puts tick boxes and files in the source tree and takes the target folder they were copied into; each ticked item is compared with the item of the same name inside it. Checking a copy of several items used to mean one Compare per item.
- **Identity mapping lists its steps** — a one-line order of work, a tooltip with a sample CSV line, the reason **Check in target** is unavailable shown next to it, and an **Only rows that need attention** filter.
- **Connection errors offer Try again** next to Open Settings, an icon marks the report banner and the persistent connection notice so color is not the only signal, **Check targets** steps back to a normal button once every site has a confirmed target (so Next is the highlighted one), and the report filter chips explain in a tooltip that they count file rows while the tiles above also count libraries, lists and permissions. In the dark theme the drop-down lists, list and grid selection and menus now use dark colors, and the narrow count columns in the Flows tables size to their headers.
- **Buttons show when they are pressed and when you tab to them** — a clear accent outline for keyboard focus, a pressed state, a stronger disabled look, and minimum button heights; text boxes outline in the accent color when focused; tooltips appear after a short delay and stay long enough to read. In the light theme secondary and placeholder text is darker, and in the dark theme the Danger buttons use a darker red so white text on them is readable.

### Fixed

- **A Document Set or OneNote notebook is no longer skipped whole on a second run** — the earlier run left it at the target, so the next run reported it as present and never looked inside. The container is now walked like a folder: new and changed files inside are copied and its dates and authors are repaired.
- **A request that times out is reported as Failed, not Cancelled** — a slow or throttled upload used to show as "Cancelled", which looks like you stopped it and is never retried. It now says the file timed out and that running the copy again retries it.
- **A file upload that SharePoint throttles waits and tries again** — Graph answers an overloaded upload with 429 and a wait time, and the file used to fail with "SharePoint error (429)" until a re-run copied it. The upload now waits the time Graph names and sends it again, up to six times (a 503 only when it also names a wait, since one without may already have been processed).
- **Canceling a library or site copy ends it cleanly** — a cancel during a library's creation was recorded as that library failing, and when the last site was being copied the run carried on and reported the site as done. The library now shows as Cancelled, the run stops, and the site is reported as canceled.
- **Document Sets and notebooks no longer fail on a throttled copy** — Graph's native copy answered "activity limit reached" under load and the row failed. Starting the copy and checking on its progress now wait out the service's retry time and ask again.
- **A published file may become version 1.1 when its dates and authors are restored with its custom columns in Migration API mode** — SharePoint saves a new minor version whenever a published file's Created By or Modified By is written. The row now says the version changed.
- **The Editor column no longer offers a placeholder name** when the source file has no editor; the author's login is used.
- **A failing folder no longer stops a scan or the folder pass** — one folder that cannot be listed becomes a failed row and the walk continues; a folder the pre-check refused is not created.
- **A Teams copy can be resumed safely** — the saved record of what was copied is written atomically and guarded against two copies at once, a corrupt record is set aside instead of discarded, a deleted team or chat is detected, and a message POST is no longer repeated after a gateway error, which created duplicate teams and channels.
- **A form with no questions copied is a failure**, not a success saved to the record of copied forms; question IDs are checked against the source so branching is not silently broken.
- **Flows**: a form is no longer matched to itself, a canceled rewrite writes a partial report, and an unreadable entry of a package is reported instead of failing the whole scan.
- **The report history is written atomically**, and problems found while folder dates and authors are written after the report was saved are added to it.

---

## 4.2.2 — 2026-11-25

### Fixed

- **Columns whose name starts with a digit or an underscore now copy their values** — SharePoint gives a column titled, for example, "5 YearsService?" the internal name `_x0035_YearsService_x003f_`, and its REST interface calls any such name by an `OData_` prefix (`OData__x0035_YearsService_x003f_`). The app asked for the bare name, so reading a list or a library's custom columns answered "The field or property '…' does not exist" and the column's values were left out (a list copy reported the column as not copied). Reading the items, creating them at the target and updating them now use the prefixed name for these columns, so their values are copied.

---

## 4.2.1 — 2026-11-25

### Changed

- **Now runs on .NET 10** — the app and its release build moved from .NET 8, whose support has ended, to the current long-term-support release, so the bundled runtime keeps receiving security fixes. The release is still a self-contained single file, so there is nothing to install. .NET 10 needs Windows 10 version 1607 or later (the app already required 1809).
- **Security: updated the Microsoft Graph libraries** — Microsoft Graph SDK 5.51.0 → 5.105.0, with the Kiota abstractions library moved to 1.22.2 to fix an advisory (GHSA-7j59-v9qr-6fq9) where Kiota's redirect handler could pass `Cookie` and `Proxy-Authorization` headers on to a different host after a redirect. The build no longer reports a vulnerable package.

### Fixed

- **Folders and Document Sets whose Created By or Modified By is a deleted account** — a plain subfolder whose Modified By was a deleted account lost its Created By as well (the write reported no error but was not saved), and a folder with neither person resolvable became the account that ran the copy. A folder or Document Set now follows the same rules in both copy modes: if both people resolve they are kept; if only the Modified By cannot be resolved it follows the Created By; if only the Created By cannot be resolved it is the System Account; if neither can be resolved both are the System Account. When a person has to be substituted, the folder or Document Set now says so in the report, as a plain folder already did. Files are unchanged. The two overlapping log lines about folders without an email are now one.
- **Deep folders no longer fail with "The length of the URL for this request exceeds the configured maxUrlLength value"** — in Migration API mode the app lists each target folder's existing files (and looks files up by path) before deciding what to overwrite or skip, and it put the whole percent-encoded folder path in the web address. SharePoint limits the path part of an address far below its 400-character limit for an item's path (every space counts as three characters), so a deep folder was refused with an HTTP 401 and the copy stopped. The path is now sent in the query string, where the limit is much higher, so these lookups work for any path SharePoint can hold. Copying permissions on a file in a deep folder (Migration API mode) addressed the target file the same way and is fixed too.
- **One missing column no longer stops a whole list from copying** — when SharePoint said a column does not exist on the source list ("The field or property '…' does not exist"), reading the list's items failed and the list copied nothing. The app now leaves just that column out, reads the list again, copies everything else, and adds a Failed row to the report naming the column that was not copied.
- **View formatting that contains `&&`, `<` or `>`** — SharePoint refuses a view's custom formatting (JSON) set over REST with those characters bare in it ("An error occurred while parsing EntityName"), so the view copied without its formatting. The app now retries once with those characters escaped, which SharePoint accepts, and a note is added only if that also fails.

### Added

- **Built-in pre-copy check** — before anything is copied, the source scan now checks every file and folder against what SharePoint will accept at the destination, so a bad name is reported up front with its full path and the reason instead of surfacing as a cryptic error partway through a long run. It flags a name that starts or ends with a space (including the invisible non-breaking space; shown as ␣ in the message), a name that ends with a period, a name longer than 255 characters, and a destination path longer than 400 characters (measured against the destination, where the base path is often longer than the source's). If nothing is flagged the copy carries on by itself, and a green line under the progress bar (repeated on the report) says how many files and folders were checked and what for; if something is flagged, the copy pauses before anything is written to the destination and a window lists every flagged item with its reason, so you can **cancel** (the default) or **copy the rest**, or save the list as a CSV. Flagged items are kept after the run: they appear as Failed rows with the reason, a banner on the report counts them and saves the list, and they are saved with the run in History so they can be fixed at the source and copied again. The folder and OneNote-notebook work the scan used to do on its own now waits until the check has been answered, so cancelling leaves the destination untouched. The pause applies to the Files scope; in the other scopes a flagged item is reported the same way without the pause. Applies to both copy modes.

---

## 4.2.0 — 2026-11-23

### Added

- **Permissions, spelled out** — a new [PERMISSIONS.md](PERMISSIONS.md), and the same text in the README and the User Guide, starts with the permissions that Smart Copy's core job needs (`Sites.ReadWrite.All`, `Files.ReadWrite.All` and, for Migration API mode only, `AllSites.FullControl`: files, libraries, lists, sites, pages and Compare) and states that everything else is optional. Each optional feature then has its own "If you want to…" entry (managed metadata to another tenant, Forms, Flows packages and live copy, and each part of Teams) listing exactly which permissions to add, whether they are Delegated or Application, which registration needs them between two tenants, and what you see if one is missing. No short codes: every permission is named in full. The User Guide also has a new *Copying Teams* section.
- **Teams tool** — a fourth tile under Other tools opens a six-step wizard (Connect, Choose, Options, Review, Copy, Results, like Forms). Its first step signs in to the source tenant and, between two tenants, to the target tenant, each with its own Cancel and Retry, so a sign-in you did not finish can be stopped and tried again without losing the other one. It lets you **tick several teams and several chats** and copy them in one run, and **untick channels** of a team to leave them out (General is always copied; copying again with more channels ticked adds just those) (a name pattern such as `{name} (copy)`, editable per team on the Review step, two teams at a time, a failing team does not stop the others, per-team results); within a team the work is also faster: people are looked up and added several at a time, the messages of up to three channels are imported at once, replies are read ahead, and a person in several teams is looked up once. It then lists the teams and chats you can see, with each channel marked standard, private or shared, its member count and whether its files folder is reachable. Select a team to copy it to a new team, **in the same tenant or in the target tenant**: its settings, members and owners, every channel (standard, private and shared, with their own member lists), each channel's files with version history and dates, and, if you choose, each channel's **messages and replies** with their original time and author. Select a chat to copy it, and its messages, into a new chat with the same people. For a copy between two tenants the **Review step** first checks who from the source team exists in the target (found by email through the identity mapping, the same one the SharePoint copies use); anyone with no match is listed and you can map them right there or copy without them. A second run of the same copy continues into the same new team instead of creating another, and a channel whose files or messages copied cleanly is not copied again (an already imported message is recognized by its timestamp and skipped). Messages are imported with Microsoft's migration-mode API, which allows only an application sign-in: save the target registration's **client secret** in Settings and grant it the Graph application permission `Teamwork.Migrate.All` (and `ChatMember.ReadWrite.All` for chats, so the imported history is made visible to the chat's people; a copied chat is always a group chat). In a channel, a file attached to a message is linked to its copy in the new channel's Files (the files are copied before the messages for this), and is named in the text when it is not one of the channel's files or Teams refuses the link; in a chat attachments are named in the text. Tabs and cards, which include the tabs and message cards that show a OneNote notebook or a Loop page, are not copied, and reactions, edits, deleted messages and system messages are not copied; an @mention becomes plain bold text; a message whose author has no match in the target is posted as the copying user with the original author named in the text. Browsing needs the delegated Microsoft Graph permissions `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `TeamMember.Read.All` and `Chat.Read`; copying also needs `Team.Create`, `Channel.Create`, `ChannelMember.ReadWrite.All`, `TeamMember.ReadWrite.All` and `TeamSettings.ReadWrite.All`, and the optional parts `User.ReadBasic.All` (two tenants), `ChannelMessage.Read.All` and `ChatMember.Read` (messages) and `Chat.Create` (chats) (see the README).
- **Teams administrator view** — a tool for admins should not be limited to the signed-in person's own teams and chats. The *administrator view*, the default whenever the source registration has a client secret (a *Only show my own teams and chats* checkbox on the Teams Connect step switches back to the personal view), reads with the source registration's own application sign-in (its client secret) instead of your account: the list shows **every team in the tenant** (through the groups endpoint, so teams you are not a member of are included), and chats are added by **choosing people** (type a name or email, *Find people*, *Add their chats*), each person's chats listed with who is in them and a chat shared by two chosen people listed once. Microsoft treats reading other people's chats and channel messages with an application permission as a protected API that needs its own approval beyond admin consent, so a refusal now names that approval instead of a generic permission error. The permissions it needs are listed under its own "If you want to…" entry. The people filter is always shown (greyed out, with the reason, in the personal view), and **Show all people** lists the whole directory to narrow by typing and tick with Select all; adding the chats of more than five people asks first, reads four people at a time and can be stopped. A rejected source client secret no longer stops the list: the tool falls back to your own teams and chats and says why. Files of a team you are not in are still copied with your own sign-in. The team list also loads several times faster: every team's channels, members and files folders are read in parallel instead of one request after another.
- **Translations for the new Teams strings** — the Teams wizard, administrator view and permission texts added in 4.2.0 (176 strings) are translated into all 29 languages instead of showing English. They are machine translations: wording for "client secret" and a few short column labels was chosen without an existing term to match, so a native review is welcome.
- **Refusals show Microsoft's own reason** — a 401/403 from the Teams tool used to show only the permission list the app expected, so a missing role and an unapproved protected API looked identical. The message now ends with what Microsoft said (for example "API requires one of Chat.ReadBasic.All, Chat.Read.All"), which is how the missing chat permission on a test registration was found.
- **Tools whose permission is missing are grayed out with the reason** — after you connect, the app silently checks whether the app registration lists the Microsoft Forms and Teams permissions. When Entra says it does not, that tile is disabled and hovering it names what to add (the Teams tile is never disabled, because the check cannot tell "not on the registration" from "not consented yet"; it shows the same note as a warning). In the Flows tool only the live copy option is disabled (packages still work), and the dialog opens on the package source. A permission that is on the registration but not yet consented to is not blocked, because the tool's first use shows the consent screen.

### Fixed

- **Folders, Document Sets and files keep Created By and Modified By when a person has no email** — a source item created or last changed by an account without an email (System Account, SharePoint App, "Everyone", a deleted account) used to end up with the importing account as both Created By and Modified By (a folder, a Document Set or a file), and a Document Set reported a clean success. Such a person is now stamped as the System Account, the same as a Migration API package does, in both copy modes, and the run log notes how many folders were affected. A Migration API file whose Created By differs from its first version's editor (content an earlier migration tool moved) also lost its Created By and Created date when the library had no custom column; those files are now stamped after the import. In the same tenant, a person the target site cannot resolve (for example a deleted user) is left out and listed in the report instead of making the whole write fail and losing the dates with it, and when only one of Created By and Modified By could be resolved the other is no longer lost along with it. Checked live in both copy modes for folders, Document Sets and files created or changed by user / user, user / System Account and System Account / System Account, for folders created by SharePoint App and Everyone, and for a person the target cannot resolve.

---

## 4.1.7 — 2026-11-20

### Fixed

- **Document Sets keep their dates, authors and version history** — a Document Set is copied by one server-side Graph copy, and nothing afterwards reached inside it, so the set and everything in it came out stamped with the copy time and the running account, and only the newest version of each file arrived (a Verification Report showed 14 sets, 93 items and 26 date mismatches). The copy now asks for the version history (and says nothing about the name, because Graph ignores the history flag when a name is passed; if Graph refuses the flag the copy is retried the old way), and when *Preserve metadata* is on, the source and the copy are then walked side by side and each item's Created, Modified, Created By and Modified By are written back, children first. A restore that falls short is a warning on a successful row, naming the first items, not a failure. This applies in both Enhanced REST and Migration API mode, including a subfolder inside a set and a custom column value on a set. OneNote notebooks go through the same native copy and now get the same version history and restore pass; a notebook stays a notebook with all its files.
- **A Document Set copied into a library without its content type no longer fails with `e_depL_COPYMOVE_DOCSETCT_NOT_ADDED_TO_TARGET_LIST`** — the target library is checked first and the content type is added (content types switched on, the Document Sets site feature activated, the type added from the site's available types). If it cannot be added, the row says which type is missing and where to add it.
- **Created By and Modified By written through the REST metadata pass were silently ignored** — the Author/Editor values were sent as a plain login string, which SharePoint accepts without an error and then replaces with the calling account. They are now sent as the JSON array of `{"Key": login}` that person columns require, and a person already given as a login is added to the target site first. Without this the Document Set restore (and any file whose authors are restored over REST) left the running account in place.
- **Accounts without an email keep their Created By and Modified By** — Graph gives no email and no UPN for an account without a mailbox, so the person was dropped and the running account stamped instead (the same loss as on list items). The first time the scan or a metadata read meets such a person, the login SharePoint holds for that item is read and remembered against their Graph user id; every later item, and every other place that reads a person, uses that (one extra read per distinct person, not per item). This holds in both Enhanced REST and Migration API mode, for files (with one and with several versions), folders and Document Sets. A person with no email who saved only an older version of a file (never the file's own author or editor) also keeps that version, in both modes. Deleted accounts still cannot be resolved (they are reported as unresolved).
- **A file's newest version takes the item's own Created By and Modified By** — each version's author and editor came from its version record, so for a file whose item-level people differ from its version history (content an earlier migration tool moved, or an item stamped after its last save) the copy got whoever saved the version instead of the file's real people. The newest version now uses the item's own values; older versions keep their own editors. In Enhanced REST mode the same rule applies to the last step of the version replay (the re-stamp after custom column values are written, which runs for any file in a library with custom columns and used to put the version record's editor back). This applies in both Migration API and Enhanced REST mode.
- **Copying a library into the same site under a new name is no longer skipped as "already exists"** — the check added in 4.1.5 recognizes an existing target library by title or by URL name, and a copy carries the source library's URL name, so within one site the source library itself matched and the copy was skipped. The source library is now never counted as the library it is being copied to.
- **A site address typed as `http://` is corrected to `https://`** when Connect is pressed (source and target). SharePoint Online only answers over https: with `http://` the Graph calls worked but every SharePoint and Migration API call failed with AADSTS500011, leaving a half-finished copy. The SharePoint sign-in scope is https as well.

---

## 4.1.6 — 2026-11-19

### Fixed

- **List items keep their Created By and Modified By** — with *Preserve metadata* on, a copied list item had its Created and Modified dates restored but its Author and Editor left as the account running the copy, because the list-item path never read or wrote those two people fields (libraries and folders already did). The source item's creator and last editor are now read, resolved on the target site and written in the same call as the dates, for new items, for existing items that are updated, and for the final pass of a version-history replay. A person the target site has never seen is added to it first (naming one that is not in its user list failed the whole write, dates included). Someone who cannot be resolved, such as a user that does not exist in a different tenant, is left out and listed in the unresolved-users report while the dates still land. An account with no email on the site is matched by its login.

---

## 4.1.5 — 2026-11-18

### Added

- **Select all / Clear all for Structure to copy** — one click checks or unchecks the whole list. *Select all* leaves the two deliberate opt-ins (term sets and *Update existing lists*) alone; *Clear all* unchecks everything.
- **A warning before a multi-tenant copy with no user mapping** — with no domain swap and no explicit pairs, every author, editor, person column and permission principal is written to the target unchanged, and anyone who does not exist there is silently dropped or replaced; the first sign was the unresolved-users list after the run. The prompt (Copy anyway / Open user mapping / Cancel) appears only when the run writes people (Preserve metadata, Copy permissions or custom columns). A matching note on the Target step (multi-tenant, no mapping) with an **Identity mapping…** link gives the heads-up earlier, before the Options step.
- **A plain re-copy repairs views that cannot render** — a view that already exists on the target is checked before it is skipped: a filter, sort or grouping on a column the list does not have (read from the XML, so it works in any language), or SharePoint saying its field types are not installed properly, makes the app rebuild that view from the source and say so in the report. Lists copied by an older version named a column after its title (`Assigned_x0020_to`), which broke every `[Me]` view; before, repairing them meant knowing to tick *Update existing lists*.

### Changed

- **Copy managed-metadata term sets is now off by default and sits in its own "Needs extra permissions" group** (different-tenant mode), because it needs the optional `TermStore.ReadWrite.All` permission and a term-store role on the target. Hovering the group heading or the ⓘ next to the checkbox lists exactly what is needed (Graph `TermStore.ReadWrite.All` on the target and `TermStore.Read.All` on the source, admin consent, and a term-store role for the target account). *Update existing lists* moved under its own "Existing lists" heading. A setting you saved earlier keeps its value.
- **Options screen: Preserve metadata and Copy mode moved out of Advanced options** into a visible **How to copy** card — they decide how faithful the copy is, but sat collapsed where most people never looked. **Structure to copy** is now collapsed by default and shows *N of M selected* in its header; Advanced options keeps only the tuning (re-apply folder metadata, custom column values, parallel copies).

### Fixed

- **A second Site Copy no longer creates "Site Assets (2)"** — a library was only recognized as existing when SharePoint refused the create, and then by title alone, so anything that slipped past (a system library, a differing title) produced a duplicate. The target is now checked first, by title and by URL name (`SiteAssets`), and the copy adds to the library that is there.
- **Copy permissions stays visible when you turn off content copy** — the list and library permissions are copied with the structure, but the checkbox was hidden along with the file options, so a structure-only copy could apply permissions you could not see or change.
- **One rejected column no longer loses a list item** — SharePoint answers *Invalid data has been used to update the list item* without naming the column (seen on an Events item). The item is now created from its Title and the other columns are written one at a time; a column SharePoint refuses is left out and named in the item's result.

---

## 4.1.4 — 2026-11-15

### Added

- **Flows: live copy between Power Automate environments** — choose flows in a source environment and create them (off) in a target environment, through the same scan, mapping and report as packages. Solution-aware flows are listed and read; in an environment with Dataverse the flows can be created inside a chosen solution (**Create in**), with the target's connection references. Needs the Power Automate Service and PowerApps Service permissions (and optionally Dataverse `user_impersonation`); see the README.
- **Flows: columns the target list lacks are left out of the steps that write them** — instead of failing on import, with a card note, a **To review** line and a ⚠ section in the report. A column that is only filtered on or read in an expression is reported and no longer blocks Next. Two columns of a step mapped to one target column are flagged.
- **Update existing lists to match the source** (Structure to copy, off by default) — replaces same-named views and the default view, list settings, and column rules and formatting on lists and libraries that already exist; updated rows show as Success.
- **Lookup columns**: lookup site columns are created after the lists exist (bound by list title, child webs included, with their projected fields), and lookup columns on a content type are recreated on a new list.
- **Flows**: a **Sign in…** button and a typed **To** site for Single tenant mode, Alt+Left / Alt+Right for Back / Next, Enter commits a pasted list ID, a report of which connection each reference was bound to, and a safe retry (flows already created are skipped).
- **Flows: an empty target-environment list explains itself** — with two tenants the list stays empty until you sign in to the target tenant, so the box now says so; a signed-in account that lists no environments gets a message naming the usual causes (no Power Automate license, no access).
- **Flows, live copy wording**: the last step is now headed **Copy the flows to the target**, its button reads **Copy flows**, and the folder card is called **Report folder** and says what it is for (live copy saves no flow files, only the report). Before, it reused the package wording, including a line saying nothing is sent to either tenant.
- **Forms**: a note on how many questions carry images that still point at the source, a question-level progress count, **Sign in again** can switch the target account, and the list header says only your own forms are listed.

### Changed

- **Disconnect** on the Connect step signs the account out, so the next Connect asks for a sign-in.
- The Flows form check in Single tenant mode compares the form's tenant with the signed-in tenant, so a package exported from another tenant can be imported.
- A column you chose yourself (or a loaded mapping) now wins over an automatic match to the same target column, which steps aside and says which column took it; one conflict that affects 19 steps is one line ("in 19 steps"), not 19.
- Power Automate calls follow paging, retry throttling and brief service errors, and report a timeout as an error instead of a cancel. A connection counts as connected only when every status is OK.
- A copied view's filter, sort, grouping and totals on a column the target lacks are left out (with a note), and view settings are applied one at a time, so one rejected setting no longer drops the filter. `AggregationsStatus = Off` is no longer sent (SharePoint rejects it).
- New columns created from XML (person, choice, managed metadata, lookup) keep the source's internal name.

### Fixed

- **A brief file lock no longer wipes the saved form IDs** (Forms ↔ Flows map).
- **A form is no longer lost when you cancel during its image check.**
- A column drop-down on the Lists & columns step no longer crashes (*Can only change SelectedItems collection in multiple selection modes*); grid edits refresh after the input settles.
- A site URL is no longer rewritten inside a longer name (`sites/HR` in `sites/HR%20Team` or `sites/HR.Team`); a per-list column rename is no longer renamed again by a global one; embedded `@{…}` expressions and `''` inside OData text no longer confuse column renames; loop and trigger reads of a column are renamed; a list named by title is matched; one unreadable flow file no longer stops a package.
- **Creating flows is never retried after a gateway error** — a 502, 503 or 504 (or a dropped connection) does not say whether the create went through, and a second try could make a duplicate flow; only throttling (429), where nothing was processed, is retried. Reads are still retried.
- **Forms "Sign in again" keeps the account you chose** — before, the chosen account lasted only until the first token refresh, after which forms were created in the old one while the screen named the new one.
- Cancelling a live copy before any flow is created no longer shows a "0 flows created" result, a role or permission error that stops the copy lists the flows that were not attempted, and copying into the environment you read from asks first.
- Cancelling a live copy still writes its report; a Live Write with no target environment says why.
- **A choice column mapped to a text, number, date or yes/no column no longer fails the import** with *The API operation does not contain a definition for parameter 'item/<column>/Value'*. The step's key now follows the target column's type (a choice is written as `item/<column>/Value`, the others as `item/<column>`), the required values the tool adds do the same, and the report lists each key that changed form.

---

## 4.1.3 — 2026-11-06

### Added

- **Views are copied with a new list or library** — the shared views of a list or library the app creates are recreated on the target: filter, sorting and grouping, columns and their order, row limit and paging, totals, column and view formatting, and which view is the default. A view the new list already has by that name (its built-in *All Items* / *All Documents*) is updated instead of duplicated. Columns the target does not have are left out of the view, and a filter that names a missing column is left out (the view is still created); both are listed in the report. Personal and hidden views are skipped. Calendar, Gantt, datasheet and modern board views are created with their own view type and data; any other view type is skipped with a note.
- **List settings are copied** — content approval, check-out (libraries), attachments (lists), open in browser (libraries), folder creation, search visibility, draft version visibility, item-level security and the list's own validation rule. Each setting is applied on its own, so one that does not apply or is refused never blocks the others. Content approval, check-out and draft visibility are switched on only after every file and the metadata passes are done, because on the empty new list they would change how the copy's own writes behave (checked-out files, drafts pending approval).
- **Column validation rules and formatting** — a column's validation formula and message and its JSON formatting are copied onto the matching target column.
- **Content types** — custom content types of a source list are created on the target site (SharePoint derives every type created over REST from *Item*, whatever parent the source had), added to the list, and the list's columns that the source type carries are recreated so they sit on the new type (SharePoint cannot link an existing column to a type over REST; a lookup or managed-metadata column is reported instead of recreated, and so is any column when the list already holds data). Copied list items are created on, or updated to, the target list's content type of the same name. Files in a library are put on their content type in the same single write that already sets their custom columns, dates and authors (both Enhanced REST and Migration API) — only when the type carries every column being written, since a column the type lacks is silently not stored — when custom columns are being copied; only custom types are carried, so ordinary Documents cost no extra write. Folders (including Document Sets, where the target has them) are put on their content type in both modes, before the folder's dates and authors are re-applied. Setting a type by name through `ValidateUpdateListItem` works for files, folders and list items, and a Modified date sent in the same call is kept.
- **Library document template and folder default values** — the library's document template is copied into the target's Forms folder and set as its template; folder default column values (`client_LocationBasedDefaults.html`) are copied with their folder paths pointed at the target library, together with the rule that applies them to new files.
- **Site scope also copies site-wide definitions** — before any list is created: custom site columns (lookup columns are skipped, and managed-metadata columns in a cross-tenant copy), custom site content types (without their own columns: those cannot be linked over REST), the left and top navigation (links whose title already exists are left alone; addresses into the source site point at the target site), and site settings (description, quick launch, tree view, horizontal quick launch, mega menu and minimal download options; not the title, the time zone, the regional settings — SharePoint refuses to write them over REST — or search visibility, which needs a higher permission). Site permissions keep using the existing **Copy permissions** option. A *Site columns, content types, navigation and settings* row in the results lists anything that could not be copied.

- **Lists and libraries that already exist on the target get what they lack** — when a list or library of the same name is already on the target, the content types it does not have and the views whose title it does not have are added (it keeps every view, setting, column rule, template and default value it already has, and its default view does not change). Needs the custom columns option (always on in Library and Site scope).
- **Content type document templates (libraries)** — a custom content type's own template file is copied into the new library's Forms folder and set as the template of the library's copy of the type. A site content type's own system folder refuses every REST write even for a site admin, so a template is not copied for the site-level type in Site scope.

- **"Structure to copy" on the Options screen** — a new section (Library and Site scope, open by default) lists every kind of structure the copy recreates, each with its own checkbox, all on by default: views, list settings, content types and their templates, column validation and formatting, library template and folder defaults, and in Site scope site columns and content types, navigation and site settings. The lookup-list and term-set options moved into it. Before, all of this was copied silently with no way to see or switch it. The run summary stored with the report lists the structure that run copied. Site navigation is now controlled by the same checkbox in both places it was copied.
- **Lookup columns resolve by item** — a lookup value for an item copied in the same run is matched by the original item instead of its display text, so duplicate titles no longer collapse onto the lowest ID; text matching remains the fallback for items copied earlier. The run report ends with a *Lookup values* line (by item / by text / not found).
- **Also copy lists that my lists look up** (Library scope, on by default) — the custom lists a selected list's Lookup columns point at are added to the copy, repeating until nothing new is needed.
- **Lookups to a child web** are recreated against the same-named list in the same child web at the target, and their values are matched against that child web.
- **Projected (additional) lookup fields** are recreated on a new list after its lookup column (`addDependentLookupField`).
- **Column mapping dialog shows lookup and managed-metadata status** — under each lookup column the list it looks up, under each managed-metadata column whether its term set will be copied. A new Options checkbox, *Copy managed-metadata term sets to the target tenant* (different-tenant mode, on by default), turns the term set copy off.
- **Managed metadata across tenants** — a managed-metadata column whose term set is not in the target term store now gets the term set copied through Microsoft Graph (group, set, terms with hierarchy, labels, synonyms, descriptions, properties), the column bound to the copy, and each value remapped to the new term GUID. Needs the optional delegated `TermStore.ReadWrite.All` permission and a term store role; without them the column is reported as not created instead of being skipped silently. A *Managed metadata* line in the report shows sets copied and values remapped or left out. Checked live only as a copy into a second group of the same term store, not across tenants.

### Changed

- **One version history setting for files and list items** — the separate *List item version history* row (*Same as files / All versions / Current only*) is gone. List items now always follow the **Copy version history** checkbox and its all / latest N choice, which is what the row did by default. An older saved choice for that row is ignored. To copy list history without file history (or the reverse), run the copy twice with different settings.
- **Options screen: one Column mapping button, and structure-only copy is spelled out** — the Column mapping button appeared twice (the card at the top of Options, added so it is not buried, and a second copy inside Advanced options that was never removed); the Advanced copy is gone. The Library/Site checkbox that turns content off was labeled *Copy library content (files)* with a tooltip from before views, content types and settings were copied. It now reads *Copy files and list items (content)*, a line under it says *Structure only: columns, views, settings and content types are copied, but no files or list items* when it is off, and the tooltip lists what is copied.
- **Single tenant: the Connect step shows which app registration and tenant the sign-in uses** — in single-tenant mode nothing said which registration (and so which tenant) the one sign-in goes to, although the registration's Tenant ID decides that (a specific tenant can only sign in to that directory; empty or `common` accepts any). A card on the Connect step now has a dropdown to choose the registration (the same list as in Settings, so switching tenants takes one click) and, under a **Show more** link that folds the explanation away by default, names its tenant, explains how to connect a site on a different tenant, and links to Settings; the Tenant ID box in Settings explains the same.
- **Error and status messages can be selected and copied** — the connection error banners on the main window, the Forms and Flows status lines, the Forms target and list messages, and the Flows package and source warnings are read-only text boxes instead of labels.
- **Rewrite report names are unique** — `rewrite-report - <package> - <date-time>.md` / `.html` (more than one package: `<first package> and N more`), so reports of several runs in one folder no longer overwrite each other. The updated package defaults to `<name> - migrated`.
- **Forms: Cancel next to the target sign-in button** — a pending sign-in can be cancelled right where it was started.
- **New optional permission: Graph `TermStore.ReadWrite.All`** — only for copying managed-metadata term sets to a different tenant (delegated, admin consent on the target registration, `TermStore.Read.All` on the source registration in different-tenant mode; the target account also needs a term store role). Nothing else asks for it and existing registrations keep working. The README and User Guide permission tables and the setup steps now list it next to the optional Microsoft Forms permission.

### Fixed

- **A copied page lost its title** — the page title was rebuilt from the file name (`my-page` became `my page`); the source page's title is now copied. A page that copies but cannot be published is reported as a draft instead of passing silently.
- **Single tenant: switching the source URL to another tenant kept signing in to the first one** — after any sign-in the app reused that account silently for every later Connect, so a URL on a different tenant never prompted (and then failed or showed the old tenant's account). A Connect for a URL whose SharePoint tenant differs from the one signed in to now clears the sign-in and asks again. If it still signs in to the old tenant, the app registration's *Tenant ID* is the reason (see the User Guide troubleshooting).
- **A Migration API copy renamed the target library to its URL name** — the import manifest took the library title from the last segment of its URL, so a library titled *Project Files* (at `/ProjectFiles`) was retitled *ProjectFiles* by every Migration API copy. It now uses the library's real title and keeps the URL name for the root folder only.
- **Empty folders kept the copy time in Migration API mode** — the post-import correction covered only folders that hold files, so an empty folder's dates and authors were never restored. Empty folders are now included.
- **A date custom column made a file lose all its custom column values** — in a file copy (both modes) a date column's value was written as a UTC ISO string (...T...Z), which ValidateUpdateListItem rejects (Enter a date like 2/23/2012); that write is all-or-nothing, so every other custom column value on the file was dropped with it, and only a per-file warning showed it. Date values are now converted to the site-local form first, as the list-item path already did. Text, note, choice, multi-choice, number, date, yes/no, person, link, currency and lookup values now all arrive.

### Notes

- Settings, column rules, the library template and folder default values are copied only to lists and libraries the app creates; ones that already exist get only the missing content types and views. This includes views (creation needs the `parameters` form with `Query`), calendar, Gantt and datasheet views, list settings, column rules and formatting, the library template, a content type's template in a library, the folder-defaults file and its rule, content type by name on files, folders and items, additive mode, and a real site-to-site Site-scope copy of site columns, site content types, left and top navigation (with addresses pointed at the target and child links) and site settings, which a second run does not repeat. Modern board views are created with the source's view type. The generated links under the *Recent* navigation node are not copied. A failure shows as a note on the list's result row.
- Not copied: the content type of files in a library with no custom columns or when custom columns are off; real Document Set creation (welcome page, shared columns; a copied folder is only set to the type); the site time zone.

---

## 4.1.2 — 2026-10-27

### Fixed

- **List item version history kept the connection account as editor on every version** — a version edited by someone else showed the account that ran the copy. Three causes: Editor/Author were sent as a plain login string, which SharePoint accepted but ignored (they are now sent in the documented JSON form, `[{"Key": login}]`); a guest's real login on the target is the `user_ext.com#EXT#@tenant` form, so the plain `i:0#.f|membership|<email>` never matched them (the person is now resolved through the target site, by ensureuser and then the site's user list); and the final in-place pass that applies people, lookup and taxonomy columns re-stamped the current version as the connection account, so an item whose last editor was someone else lost it (the last version's editor is now sent in that pass). The same site-based resolution applies to the Author/Editor stamped on files and folders.

---

## 4.1.1 — 2026-10-26

### Added

- **List item version history** — copying a list used to give every item one version, although the Copy version history option and the README implied history copied for everything (only file versions in document libraries did). A new item is now created from its oldest version and each later version is replayed with its own values, Modified date and editor, so the copy shows the same version labels (for example, 4 source versions give 1.0–4.0 with matching values and dates). A **List item version history** option (Library and Site scopes) chooses *Same as files* (the default: follows Copy versions and All / Latest N), *All versions* or *Current only*. Items that already exist on the target keep their own history. Text, number, choice, yes/no and date columns follow the history; people, lookup, taxonomy and link columns copy their current value only. Each replayed version is one extra write, so a large list takes longer with history on. Replaying needs `ValidateUpdateListItem` with `bNewDocumentUpdate=false` (the value `true` creates no version) and an item created with its first version's values, so no empty extra first version appears.

### Changed

- **Lists show in Site scope on the Options screen** — only Library scope loaded custom lists, so a Site copy never listed them and the list item version option could not apply. Site scope now loads them too (as top-level entries without expandable items).
- **List item version option appears only when it applies** — it is shown when list items will be copied (a custom list or some of its items is selected in Library scope, or, in Site scope, the site has lists and Copy library content is on), not for every Library or Site copy.
- **Target step no longer jumps while typing a URL** — the step's grid sized itself to its content, so a longer target URL widened the columns and shifted the whole layout. The grid now stretches to a fixed maximum width and the connected-site banner wraps.

### Fixed

- **Activity logs were empty** — every `activity-*.log` stopped at its two header lines. The writer read `ChannelReader.Count`, which throws on a single-reader channel, and the silent catch ended the log on the first line, so a failed run left nothing to diagnose (a 14-minute run with 5,897 "Invalid request" failures had no log). The writer now drains the queue with `TryRead` and flushes each burst.

---

## 4.1.0 — 2026-10-26

### Added

- **Forms tool (Browse step → Other tools → Forms)** — four guided steps (Forms, Target, Copy, Results) like the file copy: the target has its own step with an explicit sign-in, and a results dashboard shows copied / with warnings / failed counts, questions copied, duration, and a per-form table with reasons, plus Open selected copy and Export results (Excel). copies Microsoft Forms to the target account with every question type, choice branching, quiz type, settings, and theme, keeping the original question IDs. Exports a form's responses to Excel (responses can't be re-submitted). It uses the unofficial Microsoft Forms web API, which Microsoft does not document or support, so the dialog says so. Ranking, Likert and the form's logo, background and header images are copied too. Each copy is recorded in a local form ID map (`%APPDATA%\SharePointSmartCopy\forms-id-map.json`) for the Flows tool.
- **Flows tool (Browse step → Other tools → Flows)** — six guided steps (Packages, Sites, Lists & columns, Forms & email, Write, Report) with an automatic scan, automatic list and column matching on entry, and a report dashboard with a what-to-do-next checklist. Rewrites exported Power Automate flow packages (.zip) so they point at the target: it reads each source list's name through your connection, finds the same-named list on the target, matches columns by internal then display name, and also rewrites sites, copied form IDs, and a whole email domain. Writes patched packages and a report (including anything still pointing at the source) to a separate folder; the originals are never modified. Connections can't be moved between tenants and must be recreated and re-selected after import. After scanning, a table shows which services the flows use (SharePoint, Forms, Outlook, Teams, Planner, Excel, OneDrive, Approvals...) and which of them the tool rewrites or only reports. The column mapping is an editable grid, pre-filled by automatic matching (same name, same display name, then a similar name), with a dropdown of the target list's columns per row; the same column can map differently on different lists. Target lists and forms can also be chosen by hand: paste a list GUID or list-settings link, or a form ID or form edit-page link.
- **Forms tool refinements** — a filter box and an **Already copied** column on the forms list (from the local form ID map, which now also records the target account and date), a confirmation before copying a form to an account it was already copied to, Cancel for loading, sign-in and export (not only the copy), a confirmation when closing during a copy, and response export with real date cells, a score column when the responses carry one, and a **One workbook** option (one sheet per form). Forms API calls retry on throttling and on an expired token.
- **Flows tool refinements** — a **Load mapping…** button restores a saved mapping, an **Other values** table maps individual email addresses, the tenant ID and library paths, each form ID is checked against the source tenant, solution exports (a `Workflows` folder) are read as well as legacy packages, and the report gains **What these flows use** and **To do after import** sections plus an HTML copy (`rewrite-report.html`). List lookups run four at a time. The Sites step has a **Connections** card with explicit source and target sign-in, every step explains what it does and why, an activity list shows progress, and **Cancel** stops a pending browser sign-in in the Flows and Forms tools so it can be retried in another browser. The Forms & email step fills in the target tenant ID, the target account's address and the email domains from your sign-ins (empty cells only, with a note), lists the target account's forms to pick from (or paste an ID), the Lists & columns step shows one card per list (used by which flows, its name and every column on the source, a target-list dropdown defaulting to the same-named list, and a column mapping for the target list), and the Write step lets you name the updated package(s) with a `{name}` pattern and a live preview.
- **Flows tool redesign** — all six steps follow one layout: SOURCE (grey) and TARGET (blue) panes with tenant addresses, status chips (Ready, Needs a look, Can't read, Info), one warning at a time, a one-line "what happens" with an expandable "why", and a collapsible one-line activity strip. Lists & columns shows the source list's name (not its ID), its columns, a target-list dropdown and a column mapping side by side; a list that cannot be read still offers a mapping from the flow's own column names, and a list whose ID is already on the target says so. Packages is a list with per-package flows and drag-and-drop; Sites is simpler (the advanced "read from" column is hidden unless needed); Forms & email groups values and marks what was filled in from sign-ins; Write opens with a "Ready to write?" checklist with links to the step that fixes each item; Report lists what to review. Fixed: a card stayed "needs a look" after its columns were fixed, "✓" shown when columns could not be read, a stale "Reading…" footer, and unreadable text in the dark theme.
- **Flows tool checks before you can go on** — the Sites, Lists & columns and Forms & email steps keep **Next** off, and say why in the footer, while something would make the imported flows fail: the target is not signed in (Multi-tenant) or a site has no target, a list has no target list, a column the flows use is not on the target list, a column the target list requires is not filled in by a "Create item" step (import error "missing required property"), or a form has no valid target ID. When a required column is left out by a Create item step, the list shows a box to type the value for it, and the tool adds that value to those steps in the updated package (saved in the mapping file as `RequiredValues`). A list that would fail shows the reasons and a **Check again** button, which re-reads the target list after you fix it in SharePoint and keeps your column choices.
- **Flows tool follow-ups** — **Write updated packages** now opens a Save As dialog for each package (name pre-filled from the Save as card), so you choose where and under what name every updated copy is saved; an original can never be overwritten, and Cancel writes nothing. each package now has its own **Save as** name on the Write step (with **Keep the original names** and **Add ' - migrated'**), form names load automatically when you reach Forms & email (the button remains as a retry), the Report step has a **Back** button, and "What these flows use" is open by default. When every site in a loaded package is already on the target tenant (a package this tool wrote), one warning explains it and offers **Remove these packages**; the tool also remembers the packages it wrote. Other values no longer offer target emails or the target tenant ID as the source value.
- **Browse step: "Other tools" row** — the four copy-scope tiles are back to one row. Below them, a lighter **Other tools** row holds **Compare** (moved out of the app bar, so the header now has just History and Settings), **Forms** and **Flows**. Compare is still available on the Report step.
- **Permissions by feature** — the README and User Guide now include a matrix showing which API permissions each feature needs (for example, Flows needs neither the Microsoft Forms permission nor `AllSites.FullControl`).
- **Microsoft Forms permission** — the Forms tool needs the delegated Microsoft Forms permission on the app registration (see the User Guide). Existing features are unaffected without it.

### Changed

- **Translations complete** — all 741 strings that were English-only (the whole Forms and Flows tools, sign-in and consent errors, dialog text, the new Other tools row) are now translated into all 29 other languages. `Tools/CheckResxKeys.ps1` lists any key missing from a language and any `{0}`-style placeholder that differs from English, so a gap can no longer slip in unnoticed.
- **CSV exports open correctly in Excel** — the copy report and the saved-run report are written as UTF-8 with a byte-order mark, so accented, Cyrillic, CJK, Arabic and Hebrew file names no longer turn into garbage. One shared writer now serves both.
- **Dialog buttons are consistent** — Forms and Flows use the same **← Back** and **Close** labels as the rest of the app, and Esc closes them (it asks first if work is still running). The column mapping dialog also closes on Esc.
- **Multi-line text boxes start at the top** — the copy log in the Forms dialog (and the activity log in Flows) centered a short text vertically, so it floated in the middle of an empty box. Every text box that holds several lines or wraps now aligns to the top; one-line inputs stay centered.
- **Report summary tiles reachable by keyboard** — the Failed and Skipped tiles can be focused with Tab and activated with Enter or Space; Space on a tree checkbox now follows the same unchecked / all / items-only cycle as the mouse.
- **Toast notifications stand out in the dark theme**, and "Up to date" / "Already exists" in the Details column are localized.
- **Diagnostics export** no longer includes activity logs: those hold file names, site URLs and SharePoint's own error reports, which the export promised to leave out.

### Fixed

- **Migration API: a failure after overwrite deletes now says what happened** — the manifest upload shares the data upload's retry policy, and if preparing a batch still fails after existing target files were removed, those files report that they are missing from the target and need a re-run, instead of a bare network error.
- **Migration API: one failing library no longer fails the rest** — a library-level error is contained to that library's files.
- **Migration API: other hardening** — a job that reports no progress for two hours is given up on instead of being polled forever; a resumed download only continues if the source file is unchanged (ETag / If-Match), and starts over if it changed; throttle waits, connection resets and permanent errors (403/404/410) have separate retry budgets; a non-GET request is no longer repeated after a bare 503; download responses are released on errors; overwrite deletes run four at a time; cancel now reaches the folder lookup, delete and job-submit calls.
- **Crash recovery** no longer records not-yet-started files as finished (they stayed "Pending" after a recovered run).
- **List item permissions** are shown on the item's own row (every item used to overwrite the list's row), and a failure to read whether the source has its own permissions is reported on the item instead of silently skipping the permission copy.
- **Flows: stale matches after changing a site target** — going back and changing a site's target now re-matches the lists on the new site.
- **Flows: adding or removing a package keeps what you entered** (site targets, "read from" edits, form IDs, replacement values) instead of resetting every table; **Start over** also clears the email-domain mapping.
- **Flows: rewrite accuracy** — renaming columns can no longer overwrite a value when one rename's new name is another's old name (and a clash is skipped and reported); bare column names in `$filter` are renamed only outside quoted values; `contoso.com` no longer matches inside `contoso.com.au`; a tenant-root site mapping no longer rewrites sub-sites; list IDs written as `%7B…%7D` are rewritten; an unwritable output folder or a package with an unexpected shape fails that package instead of the whole run.
- **Forms load automatically** — the Forms dialog reads your forms as soon as it opens (you may be asked to sign in) instead of waiting for a click on **Load my forms**. The button remains as **Reload forms** and as the retry when the first attempt fails or is cancelled.
- **Copy text from anywhere** — right-click any text in the app (a grid cell, a status line, a hint, a title) and choose **Copy**. Grid cells copy the whole cell, so a long Details message can be pasted into an email. Text boxes, buttons and combo boxes keep their own behavior.
- **Forms: logo and images** — a form's logo, background and header cannot be set by patching the form (the service accepts the request and changes nothing; the files belong to the source form). The copy now uploads each image to the new form the way the Forms web app does (the file itself, sent to the form's image endpoint), checks that it really is on the form, and points the copied theme at the new background instead of the source form's. If an image still cannot be added, a copy of the file is saved under `Documents\SharePointSmartCopy\Forms images` and the warning names the file so it can be added by hand. The result of every attempt is in `formscopy-<date>.log`.
- **Forms: image warnings are now accurate** — the copy no longer says an image "was not copied" just because the source had one (the background was being carried over all along). After the copy the target form is read back; an image that is missing is patched once more on its own and checked again, and only an image that still did not arrive is reported, with a new wording that asks you to set it again in Microsoft Forms. The source and target image values are written to the `formscopy-<date>.log` file so a logo or header that does not copy can be diagnosed.
- **Forms: Ranking and Likert questions** — the repair that re-applies their options now uses the question ID the target actually assigned, compares the options as JSON instead of text, reads the question back after the repair and warns if it still differs from the source (instead of a silently wrong question). The full source, request and response for these questions is written to `%LOCALAPPDATA%\SharePointSmartCopy\Logs\formscopy-<date>.log` (left out of the diagnostics export) so a copy that still comes out wrong can be diagnosed from the real payloads. The options turned out not to be part of the question at all: Ranking options and the Likert answer scale are a separate "choices" collection of the question, which creating the question never copied. They are now read from the source and written to the copy (the default choice is updated in place, the rest are added, extra defaults removed).
- **Forms: branching and cancel** — branching rules are applied after the questions exist; cancelling mid-copy lists the partial form (with its ID) in the results; a gateway error no longer retries the create or question POST (which could duplicate a form); a damaged ID-map file is kept aside as `.corrupt-<time>` instead of being overwritten; response export clips cells over Excel's size limit instead of failing.

---

## 4.0.2 — 2026-10-22

### Changed

- **Each list now gets its own destination on the Target step** — when several lists had items selected, a single "Destination List" picker applied to all of them (every list's items landed in the one list you chose), with nothing saying which list it was for. The Target step now shows one card per source list, naming the list and letting you pick an existing target list or create a new one for it. Each defaults to the same-named target list if there is one, otherwise to creating a new list with the source name. The Options-step mapping is still shared and is based on the first existing destination.

### Fixed

- **Unchecking items under an "items only" list is now honored** — moving a list's checkbox to the middle (items-only) state ticks every loaded item, but the copy then ignored the item checkboxes entirely, so a user who unchecked all but one item still got every item copied and reported. When some items are checked and some aren't, only the checked ones are copied; with all checked, or the list never expanded, it still copies everything.
- **Lists and libraries with Lookup columns no longer fail to read (HTTP 400)** — the source read asked SharePoint for `Column/LookupId` and `Column/LookupValue`, which aren't fields on the lookup's target list, so any list with a lookup column was created at the target but copied zero items (the same query broke custom-column reads for libraries). Lookups are now read as `Column/Id` plus the column's show field, so lookups that show a column other than Title work. If SharePoint still rejects the show field, the read retries with IDs only instead of failing the whole list.

---

## 4.0.1 — 2026-10-21

### Fixed

- **Lookup values on copied list items now resolve** — custom-list item copy sent the lookup's display text, which `ValidateUpdateListItem` doesn't accept (it needs the target item's ID), so lookup values on list items failed or came out blank. They are now resolved to target item IDs the same way file columns are, and unresolved or partly-resolved values are reported on the item. The same write also stopped reporting read-only system fields as field errors.
- **"Create in target" for a missing Lookup column now works in Files scope** — the source site wasn't passed along, so the matching target list couldn't be found and the column was never created.
- **Site scope copies lists before files, and creates every list and library first** — a library's Lookup column that pointed at a custom list (or a list that pointed at a later list) couldn't be created because that list didn't exist yet, and its values had nothing to resolve against. Site scope now creates all libraries and lists, re-adds any column that couldn't bind the first time, copies custom-list items in lookup-dependency order, and only then copies library files. Lookups that point at a *document library's* files still depend on copy order, since libraries are copied last.
- **A lookup value is no longer remembered as "not found" across runs** — the lookup cache lived for the whole app session and also kept "no such value" forever, so after copying a lookup list's items and re-running, files kept failing until the app was restarted. The cache is now cleared at the start of every run, and a miss is remembered for only 90 seconds.
- **Lookups with duplicate display text resolve consistently** — the query had no ordering, so which of two same-titled items won was arbitrary; it is now always the lowest ID.
- **A clearer message when the target column isn't a Lookup** — a same-named Text (or other) column already at the target used to report only "lookup unresolved"; it now names the target column's type and says to rename or remove it. The message is translated in all 30 languages.
- **Library scope copies lookup lists first** — selected custom lists are now copied in lookup-dependency order, as Site scope already does.

### Known limitations (lookups)

Documented in the User Guide under *Troubleshooting → Lookup columns*; deliberately not addressed:

- Lookups to a list on a **different site** are not recreated and their values are skipped.
- Lookups to a **document library's** files depend on copy order (libraries are copied last).
- **Duplicate display text** can't be told apart — matching is by text, not by original item identity (that would need a source-to-target item-ID map).
- In **Library scope**, libraries are still copied before the selected lists, so a library column that looks up one of those lists may need a second run; only Site scope creates everything up front.

---

## 4.0.0 — 2026-10-13

### Added

- **Copy between two Microsoft 365 tenants (Multi-tenant mode)** — a **Connection: Single tenant / Multi-tenant** switch on the first screen. In Multi-tenant mode the source and the target each sign in with their own app registration and account (chosen right under the switch; the title bar shows "Source: … · Target: …"), and every Graph and SharePoint request is routed to the right tenant's token by site host or drive ID. Single-tenant mode is unchanged: the router has nothing registered and always returns the one sign-in. A request for a host or drive that was never connected now fails with a clear "reconnect" message instead of quietly using the other tenant's token. Setups with guest accounts, conditional access or very large libraries may behave differently, so try a small library first and report anything unexpected.
- **Identity mapping with a user table** — people and groups are different accounts in each tenant, so the **Identity mapping…** dialog is now a table of *source user → target user* (groups by name) on top of an optional email-domain swap. It supports Add/Remove, CSV import and export (quoted fields, header row), and **Fill targets from domain swap**. Rows with a problem (blank cell, duplicate source, source equal to target) are highlighted and block saving. **Check in target** looks each target email up in the target tenant and shows ✓ Found / ✗ Not found. The mapping is applied wherever an identity is written: migration-package users, file and folder author/editor, person columns and permission principals. Earlier text-box pairs convert automatically.
- **Unresolved users are reported, and can be mapped** — a cross-tenant run records every person the target tenant could not find (needed as an author, editor, permission or person column), including a pre-check of the authors and editors named in a Migration API package, which was never validated before. The report shows a banner with **Map these users…**, which opens the table pre-filled with them; **History → Map unresolved users…** does the same for older runs. Saving a mapping affects the next run — Copy if newer skips files that are already up to date, so authors already stamped are only re-stamped by an Overwrite run.
- **Crash recovery and Resume** — every run now journals its finished rows as it goes, so a crash, kill or power loss no longer leaves no History entry and nothing to verify; the next launch recovers the run as an **INTERRUPTED** entry. **History → Resume / run again** reconnects and re-runs a saved file selection with Copy if newer, so only what is missing or changed transfers.
- **Large Migration API versions stream through encrypted temp files** — a version of 500 MB or more is downloaded to a temp file, encrypted by streaming (MD5 computed over the ciphertext as it is written, the same bytes the in-memory path hashed) and uploaded from the file. The 2 GB-per-version ceiling is gone, and a multi-GB version no longer costs its size twice in memory. Smaller versions take the original path unchanged. The temp files delete themselves, including if the app dies.
- **Hyperlink and Currency columns are copied** — both were silently skipped before. (Image and Location columns still are.)
- **Diagnostics** — **Settings → Export diagnostics…** saves a zip of recent logs, system info and settings with organization details redacted (no reports, file names or site URLs). Unhandled background-thread and unobserved-task exceptions now write a `crash-*.log` instead of vanishing, logs carry full timestamps and the build/culture, and logs older than 60 days are pruned.
- **Friendlier everyday UI** — a first-run banner that points to Settings; connection errors in plain language with an **Open Settings** button (missing consent, wrong tenant ID, missing redirect, 403/404…) instead of a clipped raw message; the footer says *why* Next is disabled; a confirmation before closing or cancelling a running copy and before switching connection mode; taskbar progress (red after a run with failures) and a taskbar flash when a run finishes in the background; a **View report** button in the completion line; a resizable activity feed; Failed/Skipped summary tiles that filter the list; **Compare source & target** and **Open History** on the report; column mapping surfaced outside the collapsed Advanced options; Enter connects from the URL boxes and Esc closes dialogs; the ⓘ help icons are reachable by keyboard.

### Changed

- **Saving Settings no longer signs you out** unless the app registrations actually changed — changing only the theme or language used to reconfigure sign-in (and, in Multi-tenant mode, disconnect both sites).
- **Folder metadata is written in the order the file path already used** — the dates PATCH first, author/editor last — because the Graph `fileSystemInfo` PATCH re-stamps the item as the migrating account; the old order left every Enhanced REST folder's Modified By set to the copying account. Failures in either write are now reported in the activity log instead of discarded.
- **Copy-log sorting works in every language and covers the custom-field columns** — it matched on the English header text, so it silently did nothing in the other 29 languages.
- **Layouts wrap instead of clipping** — the Options column, label-plus-help rows, report toolbar and Settings footer wrap, and Settings, Identity mapping and History are resizable, so long translations (German, Finnish…) fit. Progress sentences are single translatable strings built from each language's existing wording.
- **Dark-theme text contrast** — links, glyphs and the setup text in Settings use a lighter accent that clears 4.5:1; the standard accent is only about 3:1 on dark surfaces.
- **The title bar no longer runs the account text under the app name** — the signed-in account(s) sat in a fixed-width box on top of the logo text, which the longer Multi-tenant text ("Source: … · Target: …") made visible on a narrow window. The text now takes only the room the buttons leave and trims with an ellipsis (the full text is the tooltip).
- **"Azure AD" is now "Microsoft Entra ID"** in the interface and the User Guide.
- **Internal** — `CopyService.ExecuteAsync` takes a named `CopyRunOptions` record instead of 26 positional parameters (the 3.4.0 "missing argument at one of four call sites" bug class), and `SharePointService` and `MainViewModel` are split into partial-class files by area (a pure move, verified line for line).

### Fixed

- **Permissions were silently lost on large libraries** — a failed page of the permission-flag read now throws (as intended), but all four callers swallowed it with an empty `catch`, so one throttled page meant every file copied with inherited permissions, reported Success, and logged nothing. The failure is now a visible warning.
- **Migration API Overwrite / If-newer deleted the target before the source was downloaded** — the delete is permanent (recycle bin purged too), so any later download failure, size limit, packaging error or cancel left the file gone from both sides. The delete now happens only after every blob for that file is uploaded, and a file that already failed keeps its existing target.
- **Unattributed import errors could be reported as Success** — the check compared SharePoint's error count to *every* failed row, including rows that failed before submission, so five download failures hid three real import failures and those three were promoted to Success.
- **If-newer's conflict retry purged targets without comparing dates** — after an "already exists" abort every conflicting target was deleted and re-imported, even one newer than the source. It now keeps a target that is already up to date.
- **Folder and file permission failures never showed anywhere** — folders have no result row and per-file errors were swallowed by bare `catch` blocks, so a failed break-inheritance or an unresolvable principal read as a clean Success. They now appear in the activity log or on the row's Permissions column.
- **A throttled user or group lookup was remembered as "not found" for the whole run**, dropping that person's grant on every later item; "not found" is now remembered for 90 seconds only.
- **List items were matched by Title** — two items titled "Q1" overwrote each other on a re-run, and blank-title items were created again every run even in Skip mode. Duplicates now pair up by position.
- **List-item Created/Modified skipped the site-local date conversion** the file and folder paths use, so the date was rejected or shifted by the site's UTC offset.
- **A failed time-zone lookup was cached as the UTC fallback for the rest of the session**, pinning that instant (often the unchanged Created date reused across every version) to a value off by the site's offset; failures are no longer cached and are retried once.
- **Deep Verify turned a date mismatch into a Match** — an Office file with identical content but a lost Modified date showed green; it now stays a Date mismatch with a note. A 0-byte target with a stamped date no longer passes as Match.
- **Enhanced REST opened large-file downloads before waiting for a transfer slot**, so queued files held idle connections the server dropped (and that path has no resume). The slot is taken first, and downloads honor cancellation.

---

## 3.6.0 — 2026-10-02

### Added

- **Localization in 30 languages** — the same 30 as the Smart Permissions web part (Arabic, Chinese Simplified/Traditional, Czech, Danish, Dutch, English, Finnish, French, German, Greek, Hebrew, Hindi, Hungarian, Indonesian, Italian, Japanese, Korean, Norwegian Bokmål, Polish, Portuguese Brazil/Portugal, Romanian, Russian, Spanish, Swedish, Thai, Turkish, Ukrainian, Vietnamese). The app follows the Windows display language by default; pick a specific language under Settings → Language (applies on next launch). Arabic and Hebrew switch the windows to right-to-left layout. Translations are machine-generated and pending native-speaker review.

---

## 3.5.3 — 2026-08-28

### Fixed

- **Migration API mode's custom-column write was overwriting each file's real Modified date and Editor with the migrating account and the current time** — applying custom column values goes through `ValidateUpdateListItem`, which always re-stamps `Modified`/`Editor` as a side effect of the write, even though SPMI's own import had already set the correct values from the source file. The post-import custom-fields pass now re-stamps `Modified`/`Created`/`Editor`/`Author` from the source file's own metadata in the same write, so the correct values survive the custom-column write instead of being clobbered by it.
- **That re-stamp landed on the wrong time of day** — `ValidateUpdateListItem`'s plain `"yyyy-MM-dd HH:mm:ss"` date format (no timezone designator) is parsed by SharePoint in the *site's* regional-settings time zone, not UTC, so submitting a UTC instant directly shifted it by the site's offset (e.g. a real 6:33am UTC modified time came back as 1:33pm on a UTC-7 site). Dates are now converted through the site's own `regionalsettings/timezone/UTCToLocalTime()` REST function before being submitted, so there's no separate zone/DST table to get out of sync with what SharePoint itself will use to parse the value back.

### Changed

- **Migration API custom columns + metadata restamp now cost far fewer REST/Graph calls per file** — the Modified/Editor re-stamp above is folded into the *same* `ValidateUpdateListItem` call as the custom-column write instead of a separate call afterward (one list-item lookup and one write instead of two), and the source file's Modified/Created/Editor/Author values are read once per library in the same bulk scan that already reads custom column values, instead of a live per-file lookup.

---

## 3.5.2 — 2026-08-26

### Added

- **Migration API mode now applies custom column values** — previously this mode explicitly skipped custom columns for non-office files entirely and told the user to re-run in Enhanced REST mode to stamp them (the SPMI manifest's per-item `<Fields>` support had been removed earlier after it caused "Missing file info" import failures). A new post-import REST pass now applies custom columns after SPMI import completes, resolving each target item by its server-relative path since the migration API doesn't surface Graph item IDs for imported files — the same underlying mechanism Enhanced REST mode already used per file.
- **Custom column failures are now visible instead of silently reported as "Success"** — a new "Custom Fields" status column (with its own Details column) appears in both the live Copy Log grid and the Copy Report grid, alongside a "Metadata Warnings" summary card on the Copy Report screen and a single end-of-run activity log line. A custom-field mismatch is tracked as its own amber "Warning" status, deliberately separate from the main Failed/Success status — the file itself still copied correctly, only some metadata didn't make it across, so treating it as a full copy failure would overstate the problem.

### Fixed

- **A single unreadable custom column emptied the entire bulk field cache for every file in the run** — `BulkReadCustomFieldsAsync` chunks columns into batches of 20 for one REST call each; if any one column in a batch wasn't actually selectable at the item level (observed with `_ExtendedDescription`, a field that appears in the fields list — not hidden, not read-only — but which SharePoint's item REST API rejects with "The field or property does not exist"), the whole batch's HTTP 400 wiped out every other column's values for every item, with the failure silently swallowed by the caller. The read now drops just the offending field and retries, and reports what was skipped instead of failing silently.
- **A single mismatched custom column blocked every other column from being applied to the same item** — if a submitted field name doesn't exist on the *target* list (e.g. a column with the same display name on both libraries but a different auto-suffixed internal name — observed with a "Notes" column), `ValidateUpdateListItem` rejects the entire request with an HTTP 400, not just that one field. The write now drops just the offending column and retries with the rest, so one column mismatch no longer blocks otherwise-valid columns like Status, Count, or Owner from being written.
- **A custom field silently absent from `ValidateUpdateListItem`'s response was reported as a successful copy** — SharePoint only returns an entry for fields applicable to the item's actual content type, so a submitted field for a column the content type doesn't include (e.g. a PDF assigned a different content type than Office files in the same library) was previously dropped from the response with no error, rather than flagged with `HasException`. A submitted field now missing from the response is treated as a failure.
- **The "Custom Columns" checkbox didn't persist across sessions** — every other file-copy option (versions, permissions, preserve metadata, etc.) is restored from saved settings on startup; this one was saved on exit but never read back in, so it silently reset to unchecked every time the app was reopened.

---

## 3.5.1 — 2026-08-04

### Changed

- **Folder metadata lookup failures are now reported with their real cause** instead of a generic "Graph lookup failed after retries" guess — the fetch pass used to swallow every exception silently, so a genuinely throttled/missing item and a folder the scan simply never identified looked identical in the log. The activity log now distinguishes "no identity from the scan" (the folder was never part of this job's own walk — expected for some manually-retargeted single-folder copies) from an actual Graph exception, and shows the real exception text for the latter.
- **The source-scan phase now reports its own throttle overhead** — total throttle events, time waited, and a wait/elapsed ratio alongside "Source scan complete," plus concurrency step-down/step-up lines matching the ones already shown for Analysis/Downloads/Uploads — so an unusually slow scan is diagnosable from its own log instead of requiring after-the-fact timestamp arithmetic.
- **Estimated time remaining no longer jumps between wildly different values tick-to-tick** — a momentary rate spike (e.g. one large file finishing) previously could swing the displayed estimate from "1 minute" to "48 minutes" and back on the very next tick. Both the main and packaging ETAs are now smoothed with an exponential moving average tied to the same 20-second window already used for the underlying rate calculation.

### Fixed

- **A folder with no subfolders of its own never received its date/author/color correction in Migration API mode**, even with "Re-apply folder metadata every run" on — a leaf folder holding 11 files with no nested directories was entirely absent from the scan's per-job folder-identity map, because that map was only created the first time a *subfolder* was found during the job's walk. A job whose walk found files but zero subfolders never got an entry at all, so its own top-level folder — not just a missing ancestor — silently kept the placeholder "Dec 31, 1999" date on every run. This is a different gap from the 3.5.0 fix (which covered a folder whose walk *did* find subfolders elsewhere but never recorded the folder's own identity); together they should cover every folder shape.

---

## 3.5.0 — 2026-08-02

### Added

- **Total Size shown alongside item counts** — the total bytes involved are now shown next to the existing item counts throughout the app: the Copy Preview header, the in-progress copy line, a new "Total Size" tile on the Copy Report screen, the Excel verification report's Overview sheet, and each run's History summary. Once a run finishes, this figure also accounts for every version actually copied when "Copy versions" is on, not just each file's current version — reusing the same per-file size data the app already tracked for its time-remaining estimate, so no extra Graph calls are needed. Left blank whenever too many rows lack a knowable size (e.g. Library/Site-scope or permission-only copies) rather than showing a misleading partial number.
- **Report filenames now recognize OneDrive personal sites** — a source or target URL under `/personal/{username}/` is now prefixed onto default report filenames the same way `/sites/`/`/teams/` site names already were.

### Changed

- **Site/user names used in report filenames are now percent-decoded** — a non-ASCII name (e.g. an accented or non-Latin site or OneDrive user name) previously showed up in filenames as a raw `%XX`-escaped string instead of its real characters.

### Fixed

- **OneNote (.one/.onetoc2) false-positive "Date Mismatch"** — a live verification report showed every target file's Modified date landing at the copy run's own timestamp regardless of what was preserved, because OneNote's server-side consolidation re-stamps Modified along with the bytes whenever it rewrites a section file, unlike other Office formats it's grouped with for the same hash-unreliable symptom. Date isn't a stable fallback signal for these two extensions either, so they're now reported "Unverified" with an explanatory note instead of a false alarm.
- **A pre-existing destination folder's Modified date could be corrupted to "Dec 31, 1999"** in Migration API mode — copying into an existing container folder that wasn't itself part of the copied source tree left no source-side metadata to stamp onto its SPMI manifest entry, so it fell back to a hardcoded placeholder date that SharePoint's import then applied for real, overwriting the folder's actual date. The container folder's own current dates are now used instead, making that manifest entry a no-op.
- **History's per-run summary could silently clip its own text** — the Total Size figure above was invisible for any run whose summary line grew long enough to overflow the fixed-width run list, since the list's default horizontal scroll region clips overflow with no wrapping or ellipsis to indicate it. The summary now wraps instead of overflowing.

---

## 3.4.1 — 2026-07-29

### Added

- **Folder color preserved** — when Preserve Metadata is on, a source folder's custom color (SharePoint's "Customize folder > color" feature) is now read and stamped onto the corresponding target folder, alongside the existing Created/Modified/Author/Editor repair. Applied via SharePoint's dedicated color-stamping endpoint, before the date/author correction pass runs — reversed order silently reverted Author/Editor to the importing account on every colored folder, since the color endpoint's own write also stamps Editor/Modified. Read/write are best-effort: an unsupported tenant or renamed internal field name never disables the rest of the metadata repair, and color failures are counted and logged separately so they don't inflate "could not correct metadata."

### Changed

- **Estimated time remaining is now weighted by file size (bytes), not item count** — a run with a burst of small files followed by a few large ones previously read as "almost done" right up until those large files started, since finishing 90% of the *files* said nothing about how much data was actually left. The estimate now tracks a recent-throughput window (falling back to the full-run average only when that window has no data yet) and shows "Calculating…" instead of a number until at least ~15 seconds and ~2% of the job have been observed — long enough to get past the upload concurrency controller's deliberate ramp-up, which previously got extrapolated into wildly high early estimates (e.g. a 20-30 minute job briefly reading "3 hours"). Falls back to the previous item-count method for scopes that don't carry per-file sizes (library/site copy, permission-only rows).
- **Copy-If-Newer re-runs are dramatically cheaper in Enhanced REST mode** — a per-target-folder existence/date snapshot (one listing per folder) replaces two Graph calls per *file*; on an all-skip re-run of a 100,000-file library this cuts roughly 200,000 round trips down to about 10,000.
- **SharePoint REST/CSOM calls needed to correct a folder's metadata are now cached instead of re-fetched per folder** — the form digest (site-scoped, ~30 min valid) and each resolved user's SharePoint ID are now reused across the whole run instead of being re-requested for every single folder, cutting a documented 39-minute correction phase by roughly 40%.
- **SPMI folder metadata now reuses folder identities the source scan already discovered**, instead of a separate re-walk of the whole tree (Enhanced REST) or an ancestor "hops up" derivation from a nearby file (Migration API) — eliminates the redundant walk entirely and removes several thousand extra Graph calls per run on a large, deeply-nested library. This also fixes a real correctness bug: the old ancestor-derivation could occasionally resolve the wrong folder — including, in one observed case, stamping the *target library root itself* with an unrelated folder's metadata.
- **Enhanced REST's folder-metadata pass is now throttle-aware** — it previously ran at fixed width with no backoff at all, immediately after the copy phase had already depleted the tenant's throttle budget.
- Several large-scale bookkeeping structures (per-file result counters, per-folder path strings, version-list lookups during replay, the 250,000-task startup for a very large copy) were replaced with versions that don't re-scan or re-allocate at that same wasteful scale — cumulatively, meaningfully less CPU/memory overhead on very large (100,000+ file) runs, with no behavior change.
- **"Copy all versions" (or a version cap above 250) is now clamped to Migration API's real per-file version ceiling** instead of silently forming a batch that fails every import attempt and reproduces itself identically on retry; the activity log now says so explicitly when it happens.
- **Migration API's prep/import pipeline no longer leaves work running unobserved after a failure** — if either side of the download→package or package→import pipeline failed unexpectedly, the other side previously kept running (or hung waiting on a channel nobody was draining anymore) after the failure had already started tearing down the resources it depended on.
- **Library and Site-scope copies now correctly track "updating metadata" while their background folder-correction passes are still running** — previously the wizard could report a run complete (and allow navigating away or closing the app) while folder dates/authors/colors for one or more libraries were still being written in the background.

### Fixed

- **A migration job's own top-level folder no longer shows a placeholder "Dec 31, 1999" date in Migration API mode** — the source scan only ever recorded folder identities for folders it found *underneath* the selected item, never the selected folder itself, so that one folder could never be matched up with its real Created/Modified metadata and silently fell back to the SPMI manifest's default placeholder date, even though every descendant folder underneath it got its correct date.
- **Permission-flag bulk read no longer silently truncates on a failed page** — on a library with 5,000+ items, a throttled page partway through previously made every item past that point copy with inherited permissions and no error, while the run still reported Success.
- **A page copy that fails partway (throttled REST call, or a missing site URL) is no longer reported as Success** — it previously left an empty stub at the target that counted as a success and was skipped on a later Copy-If-Newer re-run.
- **A fully-copied file whose post-copy permission step is interrupted no longer gets overwritten to "Cancelled"** — the file's real Success/Skipped outcome is now preserved, and the cancellation (if any) is reported separately.
- **A single throttled lookup-column resolution no longer poisons that value for the rest of the session** — every other file referencing the same lookup value previously lost that column silently, for the remainder of the run.
- **The folder-metadata pass no longer reports "complete" after abandoning every remaining folder following one failure** — a single folder's throttle-exhausted correction used to silently end the whole pass early with no error.
- **Permission read failures are now distinguished from "this item genuinely has no unique permissions"** — previously reported identically as a clean, zero-item success.
- **A failed lookup during per-version replay is now surfaced as an error** instead of silently leaving a duplicate phantom version behind with no indication anything went wrong.
- **Existing-file listings during an Overwrite pre-flight no longer silently truncate on a failed page** — a partial listing could previously cause SharePoint's Migration API to reject files as "already exists" that the pre-flight should have already cleared.
- **Folder existence/delete checks now distinguish "genuinely not there" from a transient failure**, matching a fix already applied to the equivalent file-level checks — a locked or checked-out special folder (e.g. a OneNote notebook) now reports its real cause instead of a misleading "already exists."
- **Site-scope Site Pages copies no longer silently drop custom column values** due to a cache-key mismatch specific to that scope; Library and Files-scope copies were unaffected.
- **A truncated page during version-count batching can no longer silently under-count a file's versions**, which could otherwise push that file's batch over the Migration API entry ceiling and fail its import.
- **"Re-apply folder metadata every run" now actually has an effect in Enhanced REST mode** — it previously only worked for Migration API mode; an Enhanced REST re-run with the option checked silently did nothing.
- **Enhanced REST file transfers are now bounded by the same memory budget and large-file gate Migration API already had** — previously unbounded, so many large files copying in parallel could exhaust process memory the same way a documented Migration API incident once did.
- **Newly-created empty folders in Enhanced REST mode now receive their metadata pass** — previously created with today's date and the copying account's name, never corrected afterward.
- Fixed as a side effect of the counter/lookup rework above: a folder-level permission failure can no longer be misattributed to an unrelated file that happens to share its name.
- **Copying a page whose filename contains `#`, `&`, or `+` no longer fails to be found on the source** — the lookup wasn't URL-encoding the filename before building the request.
- **The custom-column definition cache is now cleared at the start of every run** — a column added or retyped on the target between two runs (without restarting the app) was previously still resolved against the stale definition from the earlier run.
- **Date parsing during folder-metadata reads is now pinned to invariant culture**, closing a theoretical misparse on a non-Gregorian regional setting.
- **Cancelled rows now show a status in the copy log grid** instead of a blank cell.

---

## 3.4.0 — 2026-07-23

### Added

- **Compare dialog** — a new "Compare" button in the app bar opens a standalone dialog that connects to any source and target location, lets you pick a library or folder on each side, and generates a difference report — independent of running a copy or re-verifying a History entry. Produces the same Excel report shape (Overview/Source/Target/Comparison/Scan Errors) as the existing verification report.
- **"Re-apply folder metadata every run" option** — a new Options checkbox (on by default) controls whether folder Created/Modified dates and Author/Editor are re-checked for every folder on every run, or only for folders that actually receive new files this run. Turning it off makes repeated "mostly skipped" incremental runs significantly faster on large libraries. The run-settings summary now reports which mode was used.
- **Cancelled status** — items still in progress when a run is cancelled or the app is closed mid-copy are now reported as Cancelled rather than Failed, so an interrupted run's saved report no longer looks like a mass failure (e.g. thousands of untouched items previously showed up as "failed").

### Changed

- **Large-file transfer reliability overhaul** (Migration API mode): a shared, self-tuning upload-concurrency gate replaces the old fixed per-batch cap, which allowed dozens of simultaneous multi-GB uploads and caused a high failure rate ("Error while copying content to a stream") on large libraries; a new global in-memory byte budget (sized to ~40% of machine RAM, 2–16 GB) bounds total in-flight file payloads across every concurrent batch, preventing multi-GB heap growth and connection-reset storms on libraries of very large files; the first couple of batches are now deliberately small so the first SharePoint import starts within minutes instead of after hours of packaging; and a periodic resource snapshot is now logged so a native WPF crash still leaves a trail of what the process looked like beforehand.
- **Wider prep pipeline** — up to 8 batches (was 3) can now package concurrently, keeping the shared download slots fed even when a batch is stuck waiting on one slow large file.
- **User-Agent decoration** — Graph and SharePoint REST calls now send a structured, company-neutral User-Agent (`NONISV|SharePointSmartCopy|<version>`), since undecorated traffic is throttled more aggressively by SharePoint Online.
- **Throttle-aware retries** — download/upload throttling (429/503) is now handled with patience proportional to the server's Retry-After, and a throttle window discovered during one phase now carries over to the next phase instead of each one re-discovering it independently.
- **Deep Verify report naming** — exported verification reports get a "Deep" filename prefix and on-screen status/activity text says "Deep verification" when the deep Office-file comparison pass is enabled, so a deep run is distinguishable from a standard one at a glance.
- The main wizard's Step 1 (Browse Source) and Step 2 (Target folder) now scroll as a whole on small windows, instead of clipping the bottom of the folder tree.

### Fixed

- **Target-site mismatch** — editing the Target URL after already connecting, without an explicit Disconnect first, could copy into the previously-connected (and now unrelated) site while the screen showed the newly-typed URL.
- **OneNote (.one/.onetoc2) false-positive comparisons** — these files were flagged as content mismatches based on size alone despite being unchanged; they now use the same date-based fallback already applied to other Office formats SharePoint re-serializes internally.
- **Incorrect "Modified By" stamp on a directly-selected source folder** — caused by an unconditional ProgID probe that ran against the source root even for ordinary, non-special folders.
- **Empty folders not created at the target** — a folder with no files anywhere in its subtree was previously never created, since every other folder was only provisioned as a side effect of copying a file into it.
- **Empty folders always reported "Success," even on a fully up-to-date re-run** — they now correctly report "Skipped" when the target folder already exists.
- **"Re-apply folder metadata" toggle had no effect for ordinary Files/Folders-scope copies** — it only worked for Library/Site-scope and Pages copies; a missing argument at one of four call sites meant Files-scope runs always repaired every folder regardless of the setting.
- **Large heap growth / connection-reset storms on large-file libraries** — files whose size fetch failed under throttling fell back to a size of 0, letting multi-GB files bypass the large-file memory gate entirely; they now fall back to the size already captured during the initial scan.
- **WPF render-thread crash (`UCEERR_RENDERTHREADFAILURE`) on long migration jobs** — high-concurrency background threads posting UI updates via a blocking dispatcher call could overwhelm WPF's composition engine; updates are now posted asynchronously instead.

---

## 3.3.1 — 2026-07-14

### Added

- **Default report filenames now include the source and target site names** — e.g. `Marketing-Archive-CopyReport_Files_20260714_101500.csv` instead of a bare timestamp, for both the live Copy/Verification report exports and History's CSV/Verification exports. Falls back to the previous timestamp-only name if either site's URL doesn't contain a `/sites/` or `/teams/` path segment. Configurable via a new **Settings** checkbox (on by default).

### Changed

- **Migration API throttle events are now always logged** — a throttle landing inside the adaptive gate's cooldown window, or one Kiota's own retry handler quietly absorbs before `GraphThrottleNotifyHandler` reports it, previously produced no log line at all, showing up only as an unexplained stall. Rate-limited to one line per 5 seconds so a throttle storm doesn't flood the activity log.
- **Azure AD setup docs now spell out that admin consent is per-tenant** — USER-GUIDE.md and README.md previously gave inconsistent single-/multi-tenant guidance and never mentioned that consent granted in one Microsoft 365 tenant has no effect on another; both now recommend single-tenant, and the Troubleshooting sections include a concrete checklist (confirm Global Administrator role, confirm both permission blocks show "Granted," the direct admin-consent URL shortcut) for the "Approval Required"/"Need admin approval" screen.

### Fixed

- **OneNote notebooks no longer copied as a broken plain folder** — SharePoint identifies a OneNote notebook (and similar container items) via a `package` facet that Microsoft Graph often returns with no populated `folder` facet alongside it; the app's folder detection previously missed these entirely, so scanning, browsing, and file-by-file copying all treated a notebook as an ordinary file or a misclassified folder, silently losing the notebook association that SharePoint's own "Copy to" preserves. Special folders are now detected up front and copied as a single native server-side Graph operation instead — in Migration API mode, a post-import correction pass (mirroring the existing folder Author/Editor/date fix) additionally repairs the folder's `ProgID` via CSOM, since SPMI's manifest doesn't honor it on import.
- **Migration API job-submission failures now appear in the activity log** — unlike every other failure path in `MigrationJobService`, an exception thrown while submitting the import job itself (before a job ID was even obtained) previously marked the batch's files Failed with no explanation written anywhere, making a dead-on-arrival batch look identical to a silent hang.
- **Settings dialog no longer silently resets "Deep Verify Office files" to off** — saving Settings for any reason (e.g. just switching the theme) rebuilt the persisted settings object without carrying that preference over, discarding the user's choice on the very next save.

---

## 3.3.0 — 2026-07-10

### Added

- **Deep Verify Office files** — An opt-in checkbox next to Verify in the History dialog downloads both copies of any modern Office file (`.docx`/`.xlsx`/`.pptx`/`.vsdx` and variants) whose hash or modified date disagreed during verification, and compares their actual internal content part-by-part, ignoring only the specific parts SharePoint itself rewrites on upload (Document ID stamps, custom document properties, Excel's `calcChain.xml`, and similar). A file that's genuinely unchanged is reported as an ordinary **Match** — with a Note explaining it was confirmed by deep verify — rather than a separate status a user has to learn. Off by default; always verifies every flagged file with no count cap or time limit, so a run can be left to fully complete.
- **Verification Overview sheet leads with a one-glance headline** — "✓ ALL FILES MATCH" or "⚠ CONTENT DOES NOT MATCH", with the matched count and a plain-language summary right below it, ahead of the detailed count breakdown. Previously the sheet led with eight separate counts (including deep-verify-specific rows) and buried the pass/fail read at the bottom.
- **Verification report distinguishes "unverifiable" from "match"** — a new **Unverified** status covers rows where neither a content hash nor a fallback file size is available on both sides. Previously a missing signal was silently reported as Match, which could let a 0-byte or corrupt file pass green. Non-Office files missing a hash (Microsoft Graph omits `quickXorHash` for a nontrivial share of listed items) now fall back to a file-size comparison before giving up.
- **Verification's Office-reserialization exception list greatly expanded** — now covers Excel's binary-sheet `.xlsb` variant, all modern Visio formats (`.vsdx`/`.vsdm`/`.vssx`/`.vssm`/`.vstx`/`.vstm`), and legacy binary Visio/Publisher/Project (`.vsd`/`.vst`/`.vss`/`.pub`/`.mpp`) — confirmed via a real run that any Office container format missing from this list produces the same false Content Mismatch pattern as the `.xls`/`.msg` case that motivated the original list.
- **Column-creation failures now appear in the run report** — previously only written to the Debug output, invisible to the user; a library or list copy with a column that failed to create now says so in its result row.

### Changed

- **Migration API batching now also budgets by total bytes, not just item/version count** — a 250-item batch of large or version-heavy files could previously produce a multi-GB package; a 10 GB per-batch cap now applies alongside the existing count limits, reducing import time, memory pressure, and the blast radius of a fatal batch abort.
- **Migration API concurrent-import width tuned from 6 to 4** — SharePoint queues rather than truly parallelizes beyond roughly 2 concurrent imports per site collection, and 6-wide showed more server-side "Operation canceled" soft-aborts with a larger blast radius per conflict retry.
- **A single file version larger than 2 GB now fails fast with an actionable message** ("copy this file with Enhanced REST mode") instead of being downloaded three times and eventually surfacing a confusing "Stream was too long" as if it were a connection problem — Migration API buffers each version fully in memory, which has a hard 2 GB ceiling.
- **Large-file download throttling now considers a file's total size across all its versions, not just the current version** — all versions download and are held in memory concurrently until upload, so a small current version with gigabytes of prior history was exactly the out-of-memory case this gate exists to prevent, and previously slipped through it.
- **Large-file upload slice size increased from 320 KiB to 10 MiB** — a multiple of Graph's required 320 KiB granularity; cuts the round-trips for a 1 GB file from roughly 3,200 to about 100.
- **Folder/file date fields written via `ValidateUpdateListItem` now use unambiguous ISO 8601 instead of a locale-dependent format** — the old `M/d/yyyy H:mm:ss` format transposed day and month on non-US regional settings for dates on or before the 12th, and a bare time was interpreted in the target site's local time zone, silently shifting stored Created/Modified dates by the UTC offset and corrupting later Copy-If-Newer comparisons.
- **Excel report writing and History dialog run-detail loading now happen off the UI thread** — both previously froze the window, sometimes for many seconds, on a 100,000+ item run.
- **Graph 504 Gateway Timeout responses now trigger the same throttle step-down as 429/503** — previously absorbed invisibly by the underlying retry handler with no adaptive backoff. The default retry delay when no `Retry-After` header is present also dropped from 60s to 10s, since a bare 503/504 without one is usually a transient blip, not a real sustained throttle, and used to freeze all new work for a full minute regardless.
- **The run-settings summary now reflects what actually ran, not just what was selected** — Pages scope silently forces Enhanced REST with version copying off regardless of the Copy Mode/Copy Versions controls' displayed state; the summary line now reports that override instead of the pre-override selection.

### Fixed (Deep Verify)

- **False Content Mismatch on `xl/_rels/workbook.xml.rels` for unchanged Excel files** — Excel's calculation-chain cache (`xl/calcChain.xml`) was already excluded from comparison, but the relationship entry referencing it inside `workbook.xml.rels` is added or removed whenever a recalculation happens on only one side — a real structural change to that file even though it's the same already-ignored volatile artifact. Relationship (`.rels`) parts are now compared as an order-independent set of relationship type/target pairs with calcChain entries filtered out, so this no longer flags a genuinely identical file while still catching an actually-changed relationship (e.g. a removed worksheet).
- **False Content Mismatch from a SharePoint-added `customXml` relationship (and generalized against future cases)** — SharePoint stamps a Document ID into a new `customXml/itemN.xml` part on upload; that part's content was already excluded from comparison, but the relationship entry referencing it from `xl/_rels/workbook.xml.rels` wasn't — the same class of issue as the calcChain fix above. Rather than add another one-off exclusion, relationship targets are now resolved against their owning part's folder and filtered out whenever they point at a part already treated as volatile (customXml, calcChain, etc.), so any future relationship pointing into an already-excluded part is handled automatically instead of needing its own fix.
- **False Content Mismatch from a missing vs. explicit `TargetMode="Internal"` in relationship files** — `TargetMode` is optional in the OOXML spec and defaults to Internal when omitted; a source `.rels` file that omits it and a re-saved target `.rels` that writes it explicitly were being treated as two different relationships for an otherwise-identical entry. This was the actual cause of the `xl/_rels/workbook.xml.rels` mismatches surviving the calcChain fix above, since it affects every relationship-bearing `.rels` part, not just ones with a calcChain entry. Also: a `.rels` mismatch's Note now lists the specific differing relationship entries instead of just the part name, so any future false positive is diagnosable directly from the report.
- **False Content Mismatch from Excel's `calcId` recalculation stamp** — `xl/workbook.xml` contains a `<calcPr calcId="..."/>` attribute Excel updates on every recalculation (including one silently triggered by SharePoint's own preview/co-authoring pipeline), regardless of whether any actual value changed — the same class of noise as the `calcChain.xml` issue above, just inside `workbook.xml` itself. This attribute (and the similarly-volatile `fullCalcOnLoad`) is now ignored when comparing.
- **Verification status message no longer gets cut off** — it previously shared a narrow, fixed-width column with the buttons in both the main window and the History dialog, so a long message (deep-verify progress, throttle notices) was either truncated with an ellipsis or pushed the Cancel button out of view depending on which fix was in place. The status message now gets its own full-width row below the buttons and wraps instead of truncating, so the complete message is always visible.
- **Verification status no longer looks frozen/stalled during a Deep Verify pass** — the status line only ever showed the *scan's* file-count progress; once scanning finished and Deep Verify started downloading and comparing files (which can easily take longer than a few seconds per file), the line stayed stuck on the last scan text with no visible sign anything was still happening. Deep Verify's own progress messages ("N need deep verification", "Deep-verifying: N / total", "complete") now update the status line directly; only genuine transient notices (throttle waits, scan errors) still auto-clear after a few seconds rather than sticking around.
- **False Content Mismatch for legacy VML drawings** (`.vml` files used for cell comments and form-control drawings in `.xlsx`) — these are XML but weren't recognized as such, so they fell through to a strict raw-byte comparison instead of the same structural comparison every other XML part gets, flagging insignificant formatting differences from a resave as real content changes.
- **False Content Mismatch from Excel's saved window/view state** — `<bookViews>` (in `xl/workbook.xml`) and `<sheetViews>` (in each worksheet) store window position/size, the active tab, and selected cell as of the last save — not calculated content — and are regenerated by whatever process or machine last touched the file. Both are now ignored when comparing.
- **Verification report no longer shows a confusing blank cell for a file compared by size** — when Microsoft Graph doesn't return a content hash for a file (a known, already-handled occurrence), the comparison already correctly falls back to comparing file size — but the report gave no indication of this, showing an empty Source/Target Value next to a Content Mismatch verdict that looked like a broken comparison. The report now shows the actual size compared for both sides (e.g. "12,345 bytes (by size — hash unavailable on at least one side)") whenever either side lacks a hash, rather than showing a hash for whichever side happens to have one next to a size for the side that doesn't.

### Fixed

- **Folder Created By / Modified By now actually preserved in Migration API mode** — SharePoint's Migration API silently never honored `Author`/`ModifiedBy` on `<Folder>` manifest elements, even on a brand-new folder creation; every migrated folder showed the importing account regardless of the source's real author. A post-import correction pass now sets each folder's Author/Editor directly against the target via SharePoint's CSOM `UpdateOverwriteVersion()` mechanism — the only SharePoint update mode that can set these fields to a user other than the one running the copy. Dates were already being corrected by the existing metadata pass; this closes the remaining gap for the person fields.
- **Ancestor-only folders no longer show a placeholder 1999/2000 date** — a folder containing only subfolders (nothing loose directly inside it) previously never received a metadata entry, so it fell back to a hardcoded placeholder date rather than its real created/modified date. Metadata is now resolved for every ancestor folder in the selection, borrowing a descendant file's metadata and walking up the folder chain when a folder has no files of its own.
- **Already-completed migrations can now have folder metadata corrected without re-copying files** — re-running a finished Migration API copy in "If newer" mode previously skipped the entire folder metadata pass whenever every file was already up to date (nothing to import). The correction pass now runs on every re-run regardless, so a 100,000+ file migration with wrong folder dates/authors can be fixed with a fast, all-skip re-run instead of a full re-transfer. To keep that capability from slowing down every future routine re-run once metadata is already correct, each folder's current Author/Editor/Created/Modified is now checked with a single lightweight read first — a folder that's already right is confirmed in one call instead of paying the full correction cost every time.
- **Folder metadata correction no longer looks like a stall on a large tree** — this pass reported nothing between its start message and its final result, so a run with thousands of folders under sustained throttling could show 30+ minutes of nothing but "Graph throttled" lines with zero indication anything was still progressing (observed on a real run: 39 minutes silent for 3,813 folders). It now reports "Correcting folder metadata: N / M" every 100 folders, matching the progress reporting the folder metadata *fetch* phase already had.
- **Folder Modified By no longer intermittently attributed to the importing account instead of the real source author** — `UserGroup.xml` (which registers every user referenced in the import package) was being built before folder authorship was registered into the manifest, so a user who appeared only as a folder's Author/ModifiedBy — never as any file's Author/Editor in the same batch — had no corresponding entry SharePoint could resolve. Most likely to appear on a small or single-file re-copy; large, author-diverse batches happened to register the same users via their files anyway.
- **Verification's Cancel button no longer hidden at the History dialog's default window size** — it shared a stretchy layout column with an unbounded-length status line (file counts, throttle notices), which could push the button out past the visible area while the button toolbar next to it kept its full fixed width. Cancel is now always positioned first in that column, and the status text is capped with a tooltip for the full text when truncated.
- **Concurrent sign-in no longer spawns multiple browser prompts** — dozens of in-flight requests hitting an expired token at the same moment used to each independently attempt a silent refresh, and if that failed (Conditional Access policy, revoked session) each one separately fell through to an interactive prompt, triggering MSAL's concurrent-interactive-request exception. Token refresh is now single-flighted — one request refreshes, the rest wait and reuse its result.
- **A corrupted `settings.json` is now backed up instead of silently discarded** — previously fell back to defaults with no trace of the original file, and the very next Save() overwrote it for good, losing the user's Azure AD app registrations with no way to recover them by hand.
- **Migration API Skip-mode batch-abort retry now correctly marks conflicting files as Skipped** rather than retrying or failing them — Skip means "already exists," which is exactly what triggered the abort. Also: only files that genuinely failed go back to `Copying` for the retry pass; files already marked `Skipped` by an If-Newer "up to date" decision now survive the retry instead of being reset and needlessly re-copied.
- **Migration API import polling no longer reports a fabricated Success** when polling ends without ever seeing SharePoint's completion event (cancellation, a hung poll endpoint, a server-evicted job) — the outcome for any file still in flight at that point is genuinely unknown, and is now surfaced as an error advising a Copy-If-Newer re-run to reconcile, instead of silently promoted to Success.
- **SPMI's `.err` error report is now read completely** — SharePoint splits large error reports into numbered segments (`Import-{jobId}-1.err`, `-2.err`, …); only the first segment was ever read, so errors recorded in later segments went completely unattributed.
- **Import errors that couldn't be matched to a specific file now trigger a target-side confirmation check** instead of silently promoting every still-in-flight file to Success — if SharePoint reports more errors than the app could attribute to individual files, the unconfirmed files are now verified against the actual target before being marked successful.
- **Throttle-notification handler leaks fixed in `MigrationJobService`, `CopyService`, and `VerificationReportService`** — an unsubscribed (or only partially unsubscribed) handler accumulated on the app-lifetime `SharePointService` instance across runs, causing duplicate "Graph throttled" log lines on later runs and, in one case, a closed History dialog's UI being invoked from a run that had already finished.
- **A copy that throws mid-run no longer leaves the wizard stuck on "Updating Metadata" forever** — which also held Windows sleep-prevention active indefinitely. The metadata phase is now correctly reported as incomplete before the exception propagates.
- **Stale cached folder IDs no longer persist for the life of the app** — the folder-path-to-item-ID cache is now cleared at the start of every run (a folder deleted or renamed between runs previously kept resolving to its old, now-invalid ID), and a single transient resolution failure no longer poisons that folder's cache entry permanently.
- **Site-scope copies no longer silently drop libraries on sites with many drives** — the drives listing wasn't paginated, so only the first page of libraries was ever seen.
- **Skip mode's existing-file check no longer risks silently overwriting a file** — only a genuine HTTP 404 is now treated as "file doesn't exist"; other failures (a transient error, a request that got throttled even after retries) were previously read the same way as "missing," and in Skip mode that led straight to an upload that clobbered the real, existing file.
- **Small-file uploads now explicitly fail on a conflict** (`@microsoft.graph.conflictBehavior=fail`) instead of relying on a plain PUT, which always overwrites regardless of any prior existence check — closing a race where a file created between the check and the upload was silently replaced.
- **Large-file upload sessions now use 10 MiB slices instead of 320 KiB** — cuts the number of round trips for a 1 GB file roughly 32×.
- **Navigation link remapping no longer corrupts links to unrelated sibling sites** — a raw substring replace of the source site URL matched sites sharing the same prefix (e.g. replacing `/sites/HR` also matched `/sites/HRArchive`); replacement is now boundary-checked so only the exact site path is affected. Also now rewrites server-relative URL references (used by modern-page web parts and images), not just absolute ones, which previously stayed pointed at the source even with link remapping enabled.
- **Copying navigation now fails loudly if reading the source's existing links fails**, instead of proceeding to clear the target's navigation and rebuild nothing — a transient read failure previously wiped the target's nav with no way to know why it came back empty.
- **List item, bulk custom-field, and navigation reads no longer silently truncate on a failed page** — a failed request partway through pagination previously just stopped and returned whatever had been read so far (sometimes nothing), which could report a "successful" copy of zero items or drop custom column values with no warning.
- **Lookup columns are now recreated as real Lookup/LookupMulti fields** bound to the matching list on the target (resolved by title, since the source column's list GUID is meaningless there) — previously silently degraded to a plain Text column whose copied values then failed to resolve into anything.
- **Custom column creation no longer corrupts the internal name of a renamed column** — SharePoint derives a new field's internal name from its creation Title, not its `StaticName`, so creating with the display name gave the target column a different internal name than the source, and every subsequent value write (which targets the source's internal name) silently failed. Columns are now created with the internal name as the Title and renamed to the display title in a second step.
- **Column-mapping decisions now apply correctly to every library in a multi-library Site copy** — a check meant to detect "the mapping dialog was never opened" instead matched any library after the first, which was silently treated as having no column-creation decisions at all and got zero custom columns created.
- **Lookup-typed custom columns can now actually be read and copied** — both the bulk field reader and the per-item list reader were selecting them directly instead of `$expand`-ing them, which SharePoint rejects with an HTTP 400; the failure silently aborted the read, so lists using lookup columns previously "copied" zero items with no error surfaced.
- **Permission copying no longer risks stripping an item's permissions with nothing to restore them** — inheritance is now only broken after confirming the target's role definitions actually loaded; previously a failed/skipped role-definition fetch let every role assignment fail *after* inheritance was already broken, leaving the item accessible only to the importing account.
- **"Limited Access" role assignments are no longer copied** — this is SharePoint's own internal hierarchy plumbing, rejected when granted directly; copying it previously produced failed-role noise, and an item whose only unique assignment was Limited Access broke inheritance while applying nothing.
- **Permission copying now correctly reports failure when no principals could be resolved on the target** (e.g. cross-tenant users, deleted accounts) — previously reported as Success even though nothing was actually applied.
- **Permission copying now handles target paths containing `#`/`%`/`+`** the same way file copying already did, via `*ByServerRelativePath(decodedurl=...)` — previously these files' permissions were silently skipped.
- **Closing the History dialog during an active verification now cancels it** instead of leaving a scan of up to 100,000 files running headless in the background after the window is gone.
- **Sign-out failures no longer crash the app** — an MSAL cache exception during sign-out is now caught and shown as a message instead of propagating unhandled.
- **Navigating Back after the copy completes, changing options, then Next no longer silently re-shows the old run's results** without actually re-running with the new options — the wizard now correctly starts a fresh copy in this case.
- **Permission result rows are now matched to their file row by full target path first**, falling back to file name only if no path match is found — previously matched by name alone, which could attribute a permission result to the wrong row when the same file name existed in more than one location in the run.

---

## 3.2.0 — 2026-07-03

### Added

- **Verification Report** — Click "Verify" on any run in the History dialog (including runs saved before this feature existed, if their scope is still resolvable) to independently re-scan source and target via fresh Graph calls and produce an `.xlsx` workbook with Overview, Source, Target, Comparison, and Scan Errors sheets. Comparison status is Match / Content Mismatch / Date Mismatch / Only in Source / Only in Target, using a signal chosen per file type: most files get a genuine content-hash comparison (Microsoft Graph's `QuickXorHash`, already returned by the existing scan calls at no extra cost); Office and OLE compound-document formats — both modern (`.docx`/`.xlsx`/`.pptx` and related) and legacy binary (`.doc`/`.xls`/`.ppt`, `.msg`) — get a modified-date comparison instead, since SharePoint routinely re-serializes their internal container (ZIP for modern formats, OLE metadata streams for legacy ones) for indexing, thumbnails, and co-authoring, which changes size and hash for files that are genuinely fine but does not touch the item's official Modified date. The Comparison sheet shows the actual Source Value and Target Value compared for every row (blank on whichever side has no file), so a mismatch can be inspected directly instead of just flagged.
- **Tri-state folder/library selection** — Folders and libraries in the source tree now cycle unchecked → fully selected → indeterminate (parent deselected, its children stay selected) → unchecked, matching the existing "items only" behavior for custom lists, with a dash glyph shown for the indeterminate state.
- **Run settings summary** — The copy-progress screen and activity log now show a one-line summary of the run's configuration (Overwrite mode, Copy Mode, Versions, Parallel Copies, Preserve Metadata, Permissions, Custom Columns), captured at copy start so it always reflects what actually ran.
- **Sleep prevention during long runs** — The app now blocks Windows system sleep (display sleep is still allowed) while a copy, metadata update, or verification is in progress. Added after a 114,000-file run went to sleep mid-run and stalled every in-flight Graph retry for 95 minutes.
- **Automatic recovery when SharePoint cancels an entire import batch** — SharePoint's Migration API aborts a whole job once enough per-item name conflicts accumulate within it (observed threshold: 100), discarding every other valid file in that batch as collateral — a 250-file batch with a cluster of conflicts previously showed as 250 failures needing a full manual re-run. The app now detects this specific abort, clears the conflicting targets, and retries the batch once automatically before giving up on it.

### Changed

- **"If Newer" reuses the modified date captured during the initial scan** — Both the pre-flight skip filter and the per-batch pre-flight now check the source-modified date already captured for free during the folder walk before falling back to a Graph date fetch. On a 114,000-file run under sustained throttling, the old bulk fetch alone took 22 minutes and still left 110,000 dates unresolved — which the "undetermined → treat as needing copy" fallback then misrouted into hours of unnecessary re-copying. That fallback path is now unreachable for any file discovered by the normal folder scan. 
- **Adaptive throttle backoff extended to every Graph-heavy phase, and isolated per phase** — Pre-flight analysis (subfolder creation, existing-file scan), the source scan, the Verification Report scan, and bulk metadata/date fetches each now get their own adaptive concurrency gate, separate from the download-phase gate. Previously a shared gate meant analysis-phase throttling could pre-shrink download concurrency before any transfer started, and several loops resumed at full width immediately after waiting out a `Retry-After`, walking straight back into the same depleted budget — observed as repeated 60–120s waits back to back. Throttling now converges instead of oscillating.
- **Source folder-tree scan parallelized** — The folder walk now fans out across sibling subfolders concurrently instead of issuing one Graph call at a time. A 3,000+-folder library previously took roughly 30 silent minutes to scan before a copy could even start; progress ("Scanning source: N files found so far…") is now reported continuously.
- **Fewer Graph calls during large-run analysis** — HTTP/2 multiplexing is now enabled so concurrent Graph calls spread across multiple connections instead of contending for one; metadata fetches skip the `/versions` sub-request entirely when Copy Versions is off; and Skip/If Newer runs no longer fetch full metadata for files already identified as skippable before the batching pass.
- **SPMI batch preparation and container provisioning made more efficient** — Batch prep (download → encrypt → upload → manifest) now runs up to 3 batches concurrently instead of one at a time. Azure container provisioning is deferred until a batch is confirmed to actually have files to upload, avoiding hundreds of needless provisioning calls on large "copy if newer" runs where most batches are all-skip.
- Cancel is now available during metadata-update and verification phases, not just during the copy itself.
- The "Copying…" status label is now "Processing…", reflecting that the phase includes download/encrypt/upload, not just a network transfer.
- The live Activity Log panel on the Copying screen is shorter, leaving more visible room for the Copy Log results table below it.

### Fixed

- **Overwrite mode could fail entire batches with "already exists" errors, even on a re-copy of files the app itself had just written** — the pre-flight existing-file scan relied on Microsoft Graph, which does not reliably reflect files recently written by a Migration API import; a target folder could report as empty via Graph while genuinely containing files. The existing-file scan now cross-checks the same folder via SharePoint REST as well, and a Graph-only "is the target completely empty" fast path (previously used to skip the scan outright) has been removed — it was the single largest source of missed detections.
- **File deletion during Overwrite/If Newer now verifies removal instead of trusting a misleading success response** — recycling and purging an existing file could report success without the file actually being removed, because the purge step targeted the wrong recycle bin scope (site-collection instead of web). Deletion now operates by file ID, purges the correct bin, and follows up with an existence check and a second delete pass for any file that survives the first attempt.
- **Large files (500 MB+) no longer risk exhausting memory during Migration API copies** — each in-flight download holds the file's content in memory twice (raw, then AES-encrypted for upload); several large files downloading at once could trigger an `OutOfMemoryException`. Such files are now capped to a small number of concurrent downloads, independent of the overall Parallel Copies setting.
- **SPMI import failures on large files (>256 MB) eliminated** — SharePoint's importer requires an MD5 hash on every content blob. Small blobs get one automatically from Azure's single-request upload path, but blobs above the SDK's ~256 MB single-shot threshold upload as blocks and receive no automatic blob-level MD5, so every large file in an affected batch was rejected. The app now computes and attaches the MD5 itself for every blob upload.
- **Per-file import-error attribution fixed** — Errors were previously matched to files by `ListItemId` only, but SharePoint's import errors reference different GUIDs depending on error type ([File]-level errors carry the `FileId`, stream errors the `StreamId`). A batch with 3 MD5 errors could previously attribute only 1, leaving 2 genuinely failed files shown as Success. Every GUID a batch mints is now registered for attribution, and SharePoint's `.err` report is now fetched and cross-referenced on any batch with errors — not just fatal ones — before final status is assigned.
- **Large runs no longer fail outright on a single dropped connection** — A transient transport blip during pre-flight folder creation, existing-file scanning, or the empty-target check previously propagated out of the whole drive-group loop and was caught by a top-level handler that marked every still-pending file as Failed — on a 114,000-file run this meant nearly the entire job. These calls now retry with backoff, matching the download/upload paths.
- **Metadata-update elapsed time no longer shows an absurd duration** (observed as "~2025 years") — Migration API mode reported completion before its start-time field had been set. The start time is now captured before the copy begins.
- **App no longer lingers in Task Manager after closing** — background MSAL/Graph SDK threads outlived WPF's dispatcher shutdown; the process now force-exits on window close.
- **Verification Report scans no longer look hung during throttling** — a Graph throttle wait (observed recurring for over an hour on a busy tenant, up to 120s per wait) was previously silent. The scan status now shows a "⚠ Graph throttled — waiting Ns" notice, matching what copy runs already show.
- **Folder-metadata fetches and modified-date checks no longer go silent for minutes during throttling** — both previously showed no log output for up to ~29 minutes at a time; both now report progress on every retry round.
- **History dialog no longer pauses before opening** — Opening History previously deserialized all 50 saved reports' full per-file results synchronously before the window could even appear; on a tenant with very large (100,000+-file) runs in its history, decoding those in full just to show a one-line summary per run caused a multi-second pause with no indication anything was happening. The report list now loads only the fields needed for display, defers a run's full per-file results until that specific run is actually opened, exported, or verified, loads in the background so the window appears immediately, and reads report files as a stream instead of a fully-buffered string to avoid a redundant re-encoding step. A loading indicator now shows while the list populates.

---

## 3.1.1 — 2026-06-28

### Fixed

- **Migration API always engages when selected** — Copy Versions off no longer silently fell back to Enhanced REST. Migration API now runs whenever the mode is selected; with Copy Versions off it produces a current-only copy through the same fast batched path.
- **"Missing file info for list item" import errors eliminated** — Standalone `SPListItem` manifest objects were always rejected by SharePoint's importer because it cannot link them to their `SPFile`. `SPFile` alone imports the file with correct metadata. Removing the redundant `SPListItem` emission eliminated the primary source of import failures and freed the full 250-item batch size.
- **Special-character folder names** — Folder GUID resolution now uses `GetFolderByServerRelativePath(decodedurl=...)` instead of `GetFolderByServerRelativeUrl`, fixing 404 failures for folders whose names contain `#`, `%`, `&`, or other URL-reserved characters.
- **Accurate per-file import reporting** — Each file's SPMI result is now attributed by GUID. "0 of N imported" is no longer reported when files actually landed; the error column shows the specific file and reason for any genuine failure.
- **Folder dates and authors preserved** — Source folder created/modified dates and created-by/modified-by users are now written into the SPMI manifest. Previously all migrated folders showed a hardcoded 1999/2000 placeholder date on the target.

### Changed

- **SPMI batch ceiling raised to 250 items** — With per-item SPListItem errors eliminated, batches now operate reliably at SharePoint's package limit (250 items / 250 MB), reducing the number of jobs and total overhead on large runs.
- **Upfront metadata and version cache** — All file metadata and version counts are fetched in a single parallelised pass before import begins, eliminating per-batch Graph API calls and preventing stale-data failures mid-run.
- **Parallel blob uploads within each package** — File blobs are now uploaded concurrently rather than one at a time, reducing package preparation time on multi-file batches.
- **AIMD throttle tuning** — The adaptive parallelism ceiling now starts at the configured soft-start value (not the slider maximum), halves on a throttle event, and probes upward every 45 s only when the semaphore is under active load. The slider acts as a safety cap rather than a target.
- **Large-copy UI responsiveness** — File rows are added to the progress list in batches of 200 via a non-blocking async dispatcher call instead of one synchronous UI round-trip per file. Auto-scroll is coalesced to a single background-priority scroll per burst. Copies with 47,000+ files no longer freeze the progress display.
- **Success filter chip** — A "Success" chip appears alongside "All / Failed / Skipped" on both the copy log (Step 5) and report (Step 6) screens, making it easy to confirm what landed in a large run.

---

## 3.1.0 — 2026-06-13

### Added

- **Person/User column copy** — Person and People columns are now read from the source (with full user detail via `$expand`) and written to the target using the SharePoint `ValidateUpdateListItem` endpoint with claims-format keys (`i:0#.f|membership|email`). Works for both single and multi-value user fields. Applied in all three write paths: Enhanced REST, Migration API manifest, and list item copy.
- **Managed Metadata column copy** — Taxonomy (single) and TaxonomyMulti columns are now read from the source and written using the `Label|TermGuid` format. Because source and target share the same tenant term store, term GUIDs are identical — no term mapping required.
- **Copy-if-newer incremental mode** — A third overwrite option sits alongside Skip and Overwrite: "If newer" compares the source file's last-modified date against the target and copies only when the source is more recent. Files that are already up to date are reported as Skipped ("Up to date") and still receive a permission refresh when Copy Permissions is enabled. Supported by both Migration API and Enhanced REST.
- **HTTP 429 throttling backoff** — SharePoint throttle responses are now handled automatically: the app reads the `Retry-After` header (supporting both seconds and date formats), waits the instructed delay (capped at 120 s) with ±10 % jitter, and retries up to 5 times. A "Throttled, retrying in N s…" status message appears during the wait. Retry count increased from 3 to 5.
- **Column mapping: auto-match on open** — When the Column Mappings dialog opens for the first time (no saved state), source columns are automatically pre-matched to target columns that share the same internal or display name and a compatible field type. Previously the user had to click "Auto-match" manually.
- **Column mapping: type-filtered dropdowns** — Each source column's dropdown now only lists target columns whose type is compatible with the source. A Person source column no longer shows Text targets; a Date column no longer shows Lookup targets; etc. Incompatible pairings are removed from the list entirely.
- **Light/Dark/System theme** — A theme selector in Settings switches between Light, Dark, and System-follows-Windows palettes at runtime without restarting.
- **Copy log filter chips** — "All / Failed / Skipped" radio chips on the Copy progress and Report screens filter the file list in place, making it easy to focus on failures in a large run.
- **Custom title bar** — The blue app bar now doubles as the window chrome (drag-to-move, double-click to maximize). Standard caption buttons (minimize / maximize / close) are embedded in the bar.

### Changed

- **Overwrite control** changed from a checkbox to a three-way horizontal radio group: **Skip existing** / **Overwrite** / **If newer**. The previous `OverwriteFiles = true` setting is automatically migrated to `Overwrite` on first launch.
- **Permissions UI** refactored: the separate Permissions tab in the report is removed. Permission result (status + details) now appears as two inline columns on each file row — Perm Status and Perm Details. The columns are hidden when Copy Permissions is off.
- **Copy Options layout** compacted so all options fit a standard 720 px window without a scrollbar: option captions moved into ⓘ tooltips, radio groups converted from stacked to single horizontal rows, Preserve Metadata moved to Advanced.
- **Destination Name in Copy Preview** is now read-only when individual list items are selected (the name was already authoritatively chosen on the Target step). A tooltip explains this when the field is locked.
- **Navigation bar** given a distinct background (`#E9E9E9` in light mode) so it is always visually anchored and the Back/Next buttons never appear to float against white content surfaces.
- **Release packaging**: GitHub release now uses `PublishSingleFile=true` — the distributed `.exe` is a true self-contained binary and no longer an apphost wrapper that requires `SharePointSmartCopy.dll` alongside it.

### Fixed

- Fixed: phantom document library appearing in Copy Preview when only a custom list was selected. Root cause: WPF's tri-state checkbox left non-list nodes in `IsChecked = null`; the app misread `null` as "items-only mode" and included the library. Non-list nodes are now always two-state.
- Fixed: New List name not populating in Copy Preview. `OverrideName` was never set when advancing from the Target step; it is now assigned from `EffectiveDestinationListName` during step navigation.
- Fixed: custom column writes corrupting preserved metadata timestamps. `ValidateUpdateListItem` updates the `Modified` and `Editor` fields as a side effect. Fix: custom columns are now applied before the metadata preservation stamp, so the stamp always runs last.
- Fixed: column mapping auto-match silently pairing incompatible types (e.g. a Person column matching a same-named Text column). `AreTypesCompatible()` now gates all name-based matches.

---

## 3.0.0

### New Features

**Libraries & Lists copy scope**
- Copy entire document libraries to a target site — recreates the library with matching versioning settings, custom column schema, and all content.
- Copy generic lists (Tasks, Calendars, Announcements, custom lists) — recreates structure and copies list item data including all custom column values.
- Overwrite behavior: if a library or list already exists at the target, it is skipped gracefully (shown as ⏭ Skipped in the report) rather than failing.
- System libraries (Site Assets, Style Library) that are not returned by the Graph Drives API are resolved via a SharePoint REST fallback and handled correctly.

**Individual list item selection**
- Custom lists in the Libraries & Lists scope are now expandable in the browse tree — expand a list to see its items, each with a checkbox.
- Check individual items to copy only a subset; leave the list node itself checked (without expanding) to copy the whole list as before.
- Items are loaded on demand via a lightweight REST query (`$select=Id,Title`) and sorted by ID. Lists with more than 5,000 items cannot be expanded for item-level selection (the whole-list copy still works for those).

**Destination list picker for item-level copies**
- When individual list items are selected, the Target step shows a "Destination List" dropdown populated with the custom lists on the target site.
- The Next button is held disabled until a destination list is chosen, preventing accidental misconfiguration.

**Column mapping for list item copies**
- The Configure Mappings button is now accessible in the Options step when copying individual list items, with source and target columns loaded from the respective lists.
- Column mappings are applied when writing item field values to the target list, so items land in the correct columns even when source and target schemas differ.

**Site copy scope**
- Copy all document libraries and custom lists from a source site to a target site in a single operation.
- Navigation links (Quick Launch) are optionally copied alongside the content.
- Each library and list appears as its own row in the progress screen and report.

**Pages copy scope**
- Copy modern SharePoint pages (.aspx) between sites.
- Optional web part URL remapping: internal URLs within web part properties are rewritten from the source site domain to the target site domain.

**Custom column mapping**
- When copying files between libraries with different column schemas, a Configure Mappings dialog lets you map source columns to target columns or mark them for creation on the target.
- The mapping dialog is accessible from the Copy Options step when "Copy custom column values" is enabled.

### UI Improvements

- New mode selection tile on the Browse step: choose Files, Libraries & Lists, Site, or Pages before browsing.
- Copy Preview panel on the Options step is now scope-aware: shows a library/list summary for Libraries & Lists and Site scopes, and the file list for Files and Pages scopes.
- Copy Preview summary now distinguishes between whole libraries/lists selected and individual list items selected.
- Version history sub-options (Copy all / Latest N) are shown inline under the "Copy version history" checkbox with ⓘ tooltips.
- Migration API is pre-selected by default on the Options step.
- Versions column in the progress and report grids is hidden for library/list creation rows (where it is not applicable).
- The Configure Mappings button is disabled while column metadata is loading, preventing the dialog from opening with an empty column list.
- Removed splash screen on startup.

### Bug Fixes

- Fixed: Events and other custom lists showed ❌ Failed instead of ⏭ Skipped when the list already existed at the target during a site copy.
- Fixed: Migration API radio button was not pre-selected when navigating to the Options step for the Libraries & Lists scope due to a `GroupName` conflict between the two copy-mode radio button groups.
- Fixed: `CopyLibraryContent` and `RemapPageWebPartUrls` settings were not restored from disk on startup.
- Fixed: column mappings were not cleared when switching copy scope or navigating back from the Options step, causing stale mappings from a previous run to be applied.
- Fixed: opening the column mapping dialog for a custom list source caused a "malformed drive ID" Graph error. Custom lists have no drive; the fix uses the list GUID directly to load column definitions, bypassing the drive-based lookup entirely.
- Fixed: individual list item copy reported success even when no items were copied because per-item errors were silently swallowed. Item-level errors are now caught individually and surfaced in the copy report.

---

## 2.1.0

### Bug Fixes

**Copy correctness**
- Fixed: overwriting a file using the Migration API appended imported versions to the existing version history instead of replacing it. The root cause is that SPMI `UPDATE` (when a file GUID already exists) extends history rather than replacing it. The fix pre-deletes the target file before submitting the SPMI job so the import always performs a fresh `INSERT`.
- Fixed: "zombie" files — AllDocs rows left behind when a previous import failed partway through, where Graph returns 404 but the SharePoint content database still holds a record — caused subsequent SPMI imports at the same URL to fail. Zombie files are now detected via `/_api/web/GetFileByServerRelativeUrl` and permanently deleted before import.
- Fixed: Graph `DeleteAsync` only soft-deletes (moves to recycle bin). Soft-deleted records still interfere with SPMI imports at the same URL. Files are now fully purged by recycling and then deleting the resulting recycle bin entry.
- Fixed: selecting a destination folder more than one level deep placed files at the library root instead of inside the selected folder. The relative path was computed from `ServerRelativePath`, which is only populated on library-root nodes. Path computation now walks the node's parent chain, which is always populated. `TargetParentItemId` is anchored to the library root and `TargetSubFolderPath` carries the full path from library root, keeping REST and Migration API behaviour consistent.

**Authentication**
- Fixed: SharePoint REST requests could fail with 401 after a token expiry mid-session. All SharePoint REST calls now share a helper that automatically retries once with a force-refreshed token on a 401 response.

### Performance

- Folder metadata (Created By, Modified By, dates) is now applied in the background after the file copy completes rather than blocking the completion signal. For large copies with many subfolders this eliminates a multi-minute post-copy wait.
- Subfolder metadata within each folder job is applied in parallel (up to the configured parallel copies limit) instead of sequentially.

### UI Improvements

- The progress screen now shows a "Updating folder metadata…" spinner after files finish copying, and "✔ Folder metadata updated" once complete.
- The Next → button on the copy progress screen is held disabled until folder metadata finishes applying, so the report is not shown before the operation is truly complete.
- "✅ Copy complete! Click Next to see the full report." now appears only after metadata is done, not as soon as files finish.
- Copy Preview: the From / To site URL banners now wrap instead of truncating with ellipsis.
- Copy Preview: hovering over a truncated source or destination path in the preview list shows the full path in a tooltip.
- Settings dialog: increased height and fixed the layout so the Azure App Registration setup instructions are always fully visible.

### Other

- Copy settings (Overwrite, Copy Versions, Max Versions, Parallel Copies) are now persisted between sessions.
- `TargetLibraryServerRelativeUrl` is now propagated to child file jobs created during folder enumeration, avoiding a redundant API call to look up the library URL per-batch.

---

## 2.0.0

### Overview

Full rewrite of the application. The core copy engine has been rebuilt around SharePoint's Migration API for high-fidelity bulk migrations, with the Enhanced REST path retained for small batches and quick copies.

### New Features

- **Migration API mode** — imports files server-side via SharePoint's Migration Import API (SPMI). Version numbers, dates, and per-version editors are preserved exactly as on the source. Requires `AllSites.FullControl` permission and Site Collection Administrator membership on the target site.
- **Parallel Migration jobs** — the "Parallel copies" slider (1–16) now controls the number of concurrent SPMI jobs (capped at 5) when using Migration API mode, with blob uploads within each job also running in parallel.
- **Full site URL in paths** — source and target paths displayed in the copy screen, report screen, and CSV export now include the full site collection URL for clarity.
- **Run history** — completed copy runs are saved locally and viewable in the History dialog, with per-file status and CSV export.
- **← Back button on all steps** — the Back button is now available on every step including the final Report screen, so you can review options or re-run without restarting the wizard.
- **ⓘ info icons on copy modes** — the Migration API and Enhanced REST options on the Options screen now show an inline ⓘ icon; hover to see a description of each mode without cluttering the UI.

### Enhanced REST improvements (carried forward from v1)

- Modified By and Modified date correct per version in version history
- Author and Created date preserved on the file and folders
- Overwrite and skip-existing options
- Configurable max-versions limit per run

---

## 1.1.2

### Bug Fixes

- Fixed: application crashed on launch with `System.DllNotFoundException` when published as a single-file executable. WPF's native runtime DLLs do not extract reliably from a single-file bundle. The release now ships as a zip containing all files alongside the executable, eliminating the self-extraction step entirely.

### Documentation

- Added Installation section to both READMEs explaining how to download, extract, and run the zip release.
- Removed .NET 8 Desktop Runtime from Requirements — the runtime is now bundled in the release zip.
- Added SmartScreen note to Installation section.

---

## 1.1 fixes

### Bug Fixes

**Copy behaviour**
- Fixed: files were still copied when "Overwrite existing files" was unchecked. The small-file upload path (`PutAsync`) ignores conflict behaviour entirely; the fix adds an explicit existence check before any upload begins, so existing files are correctly skipped and marked `Skipped` in the results grid.
- Fixed: sequential version strategy showed today's date in the SharePoint library "Modified" column instead of the source file's date. The root cause is that SharePoint's library view reads `fileSystemInfo.lastModifiedDateTime`, not the `listItem.Modified` field set by VULI. A `PatchFileSystemDateAsync` call is now made after VULI for both the sequential strategy and the single-version copy path.
- Fixed: copied files showed the SharePoint "new item" glimmer badge. The badge is driven by `fileSystemInfo.createdDateTime`; uploading a file sets it to today. The fix extends `PatchFileSystemDateAsync` to also write `createdDateTime` so the source's original creation date is preserved.
- Fixed: folder metadata (Created By, Created Date, Modified By, Modified Date) did not match the source after a folder copy. VULI was already being called but `fileSystemInfo` dates were not being patched. `PatchFileSystemDateAsync` is now called for every folder — root and sub-folders — after VULI. Folders have no version history so patching `fileSystemInfo` has no phantom-version side-effect.

**Authentication / Connect flow**
- Fixed: the Source Connect button was permanently disabled after clicking Disconnect. The button's `IsEnabled` binding used `InvBoolToVis` (returns `Visibility`) instead of `InvBool` (returns `bool`). WPF silently ignores the type mismatch on first render, then converts `Visibility.Visible` (integer 0) to `false` via `Convert.ToBoolean`, permanently disabling the button.
- Fixed: the Target Connect button had the identical `InvBoolToVis` / `IsEnabled` mismatch and was corrected the same way.
- Fixed: after clicking the red Disconnect button, the Connect button reappeared but remained unclickable until MSAL finished its auth flow. `AsyncRelayCommand` keeps `CanExecute = false` while its task is running, and `GetAccessTokenAsync` / `GetSharePointTokenAsync` were not receiving a `CancellationToken`, so MSAL kept blocking even after cancellation was requested. Both auth methods now accept and forward a `CancellationToken` to every MSAL `ExecuteAsync` call, so cancellation is immediate.

### UI Improvements

**Splash screen**
- Changed from maximised fullscreen to a fixed 960 × 720 window matching the main application window size.
- Replaced the centred logo image with a full-bleed splash image (`splash.png`, `UniformToFill`).

**Step 2 — Connect to Target**
- Fixed a layout jump where selecting a target folder caused the TreeView to shift upward. The selected-folder banner now uses `Visibility.Hidden` (reserves space) instead of `Visibility.Collapsed` (removes space), so the layout is stable whether or not a folder is selected.
- Aligned the Target Site URL text box with the top of the folder tree by adding a compensating top margin to the field label.

**Step 3 — Copy Options**
- Reworked the panel layout: the options column is now wrapped in a `ScrollViewer` (prevents expanded version options from overflowing the window), and the Copy Preview list is placed in a `Grid` with a star row so it fills all remaining vertical space and scrolls independently.
- Replaced the three verbose description text blocks under the version options with inline `ⓘ` glyphs. Hovering over the glyph shows the full description in a tooltip, keeping the panel compact. Tooltip appears instantly with a 30-second display duration.
- Widened the options column from 260 px to 320 px so all option labels fit on one line without wrapping.
- Tightened vertical margins and border padding throughout the options box (~38 px saved) so the full panel fits on screen without requiring the scroll bar.
- Extended the Copy Options white box bottom padding so text at the bottom of the box was not clipped.

### Documentation

- Updated user guide (SharePointSmartCopy_UserGuide.docx) to v1.1: added Version strategy section to the Step 4 Copy Options chapter, explaining the Preserve metadata and Keep sequential radio options and their tradeoffs.
- Regenerated all 10 user guide screenshots to match the current UI.
- Updated both READMEs (root and Docs) to document the Version strategy options and corrected the parallel copies range from 1–8 to 1–16.
- Added a `http://localhost` redirect URI step to the root README setup instructions.
- Removed stale debug screenshot (`check_state.png`).
