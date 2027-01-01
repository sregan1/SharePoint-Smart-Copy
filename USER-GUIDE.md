# SharePoint Smart Copy — User Guide

*Migrate and sync SharePoint Online sites and files, and copy Teams, Forms and Power Automate flows*

**Version 4.5.0  ·  December 2026**

---

## Table of Contents

1. [Overview](#1-overview)
2. [Security](#2-security)
3. [System Requirements](#3-system-requirements)
4. [Setup — Azure App Registration](#4-setup--azure-app-registration)
5. [Step-by-Step Guide](#5-step-by-step-guide)
6. [Copy Modes — Detailed Reference](#6-copy-modes--detailed-reference)
7. [Copy History](#7-copy-history)
8. [Troubleshooting](#8-troubleshooting)

---

## 1. Overview

SharePoint Smart Copy is a Windows desktop application that copies files and folders between SharePoint Online site collections, preserving full version history and metadata. Whether you are migrating content to a new site, archiving documents, or reorganizing your SharePoint environment, a guided wizard handles version history, metadata preservation, and parallel transfers — no scripting or PowerShell required.  Separate tools in the same app copy Teams, Microsoft Forms and Power Automate flows.

Two copy engines are available. **Migration API** mode uses SharePoint's server-side import pipeline to achieve exact version fidelity — the same version numbers, dates, and editors appear on the target as on the source. **Enhanced REST** mode calls the Graph API directly for each version, preserving dates and editors but producing version numbers that are 2× the source count due to a SharePoint REST constraint. Both modes authenticate through your existing Microsoft 365 credentials.

### Key Capabilities

- Copy individual files, entire folders, complete document libraries, entire sites (one, or several in one run), or modern pages
- Preserve version history — copy all versions or limit to the N most recent
- **Migration API mode** — exact version numbers, exact dates, exact editors (requires Site Collection Admin on target)
- **Enhanced REST mode** — correct dates and editors per version; no admin rights required
- **Saved jobs and unattended copies** — save a copy as a job, run it from the command line (`SharePointSmartCopy.exe --run-job "name"`) or on a Windows schedule, and get a Teams, Slack or email message when it finishes
- **Keep two sites in sync, even across tenants** — a scheduled, one-way sync of new and changed files (see [Keeping Two Sites in Sync](#keeping-two-sites-in-sync))
- **Copy only what changed since the last run** — repeat runs read only the changes, for staged cutovers and nightly syncs, and the report lists what was deleted, renamed or moved at the source
- **For administrators** — an audit log of every run, Windows Event Log entries for unattended runs, certificate expiry warnings, and policies for Group Policy or Intune (see *For administrators* in Section 6)
- **Several sites in one run, with site creation** — map each source site to a target, create a missing target from the source, copy site groups with their members, custom permission levels, site administrators, the logo and the hub, and choose which libraries, lists and folders of each site to copy
- **Only copy files that match, Keep both, Fix invalid names, Update links in copied files** — control which files are copied, what happens when one exists, and whether bad names and links are repaired
- **Pause, a speed limit and a daily time window** for a running copy
- **Copy-if-newer** incremental mode — only copies files that are newer on the source, skipping files already up to date
- **Person/User, Managed Metadata, Lookup, Hyperlink, and Currency columns** copied alongside content in both copy modes — no manual field re-entry
- **Built-in pre-copy check** — every file and folder is checked against SharePoint's rules at the destination before anything is copied, so problem names and over-long paths are reported up front with the reason, not as a surprise mid-run
- Custom column mapping dialog — map source columns to matching target columns or create missing ones
- **Custom Fields status column** flags any column value that couldn't be written (e.g. a target column that looks identical but doesn't actually match by internal name), so a partial metadata mismatch is never mistaken for a fully clean copy
- Automatic HTTP 429 throttle handling — large jobs complete without interruption
- Parallel transfers with 1–16 simultaneous file copies for faster bulk operations
- Real-time progress monitoring with per-file status updates (Enhanced REST) or job-level results (Migration API)
- Copy report with succeeded, failed, and skipped counts, inline permission status, and CSV export
- **Total Size** shown alongside item counts on the preview, in-progress, and report screens, in the Excel verification report, and in History
- **OneNote notebooks** copy correctly as a single native operation, preserving their special notebook association instead of being rebuilt as a plain folder of files
- **Structure of new lists and libraries** — views, list settings, column rules and formatting, content types (with items, files and folders put on their type), the library document template and folder default values, and, in Site scope, site columns, site content types, navigation and site settings (see *What a Library, List or Site copy brings along* in Section 5)
- **Structure to copy** — on the Options step, one checkbox per kind of structure (views, list settings, content types, column rules, templates, and in Site scope site columns, navigation and settings), and the report records what a run copied
- **Update existing lists** (optional, off by default) — a list or library that already exists on the target can be brought in line with the source: same-named views (and the default view), list settings and column rules and formatting are replaced, and the results mark the row as updated instead of skipped
- **Teams** — a seven-step wizard that copies a team, with its channels, members, files and, if you choose, its messages, to a new team in the same tenant or another one, and copies a chat into a new group chat; as an administrator it lists every team in the tenant and the chats of the people you choose; people are matched by the identity mapping, and the permissions each part needs are charted in [PERMISSIONS.md](PERMISSIONS.md)
- **Flows** — rewrite exported packages (zip, including solution exports) or copy flows live between Power Automate environments, with a report of everything that was changed, left out or needs a look
- **Lookups and managed metadata** — lookup values are matched by the original item, the lists a lookup points at can be copied along, and a managed-metadata term set can be copied to another tenant through Microsoft Graph (optional `TermStore.ReadWrite.All` permission)
- **Verification Report** — independently re-scans source and target after a run and produces an Excel workbook confirming what actually matches
- **Compare** — generate the same kind of difference report for any source and target you connect to, without needing a prior copy or a saved history entry
- **Copy between two tenants** — Multi-tenant mode signs in to source and target separately, with a user mapping table and **Check in target**; the report lists people the target couldn't find so you can map them (see Section 5)
- **Resume / run again** and **crash recovery** — a run cut short is recovered as an Interrupted History entry and can be resumed
- Full copy history stored locally — browse, re-export, resume, or delete previous runs
- System sleep is blocked automatically for the duration of a copy, metadata update, or verification
- ← Back navigation available on every step, including the final report screen
- Light, Dark, and System-follows-Windows themes
- 30 interface languages — follows your Windows display language by default; change it under Settings → Language (takes effect the next time the app starts). Translations are machine-generated and pending native-speaker review
- Keyboard and screen readers — press **Alt** to see the letters for buttons and options; controls and lists have names a screen reader can read

---

## 2. Security

SharePoint Smart Copy is built on Microsoft's own identity platform and never handles your credentials directly. All communication is with Microsoft's servers only.

### Authentication — OAuth 2.0 / MSAL

When you click **Connect**, your default browser opens to Microsoft's login page — the exact same page you use to sign in to SharePoint, Teams, or any other Microsoft 365 service.  The application never sees your password.  After you authenticate, Microsoft returns short-lived access tokens, which the app uses to call Microsoft Graph and SharePoint on your behalf.

The app can also sign in as itself, with a certificate and no person, for unattended copies.  See [App-Only Sign-In](#app-only-sign-in-optional) below.

### How Your Sign-In Is Kept

Your Microsoft 365 password is never entered into or stored by the application.

- **By default nothing is kept.**  Tokens are held in memory only and are gone when the application closes.
- **Remember sign-in for scheduled jobs** (Settings, off by default) keeps the sign-in between runs, so the app and its scheduled jobs can connect without opening a browser.  The Microsoft Authentication Library (MSAL) token cache, which includes a refresh token, is then written to `%LocalAppData%\SharePointSmartCopy\signin`, encrypted for your Windows account with the Windows Data Protection API (DPAPI).  It cannot be read from another Windows account or PC, but anyone who can run programs as you can use it, like a browser's saved session.  Turning the setting off deletes all of it; signing out deletes the sign-in of that app registration.

The app does not use the Windows Credential Manager.

### Delegated Permissions — Acts as You

With the usual sign-in, the application uses delegated permissions, meaning it acts as the signed-in user.  It can only access content that your account already has permission to access through SharePoint.  It cannot touch any site, library, folder, or file that you could not access in your own browser.

### App-Only Sign-In (Optional)

When a certificate thumbprint is entered on an app registration in Settings, the app signs in as the app registration instead of as a person.  It then uses **Application** permissions (Microsoft Graph `Sites.FullControl.All` and SharePoint `Sites.FullControl.All`), which reach **every site in the tenant**, not only the sites of one person.  Restrict who can use the certificate's private key accordingly.

The certificate and its private key stay in the Windows certificate store.  The app keeps only the thumbprint.

The Teams tool's message import can use a client secret.  It is stored in the settings file encrypted for your Windows account (DPAPI), never as text.

### AllSites.FullControl — Migration API Only

When Migration API mode is used for version history, the SharePoint API permission `AllSites.FullControl` is required. This is still a delegated permission — the application acts as the signed-in user and is limited to what that user can actually do. The permission raises the OAuth context to site-collection-admin level so SharePoint recognizes the user's existing admin status; it does not grant any access beyond what the signed-in account already holds.

> **Note:** `AllSites.FullControl` is only exercised during Migration API jobs. Enhanced REST mode does not require it. If your organization does not want to grant this permission, use Enhanced REST mode instead.

### Your Own App Registration

You create and own the Microsoft Entra ID app registration in your organization's tenant (see [Section 4](#4-setup--azure-app-registration)). Your IT department controls which permissions are granted, who may use the application, and can revoke access at any time through the Azure portal — with no involvement from any third party.

### No External Servers or Telemetry

All data transfers occur directly between your computer and Microsoft's Graph API and SharePoint services. There are no intermediate servers, no analytics pipeline, and no telemetry. Your files never leave Microsoft's infrastructure.

### Local Storage Only

The app writes only to your own Windows profile, to the Windows Event Log (saved jobs that run without a window), and to the audit log folder if one is chosen.  Nothing is uploaded anywhere.

In `%AppData%\SharePointSmartCopy`:

- `settings.json` — your options, the app registration IDs, site addresses, the user mapping, and the client secret (encrypted) if you entered one
- `Reports\` — the copy history: file names, paths, status and error messages, no file content
- `jobs\` — saved jobs: sites, selection, options, user mapping and who to notify (the webhook address is encrypted)
- `Delta\` — for **Copy only what changed**: the names and IDs of the files and folders seen at the last run
- `Audit\` — the audit log: one line per run with who, when, from where to where, the options and the result, but no file names
- `ListItems\` — which target list item each source list item was copied to (item numbers only)
- `Journal\` — the run in progress, so an interrupted run can be recovered
- small working files, such as the ID maps the Forms and Teams tools keep to continue an earlier copy, and the log of the Flows tool

In `%LocalAppData%\SharePointSmartCopy`:

- `Logs\` — activity and crash logs, which contain file names, site addresses and SharePoint's error text; removed after 60 days or 200 files unless changed in Settings
- `Logs\formscopy-*.log` — only when **Write a detailed log of this copy** was ticked in the Forms tool: the questions and choices of the copied forms
- `signin\` — the remembered sign-in, only while **Remember sign-in for scheduled jobs** is on (encrypted)

Forms images and exported flows are saved in `Documents\SharePointSmartCopy`.

Encrypted here always means DPAPI: only your Windows account on this PC can decrypt it.

> **Note:** The application keeps no copy of your files. Content is streamed from the source SharePoint site to the target. In **Enhanced REST** mode, files of 100 MB or more (and files whose size is not known in advance) are held in a temporary file in your Windows temp folder while they transfer. That file is readable only by your Windows account and is deleted automatically as soon as the file's transfer ends. In **Migration API** mode, file content is encrypted before it is uploaded to the Azure storage container that SharePoint provides for the import.

---

## 3. System Requirements

- Windows 10 (version 1809 or later) or Windows 11
- No separate .NET install is needed: the release is self-contained and includes the .NET 10 runtime
- Internet access to Microsoft 365 / SharePoint Online
- A default browser for the initial Microsoft 365 sign-in flow
- An Azure Active Directory / Entra ID app registration (see [Section 4](#4-setup--azure-app-registration))

### SharePoint Permissions Required

The signed-in Microsoft 365 account must have:

- Read access (Visitor or higher) on all source libraries and folders being copied from
- Contribute or higher access on the target SharePoint site and destination folder
- If copying version history: **Edit** or higher on the source library (required to read version history via the Graph API)
- If using Migration API mode: **Site Collection Administrator** on the target site (Site Settings → Site Collection Administrators)

> **Note:** Site Collection Administrator is distinct from SharePoint Administrator at the tenant level. Even a Global Admin must be added explicitly to the Site Collection Administrators list on the specific target site.

---

## 4. Setup — Azure App Registration

Before using SharePoint Smart Copy for the first time, a one-time setup is required: registering the application in your organization's Azure Active Directory (Entra ID). This grants the application the delegated permissions needed to call the SharePoint Graph API on behalf of the signed-in user. The process takes approximately five minutes.

### Step 1 — Create the App Registration

1. Sign in to [portal.azure.com](https://portal.azure.com) as a Global Administrator or Application Administrator.
2. Navigate to **Azure Active Directory** (or **Microsoft Entra ID**) → **App registrations** → **New registration**.
3. Enter a display name such as `SharePoint Smart Copy`.
4. Under **Supported account types**, choose **Accounts in this organizational directory only** (or the option that matches your organization's requirements).
5. Under **Redirect URI**, select **Public client/native (mobile & desktop)** from the drop-down, then enter: `http://localhost`
6. Click **Register**.

### Step 2 — Grant API Permissions

Smart Copy needs only **three permissions** to copy files, libraries, lists and sites (the third is for Migration API mode only). **Everything else is optional.** For help working out which permissions your administrator needs to grant, see the [permissions guide](https://sharepointsmartsolutions.com/smart-copy/permissions) on the Smart Copy website.

1. In your new app registration, go to **API permissions** → **Add a permission**.
2. Choose **Microsoft Graph** → **Delegated permissions**. Search for and add: `Sites.ReadWrite.All`
3. Still under **Microsoft Graph** → **Delegated permissions**. Search for and add: `Files.ReadWrite.All`
4. Click **Add a permission** again. Choose **SharePoint** → **Delegated permissions**. Search for and add: `AllSites.FullControl` (needed for Migration API mode; you can skip it if you use only Enhanced REST mode).
5. Click **Grant admin consent for [your organization]** and confirm. This requires the Global Administrator role (Cloud Application Administrator can add permissions but may not be able to fully consent to all of them).

> **Optional — only for the Forms tool:** to copy Microsoft Forms, also add **Microsoft Forms** (under *APIs my organization uses*) → **Delegated permissions**: `Forms.Read` and `Responses.Read.All` on the source registration and `Forms.ReadWrite` on the target registration (one registration for both sides: `Forms.ReadWrite` and `Responses.Read.All`), then grant admin consent. It is not needed for any other feature. See [Copying Forms and Flows](#copying-forms-and-flows).

> **Optional: the Teams tool.** Each part of the Teams tool (browsing, copying teams, messages, chats, the administrator view) has its own "If you want to…" entry in the chart below and in [PERMISSIONS.md](PERMISSIONS.md), with the permissions to add and the client secret it may need.

> **Optional — only to copy managed metadata to a different tenant:** also add **Microsoft Graph** → **Delegated permissions** → `TermStore.ReadWrite.All` and grant admin consent on the registration used for the **target** (the copy writes the term set there). In different-tenant mode the registration used for the **source** needs only the read permission `TermStore.Read.All`; with one registration (single-tenant mode) `TermStore.ReadWrite.All` covers both sides, and without `TermStore.Read.All` you are not asked for it. The signed-in target account also needs a term store role, for example *Term Store Administrator*. It is not needed for any other feature, and a same-tenant copy never uses it. See [Managed metadata](#managed-metadata--how-it-copies).

#### Which permissions does each feature need?

**Required: copying files, libraries, lists and sites.** Smart Copy needs only these permissions for its core job: Files & Folders, Libraries & Lists, Entire Site, Site Pages, Compare and verifying a copy. The third one is for **Migration API mode only**: leave it out if you use only Enhanced REST mode. **Everything below this table is optional**: add a permission only if you want the feature that needs it.

| API | Type | Permission |
|---|---|---|
| Microsoft Graph | Delegated | `Sites.ReadWrite.All` |
| Microsoft Graph | Delegated | `Files.ReadWrite.All` |
| SharePoint | Delegated | `AllSites.FullControl` (for Migration API mode; can be excluded if you use only Enhanced REST mode) |

Without the first two nothing connects to SharePoint. Without the third, Migration API mode is refused ("Permission Denied") and Enhanced REST mode still works. Click **Grant admin consent** once they are added.

**Optional: add only what you want.** Each item says what you want to do, which permissions to add *on top of the required ones*, and what happens if you leave them out. Permissions are **Delegated** (the app acts as the signed-in user) unless marked **Application**.

**If you want a finished unattended job to send you an email**

- Add: Microsoft Graph, Delegated: `Mail.Send`
- Without it: the email is not sent and the run says so.  Everything else works, and a Teams or Slack webhook needs no permission.
- Not available when the app signs in with a certificate (the mail is sent from a signed-in person).

**If you want to copy managed-metadata (term set) columns to a different tenant**

- Add on the **target** registration: Microsoft Graph, Delegated: `TermStore.ReadWrite.All`
- Add on the **source** registration (when two registrations are used): Microsoft Graph, Delegated: `TermStore.Read.All`
- The signed-in target account also needs a term store role (for example *Term Store Administrator*).
- Without it: the managed-metadata column is not created, and the run report says why.

**If you want to use the Forms tool**

- Choose **Microsoft Forms** under *APIs my organization uses* (this is its own API: it is not Microsoft Graph, SharePoint or Power Automate). The list offers four **Delegated** permissions; the tool uses three of them:
  - On the **source** registration: Microsoft Forms, Delegated: `Forms.Read` ("View user's forms") to list the forms and read their questions
  - On the **source** registration: Microsoft Forms, Delegated: `Responses.Read.All` ("View responses of user's forms"), only for **Export responses**
  - On the **target** registration: Microsoft Forms, Delegated: `Forms.ReadWrite` ("View and modify user's forms") to create the copies
  - With one registration for both sides (single tenant): Microsoft Forms, Delegated: `Forms.ReadWrite` and `Responses.Read.All`
  - Not needed: Microsoft Forms, Delegated: `Responses.ReadWrite` ("Submit responses for user"). The tool never submits responses
- None of the four needs admin consent by default, so each user can consent when asked; clicking **Grant admin consent** once avoids the prompt for everyone.
- Without it: the Forms tile is grayed out, and its tooltip names what to add.
- The Forms tool uses Microsoft's unofficial Forms API.

**If you want the Flows tool to rewrite exported flow packages**

- Add nothing: the two required permissions are enough. Adding Microsoft Forms, Delegated: `Forms.Read` (above) also lets it look up form titles.

**If you want Flows to copy flows live between environments**

- Add: Power Automate Service, Delegated: `Flows.Read.All`, `Flows.Manage.All`
- Add: PowerApps Service, Delegated: `User`
- Optional, to create the flows inside a solution: Dataverse, Delegated: `user_impersonation`. The signed-in account also needs a security role that can create flows (for example *Environment Maker*).
- Without it: the Live option is disabled and says why. Packages still work.

**If you want to browse your own Teams and chats**

- Add: Microsoft Graph, Delegated: `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `TeamMember.Read.All`, `Chat.Read`
- Without it: the Teams tile shows a warning, and the tool cannot list your teams and chats.

**If you want to copy teams (without messages), in the same tenant or another one**

- Add the browsing permissions above, plus Microsoft Graph, Delegated: `Team.Create`, `Channel.Create`, `ChannelMember.ReadWrite.All`, `TeamMember.ReadWrite.All`, `TeamSettings.ReadWrite.All`
- Between two tenants, the **target** registration also needs Microsoft Graph, Delegated: `User.ReadBasic.All`
- Without it: the wizard stops on its first step and names the missing permissions.

**If you want to copy Teams messages and replies**

- Add the team-copy permissions above, plus Microsoft Graph, Delegated: `ChannelMessage.Read.All`, `ChatMember.Read`
- Add on the **target** registration: Microsoft Graph, **Application**: `Teamwork.Migrate.All`, and a client secret for that registration, saved in Settings
- Without it: the *Include messages* option is disabled (no client secret), or Microsoft refuses the import (no permission).

**If you want to copy chats**

- Add the message permissions above, plus Microsoft Graph, Delegated: `Chat.Create`
- Add on the **target** registration: Microsoft Graph, **Application**: `ChatMember.ReadWrite.All`
- Without it: the new chat cannot be created, or its messages are imported but its people cannot see them yet (the results say so).

**If you want the Teams administrator view: every team in the tenant, and the chats of people you choose**

- Add on the **source** registration: Microsoft Graph, **Application**: `Group.Read.All`, `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `TeamMember.Read.All`, `ChannelMember.Read.All`, `Files.Read.All`, `User.Read.All`
- Also save a client secret for the **source** registration in Settings. The tool then reads with that registration's own sign-in instead of your account.
- To also read other people's chats, or the messages of teams you are not in, add on the source registration: Microsoft Graph, **Application**: `ChannelMessage.Read.All`, `Chat.Read.All`, `ChatMember.Read.All`. Microsoft also requires its approval of your tenant for the Teams *protected APIs* (a request form); admin consent alone is not enough.
- Without it: the Teams tool lists only your own teams and chats, and a message names what is missing.
- Files of a team you are not a member of are copied with your own sign-in, so they copy only where your account can open the team's site.

**Two registrations (two tenants).** Each side uses its own app registration and its own consent. The source registration needs only what is read from the source; the target registration needs what is written there. A registration used for both sides needs both sets. Grant admin consent in **each** tenant.

**Notes**

- **Admin consent.** Application permissions always need admin consent, and so do most of the Teams permissions. The simplest way is to click *Grant admin consent* once after adding everything.
- **Client secret.** Only the Application features above need one: on the target registration to import Teams messages and chats, and on the source registration for the Teams administrator view. Create it under *Certificates & secrets* on that registration and paste its **Value** (not its ID) into **Settings → Azure app registrations**. It is stored encrypted for your Windows account and is never sent anywhere except to Microsoft's sign-in service.
- **Grayed-out tiles.** Forms is disabled until its permission is on the registration. Teams is never disabled: it shows a warning tooltip you can copy and paste to your administrator.
- **No permissions needed** to browse saved History or open Settings (local only).

The same text is in [PERMISSIONS.md](PERMISSIONS.md).

> **Important — admin consent is per-tenant:** Consenting to these permissions in one Microsoft 365 tenant has no effect on any other tenant. If you're deploying to a new customer or a second tenant, repeat this entire Azure App Registration section — a new app registration, new permissions, and a fresh **Grant admin consent** click — inside *that* tenant. Consent can never be reused across tenants.

### Step 3 — Copy Your Application ID

On the **Overview** page of your new app registration, copy the **Application (client) ID** — a GUID in the format `xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx`. You will need this in the next step.

### Step 4 — Configure SharePoint Smart Copy

Launch SharePoint Smart Copy and click the **Settings** button (⚙) in the top-right corner of the application window.

*Settings dialog — add and manage Microsoft Entra ID app registrations*

Settings has three tabs: **App Registrations**, **General** (theme, language, remembered sign-in, report file names) and **Logs and audit** (what is kept on this PC, the audit log folder, Export diagnostics).

1. On the **App Registrations** tab, click **Add** to create a new registration entry.
2. Enter a friendly **Name** for the registration, e.g. `Contoso Production`.
3. Paste the **Application (client) ID** from Step 3 into the **Client ID** field.
4. Enter your **Tenant ID** — use your organization's domain (e.g. `contoso.onmicrosoft.com`) or the tenant GUID. If unsure, enter `common`.
5. Click **Save**.
6. On the first screen, choose the registration under **Sign in with app registration**.

> **Note:** You can add multiple app registrations (for example, one for production and one for a dev tenant) and choose between them on the first screen.  Selecting one in Settings only opens it for editing.

---

## 5. Step-by-Step Guide

SharePoint Smart Copy guides you through a six-step wizard. The step indicator at the top of the window shows your current position. You can navigate back to any previous step at any time — including from the final report screen — using the **← Back** button at the bottom of the window, except while a copy is actively in progress.

### Keeping Two Sites in Sync

A one-way sync from a source to a target, in the same tenant or across two tenants, run by the Windows Task Scheduler.

1. Connect both sites.  For two tenants, choose **Multi-tenant** on the first screen and set up the user mapping (see *Copying Between Two Tenants*).
2. Select the libraries, folders or files under the **Files** scope.
3. On the Options step, open **Advanced options** and turn on **Copy only what changed since the last run**.
4. Click **Save as job...**, name the job and, if you like, say who to tell when it ends.
5. Open **Saved jobs** (top bar), select the job and click **Schedule...**: once, every day or every week.

The first run copies everything.  Later runs copy what is new or edited since the last run.

**For runs with nobody at the keyboard**, use one of these:

- **Remember sign-in for scheduled jobs** (Settings, **General** tab), then click **Connect** once for each site.  You need to be signed in to Windows when the job runs.
- **Certificate sign-in** on both app registrations.

The PC has to be on.  A run missed because it was off starts when it is back on.

**What is not synced:** changes made at the target stay there and do not go back to the source.  Files deleted at the source, and folders renamed or moved there, are not deleted, renamed or moved at the target; the report lists them so you can clean up.

### Step 1 — Connect to Source

Enter the full URL of the SharePoint site collection you want to copy from — the root URL of the site, for example:

```
https://company.sharepoint.com/sites/hr-documents
```

Click **Connect**. Your browser opens to the standard Microsoft 365 sign-in page. After signing in with an account that has Read access to the source site, the status bar confirms the connected user.

*Step 1 — Source site URL entered and connected*

**Disconnect** also signs the account out, so the next **Connect** opens the Microsoft sign-in again with the account picker instead of silently reusing the remembered account. (In Single tenant mode the target shares that sign-in, so it is disconnected too.)

Click **Next →** to proceed.

### Step 2 — Browse and Select Files

The application loads all document libraries from the source site into a tree view. Expand a library or folder by clicking the arrow to reveal its contents. Check the box next to any file, folder, or library you want to include in the copy.

*Step 2 — Browse and select files from the source site*

- Checking a folder automatically selects all files and sub-folders within it.
- Clicking a fully-checked folder again cycles it to an indeterminate state (shown with a dash) — the folder itself is deselected but its children remain selected, letting you exclude just the folder's own direct files while still copying its subfolders.
- Use **Select All** to check everything across all libraries, or **Deselect All** to clear all selections.
- File type icons indicate the format: 📝 Word, 📊 Excel/PowerPoint, 📄 PDF, and so on.
- File sizes are displayed to the right of each file name.

Click **Next →** once your selection is complete.

### Step 3 — Connect to Target

Enter the full URL of the SharePoint site you want to copy **TO**, then click **Connect**. If you already authenticated in Step 1, the connection is usually silent — no browser sign-in required.

*Step 3 — Target site connected and destination folder selected*

After connecting, the right panel shows the target site's document libraries as a folder tree. Click any folder to select it as the destination — the selected path is highlighted in blue. All selected source items will be copied into this folder.

Click **Next →** to proceed to copy options.

### Step 4 — Copy Options

Configure how the copy operation should behave:

*Step 4 — Copy options and copy preview*

- **Overwrite mode** — a three-way selector controlling what happens when a file already exists at the destination:
  - **Skip existing** — files already present at the destination are left untouched and recorded as Skipped in the report.
  - **Overwrite** — files with matching names are replaced unconditionally.
  - **If newer** — files are copied only when the source is more recently modified than the target. Files already up to date are recorded as Skipped.
- **Copy versions** — when checked, SharePoint version history is copied alongside each file. Requires versioning to be enabled on the source library.
- **Parallel copies** — controls how many files (or Migration API jobs) run simultaneously. The default of 8 is a good balance; raise to 8 or 16 on a fast connection for large batches.
- **Preserve metadata** — when checked, folder Created/Modified dates, Author/Editor, and custom folder color are copied to the target. List items keep their Created/Modified dates and Created By/Modified By too; a person who does not exist on the target is left out and listed in the unresolved-users report. Document Sets are copied as Document Sets, with their version history, and (with Preserve metadata on) the dates and authors of the set and everything inside it are restored afterwards; if the target library lacks the Document Set content type the app adds it when it can. The **Re-apply folder metadata every run** option (in Advanced options) (on by default) controls whether that repair runs for every folder on every run, or only for folders receiving new files this run — turning it off speeds up repeated incremental runs on large libraries where most files are already up to date.

When **Copy versions** is enabled, two additional controls appear:

*Step 4 — Version and copy mode options (visible when Copy versions is checked)*

- **Copy all versions** — copies the complete version history for every file.
- **Latest N versions** — copies only the N most recent versions of each file.

*List item version history* (Library and Site scopes) follows the same options: with **Copy version history** off, list items copy with their current values only; otherwise they copy all versions or the latest N, exactly as files do. There is no separate setting for list items.

History is replayed for items the run creates: the item is created from its oldest version, then each later version is written with its own values, Modified date and editor, so the target shows the same version labels (1.0, 2.0, 3.0…). Items that already exist on the target keep their own history and are updated in place as before. Text, number, choice, yes/no and date columns follow the history; people, lookup, taxonomy and link columns copy their current value only. If a version cannot be written, the item row says which part did not copy.

- **Fix invalid names automatically** — repairs names and paths SharePoint would refuse instead of skipping them: spaces at the start or end and a trailing period are removed, characters such as `* : < > ? | " \` become `_`, reserved names (CON, PRN, `~$` prefix, `_vti_`) get a `_`, and names or paths that are too long are shortened (the extension is kept). Folders are repaired the same way so files stay in the right folder, and each renamed row says what the item was called. Off, those items are flagged and skipped.
- **Only copy files that match** (the expandable card on this step) — modified on or after/before a date, only or not these file types, at least/at most a size in MB, created by. All the rules you fill in must match. Files that do not match are left out and counted in the log; folders nothing is copied into are not created. The rules apply to this run only and are not saved.
- **Copy only what changed since the last run** (Files scope; saved with a job) — for a copy you repeat. The first run copies everything and keeps a change bookmark of the source library; later runs ask SharePoint only what changed after it, so they do not read the whole source again, and copy just the new and edited files (the option switches *Skip* to *If newer* so an edited file updates). The bookmark moves forward only when a run finishes with nothing failed or canceled. Items deleted at the source and folders renamed or moved at the source are **not** applied at the target.  The report has a skipped row for each one, with its old path at the target, and a note with the totals, so you can clean up the target yourself.  A deleted or moved folder has one row, not one per file in it. If you change or delete things at the target yourself, run once without this option to bring it back in line. If the bookmark is refused or the target folder is gone, the app reads everything again and keeps a new one.
- **Update links in copied files to point at the copies** (off by default) — points links that lead to something this copy copied at the copy, so they keep working after the source is gone. It covers hyperlinks, linked pictures and objects, `HYPERLINK` fields and `HYPERLINK()` formulas in Word, Excel and PowerPoint files, and the hyperlink and rich-text columns of copied list items. Only the current version of a file is changed. A link is rewritten only when the thing it points to was copied in this run; links to anything else, sharing links, relative links, links to other websites, signed or password-protected files and old .doc/.xls/.ppt files are left as they are. When it finishes, the **Link report** button (report step, and History for a saved run) gives a CSV that lists every link it looked at: the item, where inside it, what happened, the original link, the new link and why. A file whose links were fixed is no longer identical to the source, so Verify marks it Unverified with a note instead of a mismatch.
- **Copy permissions** — gives copied items that have their own permissions the same people, groups and roles at the target.  By itself it only adds access.  **Make permissions match the source**, under it, is off by default because it takes access away: libraries, lists, folders, files and items the run copies then also lose access the source does not give, and one that inherits its permissions at the source inherits them again.  If a person, group or role cannot be matched, nothing is removed from that item.  The account that copies keeps its access, and permissions of the site itself are only added.
- **Speed limit and time window** (the expandable card on this step) — a limit in MB per second on how fast the copy reads from the source (this paces the whole copy), and/or "only copy between" two times of day, for example 20:00 and 06:00. Outside the window the copy waits by itself and carries on when it opens; a file already being sent finishes. They apply to this run and are kept with a saved job. While a copy runs, **Pause** stops new work until you click **Resume**.
- **If a file already exists at the target** now has **Keep both**: the incoming file is copied as `name (1).ext` and the existing one is left alone.
- **Run pre-copy check** (Files scope) — the button next to *Start Copy*. It scans your selection and checks every file and folder name and path at the destination (leading or trailing spaces, names ending in a period, reserved names, paths over the limit), lists what SharePoint would reject, and copies nothing. Use it on a large selection to fix names before you start; *Start Copy* runs the same check again before it writes anything.
- **Don't add an extra minor version (libraries with minor versions)** — file versions always copy with their own numbers. This only matters when the target library uses minor versions (1.0, 1.1, 2.0...): after the copy, the original Modified By and Modified Date are written onto the file, and SharePoint saves that write as one more minor version, so a published 1.0 ends up as 1.1. When checked (on by default), minor versions are turned off on the target library for that one write and back on right after, so 1.0 stays 1.0; drafts are written with minor versions on, so they stay drafts. It applies to Migration API mode (in Enhanced REST mode the copy's own uploads would run while the library is switched off). It needs permission to change library settings on the target; without it the copy continues as before. While a library is switched off, anyone else saving in it creates a major version. If a run is stopped while a library is switched off, the next copy turns it back on. Available while *Preserve metadata* is on.

The **Copy mode** selector sits in the **How to copy** card on the Options step (next to *Preserve metadata*) and controls how files are transferred:

- **Migration API (Recommended)** — version numbers on the target exactly match the source (1.0, 2.0, 3.0…), with the correct Modified date and editor per version, and correct folder creation/modification dates and Created By/Modified By. With Copy Versions off, only the current version is imported via the same fast batched path. Requires Site Collection Administrator on the target site. Hover the ⓘ icon for a summary.
- **Enhanced REST** — correct dates and editors per version, but version numbers are 2× the source count (e.g. 2, 4, 6 for a 3-version file) due to a SharePoint REST constraint. No admin rights required. Hover the ⓘ icon for a summary.

> **Note:** Choose **Migration API** when exact version numbers matter or for large batches. Choose **Enhanced REST** when you do not have Site Collection Admin rights, or for small quick copies where sequential numbering is not critical.

The right panel shows a preview of the top-level items to be copied. Click **Start Copy →** to begin.

### Copying only the structure (no files or items)

In Library and Site scope, untick **Copy files and list items (content)** at the top of the Options step. A line under it confirms *Structure only*: the copy then creates the libraries and lists with their columns, views, settings and content types (and, in Site scope, the site columns, site content types, navigation and site settings), and copies no files or list items. Tick it again to copy the content as well. A library or list that already exists on the target only gets the content types and views it lacks.

### Choosing what structure is copied

In Library and Site scope the Options step has a **Structure to copy** section (collapsed by default, with a count such as *8 of 10 selected* in its header, below *How to copy* and above *Advanced options*). Each checkbox is one kind of structure, on by default except *Update existing lists* and the term-set option. **Select all** and **Clear all** above the list check or uncheck every box; *Select all* leaves those two alone, *Clear all* unchecks them as well:

![The Options step of a Libraries and Lists copy with the Structure to copy section](SharePointSmartCopy/Docs/screenshots/04_options_library.png)

| Checkbox | What it covers |
|---|---|
| **Views** | Shared views, including calendar, Gantt, datasheet and board views and the default view |
| **List settings** | Content approval, check-out, attachments, folder creation, item-level security and the list's own validation rule |
| **Content types and their document templates** | Custom content types on the list, their columns and templates, and the type of copied items, files and folders |
| **Column validation rules and formatting** | A column's validation formula and message and its JSON formatting |
| **Library template and folder default values** | The library's document template and its folder default values |
| **Update existing lists to match the source** | Off by default. For lists and libraries that already exist on the target: replaces same-named views and the default view, list settings, and column rules and formatting (see below) |
| **Site columns and site content types** (Site scope) | The site-wide definitions the lists build on |
| **Navigation** (Site scope) | Quick Launch and top navigation |
| **Site settings** (Site scope) | Description, quick launch, tree view and the other settings that can be written |
| **Also copy lists that my lists look up** (Library scope) | Adds the custom lists that a selected list's Lookup columns point at |
| **Copy managed-metadata term sets** (different-tenant mode) | Off by default, in a separate *Needs extra permissions* group: copies a managed-metadata column's term set to the target term store. Needs the optional `TermStore.ReadWrite.All` permission |

Columns themselves, projected lookup fields and the data are not switches: columns are always created, and *Copy files and list items (content)* above the section controls the data. The choices are remembered for the next run, and the run summary on the report (and in History) lists the structure that run copied, for example *Structure: Views, List settings, Content types*.

### What a Library, List or Site copy brings along
When a Libraries & Lists or Site copy **creates** a list or library on the target, it copies the list's structure as well as its content:

| What | How it is copied |
|---|---|
| **Columns** | Created on the list, with your column mapping applied. Column validation rules (formula and message) and column formatting are copied onto the matching column |
| **Views** | Shared views are recreated: filter, sorting, grouping, columns and their order, row limit, paging, totals, formatting, and the default view. A view with the same name as one the new list already has (its built-in *All Items* / *All Documents*) is updated instead of duplicated. Calendar, Gantt, datasheet and modern board views are created with their own type. Personal and hidden views are skipped |
| **List settings** | Content approval, check-out, attachments (lists), open in browser (libraries), folder creation, search visibility, draft version visibility, item-level security, and the list's own validation rule |
| **Content types** | Custom content types are created on the target site (SharePoint derives every type created this way from *Item*) and added to the list; the list's columns that the source type carries are recreated so they sit on the new type. Copied list items, files and folders are put on the matching type, a file only when the type carries every column being written to it |
| **Document template** | The library's template file is copied into the target's Forms folder and set as its template |
| **Folder default values** | The library's folder default column values, with their folder paths pointed at the target library, and the rule that applies them to new files |

**Site scope** also copies the site-wide definitions the lists build on, before any list is created: custom **site columns**, custom **site content types** (without their own columns, which cannot be linked over REST), the **left and top navigation** (links whose title already exists on the target are left alone, and addresses into the source site point at the target site), and **site settings** (description, quick launch, tree view, horizontal quick launch, mega menu and minimal download options). The site title, address, time zone and regional settings are not changed. Site permissions use the existing **Copy permissions** option. Tick **Also copy the site logo and hub association** to set the target's logo (and group picture) and join the same hub (same tenant only; needs a SharePoint administrator; the theme is not copied). Tick **Also copy group members, custom permission levels and site administrators** under it to bring the people in the site's groups, the custom permission levels and the site collection administrators as well (people are matched with the user mapping; ones the target cannot find are listed on the report; sharing links and guests are not recreated). A *Site columns, content types, navigation and settings* row in the results lists anything that could not be copied.

What to know:

- **Attachments** of list items are copied.  When an item is copied again, an attachment with the same name is replaced (the old one goes to the recycle bin), and others at the target stay.  One that cannot be copied is named on the item's row.
- **Copying a list again** — the app remembers which target item each source item was copied to, and updates that one, also when titles repeat or changed.  An item deleted at the target since then is created again.  Items it has no record of, such as those copied by an earlier version or on another PC, are matched by title; an item with a new title is then added as a new one.
- Everything above is copied to lists and libraries the copy **creates**. A list or library that already exists on the target only gets what it lacks: the content types it does not have and the views whose title it does not have are added. Its existing views, default view, settings, column rules, template and default values are not changed, unless you tick **Update existing lists to match the source**: then a view of the same name is rewritten to the source's definition (filter, sort, grouping, columns, row limit, paging; a view with no filter on the source loses the target's filter), the source's default view becomes the default, and list settings and column rules and formatting are applied again. Content types stay add-only (recreating a column on a list that has data would delete its values), and so do the library template and folder defaults; views that exist only on the target are left alone. A row that was updated is shown as **Success** with the note *Existing list updated to match the source*. The option only applies when custom columns are being copied. A view's filter, sort, grouping and totals that name a column the target does not have are left out of the view, with a note, so the view still opens (SharePoint otherwise accepts it and then fails to show it: *One or more field types are not installed properly*).
- A custom content type's own **document template** (the file new documents of that type start from) is copied into the new library's Forms folder and set on the library's copy of the type. It is not copied for the site-level type in Site scope (a site content type's own folder cannot be written over REST).
- Anything that cannot be copied is listed on that item's result row (for example *views, settings or content types: …*), and the rest of the copy carries on. A view's missing columns are left out of the view, and a filter that names a missing column is left out so the view is still created.
- **Content types on files and folders** are written together with the custom column values, so files get their type only when custom columns are being copied and the library has at least one custom column (custom columns are always copied in Library and Site scope). Only custom types are carried; ordinary Documents and Folders need no extra write. A folder's type is set before its dates and authors are re-applied.
- **Document sets** are folders on a special content type. The copy sets a copied folder to the type when the target list has it, which needs the *Document Sets* feature turned on for the target site collection. It does not create the document set's welcome page or shared columns.
- **Calculated columns** are not created at the target, and the report and **Assess** do not mention them.  Create them again by hand; SharePoint then works out their values.
- **Lookup site columns** are created after the lists, bound to the target list of the same title; a lookup into another web of the site collection needs the same web path on the target, and the extra columns a lookup shows from its list are added too. A column whose list is not on the target is listed in the results. Managed-metadata site columns are not copied in a cross-tenant copy (list columns are handled by the term set copy, see *Managed metadata*).
- **List settings are applied in two steps:** most when the list is created, but content approval, require check-out and draft visibility only after all files and the metadata passes are done, so they cannot interfere with the copy's own writes.
- A custom column on a copied content type is recreated on the new (still empty) list so it sits on the type. A managed-metadata column, a projected (extra) lookup field, or any column on a list that already holds data, is listed in the report instead.
- Modern **board** views are created and set to the board type. Document Set types need the feature on the target site collection.
- The links under the *Recent* navigation node are generated by SharePoint and are not copied.

### Copying several sites at once

With **Site** scope the Browse step shows a site picker instead of a single site tree. It lists the sites you can reach on the source's SharePoint host (followed sites, subsites, and a **Search sites** box); a site that is not listed can be added with **Add a site by address**. Tick every site to copy; the site you connected is always included.

Each ticked site has a **Choose what to copy** row. Open it to see the site's libraries as a tree, all ticked; untick a library to leave it out, or open it and untick folders to copy only the rest (a ticked folder copies everything inside it, a dash means the folder itself is not selected but what is ticked inside is). Leave it closed to copy the whole site. Custom lists are listed too, each all or nothing; pages and site settings follow the options as before. Leave a list that other lists look up ticked, or those lookups will not resolve. Under the picker, **Target for each site** lists the target site for every source site. Each target address is filled in from the same path on the target host; change it where the sites are named differently. Every target must be different from its source.  Several sources can go into one target; a warning then says that libraries and lists with the same name are combined there. **Check targets** confirms them; a target that does not exist shows **Create this site**, which makes it from the source (title, description, language and kind; the logo, theme, regional settings and hub link are not copied). It needs the tenant setting that lets users create sites, or a SharePoint administrator; a group-connected site also needs the Microsoft Graph permission `Group.ReadWrite.All`, and Next stays disabled until each one has been checked. **Import CSV** and **Export CSV** read and write the list so a plan can be prepared in a spreadsheet. The file has two columns, `Source` and `Target`, one site per line, each a full site address: the source must be on the same SharePoint host as the site you connected, and the target is the existing site it is copied into (it may be left empty to use the same path on the target). The header line is optional, lines starting with `#` are ignored, and columns may be separated by commas, semicolons or tabs. The **ⓘ** button next to Import CSV shows this format with an example, and **Save template** writes a starting file.

Each site shows the storage its site collection uses (files, versions and the recycle bin), and the line above the list shows the total for the ticked sites, so you can see how big a run is before starting it. The sizes arrive in the background; a site whose size cannot be read shows "size unknown", and a subsite shows the size of its site collection (a site and its own subsite both ticked count that storage twice).

**Assess** reads the ticked sites without writing anything and saves a CSV with one row per list or library: its item count and whether it is over the 5,000-item threshold, its versioning and approval settings, whether it has its own permissions, the number of lookup and managed-metadata columns, and any columns of a type this app cannot recreate. Use it to find the lists that need attention before the run.  **Cancel** stops it without saving anything.

During the run the sites are copied one after another and the activity log announces each (*Site 2 of 5*). A site that fails is recorded and the next one still runs. The copy log and the report have a **Site** column and a site filter, and a short list shows each site's status (Copying, Done, Failed, Canceled) and counts. Links between the copied sites (navigation, page web parts, lookups into another site of the run) are rewritten to point at the target site that replaced them. The saved report, its CSV export and History list the sites of the run.

If some files or sites failed, **Retry failed** on the report screen goes back to Start with **Copy if newer**: what was copied is skipped as up to date, and only what failed or is missing is copied again.

### Step 5 — Copy in Progress

The progress bar shows the overall percentage complete. The counter shows completed / total files and the elapsed time updates every 400 milliseconds.

*Step 5 — Copy in progress with real-time file status*

Each file appears in the list with its current status:

| Icon | Status | Description |
|------|--------|-------------|
| ⏳ | Pending | Waiting in the transfer queue |
| ⟳ | Copying | File transfer is in progress |
| ✓ | Success | Copied successfully (version count shown when version copying is enabled) |
| ✗ | Failed | An error occurred; the reason appears in the Error column |
| ↷ | Skipped | File already exists at the destination and Overwrite was not enabled |
| 🚫 | Cancelled | Still in progress when the run was stopped or the app was closed — not attempted, and not counted as a failure |

Use the **filter chips** (All / Success / Failed / Skipped) above the file list to focus on a subset of results — useful when copying thousands of files. Cancelled items appear under the **Failed** chip, since they're still unfinished work, but they're counted separately in the summary so an interrupted run doesn't look like a mass failure.

**Pre-copy check.** As soon as the source scan finishes, and before any file is transferred, the app checks every item against what SharePoint will accept at the destination:

- a file or folder name that starts or ends with a space (including the invisible non-breaking space, shown as ␣ in the message), or ends with a period
- a file or folder name longer than 255 characters
- a destination path longer than 400 characters (the path is measured at the destination, which is often longer than the source path because of the target library and folder)

**If nothing is flagged, the copy carries on by itself.** You are never asked to confirm a clean check. A green line under the progress bar, repeated at the top of the report, says what was checked, for example: "✔ Pre-copy check passed: 1,240 file and folder name(s) and path(s) checked at the destination for spaces at the start or end, names ending in a period, names over 255 characters, and paths over 400 characters." The activity log shows the same result.

**If something is flagged, the copy pauses before anything is written to the destination** and a window lists each item with its full path and the reason. You choose:

- **Cancel copy** — stops here. Nothing has been copied. This is the default, and so is pressing Esc or closing the window.
- **Copy the rest** — copies everything that is valid and leaves the flagged items uncopied.
- **Save list…** — saves the list as a CSV so you can work through it.

Flagged items are kept after the run. Each one appears as a **Failed** row with the reason and its full path, and a banner at the top of the report shows how many were not copied, with a **Save list…** button. The rows are saved with the run in History, so the list is still there later. To fix an item, rename or shorten it at the source (or copy to a shallower destination) and run the copy again. If you cancelled at the check, the other items are marked **Cancelled**, since they were never attempted.

The pause-and-choose window applies to the **Files** scope. In the Libraries & Lists, Site and Pages scopes a flagged item is not copied and is reported in the same way, without the pause.

Click **Cancel** to stop the copy at any time. Files already transferred remain in the destination — the operation is not rolled back. When all files are processed, the **Next →** button becomes active.

### Step 6 — Copy Report

At the top of the report a banner says how the run ended (all copied or already up to date, some failed, or canceled) and what to do next. If something failed, **Retry failed** is the highlighted button; otherwise **Start New Copy** is. **Export CSV** and **Verify with Excel Report** (with its **Deep verify Office files** option) are grouped under "Export and verify"; **Compare source & target** and **Open in History** are under "Review".

The report screen summarizes the completed copy with four summary cards (a fifth, **Cancelled**, appears only if the run was stopped early):

*Step 6 — Copy report with summary cards and per-file results*

| Card | Meaning |
|------|---------|
| Green — **Succeeded** | Number of files copied successfully |
| Red — **Failed** | Number of files that could not be copied (see the Error column for details) |
| Yellow — **Skipped** | Files not copied because they already existed at the destination |
| **Duration** | Total elapsed time for the entire copy operation |
| **Cancelled** *(hidden when zero)* | Items still in progress when the run was stopped or the app was closed — not attempted, so not counted as Failed |

The full per-file results table is shown below the summary cards. Use the **filter chips** (All / Success / Failed / Skipped) to narrow the list. Available actions:

- **← Back** — returns to Step 5 (progress screen) to review the run details, or navigate further back through the wizard
- **Export CSV** — saves the complete report to a comma-separated file. The suggested filename is prefixed with the source and target site names (e.g. `Marketing-Archive-CopyReport_Files_....csv`); turn this off in **Settings** if you'd rather not have it
- **Start New Copy** — begins another copy operation; your sign-in session is reused automatically
- **Compare source & target** and **Open History** — open the Compare tool and the run history without leaving the report
- **Failed / Skipped cards** — click a card to filter the list to just those items

### Copying Between Two Tenants (Multi-tenant Mode)

On the first screen, choose **Multi-tenant** next to **Connection** when the source and the target are in **different** Microsoft 365 tenants. In the default **Single tenant** mode both sites share one sign-in, exactly as described above.

> **Note:** Setups with guest accounts, conditional access or very large libraries may behave differently in multi-tenant mode. Try it on a small library first and check the result with a Verification Report, and please report anything unexpected on GitHub.

1. **Create an app registration in each tenant** (Section 4) and add both in **Settings**. Each tenant's administrator must grant consent for its own registration.
2. On the first screen, choose the **Source app registration** and the **Target app registration**. You sign in to each site separately, with an account from that tenant. The title bar shows both accounts (*Source: … · Target: …*).

   ![The first screen in Multi-tenant mode, with a separate app registration for each side](SharePointSmartCopy/Docs/screenshots/10_multitenant_source.png)
3. Click **Identity mapping…** (on the first screen or the Target screen) to say who is who in the two tenants:
   - **Source / Target email domain** — a shortcut: an address such as `jane@contoso.com` is written to the target as `jane@fabrikam.com`. Guest accounts (`…#EXT#…`) are not rewritten.
   - **The table** — one row per person or group: the source user on the left, the matching target user on the right (users by email address, groups by name). A row always wins over the domain swap. Use **Add** and **Remove**, **Import CSV…** / **Export CSV…**, and **Fill targets from domain swap** to propose a target for rows you have left empty. Rows with a problem (a blank cell, a duplicate source, source equal to target) are highlighted and must be fixed before you can save.
   - **Check in target** looks each target email up in the target tenant and shows **✓ Found** or **✗ Not found** next to it. It needs the target site's URL (enter it on the Target screen first). Looking a user up also adds them to the target site's user list, which the copy does anyway before it can make them an author or give them access.

   ![The identity mapping table with Check in target results](SharePointSmartCopy/Docs/screenshots/11_identity_mapping.png)
4. Authors, editors, person columns and permissions are written using that mapping. Anyone who cannot be found in the target is left out — not given access, not set as author or editor, dropped from person columns — and recorded.
5. When a run finishes and anyone could not be found, the report shows a banner with **Map these users…**, which opens the table already filled in with those people (with a suggested target from the domain swap where possible). **History → Map unresolved users…** does the same for an earlier run. Saving a mapping applies to the **next** run: Copy if newer skips files that are already up to date, so the authors on files that were already copied do not change. Run again with **Overwrite** to re-stamp them. Permissions are refreshed on skipped files either way.

   ![The report banner listing people the target could not find](SharePointSmartCopy/Docs/screenshots/13_unresolved_report.png)

   ![The mapping table opened with those people already added](SharePointSmartCopy/Docs/screenshots/12_identity_prefill.png)

What differs from a same-tenant copy:

- **Managed-metadata (taxonomy) columns and their values are not copied** — term IDs only exist in the tenant that owns the term store.
- **OneNote notebooks and document sets cannot be copied** between tenants yet; they are reported as failed with an explanation.
- **Entra groups do not carry over** unless you map them with an override.
- The source and target must be on **different SharePoint hosts**. For two sites in the same tenant, use Single tenant mode.
- Switching between Single tenant and Multi-tenant disconnects both sites (you are asked first).

### Copying Forms and Flows

On the **Browse** step, below the four copy-scope tiles, an **Other tools** row has four buttons: **Compare**, **Forms**, **Flows** and **Teams**.  They are not copy scopes: each opens its own window.  Forms and Flows use the sign-ins you already made (Single tenant: one shared sign-in; Multi-tenant: the source and target sign-ins).

> **Unofficial API.** The Forms tool talks to the Microsoft Forms web API, which Microsoft does not document or support. It works today but may change without notice. Try a few forms first.

**Forms** — four steps, like the main copy wizard:

1. **Forms** — your forms load as soon as the dialog opens (you may be asked to sign in); **Reload forms** reads them again, and **Load my forms** is the retry if the first attempt failed or was cancelled. Your own forms are listed; forms owned by Microsoft 365 groups are not listed yet. A form shared with you is not in the list either, but you can add it: paste the address of its edit or response page (the `id=` part is used) or the form ID into **Add a shared form** and click **Add form**. A short `forms.office.com/r/...` link does not contain the ID and cannot be used. Tick the forms to copy; the **filter box** narrows the list by title or type (**Select all** then takes just the visible forms), and the **Already copied** column shows forms you copied before. **Export responses…** (bottom left) writes one Excel file per ticked form, or one workbook with a sheet per form if **One workbook** is ticked; responses can't be re-submitted into a copy. If a selected form was already copied to the same account, you are asked before a second copy is made.

   ![Choosing forms to copy](SharePointSmartCopy/Docs/screenshots/14_forms_select.png)

2. **Target** — choose where the copies go. In *Single tenant* mode they are created in the same account, next to the originals. In *Multi-tenant* mode this step has its own **Sign in to the target account** button (separate from the SharePoint sign-ins) and confirms that the account can use Microsoft Forms before you can continue. You can add a suffix to the copied titles here.  **Write a detailed log of this copy** is off by default; tick it only to solve a problem with a form, because the log file then holds the questions and choices of the copied forms.

   ![The Forms Target step](SharePointSmartCopy/Docs/screenshots/15_forms_target.png)

3. **Copy** — shows progress form by form. **Cancel** stops after the current form (Cancel is also available while loading, signing in and exporting). Closing the window during a copy asks first, because it can leave a half-built form in the target.
4. **Results** — a dashboard like the file copy's report: how many forms copied, copied with warnings, or failed, how many questions copied, and how long it took. The table lists each form with the reason for any warning or failure. **Open selected copy** and **Open Microsoft Forms** jump to the copies, **Export results…** saves the table to Excel, and **Show form ID map** opens the file the Flows tool uses. **Copy more forms** starts again.

   ![Forms results with a warning](SharePointSmartCopy/Docs/screenshots/17_forms_results.png)


Each copy keeps all questions (with their original IDs), choice branching, quiz type, settings, and theme. After each copy the tool checks that the copy has as many questions as the source. Ranking options and Likert scales are copied too, and so are the form's logo, background, and header images: each is uploaded to the new form, then checked on the copy. If an image cannot be added, a copy of the file is saved in `Documents\SharePointSmartCopy\Forms images` and the warning names it, so you can add it in Microsoft Forms by hand. Quiz scoring is not verified; that is noted in the results.

**Flows** — six steps. The same layout runs through all of them: **SOURCE** (grey) is where your flows come from and **TARGET** (blue) is where they go, each with its tenant address. Every step opens with one line saying what happens, and a **What happens here** link for the longer reason. A small **What the tool is doing** strip at the bottom shows the latest action; click it to see the whole log (it opens by itself when something fails).

1. **Packages** — a choice at the top: **Copy live between environments** or **Use exported packages (.zip)**. *Live*: a **Source** and a **Target** card show the app registration, the account and the environment. A side that is signed in lists its environments by itself; pick the **From** and **To** environments, tick the flows to copy (**Select all** / **Select none**; solution-aware flows are listed too), and press Next; the tool reads the flows and takes them through the same steps as packages. In Multi-tenant mode, **Sign in to** *registration* on the Target card signs in to the target, and **Switch account** changes a side's account. *Zip*: export your flows in Power Automate (**Export → Package (.zip)**) and add the files, or drag them onto the window. Each package is listed with the flows found in it and how many sites and lists they use; **✕** removes one. Add the **original** exports from the source, not packages this tool wrote earlier (the tool recognizes those and warns). Solution exports (.zip files with a `Workflows` folder) are read too. **Have a saved mapping? Load it…** fills the following steps from a mapping you saved earlier. **What these flows use** (closed by default) lists the services the flows use and what the tool does about each.

   ![Copying live: a Source and a Target card, each with its account and environment](SharePointSmartCopy/Docs/screenshots/18_flows_live.png)

   ![The Flows Packages step](SharePointSmartCopy/Docs/screenshots/18_flows_packages.png)

2. **Sites** — shows where each flow's site moves to. The **Source** and **Target** lines show each tenant's address, the account it is connected as, and a state chip. In *Multi-tenant* mode, **Change source…** signs in to the source again, and **Sign in to target…** signs in to the target (the window always opens, so you can switch account or browser; the button turns into **Cancel** while it waits). The tool reads the target tenant's address from the account and fills in every empty target site with the same path on it. The table is **From** (the address in your flows), **To** (the target site, editable) and a status chip. A site left empty is not changed, and the report lists it. In *Single tenant* mode there is one sign-in for both sides, so the Target line shows the same account as the Source line; if nobody is signed in yet, **Sign in…** opens that sign-in. A flow site that is the same as the source site you connected on the Browse step starts out pointed at your target site, and **Sign in…** fills every other empty one with the same path on your tenant. Look through the **To** column and type the full address of any target that is still empty (a placeholder in the empty cell reminds you). Next stays off only while every target is empty, so a package that keeps its sites needs one typed. If a flow's sites are on a different tenant than your source connection, **Advanced: read lists from a different address** opens by itself with the corrected address. One warning at a time is shown under the connections.

   ![The Flows Sites step](SharePointSmartCopy/Docs/screenshots/19_flows_sites.png)

3. **Lists & columns** — **one card per list** the flows use, however many flows use it. A card has a header (the list's name, which target it goes to, how many flows use it, and a status chip) and opens into a **SOURCE** pane (tenant, list name and ID, site) and a **TARGET** pane (tenant, a dropdown of every list on the target site, or paste an ID). The same-named target list is chosen for you. Below is the **column mapping** from source to target: the columns the flows use (tick "Show all columns" for the rest) with the target column chosen for you. You only need to act on cards marked **Needs a look** and rows marked *Similar name* or *No match*; a row you fix stops asking for attention. A column that the flows **write** (in Create item or Update item steps) and the **target list does not have** is set to **Leave out of the flows (not on the target)** by default: those steps stop writing that field (importing a flow that writes a field the list does not have fails), the card says which columns are left out, and the report lists each one under **To review**. A column the flows only filter on, sort by or read in an expression does not stop the import, so it does not block **Next**; the row is marked and the report lists it, because that step will not find the column when the flow runs. The value that field carried is not saved anywhere on the target. Add the column to the target list and click **Check again**, or pick another column, to keep it. If you map two columns of the same step to one target column, Next stays off and the card names them (the second would overwrite the first's value, and the import would reject the field that was left unchanged). If the source list cannot be read, the card says why and still lets you map, using the column names found in the flow. If the list's ID is already a list on the target (a package this tool wrote), the card says **Already on target**. The summary line at the top ("7 lists · 5 ready · 2 need a look") always matches the cards.

   ![A list card with its column mapping](SharePointSmartCopy/Docs/screenshots/20_flows_lists.png)

**Next stays off until the flows would work.** On Sites (Multi-tenant: target signed in, every site has a target), Lists & columns (every list has a target list, every column the flows **write** exists there (or is left out), no two columns of one Create item step go to the same target column, and every column the target list requires is filled in by the flow's Create item steps, or by a value you type on the list card, which the tool adds to those steps) and Forms & email (a valid target form), the footer says what is in the way. Fix it, use **Check again** on a list card after changing the list in SharePoint, and Next turns on.

4. **Forms & email** — each form in your flows is shown with its target. A flow only stores a form's ID, form names load automatically when you arrive (**Load form names…** retries): the tool reads each form's title from Microsoft Forms (source account, including forms shared with it) and the forms the target account owns, and reports what it found on each side right under the button (or why it could not). A form whose title matches exactly one target form (or "title (copy)") is matched for you; otherwise pick the new form from the dropdown, or paste its ID or edit-page link. Either works, and **Cancel** stops a pending sign-in. A form's ID carries its tenant, and the copy must be in the **target's** tenant: across tenants that is a different tenant from the form in the flow; in Single tenant mode it is the tenant you are signed in to (a package exported from another tenant can be imported here, and then needs a target form). The dropdown lists only forms the target account owns, not group-owned forms. **Other values** (email addresses, the tenant ID, library paths) are grouped by kind. Values the tool filled in from your sign-ins are marked **✓ filled in**; **Clear values filled in automatically** undoes them. Email domains are one sentence: *Move every address on [domain] to [domain]*.

   ![The Flows Forms and email step](SharePointSmartCopy/Docs/screenshots/21_flows_forms.png)

5. **Write** — *Live mode*: the step is headed **Copy the flows to the target** and its button reads **Copy flows**. Nothing is saved as a package: each flow is created **off** (stopped) directly in the target environment, and nothing runs until you have reviewed it. **Bind each flow's connections to my existing connections** (on by default) points each connection reference at one of *your* connected connections in the target; a connection that reports any error is skipped, and the report lists which connection each reference was bound to. In an environment with Dataverse, **Create in** lists its unmanaged solutions: choose one to create the flows inside it (they are then solution-aware; the target's connection reference for each connector is used, and one is added to the solution when there is none), or leave **My flows (not in a solution)**. Copying into the same environment you read from asks first. The **Report folder** is the only thing written to your computer: an HTML page and a Markdown file listing what was changed in each flow, the columns left out, the connections matched and what still needs your review. Keep it with your migration records. If one flow fails, press **Copy flows** again: flows created earlier are skipped, not duplicated. Cancelling still writes the report with what was created. *Zip mode*: a **Ready to write?** list says where everything stands (packages, sites, lists, columns, forms, email); a line that needs a look has a **Go to step** link. Choose the output folder (it is remembered) and the name of each updated package in the **Names of the updated packages** card (type a new name per package, or use **Keep the original names** or **Add ' - migrated'**). When you click **Write updated packages**, a Save As dialog opens for each package with that name filled in; you can change the folder or name there, the tool refuses to save over an original, and Cancel writes nothing. **Save mapping…** keeps your choices as a JSON file.

   ![The Flows Write step](SharePointSmartCopy/Docs/screenshots/22_flows_write.png)

6. **Report** — what was written, how many replacements were made, and **To review**: each item the tool could not settle, in words, with a **Go to step** link where one step fixes it. **Open output folder**, **Open report**, **Open Power Automate** and **Save mapping…** are one click away, and **What to do next** is numbered. `rewrite-report.html` (also saved as `rewrite-report.md`) lists what the flows use, what to do after import, and every change.

   ![The Flows Report step](SharePointSmartCopy/Docs/screenshots/23_flows_report.png)

After importing a package into Power Automate, **recreate each connection and re-select it** — connections can't be moved between tenants. Import flows turned off, review them, then turn them on. Your original packages are never modified.

**Requirements and limits**

- Forms needs delegated permissions from the **Microsoft Forms** API (under *APIs my organization uses*) on the app registration: `Forms.Read` and `Responses.Read.All` on the source and `Forms.ReadWrite` on the target (see Step 2 of the Azure setup). If it is missing, the dialog shows a hint.
- **Copying into a solution:** each connection of a flow goes through a connection reference in the target environment.  A reference bound to one of your own connections is used first; if none is and you have a connection, a new reference is made for it.  Only when you have no connection for that connector is a reference somebody else bound used, and the log and report ask you to check it.
- Legacy flow packages are fully supported. In a solution export the flow definitions are rewritten, and so are site and list addresses in its environment variables.  Other variable values and the connection references are not, and the report says so.  A step that runs another flow still points at the source flow unless that flow is in the same solution; the report lists those steps so you can choose the flow again. Rewritten solution exports import cleanly. Live copy reads solution flows through the same API as other flows.
- A column that a flow **writes** and the target list does not have is left out of those steps (the import would otherwise fail on it) and listed under **To review**. A column that is only filtered on, sorted by or read in an expression does not block the copy, but that step fails when the flow runs; the report names those. Whole steps are never removed: a list with no target list, or a required column nothing fills, keeps Next off.
- Column reads inside a loop or of the trigger's item (`items('Apply_to_each')?['Column']`, `item()?['Column']`, `triggerBody()?['Column']`) are renamed like `body/Column` reads, and a list a flow names by its title is matched by that title on the target. A flow file that cannot be read is copied unchanged and flagged in the report.
- **Create flow fails with "connection has error status"** when the connection a flow is bound to in the target is broken (an expired sign-in, a changed password, a Conditional Access policy). Open **Connections** in Power Automate for the target environment, choose **Fix connection** (or create the connection again), and save the flow again.
- Forms: images on questions and on their choices are copied as links to the source form's images, so they stop showing if the source form is deleted or when the copy is in another tenant; the results note says how many questions are affected. Only forms owned by the signed-in account are listed (group-owned forms and forms only shared with you are not). **Sign in again** on the target (Multi-tenant) opens the account picker, so another account can be chosen.
- The tool edits the same values you would change by hand in a package's `definition.json` (form ID, site URL, list GUIDs, column names), and writes a new package for you to import.
- Column names inside complex flow expressions are matched by pattern; review the report.

---

### Copying Teams

**Other tools → Teams** opens a seven-step wizard (Connect, Teams, Chats, Options, Review, Copy, Results), the same shape as Forms.

1. **Connect** — sign in to the source tenant and, in different-tenant mode, to the target tenant. Each side has its own **Sign in** button; while the browser sign-in is open you can click **Cancel** to stop waiting, then **Retry**, and a sign-in that fails or is canceled leaves the other side as it was. **Sign in as someone else** switches the account. A side that is already signed in on the main window shows as connected. Next stays disabled until every side needed is signed in.

   ![The Teams Connect step with both tenants signed in](SharePointSmartCopy/Docs/screenshots/24_teams_connect.png)

2. **Teams** — your teams (each channel marked standard, private or shared, with its member count and whether its files folder is reachable) load automatically. **Tick the teams** to copy: several together (**Select all** ticks every team, **Clear** unticks them). Under each team its channels are ticked too: **untick a channel to leave it out** (General is always copied, because every team has one). **Reload** reads the lists again. Tick no team to copy only chats.  The channels of a team are read when you open it; a team you do not open is copied with all its channels.  Type in **Filter teams** to shorten the list; teams already ticked stay ticked.

   ![The Teams step with channels ticked](SharePointSmartCopy/Docs/screenshots/25_teams_teams.png)

3. **Chats** — chats are optional and **"Don't copy any chats" is the default**. Choose **Copy chats** to tick the signed-in account's own chats; with a client secret saved for the source registration the **administrator view** is the default instead (tick **Only show my own teams and chats** on the Connect step to list just your account's, which needs no secret): in two numbered steps, choose people (type a name or email and click **Find people**, or **Show all people**, which typing then narrows), then **Add their chats**. More than five people ask for confirmation first, and the button becomes **Stop** while the chats are read; a chat between two of the chosen people is listed once. **Select all chats** and **Clear chats** work on the chat list. Meeting chats can't be copied. Reading other people's chats needs Microsoft's protected-API approval, which the tool explains when it is missing.  **Filter chats** shortens the list the same way.

   ![The Teams Chats step in the administrator view](SharePointSmartCopy/Docs/screenshots/26_teams_chats.png)

4. **Options** — the name pattern for the copies and what to copy: settings, members and owners, files, and messages. **Remove me as owner when the copy is done** takes the account that ran the copy out of the new team at the end, provided the copied members include another owner. The pattern uses `{name}` for the original team's name, so `{name} (copy)` makes "Sales (copy)" from "Sales". With several teams the pattern must contain `{name}`. For a chat: nothing to choose.  **If it was copied before, also copy what was added since** adds to an earlier copy; see *Running it again*.

   ![The Teams Options step](SharePointSmartCopy/Docs/screenshots/27_teams_options.png)

5. **Review** — a summary of what will be copied, and a table of every team with the name its copy will get. The table also shows how many of each team's channels will be copied. Change any name in the table: names must not be empty or the same as each other. A copy with the same name as an earlier copy continues that copy; a different name creates a new team. Between two tenants this step also checks who from the source teams has an account in the target, found by email through the same identity mapping the SharePoint copies use, and lists each person once however many teams they are in. Anyone with no match is left out; click **Map people…** to map them now.  People in the ticked chats are checked too.

   ![The Teams Review step with the names of the copies and the people check](SharePointSmartCopy/Docs/screenshots/28_teams_review.png)

6. **Copy** — a live log with **Cancel**. Several teams are copied two at a time, then the chats one after another, each into its own new group chat, and a team that fails does not stop the others (a permission problem, which would hit every team the same way, stops starting new ones). Cancel stops after the teams running. Copying again with more channels ticked continues into the same team and adds just those channels.

   ![The Teams Copy step with its live log](SharePointSmartCopy/Docs/screenshots/29_teams_copy.png)

7. **Results** — laid out like the Files report: a banner for the outcome (green, amber for warnings, red for failures, gray if canceled) with the tenant and owner, number tiles (Teams copied out of the batch, channels, members, files and messages, plus failed, left out and duration), and a status line for each part of each team with every warning. A single team has **Open in Teams**; for several, each team's link is on its Team line. **Copy report** puts the full text on the clipboard. **Copy another** goes back to step 2.  **Save report...** saves it as a file.

   ![The Teams Results step with a warning](SharePointSmartCopy/Docs/screenshots/30_teams_results.png)


**What is copied.** A team's settings, members and owners, every channel (standard, private and shared, each with its own member list), each channel's files with their version history and dates, and, if you choose, each channel's messages and replies with their original time and author. Inline images come along. A chat is copied, with its messages, into a new group chat with the same people. The imported history is visible to the chat's original (mapped) people; the account that ran the copy sees it only if it was one of them.

**What is not copied.** The team photo, tabs, apps, bots and connectors, pinned messages and moderation settings; file attachments in a chat (their names are written into the message text; an image pasted into the message text is copied with it); in a channel, a file attached to a message is linked to its copy in the new channel's Files when you copy files too (the files are copied first), and is only named in the text when the file is not one of the channel's files or Teams refuses the link; reactions, edits, deleted messages and system messages such as "someone joined". The text of a card is written into the message, but the card itself is not. Notebooks and Loop pages that a channel shows through a tab or a message card are not recreated there: the OneNote and Loop files are copied with the channel's files, but the tab or card that pointed at the original is not copied. In a chat, an @mention of a person who has a match in the target stays a mention; in a channel, or when the person has no match, it becomes plain bold text. A message whose author has no match in the target is posted as the copying user, with the real author named in the text. One-to-one chats become group chats, and meeting chats cannot be copied.

**Speed.** Within a team, the people are looked up and added several at a time, the messages of up to three channels are imported at the same time (Microsoft limits the import to 5 requests a second per channel, not per team), and the replies are read ahead while the messages are posted. Two teams are copied at once, each with its own copy engine, and a person who is in several teams is looked up in the target once.

**Running it again.** A second run of the same copy (the same name) continues into the same new team instead of creating another. A channel whose files or messages copied cleanly is not copied again, and an already imported message is recognized by its timestamp and skipped. If you cancel part-way, run it again and it carries on.  To bring over what was added since, tick **If it was copied before, also copy what was added since** on the Options step: new and changed files, new messages and replies, and new members then go into the earlier copy, for chats too.  A file changed in the copy later than in the source is left alone.  Changes to messages and deletions are not carried over.  The channel or chat is closed for posting while messages are added to it.

**Permissions.** Browsing and copying teams use Microsoft Graph delegated permissions. Copying **messages** and **chats** also needs two Graph **application** permissions and a client secret on the target registration, because Microsoft's import API accepts only an application sign-in: save the secret under **Settings → Azure app registrations**. Until it is saved the *Include messages* option is disabled and says why. The exact permissions for each part are in the chart under [Which permissions does each feature need?](#which-permissions-does-each-feature-need) and in [PERMISSIONS.md](PERMISSIONS.md). The Teams tile never grays out; if a permission is missing it shows a warning you can copy and send to your administrator.

## 6. Copy Modes — Detailed Reference

### Choosing a Mode

The **Copy mode** option appears on the Copy Options screen when **Copy versions** is enabled.

| Scenario | Recommended Mode |
|----------|-----------------|
| Large batches (50+ files or 200+ versions) | Migration API |
| Exact version numbers required | Migration API |
| Full migration fidelity needed | Migration API |
| Small batches or quick one-off copies | Enhanced REST |
| No Site Collection Admin rights | Enhanced REST |
| Per-file progress in real time | Enhanced REST |

### Migration API

Uses SharePoint's built-in Migration Import API (SPMI). Files are packaged client-side, uploaded to SP-provisioned Azure Blob containers, then imported server-side by SharePoint.

**Advantages:**

- Version numbers on target exactly match source (1.0, 2.0, 3.0, …)
- Modified By and Modified date correct per version in history
- Author and Created date preserved on the file
- Bypasses per-item throttling — SP processes the batch as a single job
- Scales well: 500 files with 10 versions each has roughly the same client-side overhead as 50 files

**Limitations:**

- Minimum 1–2 minutes of overhead per run regardless of file count (container provisioning, manifest packaging, blob upload, SP processing)
- No per-file progress during SP's processing phase — results appear only after the full job completes
- Error reporting is at the job level; individual file failures may have limited detail
- Requires `AllSites.FullControl` delegated permission and Site Collection Administrator membership on the target site
- Any single file version larger than 2 GB cannot be copied in this mode (each version is buffered fully in memory for encryption) — use Enhanced REST for files with a version this large

### Enhanced REST

Uses the SharePoint REST and Microsoft Graph APIs directly. Each file version is uploaded individually, with metadata and timestamps patched immediately after.

**Advantages:**

- Results appear per file as each one completes — you see progress in real time
- Low overhead for small batches: a 5-file copy completes in seconds
- No elevated permissions required beyond standard contributor access
- Per-file error messages are clear and immediate

**Limitations:**

- Version numbers are 2× the source count (e.g. versions 2, 4, 6 for a 3-version source file) — a SharePoint REST constraint; the correct dates and editors are still preserved
- Subject to SharePoint throttling (HTTP 429) on large batches with high parallelism
- Slower than Migration API for large migrations with many versions

---

### Saved jobs, command line and schedule

Set up a copy once and run it again, on its own, without anyone at the keyboard.

1. On the Options step (every scope except Site Pages) click **Save as job...**, name it, and optionally say who to tell when it ends: a Microsoft Teams or Slack incoming-webhook address, and/or an email address (sent from the signed-in account with Microsoft Graph; needs the optional delegated permission **Mail.Send**). A job keeps where you copy from and to, what is selected, and every option, including the filter, the app registrations, the user mapping and the column mapping, so later changes in the window do not affect it.  Jobs saved by an earlier version use the current settings for the options they do not hold; save them again to fix that.
   In Library scope the job holds the libraries and lists you ticked; it finds them again by ID, so renaming one is fine.  A library or list added at the source later is not part of the job.  If one of them is gone when the job runs, it gets a failed row and the rest is copied.  For a list whose items go into another list, the job holds the target list, the column mapping, and either the ticked items or, when all of them are ticked, every item in the list at the time of the run.

   Under the notification addresses, **Name failed items in the message and attach the report to emails** adds the first 10 failed items to the message and attaches the report as a CSV file (zipped when it is large) to an email.  It is off by default, because file names then leave this PC.
2. **Saved jobs** (top bar) lists them. **Open in wizard** connects both sites and loads the job so you can review it and press Start Copy. **Run in background now** starts it without a window; the result is in History. **Schedule...** creates a Windows Task Scheduler task (once, every day or every week, at a time you choose) that runs the job.  A run that was missed because the PC was off starts when it is back on, a run has no time limit, and a new start is skipped while the job is still running.  To give a schedule made by an earlier version these settings, create it again. **Notifications...** changes who is told when an unattended run ends, without opening the job. **Check** signs in and looks up the sites, libraries and folders of a job without copying, and shows what it could not find. **Delete** removes the job and its schedule.  Hold Ctrl or Shift to select several jobs: they run one after another, and **Check**, **Export...** and **Delete** work on all of them.
3. From a command prompt, PowerShell or any scheduler: `SharePointSmartCopy.exe --run-job "job name"` runs it with no window and prints progress. `--run-jobs "job 1" "job 2"` runs several, one after another, and ends with the worst of their exit codes. `--check-job "job name"` looks up what the job names without copying (**0** all found, **2** something was not). `--list-jobs` lists the jobs, `--no-notify` skips the notification, and `--sign-in` allows a sign-in window to open when one is needed (**Run in background now** does this for you). Exit codes: **0** done, nothing failed; **1** it ran, but some items failed or were canceled, or it did not reach its end; **2** could not run (job not found, a site could not be connected, a sign-in is needed, the same job is already running, an error); **3** command line not understood. Items the pre-copy check flags are left out and the run goes on.

A scheduled job runs while you are signed in to Windows and needs a sign-in that does not open a browser.  When it has none it does not wait: it ends with exit code 2 and says so in its notification.  Two ways:

- **Remember sign-in for scheduled jobs** (Settings, **General** tab): the app keeps your Microsoft sign-in between runs, encrypted for your Windows account (DPAPI). Turn it on, then click **Connect** once for each site of the job.  Sign out in Settings, or turn the setting off, to delete it. Anyone who can run programs as you can use it, like a browser's saved session.
- **Certificate sign-in** (Settings, on the app registration): enter the thumbprint of a certificate in this PC's Windows certificate store (Personal) whose public key is uploaded to the app registration. The app then signs in as the app, not as a person, so no one needs to be signed in at all.  When every sign-in of a job uses a certificate, **Schedule...** also offers **Run even when I am not signed in to Windows**.  Windows needs your Windows password for that, and keeps it; this app does not save it. The registration needs **Application** permissions with admin consent: Microsoft Graph `Sites.FullControl.All` and SharePoint `Sites.FullControl.All`, and the tenant ID must be a real tenant (not "common"). Forms, Flows, the Teams import, the followed-sites list and email notifications need a person and are not available in this mode. Created By and Modified By on copied items attribute to the app unless they are mapped.

#### Importing jobs from a JSON file

**Saved jobs** > **Import...** creates several jobs from one file, for example to split one site into several.  The file is a list of jobs:

```json
[
  {
    "Name": "Team to HR",
    "Scope": "Files",
    "SourceUrl": "https://contoso.sharepoint.com/sites/Team",
    "TargetUrl": "https://contoso.sharepoint.com/sites/HR",
    "Roots": [
      { "SourcePath": "Shared Documents/HR", "TargetPath": "Shared Documents/Import" }
    ]
  },
  {
    "Name": "Team to Finance",
    "SourceUrl": "https://contoso.sharepoint.com/sites/Team",
    "TargetUrl": "https://contoso.sharepoint.com/sites/Finance",
    "Roots": [
      { "SourcePath": "Shared Documents/Finance", "TargetPath": "Shared Documents/Import" }
    ]
  }
]
```

- `Name`, `SourceUrl`, `TargetUrl` and at least one item in `Roots` are needed.  A job can have several items in `Roots`.
- `SourcePath` and `TargetPath` start with the library, as it appears in the address (`Shared Documents`) or by its title (`Documents`).  `SourcePath` can be a library, a folder or a file.  A folder keeps its name: the job above creates `Import/HR`.  A whole library copies its contents.  Folders missing at the target are created.
- Only jobs of the Files scope can be written by hand.  Site pages cannot be copied this way.
- Other options use the names found in the job files under `%APPDATA%\SharePointSmartCopy\jobs`, for example `"OverwriteMode": "IfNewer"` or `"CopyVersions": false`.  Options left out get the app's defaults, not what the window is set to.  Column mappings are not taken from the window.
- The app registrations and user mapping are the ones set in the window when you import, unless `Settings` names them.  Two sites in one tenant make a single-tenant job.  For sites in two tenants, choose multi-tenant and both registrations on the first screen before importing.  If your tenant has several SharePoint addresses (multi-geo), add `"Settings": { "ConnectionMode": "SingleTenant" }`.
- Write dates as `2026-01-31` and times as `20:00`.
- Entries that cannot be imported are listed with the reason, including a misspelled option name or a value that cannot be used.  If a job with the same name exists, you are asked whether to replace it.  Its schedule stays, and so does who is notified, unless the file names someone.
- Importing does not sign in.  Paths are looked up each time the job is opened or run, so a wrong path is reported then.

**Export...** saves the selected jobs in such a file, for another PC or as a backup.  Jobs of every scope can be exported and imported again.  Webhook addresses and Windows schedules are not part of the file, so set those again after importing.

### For administrators

#### Getting a Teams or Slack webhook address

A webhook address is a private web address that posts whatever is sent to it into one channel.  Teams or Slack creates it; nothing is registered for the app.

**Microsoft Teams** (uses the Workflows app):

1. Next to the channel's name, open **…** and choose **Workflows**.
2. Pick the template for posting to a channel when a webhook request is received (for example **Send webhook alerts to a channel**).
3. Confirm the team and channel, then create the workflow.
4. Copy the web address it shows and paste it into the job.

If you do not see Workflows or the template, your organization may have restricted it; ask your administrator.  The older channel *connectors* have been retired.

**Slack:**

1. Go to [api.slack.com/apps](https://api.slack.com/apps), choose **Create New App** > **From scratch**, and pick your workspace.
2. Open **Incoming Webhooks** and turn it on.
3. Click **Add New Webhook to Workspace** and choose the channel.
4. Copy the address (it starts with `https://hooks.slack.com/`) and paste it into the job.

In the **Save as job** window, the email address and the webhook address are under **Notifications (optional)**.

Anyone who has the address can post to that channel, so treat it like a password.  To change it on an existing job, use **Saved jobs** > **Notifications...**.

**Audit log.**  Every run adds one line to a CSV file: who ran it (Windows and Microsoft accounts), on which PC, when, from where to where, the options, the counts and the result.  This includes the Teams, Forms and Flows tools (not the rewriting of exported flow files) and saved jobs that could not run.  There are no file names in it.  The app never deletes it.  **History → Export audit log** saves all of it in one file.  To collect the logs of several PCs, choose an **Audit log folder** in Settings (**Logs and audit** tab), such as a network share: each PC and user writes its own file there, in addition to the local one.  If the folder cannot be reached, the run goes on and its report says so.

**What is kept.**  The **Logs and audit** tab in Settings has the number of reports in History (50), and how many days (60) and files (200) of activity logs are kept.  0 means no limit.

**Windows Event Log.**  Saved jobs that run without a window write to the *Application* log, with the source *SharePoint Smart Copy*:

| Event ID | Level | Meaning |
|---|---|---|
| 1000 | Information | A job started |
| 1001 | Information | It finished with nothing failed |
| 1002 | Warning | It finished, but items failed or were canceled, or it did not reach its end |
| 1003 | Error | It could not run |
| 1004 | Error | It stopped on an unexpected error |
| 1010 | Warning | A sign-in certificate expires within 60 days or has expired |

Event Viewer shows a note above the text saying that the description of the event cannot be found, because the app does not register itself (that needs administrator rights).  The text is complete all the same.  To remove the note, an administrator can run this once in Windows PowerShell: `New-EventLog -LogName Application -Source "SharePoint Smart Copy" -MessageResourceFile "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\EventLogMessages.dll"`.

**Certificate expiry.**  When an app registration signs in with a certificate, the app warns from 60 days before it expires: on the first screen (with a link to Settings), beside the registration in Settings, and in the output and notification of a saved job.  A job set to tell you only about problems still sends one message at 60, 30 and 7 days, and when the certificate has expired.

**Policies.**  Set these values with Group Policy or Intune under `HKEY_LOCAL_MACHINE\SOFTWARE\Policies\SharePointSmartCopy` (or the same key under `HKEY_CURRENT_USER`; the machine value wins).  They apply to the window and to saved jobs, and are read when the app starts.

| Value | Type | Effect |
|---|---|---|
| `AllowedClientIds` | Multi-string or string | Only these app registrations (client IDs) can sign in |
| `AllowedTenants` | Multi-string or string | Only accounts and sites of these tenants can be used, for example `contoso` or `contoso.sharepoint.com` |
| `BlockOverwrite` | DWORD 1 | **Overwrite** cannot be chosen |
| `BlockPermissionCopy` | DWORD 1 | Permissions cannot be copied |
| `AuditFolder` | String | Every run is also written to the audit log in this folder; the user cannot change it |

In a string, separate several values with a semicolon.  A saved job that needs something a policy blocks does not run, and says why.  In the window the option is grayed out, with a line under it that says your organization turned it off.  Block Overwrite does not stop **Copy if newer** from updating an older file.  The policies limit this app only: they do not replace permissions and Conditional Access in Microsoft Entra ID.

## 7. Copy History

Every completed copy run is saved automatically to the local history. Access it by clicking the **History** button in the top-right corner of the application window.

*Copy History — list of previous runs*

The left panel lists previous runs in reverse chronological order. Each entry shows the source and target site URLs, a summary of file counts (succeeded / failed / skipped), and the total duration. Click any run to select it and view its details.

*Copy History — run selected, showing per-file details*

With a run selected, the right panel shows the summary cards and the complete per-file results table for that run. Available actions:

- **Export CSV** — saves the selected run's per-file report to a comma-separated file, with the same source/target site name filename prefix as Step 6 (see Settings to turn it off)
- **Resume / run again** — reconnects and re-runs the selected run's selection with **Copy if newer**, so files that were already copied are skipped and only what is missing or changed is transferred. Available for runs that copied a file selection. Custom column mappings are not restored; set them again on the Options step if you used them.
- **Verify** — runs an independent Verification Report for the selected run (see below)
- **Delete Run** — permanently removes the selected run from the history
- **Export audit log** (top right) — saves one line for every run on this PC, also those no longer in History (see *For administrators* in Section 6)
- **Close** — returns to the main application window

A run that was cut short — the app was closed, crashed or lost power mid-copy — is recovered the next time you start the app and appears here marked **INTERRUPTED**, with the items that had finished. Use **Resume / run again** to carry on.

> **Note:** History keeps the last 50 runs.  Change the number with **Keep reports** in Settings (0 = no limit).  Older runs are removed automatically; their lines in the audit log stay. All history is stored locally in `%AppData%\SharePointSmartCopy\Reports\` — it is never uploaded or shared.

### Verification Report

The copy report itself only reflects what the app *attempted* — the Verification Report independently confirms what is actually present, by re-scanning both the source and target with fresh Graph API calls rather than reusing any data collected during the copy.

Select a run in History and click **Verify**. You will be prompted for a location to save an Excel (`.xlsx`) workbook, then the app re-walks the source and target folder trees. This can take some time on large libraries — the status line shows files found on each side as the scan progresses, and shows a throttle notice if the Microsoft Graph API is rate-limiting the scan, so a slow scan is never mistaken for a hang. Click **Cancel** at any point to stop the verification.

The resulting workbook contains:

| Sheet | Contents |
|---|---|
| **Overview** | A one-glance headline (✓ all files match, or ⚠ content does not match) followed by summary counts — matched, content mismatch, date mismatch, only in source, only in target |
| **Source** | Every file found on the source side, with its relative path |
| **Target** | Every file found on the target side, with its relative path |
| **Comparison** | Every relative path with its match status (Match, Content Mismatch, Date Mismatch, Only in Source, Only in Target, or Unverified), plus the Source Value/Target Value that were compared and a Note explaining anything Deep Verify found |
| **Scan Errors** | Present only if a source or target root could not be scanned (e.g. it was deleted or renamed since the copy) |

**What it covers:** files only (names, content and dates).  It does not check empty folders, older versions, permissions or column values, and the Summary sheet says so.

> **Note:** Whether a file went missing is confirmed by relative path (does a file with the same name and location exist on both sides). Whether its *content* actually matches uses a different signal depending on file type, because a single approach doesn't work for everything:
>
> - **Most file types** (PDFs, images, archives, and other non-Office formats) get a genuine content comparison — Microsoft Graph's content hash for the source and target files must match exactly. A difference is reported as **Content Mismatch**.
> - **Office and Outlook files** — modern Word/Excel/PowerPoint/Visio formats (`.docx`, `.xlsx`, `.xlsb`, `.pptx`, `.vsdx`, and their template/add-in variants) and legacy binary formats (`.doc`, `.xls`, `.ppt`, `.vsd`, `.pub`, `.mpp`, `.msg`) — can't rely on a hash comparison. SharePoint routinely re-serializes these files' internal container (the ZIP structure behind modern formats, or the OLE metadata streams behind legacy ones) for indexing, thumbnails, and co-authoring, which changes the file's size and hash without changing its actual content. If the hash happens to match anyway, that's still trusted as a genuine match; otherwise these files fall back to a **modified date** comparison (within a few seconds' tolerance) — the app is already responsible for preserving the source's modified date onto the target, so a mismatch here means that didn't happen. This is reported as **Date Mismatch**. If neither a hash nor a modified date is available on both sides, the file is reported as **Unverified** rather than assumed to match.
>
> **Preserve Metadata must have been enabled on the original copy** for the Office-file date check to be meaningful — if it was off, the target's date was never set to match the source, and a Date Mismatch does not necessarily indicate a real problem.
>
> Verification can only be run for saved reports that recorded their source/target scope. Runs from before this feature was added do not have that information, and the **Verify** button is disabled for them.

**Deep verify Office files** (optional checkbox next to Verify): the date-based check above proves SharePoint preserved the modified date, not that the file's actual content matches — a rewritten-but-corrupt Office file could still pass. Checking this box downloads both copies of every modern Word/Excel/PowerPoint/Visio file (`.docx`/`.xlsx`/`.pptx`/`.vsdx` and variants) whose hash or date disagreed, and compares their actual internal content, ignoring only the specific parts SharePoint itself rewrites (Document ID stamps, custom document properties, and similar metadata). A file that's byte-identical in content is reported as an ordinary **Match** — with a Note on the Comparison tab explaining it was confirmed by deep verify — even though its raw hash differed. This is slower — it downloads files rather than just listing them — so it only runs on files that need it, but every flagged file is always checked; there's no cap or time limit that would leave some unverified. Off by default; legacy binary Office formats and non-Office files are unaffected by this option.

### Compare (Source vs. Target)

On the **Browse** step, click **Compare** in the **Other tools** row (below the copy-scope tiles) to generate a difference report between any two locations — without needing a prior copy or a saved History entry first. This is useful for checking whether a site copied by another means (or edited independently on both sides since a copy) still matches, or for a one-off audit that was never meant to be a full copy job.

*Compare — connect to any source and target and pick a library or folder on each side*

Connect a **Source** and a **Target** independently (**Connect source** and **Connect target**), the same way you would in the main wizard, then select a library or folder in each side's tree: click a library to compare all of it, or expand it and click a folder to compare just that folder. A line under each tree names what is selected (for example "Selected folder: Policies › HR Handbook") and the selected row stays highlighted. Click **Compare with Excel Report** to scan and save the resulting workbook — it's produced by the same engine and has the same sheet layout (Overview/Source/Target/Comparison/Scan Errors) as the Verification Report above, including the optional **Deep verify Office files** checkbox. A Compare run is never saved to History. There are two modes. **One library or folder against another** (the default) compares everything inside the two items you picked. **Several files and folders into one target folder** is for a copy of several items into one place, made by this app or by another tool: the source tree then has tick boxes and shows files, you tick the files and folders to check (a ticked folder stands for everything in it; a whole library is not ticked, tick its folders instead), and you pick the one target folder they were copied into. Each ticked item is compared with the item of the same name inside that folder, in one report, and the line under each tree says exactly what will be compared.

---

## 8. Troubleshooting

### Switching to another tenant still signs in to the first one

In **Single tenant** mode one sign-in serves every site. If you change the source URL to a site on a different tenant, the app now clears the sign-in and prompts again. If the prompt still offers (or forces) the first tenant, look at the card at the top of the Connect step: its **Sign in with app registration** dropdown shows (and lets you change) the registration the sign-in uses, and **Show more** under it names that registration's tenant and explains how to connect a site on another one: a registration with a specific **Tenant ID** can only sign in to that directory, so another tenant needs either a multi-tenant registration (leave Tenant ID empty to use `common`) or **Multi-tenant** mode, which signs in to the source and target separately. Closing and reopening the app also clears the sign-in.

### A copied view says "One or more field types are not installed properly"

The view's filter, sort, grouping or totals name a column the target list does not have, or the column exists under a different internal name (a column created by an older copy was named after its display title, for example `Assigned_x0020_to` instead of `AssignedTo`). New copies keep the source's internal names, and when a view is copied the tool matches such a column by its display title and leaves out anything that still has no column. To repair a list that was copied earlier, just copy it again: a view that cannot render is rebuilt from the source even with **Update existing lists to match the source** off (views that work are left alone unless that option is ticked), and the results list each view it rebuilt, rewrote or trimmed.

### A multi-tenant copy asks "No user mapping set"

Authors, editors, person columns and permissions are looked up in the target tenant by the same email address. With no domain swap and no explicit pairs set, anyone who does not exist there is left out or replaced. Choose **Yes** to copy anyway, **No** to open **Identity mapping…** first (the copy does not start), or **Cancel** to go back. The prompt does not appear when a mapping exists or the run writes no people.

### A second Site Copy made "Site Assets (2)"

Older versions only recognized an existing library when SharePoint refused to create a second one. The app now looks first and matches by title and by URL name, so a repeat copy adds to the library that is there. A duplicate made earlier has to be deleted (or its files moved) by hand.

### A Document Set or OneNote notebook row says dates or authors could not be restored

These are copied by one server-side copy, so the app writes the original dates and authors back afterwards, item by item. If some could not be written, the row stays a success and names the first few items. The files and their versions are copied either way. Run the same copy again to retry (the notebook or set is skipped if it already exists, so use **Overwrite** to repeat it), and check **Map these users…** in the report when a person does not exist in the target. If a Document Set fails because the target library lacks its content type, the message says which type to add under Library settings, Advanced settings, *Allow management of content types*.

### Cannot connect to source or target site

- Verify the URL is the full root URL of the site collection, e.g. `https://company.sharepoint.com/sites/sitename` — not a document library URL.
- The address must be a **site**, not an admin center. `https://company-admin.sharepoint.com` (the SharePoint admin center) and the Microsoft 365 admin center are refused with a message that says so; use the site's own address instead.
- Confirm the signed-in account has at least Read access (Visitor permission level) on the site.
- Check that admin consent has been granted for `Sites.ReadWrite.All`, `Files.ReadWrite.All`, and `AllSites.FullControl` in the Azure portal.
- If the browser shows **Need admin approval** / **Approval required**, admin consent is missing or incomplete for *this specific tenant*. Have a Global Administrator for that tenant do the following:
  - Confirm they're signed in as **Global Administrator** — Cloud Application Administrator or Application Administrator may not be able to consent to all of these permissions.
  - Open the app registration's **API permissions** page and verify every row — both the Microsoft Graph block and the SharePoint block — shows a green "Granted for [tenant]" status. If a permission was added after consent was last granted, click **Grant admin consent** again to cover it.
  - As a one-click alternative, visit `https://login.microsoftonline.com/{tenant-id}/adminconsent?client_id={app-client-id}` while signed in as Global Admin — this grants tenant-wide consent directly without navigating the portal.
- **Admin consent does not transfer between tenants.** If this is a new Microsoft 365 tenant, repeat the full Azure App Registration setup in Section 4 — including a fresh admin consent grant — inside that tenant; consent granted for another tenant's app registration has no effect here.
- If the browser shows a **Permissions requested** screen that includes *Have full control of all site collections*, that is the `AllSites.FullControl` permission for Migration API mode and it has not been consented in this tenant yet. A Global Administrator can accept it with **Consent on behalf of your organization** ticked, which grants it once for everyone in the tenant. See the [permissions guide](https://sharepointsmartsolutions.com/smart-copy/permissions) for what each permission is for.

### Migration API — Permission Denied

- Ensure `AllSites.FullControl` delegated permission is added to the Microsoft Entra ID app registration and admin consent has been granted.
- Ensure the signed-in account is listed in **Site Settings** → **Site Collection Administrators** on the target site. Tenant-level SharePoint Admin or Global Admin roles are not sufficient on their own.
- If you cannot obtain these permissions, switch to **Enhanced REST** mode — it does not require admin rights.
- For help working out which permissions your administrator needs to grant, see the [permissions guide](https://sharepointsmartsolutions.com/smart-copy/permissions).

### Files are failing with errors

- **File too large** — SharePoint Online supports files up to 250 GB. Files above this limit cannot be copied.
- **"File version is X GB — larger than the 2 GB this mode can buffer" (Migration API mode)** — a single version of the file exceeds what this mode can hold in memory during encryption. Switch to **Enhanced REST** mode for that file (or the whole batch).
- **File is checked out** — check the file back in at the source site before retrying.
- **Permission denied** — verify the signed-in account has Contribute or higher access on the target folder.
- **Path too long** — SharePoint Online has a 400-character limit on the full URL path. The pre-copy check flags these before the copy starts. Shorten folder names or use a shallower structure.
- **"Starts or ends with a space" / "ends with a period"** — SharePoint does not allow these names. The pre-copy check flags them with the full path; the space is often invisible (a non-breaking space, or a trailing space on a parent folder). Rename the item at the source and copy again.
- **Throttling (429 Too Many Requests)** — the Microsoft Graph API rate-limits heavy usage. The application retries automatically, but very large batches may take longer.
- **"SharePoint aborted the batch after N name conflicts" in the activity log (Migration API mode)** — this is expected automatic recovery, not a failure. SharePoint's Migration API cancels an entire import batch once enough files at the destination already exist, which would otherwise discard every other valid file in that batch. With **Skip existing** selected, the app marks the conflicting files Skipped (matching what Skip means) and resubmits the rest once. With **Overwrite** or **If newer**, the app clears the conflicting targets and resubmits the whole batch once. If a retry still fails, the affected files are reported individually in the final results — re-running the copy again typically clears them, since a fresh pre-flight scan re-detects the current state of the target.
- **A file shows "⚠ Warning" in the Custom Fields column** — the file itself copied successfully; only one or more custom column values could not be written. Check the Custom Fields Details column for the reason. The most common cause is a target column that looks identical to its source counterpart (same display name and values elsewhere) but doesn't actually share the same internal name — SharePoint auto-suffixes a column's internal name at creation time if it collides with another field, so "Notes" on the source and "Notes" on the target can silently be different fields underneath. Open the Column Mapping dialog and confirm the source column is mapped to the target's real internal name (visible in **Library Settings** → click the column → the `Field=` value in the URL), rather than relying on the display name to match automatically.

### Lookup columns — how they copy and where they can't

A Lookup column stores a pointer to an item in another list, and item IDs differ between source and target. So the copy writes the matching **target item's ID**. For an item copied in the same run, the match is made by the **original item** (so two items with the same title are told apart); for an item that was already at the target, the copy falls back to the column's **display text** (its "show field", usually Title). The run report ends with one *Lookup values* line: how many values were matched by item, by text, and not found. This works in both copy modes and between tenants.

In **Library** scope, the option **Also copy lists that my lists look up** (on by default) adds the custom lists that a selected list's Lookup columns point at, repeating until nothing new is needed, so the column can be created and its values resolved in one run. A lookup to a list in a **child web** of the same site collection is recreated against the same-named list in the same child web at the target (the child web must already exist there), and its values are matched against that child web. **Projected (additional) fields** — the extra columns a lookup shows from the other list — are recreated on a new list once its lookup column exists. The Column mapping dialog shows under each lookup column which list it looks up, and under each managed-metadata column whether its term set will be copied.

For a value to come across:

- The target must have a **Lookup column** of that name, bound to a list that has an item with the same display text. When a library, list or site is copied, the column is recreated and bound to the target list with the **same title** as the source's lookup list. In **Files** scope, "Create in target" does the same.
- The lookup list's **items must already be at the target.** In Site scope this is done for you: every library and list is created first, columns that couldn't bind yet are added once all lists exist, custom-list items are copied (lists that others look up come first), and library files are copied last.

**Known limitations** — these are not bugs to report; they are not supported today:

- **Duplicate display text** — for items that were **not** copied in this run, two target items with the same display text (two items titled "Q1") resolve to the one with the lowest ID.
- **Lookups to a different site collection** — a column that looks up a list on another site collection is not recreated (the target list can't be found), and its values are skipped.
- **Projected fields on a list that already exists** — they are added only when the app creates the list (or adds its missing structure); a projected field already on the target is left alone.
- **Lookups to a document library's files** — libraries are copied after custom lists, so a lookup that points at a library's items finds nothing to match on the first run. Run the copy again after the library has been copied.
- **Library scope with a mix of libraries and lists** — only **Site** scope creates all lists and libraries up front. In Library scope, libraries are copied before the lists you selected, so a library column that looks up one of those lists may need a second run after the lists have been copied. Among the selected lists themselves (and the lists added by *Also copy lists that my lists look up*), ones that others look up are copied first. Lists added that way are custom lists only, not libraries.
- **A same-named column that isn't a Lookup** — if the target already has a column with that name but a different type (for example Text), the values are not written and the Custom Fields Details column says so. Rename or remove it and copy again.
- **Items missing at the target** — a value whose display text matches nothing is reported as "unresolved"; the file or item itself still copies.

### Managed metadata — how it copies

A managed-metadata column is bound to a **term set** in the tenant's term store, and a term is identified by a GUID.

- **Same tenant:** the column is recreated with the same term set, and each value is written with its term GUID. Nothing else is needed.
- **Different tenant:** the term store of the target does not have those GUIDs. The app copies the **term set** (group, set, terms with their hierarchy, labels in every language, synonyms, descriptions and custom properties) to the target through Microsoft Graph, builds a map from every source term to its new term, binds the column to the copy, and writes each value with the new term. The copy is repeatable: a group, set or term that is already at the target (matched by name) is reused.  A term whose extra labels the target refuses (often a language it does not offer) is created with its default label only.  Terms that could not be created are counted together with the terms below them, and the line is then marked as failed. The run report gets a *Managed metadata* line: term sets copied (created / already there) and how many values were remapped or left out.
- **The switch:** on the Options screen (different-tenant mode) **Copy managed-metadata term sets to the target tenant** is off by default (it needs the extra permission below). Leave it off to skip the term store entirely; the column is then reported as not created. The Column mapping dialog says under each managed-metadata column whether its term set will be copied.
- **What it needs:** the optional delegated Microsoft Graph permission `TermStore.ReadWrite.All` on the registration used for the target (admin consent; the source registration needs `TermStore.Read.All`) and a term store role (for example *Term Store Administrator*) for the signed-in target account. The first term set copy may show a consent prompt. Without them the column is **not created** and the report says so, instead of being skipped silently.
- **Not copied:** term GUIDs themselves (Graph always assigns new ones), tagging availability, deprecation, pinned and reused terms (each is copied as an ordinary term), term order, term store roles and Enterprise Keywords. A term set that belongs to only the source site collection is copied into the target site's own site-collection group.
- A value whose term is not in the copied set (a term outside the column's branch, or one deleted at the source) is left out and counted.

### Version history not copying

- Versioning must be enabled on the source document library (**Library Settings** → **Versioning Settings**).
- The signed-in account needs **Edit** or **Design** permission on the source library to read version history via the Graph API.
- If version copying repeatedly fails for specific files, try reducing **Latest N versions** to a small value (e.g. 3) instead of copying all versions.

### Slow copy performance

- Increase the **Parallel copies** slider on the Options screen. Values of 8 or 16 significantly improve throughput on fast connections.
- For very large batches (thousands of files), **Migration API** mode typically outperforms Enhanced REST significantly.
- SharePoint throttles requests during peak hours. Running large operations outside business hours typically yields better performance.

### Token expired or re-authentication required

Access tokens are valid for approximately one hour. If the application has been idle, click **Connect** on Step 1 — the app first tries to renew the sign-in silently. If silent refresh fails, your browser will open for re-authentication. Previous selections and settings are preserved.

### The connection error tells me to open Settings

Connection problems that come from the app registration (no Client ID yet, the wrong Tenant ID, a missing redirect address, consent not granted) are explained in plain language under the **Connect** button, with an **Open Settings** button when the fix is there. The technical detail is kept in brackets at the end of the message — include it if you ask for help.

### Sharing diagnostics when you report a problem

In **Settings**, on the **Logs and audit** tab, click **Export diagnostics…** to save a zip with recent logs, basic system information and your settings with organization details removed. It does not include copy reports, file names or site URLs.

**Copy errors: the activity log.** Each copy or verify run also writes an `activity-*.log` file to `%LocalAppData%\SharePointSmartCopy\Logs` (paste that into File Explorer's address bar). It lists what happened step by step, including the full text of SharePoint's own error responses, so it is usually the most useful file when a copy fails partway. Because it contains file names, site URLs and SharePoint's error text, it is **not** part of the diagnostics zip. Open it, remove anything you don't want to share, and attach the file or paste the relevant lines when you post the problem, for example in a GitHub issue. The newest file is the latest run. Logs older than two months are removed automatically.

### Settings not persisted

Settings are written to `%AppData%\SharePointSmartCopy\settings.json`. On managed corporate machines, Group Policy may restrict writes to the AppData folder. Contact your IT department to verify write access to the `AppData\Roaming` location for your user profile.
