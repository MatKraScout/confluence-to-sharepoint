# Confluence → SharePoint Online: Guide

The script `confluence2sharepoint.py` reads an entire Confluence page tree via the
REST API, starting from an entry page, and turns it into **modern SharePoint
pages** (Site contents → Site Pages). Attachments and images go into a document
library. Source, target and the depth of the page tree are entered in a simple
input form; alternatively the script can be run from the command line.

## Quick answers

| Question | Answer |
|---|---|
| Do I need to export the pages as HTML? | **No.** The script fetches everything itself through the API. An HTML export as the starting point is actually worse: links and attachments are harder to map. |
| Is the link to the entry page enough? | **Yes.** The URL or page ID of the entry page is enough; all child pages are included automatically. You also need a Confluence access token. |
| Is a link to a SharePoint site or library enough? | **For the target, yes**: the URL of the SharePoint site (e.g. `https://company.sharepoint.com/sites/Wiki`) and optionally the library name. In addition, an **app registration in Microsoft Entra ID** is required so the script is allowed to write (see step 2). |
| Why not just upload the HTML files to SharePoint? | For security reasons, SharePoint Online does not display uploaded `.html` files in the browser; it offers them as a download instead. That is why the script creates real SharePoint pages. |

> The script runs on **your computer** (or a server in your company network),
> because it needs access to your Confluence and your Microsoft 365 tenant.
>
> Note: the input form is in English, the progress messages in the log are in German.

---

## Step 1: Confluence access

**Confluence Cloud** (`…atlassian.net`)
1. https://id.atlassian.com/manage-profile/security/api-tokens → *Create API token*.
2. You then need: your email address and the token.
3. Base URL: `https://COMPANY.atlassian.net/wiki`

**Confluence Server / Data Center** (self-hosted)
1. Profile picture → *Settings* → *Personal Access Tokens* → *Create token*.
2. Base URL: e.g. `https://confluence.company.com` (without `/display/...`).

Your account needs read access to all pages you want to migrate.

## Step 2: App registration in Microsoft Entra ID (one-time)

This usually requires an M365 / Entra admin.

1. https://entra.microsoft.com → *Applications* → *App registrations* → *New registration*
   Name e.g. `Confluence-Migration`, single tenant only. Note down the
   **Application (client) ID** and the **Directory (tenant) ID**.
2. Choose **one** of the two sign-in methods:

   **A) Interactive sign-in as yourself** (simpler, good for a one-time migration)
   - *API permissions* → *Microsoft Graph* → **Delegated** → `Sites.ReadWrite.All` → add.
     Depending on tenant settings, an admin may have to grant consent.
   - *Authentication* → *Allow public client flows* → **Yes**.
   - You need edit permissions on the target site yourself.
   - No secret required: on start, the script shows a code that you enter at
     https://microsoft.com/devicelogin.

   **B) App sign-in with a client secret** (for automated or larger runs)
   - *API permissions* → *Microsoft Graph* → **Application** → `Sites.ReadWrite.All`
     → *Grant admin consent*.
   - *Certificates & secrets* → *New client secret* → copy the value.
   - Least-privilege option: use `Sites.Selected` instead of `Sites.ReadWrite.All` and
     grant the app write access to the target site only. If creating pages then
     fails with HTTP 403, fall back to `Sites.ReadWrite.All`.

## Step 3: Installation

Python 3.9 or newer:

```bash
python -m venv venv
```

```bash
source venv/bin/activate        # Windows: venv\Scripts\activate
```

```bash
pip install requests beautifulsoup4 msal
```

The input form uses **tkinter**, which ships with Python on Windows and macOS.
On Linux it may have to be installed separately:

```bash
sudo apt install python3-tk
```

## Step 4: Open the input form

Start the script **without arguments** (or with `--gui`):

```bash
python confluence2sharepoint.py
```

On Windows you can also double-click the file if `.py` files are associated with Python.

The form has three sections:

**Source: Confluence**

| Field | What to enter |
|---|---|
| Confluence base URL | `https://COMPANY.atlassian.net/wiki` (Cloud) or `https://confluence.company.com` (Server/DC) |
| Entry page (URL or ID) | Simply paste the URL of the entry page from the browser, or its numeric page ID |
| User email | Cloud only: your Atlassian email address. Leave empty for Server/DC |
| API token / PAT | The token from step 1 |
| Page tree depth | Slider from **1** to **Full**: number of levels below the entry page that are migrated. `1` = entry page plus its direct child pages, `Full` = the complete tree |

**Target: SharePoint Online**

| Field | What to enter |
|---|---|
| SharePoint site URL | e.g. `https://COMPANY.sharepoint.com/sites/Wiki` |
| Library (optional) | Document library for attachments; empty = the site's default library |
| Folder for attachments | Folder inside that library (default `Confluence-Anhaenge`) |
| Tenant | `COMPANY.onmicrosoft.com` or the directory (tenant) ID |
| Client ID | Application (client) ID of the app registration from step 2 |
| Client secret (optional) | Only for option B. Leave empty for interactive sign-in (option A) |

**Options**

| Option | Meaning |
|---|---|
| Local output folder | Where backup, `mapping.csv` and the progress file `state.json` are stored |
| Body format | Leave at `export_view`; switch to `view` if Confluence returns errors |
| Test run only | Reads from Confluence and exports locally, writes **nothing** to SharePoint. The target fields are greyed out |
| Create pages as drafts | Pages are created but not published |
| Re-create pages that were already migrated | Deletes pages from an earlier run and creates them again |

Click **Start**. Progress and errors appear in the log window at the bottom.
With interactive sign-in (option A), the log shows a code: open
https://microsoft.com/devicelogin, enter the code and sign in. The migration then continues.

The form remembers your entries for the next start in `~/.confluence2sharepoint.json`
(your user folder). **Tokens and secrets are never saved.** They are pre-filled only
if the environment variables `CONFLUENCE_TOKEN` / `GRAPH_CLIENT_SECRET` are set.

## Step 5: Test run, then migration

1. **Test run:** leave *Test run only* ticked and set the slider to `1` for a first try.
   The output folder then contains:
   - one subfolder per page with `original.html`, `index.html` (readable offline) and `attachments/`
   - `mapping.csv`: list of all pages found

   Open the entry page's `index.html` in your browser and check the result. This export
   also serves as a **backup** of the current Confluence content.
2. **Migration:** untick *Test run only*, fill in the target fields, set the slider to
   the depth you want (usually `Full`) and click **Start** again. Ideally migrate into a
   **test site** first.

**Interruptions are harmless:** progress is stored in `state.json` in the output folder.
Clicking Start again skips finished pages and attachments and continues with the rest.
Errors are written to `errors.txt`; the old → new mapping is in `mapping.csv`.

## Alternative: command line

All settings are also available as arguments, e.g. for scripted runs. Secrets are passed
as environment variables:

```bash
export CONFLUENCE_TOKEN='YOUR-TOKEN'        # Windows PowerShell: $env:CONFLUENCE_TOKEN='YOUR-TOKEN'
```

```bash
export GRAPH_CLIENT_SECRET='SECRET'         # option B only, otherwise skip
```

Test run:

```bash
python confluence2sharepoint.py \
  --confluence-url https://COMPANY.atlassian.net/wiki \
  --confluence-user you@company.com \
  --entry "https://COMPANY.atlassian.net/wiki/spaces/TEAM/pages/123456789/Home" \
  --export-only
```

Migration:

```bash
python confluence2sharepoint.py \
  --confluence-url https://COMPANY.atlassian.net/wiki \
  --confluence-user you@company.com \
  --entry "https://COMPANY.atlassian.net/wiki/spaces/TEAM/pages/123456789/Home" \
  --sharepoint-site https://COMPANY.sharepoint.com/sites/Wiki \
  --tenant COMPANY.onmicrosoft.com \
  --client-id 00000000-0000-0000-0000-000000000000
```

(For Server / Data Center, omit `--confluence-user`.)

| Argument | Form field |
|---|---|
| `--max-depth N` | Page tree depth (`-1` = Full, default; `0` = entry page only) |
| `--library "Documents"` | Library |
| `--folder NAME` | Folder for attachments |
| `--out FOLDER` | Local output folder (default `export`) |
| `--body-format view` | Body format |
| `--export-only` | Test run only |
| `--draft` | Create pages as drafts |
| `--force` | Re-create pages that were already migrated |

## Step 6: Follow-up in SharePoint

- Add the entry page to the **site navigation** or set it as the home page
  (Site Pages → select page → *Make homepage*).
- Spot-check tables, links and attachments.
- Touch up pages that contain images (see below).
- Optional: set the Confluence pages to read-only and point to the new address
  there (the URLs are in `mapping.csv`).

## What is migrated and what is not

| Migrated | Limitations |
|---|---|
| Text, headings, lists, tables, bold/italic | Layout (columns, panels, info boxes) becomes plain text |
| Page hierarchy, as a "parent page" link at the top and a "child pages" list at the bottom | SharePoint pages are stored flat in *Site Pages*; there is no real tree |
| Links between migrated pages (rewritten to the new URLs) | Links to pages outside the tree still point to Confluence |
| Attachments (uploaded to the library and linked on the page) | **Images appear as a link `[Bild: name.png]`, not embedded.** The text web part cannot hold images; if needed, add them in SharePoint with an Image web part |
| Macros, as far as Confluence renders them as HTML | Dynamic macros (Jira, page tree, table of contents, code highlighting) lose their function |
| | Comments, version history, authors and permissions are not migrated |

For very large spaces (hundreds of pages, many macros), commercial migration tools
may be worth a look. For a few dozen to a few hundred regular wiki pages, this
script is usually sufficient.

## Troubleshooting

| Message | Cause / fix |
|---|---|
| `401` from Confluence | Wrong token or email; for Server/DC omit `--confluence-user` |
| `404` on `/rest/api/content/...` | Wrong base URL; for Cloud it must end in `/wiki` |
| Error with `body.export_view` | Set *Body format* to `view` (`--body-format view`) and retry |
| `403` from Graph | Missing permission/admin consent, or no edit rights on the site |
| `AADSTS7000218` | Option A: *Allow public client flows* is not enabled |
| `409` when creating a page | A page with the same name already exists; delete it or tick *Re-create pages…* (`--force`) |
| Library not found | The message lists the existing library names; enter one exactly as shown in *Library* |
| `tkinter fehlt` (tkinter missing) | Linux: `sudo apt install python3-tk`, or use the command line |
