# Outlook Calendar Manager

**Version 3.5** | **Author:** [KNail](https://github.com/knail)

Outlook Calendar Manager is a Windows PowerShell desktop tool for querying
Microsoft 365 users' default calendars, importing holidays from Outlook `.HOL`
files, and reviewing calendar entries for removal. It uses Microsoft Graph
application permissions; it does not require the Outlook desktop application.

**Quick links:** [Requirements](#requirements) · [Microsoft Graph setup](#configure-microsoft-graph) ·
[Launch](#start-the-tool) · [Usage](#use-the-tool) · [Screenshots](#screenshots) ·
[Troubleshooting](#troubleshooting)

> **Before you begin:** This tool can add or delete calendar entries for multiple
> users. Test with a small, approved set of test mailboxes first. Deleting a
> meeting organized by the mailbox owner can send cancellation messages to
> attendees. The tool cannot restore deleted items.

## What the tool does

- **Query Calendars:** Find events by user, start date, entry type, subject,
  category, and location (shown as region). Review or export the results.
- **Import Calendar Entries:** Create all-day entries from a selected region in
  an Outlook `.HOL` file. Optionally skip existing all-day events with the same
  subject and date. The tool may also create the selected Outlook category.
- **Remove Calendar Entries:** Select individual entries from a query or a
  results file, review the selection, and explicitly confirm deletion.
- **Audit:** Write separate, timestamped log and results files for each run.

## Requirements

- Windows with Windows PowerShell 5.1 or PowerShell 7, running in an STA session.
- Access to Exchange Online mailboxes and Microsoft Graph.
- An administrator-approved Microsoft Entra application with a client secret.
  Delegated sign-in is not supported.
- The `Microsoft.Graph.Authentication`, `Microsoft.Graph.Calendar`, and
  `Microsoft.Graph.Users` PowerShell modules. Keep their versions aligned.
- Optional: `ImportExcel` to read or write `.xlsx` files. CSV works without it.
- Internet access for Microsoft Graph and, if installing modules through the
  tool, PowerShell Gallery.

Use the **PowerShell modules** button in the window to inspect, install, or
update the modules for the current user. Review the confirmation before
installing; restart the tool after changing modules. Your environment may
require administrator assistance or a different approved installation process.

## Configure Microsoft Graph

1. Register an application in Microsoft Entra ID and record its **Application
   (client) ID** and **Directory (tenant) ID**.
2. Add Microsoft Graph **application** permissions appropriate to your use:
   `Calendars.ReadWrite` for calendar operations and `MailboxSettings.ReadWrite`
   for mailbox settings and categories. Grant administrator consent. These
   permissions can provide broad access across the tenant; consult your
   administrator about [limiting application access to mailboxes](https://learn.microsoft.com/en-us/graph/auth-limit-mailbox-access).
3. Create a client secret using your organization's security policies. Copy
   its **value**, not its secret ID.
4. Open the tool, select **Change Microsoft Graph settings...**, and enter the
   client and tenant IDs. Optionally enter the secret there for reuse during
   this session, or leave it blank to enter it for each run.

The script contains no preconfigured tenant or application IDs. Settings are
not persisted. The session secret is held in memory and disposed when the
window closes; never put a real secret into this script or commit it to GitHub.
See Microsoft's guidance on [registering an application](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app)
and [adding application credentials](https://learn.microsoft.com/en-us/entra/identity-platform/how-to-add-credentials).

## Start the tool

Download [Outlook-Calendar-Manager.ps1](Outlook-Calendar-Manager.ps1) from this
repository or clone the repository with GitHub Desktop. From the folder
containing the script, launch it with Windows PowerShell 5.1:

```powershell
powershell.exe -STA -NoProfile -File ".\Outlook-Calendar-Manager.ps1"
```

For PowerShell 7, use:

```powershell
pwsh.exe -STA -NoProfile -File ".\Outlook-Calendar-Manager.ps1"
```

In Visual Studio Code, save and run the complete script rather than a selection.
Only one copy can be open in the same Windows session.

Use the **100%**, **125%**, and **150%** buttons in the banner to adjust the
window zoom. Scroll the window to reach content that does not fit on screen.
Select **View details and instructions...** under a tab to open its resizable,
scrollable guide, with the script version and a link to the author's repositories.

The primary action is disabled until the required fields are populated. Hover
over it to see the missing items; the same information is provided to
accessibility tools.

To explore the interface without calling Microsoft Graph, leave the Graph
settings blank. You can open the tab guides and preview local input files.
The examples below are for local previews only, not for live calendar operations.

## Prepare input files

### Users file

Use a CSV file with a `UPN` or `UserPrincipalName` column. The following
addresses are reserved examples; replace them with authorized target users.

```csv
UserPrincipalName
user1@example.com
user2@example.com
```

An `.xlsx` file with the same column is also supported when ImportExcel is
installed. On the Query tab, addresses can instead be typed or pasted,
separated by commas, semicolons, or new lines.

### Holiday file

Choose an Outlook `.HOL` file containing a region header and event count.
Each event line contains a subject and a date in `yyyy/MM/dd` format:

```text
[Example Region] 2
Example Holiday, 2027/01/01
Another Holiday, 2027/05/10
```

The event count can also appear on the line after the region header. Check
**View holidays** before importing; malformed event lines are skipped and
reported in the log.

### Sample removal results

Save the example below as a CSV to try the selection dialog without querying
Microsoft Graph. On **Remove Calendar Entries**, browse to the file, then click
**Select entries...**. These are fictional addresses and event IDs.

```csv
Target Username,Subject,Start,End,All Day,Category,Region,Show As,Calendar Entry ID
user1@example.com,Example Holiday,2027-01-01,2027-01-02,Yes,Holidays,Example Region,Free,sample-event-001
user2@example.com,Another Holiday,2027-05-10,2027-05-11,Yes,Holidays,Example Region,Free,sample-event-002
```

## Use the tool

### 1. Choose an export folder

Click **Folder...** under **Logs / Results destination**, choose an existing
folder, and adjust the filename if desired. `C:\Scripts` is the suggested
starting location when it already exists. Select `.csv`, or `.xlsx` when
ImportExcel is available. The tool adds a timestamp if needed and avoids
overwriting existing output files.

### 2. Query calendars

1. On **Query Calendars**, enter users or browse to a users file; use **View
   users** to verify the combined list.
2. Select the date range, entry type, optional filters, and fallback time zone.
   The date filter matches the event's start date in the selected mailbox time
   zone; a multi-day event that starts before the range is not included.
3. Click **Run Query**, provide the secret if prompted, and inspect **View query
   results** and the exported results. Check the summary for failed users.

The fallback time zone is used if the mailbox time zone cannot be retrieved.
Query results and the queried user list are available to the other tabs for
the current session.

### 3. Import holidays

1. On **Import Calendar Entries**, select a users file or reuse users from a
   completed query. Select a `.HOL` file and choose its region.
2. Review **View users** and **View holidays**. Set the category, fallback
   time zone, and availability. Leave duplicate checking enabled unless you
   intentionally want to allow duplicates.
3. Click **Validate & Continue**, review the confirmation, and approve only
   when the counts and settings are correct.
4. Review the summary and results, then query the affected calendars to verify.

Duplicate checking compares all-day events by subject and date, not by
category or region. If an existing-entry check fails, the tool does not add
holidays for that user. A failed request can have an uncertain outcome; inspect
the calendar and results before retrying.

### 4. Remove selected entries

1. On **Remove Calendar Entries**, choose the last query results or browse to a
   CSV/XLSX results file containing `Target Username` and `Calendar Entry ID`.
2. Click **Select entries...**, apply the selection, and inspect the preview.
   The selection table and preview scroll horizontally when needed. Columns
   are initially sized from up to 100 entries; drag a column boundary to adjust
   it for longer values.
   A results file may contain previously existing or skipped entries as well as
   newly created entries; never assume every listed entry was created by this
   tool.
3. Click **Review & Remove**, review the warning and counts, and choose
   **Confirm Deletion** only for entries you intend to delete.
4. Review the summary and Results export for removed, missing, or failed items.

The tool cannot undo deletions. Confirm the target users and entries carefully;
removing an organized meeting can notify its attendees.

## Logs, results, and privacy

Each run can create a **Log** and a **Results** file in the selected folder.
Results include user identifiers, event subjects, dates, locations, categories,
and Graph event IDs. Logs can also include user and event details and error
messages. Treat both as sensitive; do not commit real exports, input files,
screenshots containing personal information, or secrets to a public repository.
CSV files opened in spreadsheet software can interpret untrusted cell contents
as formulas; review and open them using your organization's safe procedures.

For Excel output, CSV recovery journals are retained if workbook finalization
fails. Review the run summary for their locations. Import and removal exports
are created only after confirmation; query exports are created before sign-in.

## Troubleshooting

| Problem | What to check |
| --- | --- |
| IDs are not configured | Open **Change Microsoft Graph settings...** and enter valid, non-empty application and tenant IDs. |
| Graph commands are missing | Check the required modules, align Graph module versions, and restart the tool. |
| Authentication or access fails | Verify the secret value, tenant, application permissions, administrator consent, and mailbox access restrictions. |
| Excel input or output is unavailable | Install ImportExcel using your approved process, restart the tool, or use CSV. |
| A user or event failed | Read the summary and corresponding Log and Results files; verify the mailbox before retrying. |
| Dates appear unexpected | Check the mailbox time zone and fallback setting, and verify whether the event is all-day. |

## Screenshots

The screenshots show the tool before connecting to Microsoft Graph or loading
mailbox data. Click any image to open it at full size.

| Query Calendars | Import Calendar Entries | Remove Calendar Entries |
| --- | --- | --- |
| [![Query tab showing user inputs, date range, and event filters](screenshots/2026-12-18_16-34-49.png)](screenshots/2026-12-18_16-34-49.png) | [![Import tab showing users and holiday file inputs, region, category, availability, and duplicate checking](screenshots/2026-12-18_1635-import-calendars.png)](screenshots/2026-12-18_1635-import-calendars.png) | [![Remove tab showing the entry source, selection controls, deletion warning, and scrollable preview](screenshots/2026-12-18_1635-remove-calendars.png)](screenshots/2026-12-18_1635-remove-calendars.png) |

### Microsoft Graph settings

The client ID, tenant ID, and optional session secret are blank in this example.

[![Microsoft Graph Settings dialog with empty client ID, tenant ID, and secret fields](screenshots/2026-12-18_16-34-54.png)](screenshots/2026-12-18_16-34-54.png)

### PowerShell module manager

Use this window to see which modules are installed, missing, or ready to update.
The versions shown are examples, not minimum requirements.

[![PowerShell Modules dialog showing installed versions, missing Graph modules, and optional ImportExcel](screenshots/2026-12-18_1635-powershell-modules.png)](screenshots/2026-12-18_1635-powershell-modules.png)
