# AGENTS.md

PowerShell scripts that make a Microsoft 365 tenant (Deal and Dover Scouts) match a setup workbook. Read `README.md` for the full column reference and house rules; this file is what an agent must know before touching anything.

## Safety rules

- **Never run a script with `-Apply`** (or `-Apply -Prune`, `-PruneOwners`, `-Remove`) unless the user has just asked for that exact run. These change a live tenant. Dry runs (no `-Apply`) are the default and are fine to suggest, but they still sign in to the tenant and read real data, so ask before running one.
- **This repo holds no user data and must stay that way.** Never commit names, email addresses, passwords, tenant IDs or logs. Use `example.org` and made-up people (`jane.smith@example.org`) in examples, help text and `sample/`.
- **Do not open or print the local data files** unless the user asks: `users.csv`, `groups.csv`, `memberships.csv`, `contacts.csv`, `guests.csv`, `*.xlsx`, `sync-log-*.txt`, `new-user-credentials-*.csv`, `export-*/`. They are git-ignored and hold personal data. Use `sample/` to understand the format.
- `docs/` and `*.pdf` are git-ignored on purpose (they name real people). Do not add them back.
- Do not commit or push unless asked.

## Files

| File | Purpose |
|---|---|
| `Sync-M365.ps1` | The main script. Reads users, groups, memberships (and contacts) and makes the tenant match. Dry run unless `-Apply` |
| `Export-M365.ps1` | Read-only. Exports the tenant to starting-point CSVs in `export-<timestamp>/` |
| `Convert-Setup.ps1` | CSVs <-> one Excel workbook (`-ToWorkbook`, `-ToCsv`), and `-ToSharePoint` to upload it (refuses to overwrite without `-Force`). Needs the `ImportExcel` module |
| `Invite-Guest.ps1` | Invites external guests (from the workbook's Guests sheet with `-FromSharePoint`, a CSV, or one `-Email`; a row with Status `Remove` is taken out of its group) and adds them to groups. `-AllowedDomains` defaults to `scouts.org.uk`; widen it on the command line, not in data files |
| `sample/` | Fake example CSVs showing the column layout |

The workbook in SharePoint is the single source of truth for user data. `Sync-M365.ps1 -FromSharePoint` reads it directly. The CSVs are temporary copies.

## Working on the scripts

- PowerShell 7. Modules: `Microsoft.Graph`, `ExchangeOnlineManagement` (for `-IncludeExchange`), `ImportExcel`. There is no test suite; check syntax with `pwsh -NoProfile -Command "[void][System.Management.Automation.Language.Parser]::ParseFile('./Sync-M365.ps1',[ref]$null,[ref]$e); $e"` and verify behaviour with a dry run on the user's side.
- Every script is **safe by default**: changes only with `-Apply`, dry-run lines are logged at level `DRYRUN`. Keep that property in any new code, and keep scripts idempotent (running twice only does what is still missing).
- Follow the existing style: comment-based help at the top of each script (update `.PARAMETER` and `.EXAMPLE` when you add a parameter), a `Say` helper for logging, `$ErrorActionPreference = 'Stop'`.
- Rules belong in the scripts, not in people's heads: if a house rule can be checked, enforce it in `Sync-M365.ps1` (it refuses to run when broken, for example uppercase in email addresses or an M365 group with no owner).
- Change only what was asked. Update `README.md` when behaviour or columns change.

## Wording

- Say "position", not "post". Say "Microsoft 365 group membership", not "Scout group", when meaning group membership in the tenant.
- Email addresses are all lowercase, words separated by dots (`digital.support@`), Scout groups include the town (`15th.dover@`).

## Typical tasks

| Task | Where to look |
|---|---|
| Add a column to groups or users | `Sync-M365.ps1` (read and apply), `Convert-Setup.ps1` (sheet, validation, Read me rules), `Export-M365.ps1`, `sample/`, README column table |
| New position / handover | Data change in the workbook, then a dry run, then `-Apply -Prune -IncludeExchange` by the user |
| Guest access | `Invite-Guest.ps1` (guests are not in users.csv, so `-Prune` never touches them) |
