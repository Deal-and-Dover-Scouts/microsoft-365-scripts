# M365 sync kit

Your people, your groups and who is in what are described in one Excel workbook (or the CSV files it is made from). One script makes Microsoft 365 match it. You manage the spreadsheet, the script does the clicking.

## Quick start

Starting from an existing tenant (the usual case):

1. Do the [one-off setup](#one-off-setup) below.
2. `./Export-M365.ps1 -IncludeExchange` writes what is in the tenant to an `export-<timestamp>` folder. Read its `export-notes.txt`.
3. `./Convert-Setup.ps1 -ToWorkbook -Path ./export-<timestamp>` turns that folder into the workbook.
4. Tidy the workbook (see [Starting from what is already in your tenant](#starting-from-what-is-already-in-your-tenant)), then [upload it to SharePoint](#uploading-the-workbook-to-sharepoint), a library only your admins can open.
5. `./Sync-M365.ps1 -FromSharePoint` is a dry run. Check what it says it would do, then add `-Apply`.

From then on, change the workbook and run step 5. Starting from nothing: copy `sample/` and edit the rows, then `-ToWorkbook` as above.

The defaults in the scripts (SharePoint group `Digital Support Team`, folder `M365 setup`, workbook `Deal-and-Dover-M365-Setup.xlsx`, and the house rules below) are Deal and Dover's. Use `-SharePointGroup`, `-SharePointFolder` and `-WorkbookName` for yours, and treat the house rules as examples.

## What is in the folder

| File | What it holds |
|---|---|
| users.csv | One row per person: name, home group, office, manager, licence, status |
| groups.csv | One row per Team, group, security group or shared mailbox |
| memberships.csv | One row per person per group. This is where multiple teams and roles live |
| contacts.csv | Optional. Outside people who receive a distribution list's mail |
| guests.csv | Optional. People from other organisations to invite as guests |
| Sync-M365.ps1 | Makes the tenant match the data |
| Export-M365.ps1 | Read only. Writes the tenant's current state out as CSVs |
| Convert-Setup.ps1 | CSVs to the workbook and back |
| Invite-Guest.ps1 | Invites guests and puts them in groups |

The sample rows use example.org and made-up people. Replace them with your own.

## Editing in Excel for the web

`Convert-Setup.ps1` turns the CSVs into one workbook, `Deal-and-Dover-M365-Setup.xlsx`, so the team can edit them in Excel for the web instead of as loose files.

```
./Convert-Setup.ps1 -ToWorkbook
```

The workbook has a sheet each for Users, Groups, Memberships, Contacts and Guests, plus a Read me sheet with the rules. Each sheet is a table with a frozen header, drop-down lists for the fixed values (Status, Type, Role, yes or no), pick-lists for group and person names, and a check that email addresses are lowercase. Upload it to a SharePoint library only the Digital Support Team can open. The file controls who has access to what, and it holds personal data, so treat edit access to it as admin access. SharePoint's version history is the record of who changed what.

To use an edited workbook, download it and convert it back. This writes the CSVs into a new folder and overwrites nothing:

```
./Convert-Setup.ps1 -ToCsv -Workbook ~/Downloads/Deal-and-Dover-M365-Setup.xlsx
```

Look over the CSVs, copy them next to Sync-M365.ps1, and do a dry run as usual. Needs `Install-Module ImportExcel -Scope CurrentUser`.

## Uploading the workbook to SharePoint

The script can do it for you:

```
./Convert-Setup.ps1 -ToSharePoint -Workbook ./Deal-and-Dover-M365-Setup.xlsx
```

(Or add `-ToSharePoint` to a `-ToWorkbook` run to build and upload in one go.) It signs you in, finds the Documents library of the Microsoft 365 group `-SharePointGroup` (default `Digital Support Team`), creates the folder `-SharePointFolder` (default `M365 setup`) if it is not there, and uploads the file. It prints a link to open it. If a workbook with that name is already there it stops and changes nothing. Add `-Force` to replace it, and the old copy stays in SharePoint's version history. You can only upload to a site you can edit.

To do it by hand instead:
1. Open the group's SharePoint site (in Teams, open the team, then Files, then Open in SharePoint; or from the Microsoft 365 admin centre choose Teams & groups, then the group, then its site).
2. Choose **Documents**. Open the `M365 setup` folder, or choose **New**, **Folder** to make it.
3. Choose **Upload**, **Files**, and pick the workbook. Or drag the file into the browser window.
4. Check that the library is only open to your admins: **Settings**, **Site permissions**. The workbook decides who gets access to what, and holds personal data.

## The workbook lives in SharePoint

The workbook is the only copy of the user data. It sits in the `M365 setup` folder of the Digital Support Team's SharePoint site, which only that Team can open. Nothing else keeps a copy: the CSVs are not kept in this folder or in git.

Edit it in Excel for the web or the desktop app. To apply it, read it straight from SharePoint:

```powershell
./Sync-M365.ps1 -FromSharePoint -SkuPartNumber O365_BUSINESS_ESSENTIALS
./Sync-M365.ps1 -FromSharePoint -SkuPartNumber O365_BUSINESS_ESSENTIALS -Apply -Prune -PruneOwners -IncludeExchange
```

The script downloads the workbook to a temporary folder, reads it into memory and deletes the temporary files straight away. You need to be a member of the Digital Support Team, and `Install-Module ImportExcel -Scope CurrentUser`. Use `-SharePointGroup`, `-SharePointFolder` and `-WorkbookName` if the workbook moves.

Two things still land on this computer: the run logs (`sync-log-*.txt`, which list names and addresses) and the temporary password file when a new user is created (`new-user-credentials-*.csv`). Both are ignored by git. Hand out the passwords, then delete that file, and clear old logs now and then.

## Starting from what is already in your tenant

`Export-M365.ps1` reads your tenant and writes the same three CSVs, so you can start from reality instead of a blank sheet. It is read only and never changes anything.

```
./Export-M365.ps1 -IncludeExchange
```

(Leave off `-IncludeExchange` if you do not need shared mailboxes.) It creates a new `export-<timestamp>` folder with users.csv, groups.csv, memberships.csv and `export-notes.txt`. Read the notes first. They list what was skipped (guests, dynamic groups, the Viva Engage system group, distribution lists, accounts behind shared mailboxes) and what you need to fix, such as M365 groups that have no owner.

To get an editable workbook from the export, point the converter at the new folder (the export has no contacts or guests, so those two sheets start empty):

```
./Convert-Setup.ps1 -ToWorkbook -Path ./export-<timestamp> -Workbook ./Deal-and-Dover-M365-Setup.xlsx
```

Then delete rows you do not want managed (break-glass accounts, for example), fill in RoleTitle in memberships.csv, copy the three CSVs next to Sync-M365.ps1 and do a dry run. Existing job titles are kept in an `ExistingJobTitle` column for reference and the sync script leaves them alone until you add RoleTitle values.

## One-off setup

1. Install PowerShell 7 on the computer you will run this from.
2. In PowerShell 7 run `Install-Module Microsoft.Graph -Scope CurrentUser`.
3. If you want shared mailboxes and hidden groups, also run `Install-Module ExchangeOnlineManagement -Scope CurrentUser`.
4. To use the workbook, also run `Install-Module ImportExcel -Scope CurrentUser`.
5. You sign in as yourself when a script asks, and you need an admin role that can create users and groups (for example User Administrator plus Groups Administrator, or Global Administrator), plus Exchange Administrator for `-IncludeExchange`. The first run asks you to consent to the Microsoft Graph permissions it needs. Nothing is stored; there is no app registration or secret.
6. If you work from CSVs, put the scripts and the CSVs in one folder. Open the CSVs in Excel and save as CSV UTF-8 (not plain CSV) so accented names survive.

## Running it

Always dry run first. Nothing changes unless you add `-Apply`.

```
./Sync-M365.ps1
```

The first run lists the licences in your tenant. Copy the right Business Basic one (commonly `O365_BUSINESS_ESSENTIALS`, but nonprofit tenants can differ, so check the list) and run:

```
./Sync-M365.ps1 -SkuPartNumber O365_BUSINESS_ESSENTIALS
```

When the dry run output looks right:

```
./Sync-M365.ps1 -SkuPartNumber O365_BUSINESS_ESSENTIALS -Apply -IncludeExchange
```

Add `-Prune` once you trust it. That also removes people from groups they are no longer listed in.

Start with three or four test people and one test Team before you load everyone. Sign in as one of them and check the Team, the shared mailbox and the profile card look right.

## Day to day

| You want to | Do this |
|---|---|
| Add a new person | Add a row to users.csv, then rows in memberships.csv for each group |
| Put someone in another team | Add a row to memberships.csv |
| Change someone's role | Edit RoleTitle in memberships.csv |
| Make someone a team owner | Set Role to Owner |
| Remove someone from one team | Delete their row, run with `-Prune` |
| Someone leaves | Set Status to Leaver in users.csv, run the script |
| Add a new team | Add a row to groups.csv, owners in memberships.csv |

Run the script after each batch of changes. It is safe to run repeatedly, it only does what is different.

## How multiple roles stay findable

RoleTitle in memberships.csv is combined into the person's Job title in Microsoft 365. Jane above becomes `District Trustee; Treasurer 1st Anytown`, so a search in Teams or Outlook shows both roles on her profile card. Department holds their home group. Set ManagerUPN where there is a natural reporting line and the Organisation tab fills in.

For browsing by team or role, point a SharePoint People web part at each group, or pin the group's membership list in a Who's Who page.

## Role mailboxes (treasurer@, secretary@ and so on)

Make each position its own M365 group with its own address, and put whoever holds the position in it as a Member. Set AllowExternalSenders to `yes` so outsiders can write to it. Everything sent to that address lands in the group's shared inbox, which every member sees in Outlook under Groups, along with the whole history.

When the treasurer changes:
1. In memberships.csv delete the old treasurer's row for that group and add one for the new person.
2. Run the script with `-Apply -Prune -IncludeExchange`.

The new treasurer can immediately open the group and read all the mail from before they started. The old one loses access.

Set these two columns to `yes` on a role mailbox in groups.csv and the script handles the rest (both need `-IncludeExchange`):
- **FollowInInbox:** members get the group's mail in their own inbox as well as in the group. It applies to current members and to anyone added later.
- **SendAsMembers:** members can send email as the group address. Anyone listed in users.csv who is no longer a member (or who is marked Leaver) has the right removed, even without `-Prune`, so a former treasurer cannot keep writing as the treasurer. People who are not in users.csv, such as an admin account, are never touched.

Rules that make this work:
- Everyone uses the group address for role business and replies from the group, not from their personal address. Mail sent from a personal address stays in that person's own mailbox and leaves with them.
- Exchange can take a few minutes to catch up with a new group or a new member. If a message in the log says it could not read or apply something yet, wait ten minutes and run the script again. It only does what is still missing.
- Keep two kinds of role group apart. A role mailbox (`GRP 1st Anytown - Treasurer`) is one position with its own address. A role list (`ROLE - Treasurers`) is everyone who holds a type of position, handy for emailing all treasurers at once.

## Users.csv: ExtraAddresses

An optional column. Put extra email addresses for a person in it (separated by `;`, all lowercase), for example their old address on `doverdistrictscouts.org.uk`, and the sync adds them as secondary addresses on their mailbox so mail to them keeps arriving. A new person's mailbox takes a few minutes to appear, so run the sync again if the log says it could not read it yet. Needs `-IncludeExchange`.

## Groups.csv columns

| Column | Values |
|---|---|
| Type | `M365` (group with its own email address, shared inbox, calendar and files, can be a Team), `Security` (access control only). `Shared` (a classic shared mailbox, needs `-IncludeExchange`) is supported but you do not need it, see Role mailboxes below |
| Type: DistributionList | A distribution list for the group-level contact addresses (`15th.dover@`). Members are people from memberships.csv plus outside people in `contacts.csv` (Email, DisplayName, GroupName), who become mail contacts hidden from the address book. No shared inbox or history, no owner needed. Needs `-IncludeExchange`. `-Prune` removes people no longer listed |
| Alias | The email address before the @. Alias `anytown-treasurer` gives `anytown-treasurer@yourdomain.org` |
| Visibility | `Public` (anyone can find and join) or `Private`. Ignored for Security and Shared |
| CreateTeam | `yes` turns an M365 group into a Team |
| AllowExternalSenders | `yes` lets people outside the tenant email the group |
| HideFromAddressBook | `yes` hides an M365 group from the address book, `no` makes it findable and un-hides it if it was hidden (needs `-IncludeExchange`) |
| FollowInInbox | `yes` delivers the group's mail to each member's own inbox too (needs `-IncludeExchange`) |
| KeepAddress | `yes` leaves an existing group's email address alone, so the sync does not rename it to match Alias (needs `-IncludeExchange`) |
| PrimaryAddress | Optional full email address for the group when it must differ from Alias@domain, for example `treasurer@15thdoverscouts.org.uk`. The domain must already be added to the tenant. A new group gets this address on the second run (needs `-IncludeExchange`) |
| ExtraAddresses | Optional extra addresses for the group, separated by `;`, all lowercase, on a domain already added to the tenant. Mail to them arrives in the group. A new group gets them on the second run (needs `-IncludeExchange`) |
| SendAsMembers | `yes` lets members send as the group address and removes that right from people who leave the role (needs `-IncludeExchange`) |

Suggested naming: `DIST - ...` for district bodies, `GRP name - ...` for group teams, `ROLE - ...` for cross-cutting role lists, `ADMIN - ...` and `POLICY - ...` for security groups. The prefix makes everything sort sensibly, which matters because Business Basic cannot enforce a naming policy.

## Guests sheet (guests.csv)

People from other organisations, invited as guests and added to a group by `Invite-Guest.ps1`. Columns: Email, DisplayName (may be blank), GroupName, Status (`Active`, or `Remove` to take them out of that group; blank means Active). Guests must have an address on an allowed domain (`-AllowedDomains`, default `scouts.org.uk`). See the People rule below for how to run it.

## Contacts.csv

Outside people (no account, personal email) who receive a distribution list's mail. Columns: Email, DisplayName, GroupName. They become mail contacts, hidden from the address book, and cannot sign in to anything. The file holds personal email addresses, so keep it with the other CSVs somewhere restricted.

## House rules

These are the rules we follow. The ones marked (enforced) are checked by Sync-M365.ps1, which refuses to run if they are broken.

**Email addresses**
- (enforced) No capital letters in any email address. Aliases in groups.csv and UserPrincipalNames in users.csv must be all lowercase.
- Words in an address are separated by dots, not hyphens or run together: `digital.support.team@`, not `DigitalSupportTeam@` or `digital-support-team@`.
- Scout group addresses always include the town, because Deal and Dover share numbers (there is a 5th Deal and a 5th Dover): `15th.dover@`, `5th.deal@`. Groups are named `GRP 15th Dover`, with positions as `GRP 15th Dover - Treasurer`. The old `15th@doverdistrictscouts.org.uk` style addresses are kept as extra addresses on the Dover groups only.
- Team addresses leave out the word "team": `programme@`, `digital.support@`. Team addresses are internal only (AllowExternalSenders `no`). Only positions the public needs to reach (`hello@`, `chairperson@`, `treasurer@`, `dlv@`) accept outside email. Other role mailboxes (`programme.lead@`, `digital.support.lead@`) are internal.
- Existing groups with a mixed-case address are renamed to match the Alias by the sync (with `-IncludeExchange`). The old address stays as a secondary so mail still arrives.
- The Export script writes aliases in lowercase for the same reason.

**Group names**
- District positions are role mailboxes named `DIST - <Position>` (for example `DIST - Treasurer`) with a short address that leaves out "district" (`treasurer@`, `dlv@`). Whether outsiders may write to a position is set per position with AllowExternalSenders.
- Group-level positions, when we add them, use `GRP <name> - <Position>`. Lists of everyone who holds a type of position use `ROLE - ...`. Security groups use `ADMIN - ...`, `POLICY - ...` or `WP - ...` (the WordPress role groups: Administrators, Editors, Authors, Contributors).

**Positions and handovers**
- Each position has its own M365 group. The person holding the position is a Member, never an Owner, because `-Prune` never removes Owners. The only Owner of every group is the unlicensed `system.administration@yourtenant.onmicrosoft.com` account, so no person gets owner powers or reads group content by default. The Digital Support Team make changes as tenant admins, through these CSVs and the sync. Run with `-PruneOwners` to take earlier owners off a group (it adds the new owner first and never leaves a group without one, so it takes two runs).
- On a role mailbox (a group with FollowInInbox or SendAsMembers on) and on security groups, Owners are not added as members, so they do not follow the mail, get send-as or count as a role holder. Only Member rows do. Run with `-Prune` once so an owner who was added as a member before is taken out.
- When a position changes hands: delete the old holder's row, add the new holder's, run `-Apply -Prune -IncludeExchange`. The new holder sees the full history and the old one loses access.
- Role business is done from the group address, not from a personal address.

**People**
- Everyone who is managed is in users.csv. Guests (people from other organisations) are not. They are invited with `Invite-Guest.ps1` and removed with `-Remove`. For many at once, list them on the Guests sheet of the workbook (Email, DisplayName, GroupName) and run `./Invite-Guest.ps1 -FromSharePoint`, dry run first, then again with `-Apply`. The sheet holds personal email addresses, so it stays in SharePoint with the rest. (`-CsvPath ./guests.csv` still works for a local file.) Only addresses on the allowed domains are invited: see `-AllowedDomains`. To take a guest out of a group, set Status to Remove on their row and run the same command again. Deleting a row does nothing, so delete it only after the removal has run. The guest's account stays in the directory, and removal is never blocked by the domain list. For one person without the sheet: `./Invite-Guest.ps1 -Email … -GroupName … -Remove -Apply`.

## Things to know

- Every M365 group must have at least one Owner in memberships.csv. The script refuses to run otherwise.
- You will be added as an owner of every group the script creates. That is how Graph works. Remove yourself later in the admin centre if you do not want it, and list yourself as an Owner in the CSV if you do.
- With `-IncludeExchange`, an existing M365 group whose email address differs from its Alias is renamed to match. The old address is kept as a secondary so mail sent to it still arrives. The dry run lists each change.
- Job titles are updated whenever roles change but are never blanked. If someone loses all roles, clear their title by hand.
- Shared mailbox access is add-only. Remove access by hand or in Exchange admin.
- Group-creation restriction (the POLICY - Group Creators idea) is a tenant setting. The script creates the security group, but you switch the restriction on in Entra admin centre under Groups > General.
- Passkey and MFA registration, Teams policies, branding and sharing settings are not touched by this script. Those are tenant settings from the earlier checklist.
- New users get a random temporary password and must change it at first sign-in. The passwords land in `new-user-credentials-<timestamp>.csv`. Treat it like a password list: hand them out securely and delete the file.
- These CSVs hold names of members and leaders. Keep them somewhere with restricted access (not in email), and delete old copies.
- Each run writes a log file next to the script.

## Licence

MIT, see [LICENSE](LICENSE). The scripts change a live Microsoft 365 tenant: read what a dry run says before you use `-Apply`, because the licence gives no warranty.
