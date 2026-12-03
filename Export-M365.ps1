<#
.SYNOPSIS
    Exports what is already in your Microsoft 365 tenant into the three CSV
    files used by Sync-M365.ps1, as a starting point.

.DESCRIPTION
    READ ONLY. This script never changes anything in your tenant.

    It writes users.csv, groups.csv, memberships.csv and export-notes.txt into a
    new folder called export-<timestamp> next to the script, so it cannot
    overwrite CSVs you are already working on. Read export-notes.txt first: it
    lists what was skipped and what you need to fill in.

    What comes out:
      users.csv        Member accounts (not guests). Status is Leaver for disabled
                       but licensed accounts. Existing job titles go into the
                       ExistingJobTitle column for reference only.
      groups.csv       Microsoft 365 groups (with CreateTeam, external senders and
                       address book settings read from the tenant) and security
                       groups. With -IncludeExchange, shared mailboxes too.
      memberships.csv  Members and owners of those groups. RoleTitle is left blank
                       for you to fill in.

    Not exported: guests, dynamic groups, the Viva Engage system group, groups
    synced from on-premises, and distribution lists or mail-enabled security groups (the sync script cannot
    manage those through Microsoft Graph).

    Requires PowerShell 7 and the Microsoft Graph module:
        Install-Module Microsoft.Graph -Scope CurrentUser
    For shared mailboxes (-IncludeExchange):
        Install-Module ExchangeOnlineManagement -Scope CurrentUser

.PARAMETER Path
    Folder to create the export folder in. Defaults to the script's folder.

.PARAMETER IncludeExchange
    Also export shared mailboxes and who has full access to them.

.EXAMPLE
    ./Export-M365.ps1
    ./Export-M365.ps1 -IncludeExchange
#>
[CmdletBinding()]
param(
    [string]$Path = $PSScriptRoot,
    [switch]$IncludeExchange
)

$ErrorActionPreference = 'Stop'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$outDir = Join-Path $Path "export-$stamp"
New-Item -ItemType Directory -Path $outDir | Out-Null
$notes = New-Object System.Collections.Generic.List[string]

function Note {
    param([string]$Message)
    $notes.Add($Message)
    Write-Host "  note: $Message" -ForegroundColor Yellow
}

Connect-MgGraph -Scopes 'User.Read.All', 'Group.Read.All', 'GroupMember.Read.All', 'Directory.Read.All' -NoWelcome
Write-Host "Connected to Microsoft Graph as $((Get-MgContext).Account)"

# ---------------------------------------------------------------- users

Write-Host 'Reading users...'
$allUsers = @(Get-MgUser -All -Property 'id,userPrincipalName,displayName,givenName,surname,department,officeLocation,jobTitle,usageLocation,accountEnabled,assignedLicenses,userType')

$userRows = New-Object System.Collections.Generic.List[object]
$upnById = @{}
$upnSet = @{}
$guestCount = 0
$n = 0

foreach ($u in ($allUsers | Sort-Object UserPrincipalName)) {
    $n++
    $upn = [string]$u.UserPrincipalName
    $licensed = @($u.AssignedLicenses).Count -gt 0

    if ($u.UserType -eq 'Guest') { $guestCount++; continue }
    if (-not $u.AccountEnabled -and -not $licensed) {
        Note "Skipped $upn : disabled and unlicensed (often the account behind a shared mailbox)."
        continue
    }

    Write-Progress -Activity 'Reading managers' -Status $upn -PercentComplete ([int](100 * $n / [Math]::Max($allUsers.Count, 1)))
    $mgr = ''
    try {
        $m = Get-MgUserManager -UserId $u.Id -ErrorAction Stop
        $mgr = [string]$m.AdditionalProperties['userPrincipalName']
    }
    catch { $mgr = '' }

    $loc = 'GB'
    if ($u.UsageLocation) { $loc = [string]$u.UsageLocation }
    $licence = ''
    if ($licensed) { $licence = 'yes' }
    $status = 'Active'
    if (-not $u.AccountEnabled) { $status = 'Leaver' }

    $userRows.Add([pscustomobject][ordered]@{
        UserPrincipalName = $upn
        DisplayName       = [string]$u.DisplayName
        GivenName         = [string]$u.GivenName
        Surname           = [string]$u.Surname
        Department        = [string]$u.Department
        OfficeLocation    = [string]$u.OfficeLocation
        ManagerUPN        = $mgr
        Licence           = $licence
        UsageLocation     = $loc
        Status            = $status
        JobTitle          = ''
        ExistingJobTitle  = [string]$u.JobTitle
    })
    $upnById[$u.Id] = $upn
    $upnSet[$upn.ToLower()] = $true
}
Write-Progress -Activity 'Reading managers' -Completed
if ($guestCount -gt 0) { Note "$guestCount guest account(s) were not exported." }
Write-Host "  $($userRows.Count) user(s) exported"

# ---------------------------------------------------------------- groups and memberships

Write-Host 'Reading groups...'
$allGroups = @(Get-MgGroup -All -Property 'id,displayName,mailNickname,groupTypes,mailEnabled,securityEnabled,visibility,description,resourceProvisioningOptions,onPremisesSyncEnabled')

$groupRows = New-Object System.Collections.Generic.List[object]
$memberRows = New-Object System.Collections.Generic.List[object]
$seenNames = @{}

foreach ($g in ($allGroups | Sort-Object DisplayName)) {
    $name = [string]$g.DisplayName
    $isUnified = $g.GroupTypes -contains 'Unified'
    $isDynamic = $g.GroupTypes -contains 'DynamicMembership'

    if ($g.OnPremisesSyncEnabled) { Note "Skipped '$name' : synced from on-premises."; continue }
    if ($isDynamic) { Note "Skipped '$name' : dynamic membership group."; continue }
    if ($g.MailNickname -like 'groupforanswersinvivaengage*') { Note "Skipped '$name' : Viva Engage system group."; continue }

    $type = $null
    if ($isUnified) { $type = 'M365' }
    elseif ($g.SecurityEnabled -and -not $g.MailEnabled) { $type = 'Security' }
    else {
        Note "Skipped '$name' : distribution list or mail-enabled security group. The sync script cannot manage these. Recreate it as an M365 group if you want it managed."
        continue
    }

    if ($seenNames.ContainsKey($name)) { Note "Skipped a second group called '$name'. Names must be unique, rename one of them."; continue }
    $seenNames[$name] = $true

    $createTeam = 'no'
    $ext = 'no'
    $hide = 'no'
    $vis = ''
    if ($type -eq 'M365') {
        if ($g.ResourceProvisioningOptions -contains 'Team') { $createTeam = 'yes' }
        $vis = [string]$g.Visibility
        try {
            $extra = Invoke-MgGraphRequest -Method GET -Uri ('https://graph.microsoft.com/v1.0/groups/' + $g.Id + '?$select=allowExternalSenders,hideFromAddressLists')
            if ($extra.allowExternalSenders) { $ext = 'yes' }
            if ($extra.hideFromAddressLists) { $hide = 'yes' }
        }
        catch { Note "Could not read the external sender and address book settings for '$name'. Check them by hand: they are set to 'no' in the export." }
    }

    $desc = ([string]$g.Description) -replace '\s+', ' '
    $groupRows.Add([pscustomobject][ordered]@{
        GroupName            = $name
        Alias                = ([string]$g.MailNickname).ToLower()
        Type                 = $type
        Visibility           = $vis
        CreateTeam           = $createTeam
        AllowExternalSenders = $ext
        HideFromAddressBook  = $hide
        FollowInInbox        = 'no'
        SendAsMembers        = 'no'
        Description          = $desc
    })

    $ownerIds = @(Get-MgGroupOwner -GroupId $g.Id -All | ForEach-Object { $_.Id })
    $memberIds = @(Get-MgGroupMember -GroupId $g.Id -All | ForEach-Object { $_.Id })
    $everyone = @($ownerIds + $memberIds | Select-Object -Unique)

    $written = 0
    $notExported = 0
    $hasOwner = $false
    foreach ($id in $everyone) {
        if (-not $upnById.ContainsKey($id)) { $notExported++; continue }
        $role = 'Member'
        if ($ownerIds -contains $id) { $role = 'Owner'; $hasOwner = $true }
        $memberRows.Add([pscustomobject][ordered]@{
            UserPrincipalName = $upnById[$id]
            GroupName         = $name
            Role              = $role
            RoleTitle         = ''
        })
        $written++
    }
    if ($notExported -gt 0) { Note "'$name' : $notExported member(s) not exported (guests, nested groups or accounts skipped above)." }
    if ($type -eq 'M365' -and -not $hasOwner) { Note "'$name' has no owner we could export. Add an Owner row for it in memberships.csv, the sync script requires one." }
}

# ---------------------------------------------------------------- shared mailboxes (optional)

if ($IncludeExchange) {
    Write-Host 'Reading shared mailboxes...'
    Connect-ExchangeOnline -ShowBanner:$false

    # read the follow in inbox and send-as settings of each M365 group
    foreach ($row in @($groupRows | Where-Object { $_.Type -eq 'M365' })) {
        try {
            $ug = Get-UnifiedGroup -Identity $row.Alias -ErrorAction Stop
            if ($ug.AutoSubscribeNewMembers) { $row.FollowInInbox = 'yes' }
            $sendAs = @(Get-RecipientPermission -Identity $row.Alias -ErrorAction Stop |
                Where-Object { $_.AccessRights -contains 'SendAs' -and "$($_.Trustee)" -notlike 'NT AUTHORITY*' })
            if ($sendAs.Count -gt 0) { $row.SendAsMembers = 'yes' }
        }
        catch { Note "Could not read the follow in inbox and send-as settings for '$($row.GroupName)'. They are set to 'no' in the export." }
    }

    $defaultDomain = ''
    if ($userRows.Count -gt 0) { $defaultDomain = $userRows[0].UserPrincipalName.Split('@')[1] }

    foreach ($mb in @(Get-Mailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited)) {
        $addr = [string]$mb.PrimarySmtpAddress
        $name = [string]$mb.DisplayName
        if ($seenNames.ContainsKey($name)) { Note "Skipped shared mailbox '$name' : a group has the same name. Rename one of them."; continue }
        $seenNames[$name] = $true
        if ($defaultDomain -and $addr.Split('@')[1] -ne $defaultDomain) {
            Note "Shared mailbox $addr is on a different domain from $defaultDomain. Use -Domain with the sync script, or fix the address by hand."
        }
        $groupRows.Add([pscustomobject][ordered]@{
            GroupName            = $name
            Alias                = $addr.Split('@')[0]
            Type                 = 'Shared'
            Visibility           = ''
            CreateTeam           = 'no'
            AllowExternalSenders = 'no'
            HideFromAddressBook  = 'no'
            FollowInInbox        = 'no'
            SendAsMembers        = 'no'
            Description          = ''
        })
        $perms = @(Get-MailboxPermission -Identity $addr | Where-Object {
            -not $_.IsInherited -and "$($_.User)" -notlike 'NT AUTHORITY*' -and $_.AccessRights -contains 'FullAccess'
        })
        foreach ($p in $perms) {
            $who = "$($p.User)".ToLower()
            if ($upnSet.ContainsKey($who)) {
                $memberRows.Add([pscustomobject][ordered]@{
                    UserPrincipalName = $who
                    GroupName         = $name
                    Role              = 'Member'
                    RoleTitle         = ''
                })
            }
        }
    }
    Disconnect-ExchangeOnline -Confirm:$false
}
else {
    Note 'Shared mailboxes were not exported. Run again with -IncludeExchange to include them.'
}

# ---------------------------------------------------------------- write files

$userRows   | Export-Csv -Path (Join-Path $outDir 'users.csv')       -NoTypeInformation -Encoding utf8BOM
$groupRows  | Export-Csv -Path (Join-Path $outDir 'groups.csv')      -NoTypeInformation -Encoding utf8BOM
$memberRows | Export-Csv -Path (Join-Path $outDir 'memberships.csv') -NoTypeInformation -Encoding utf8BOM

$report = @(
    "Export of your Microsoft 365 tenant, $stamp",
    '',
    "Users exported:        $($userRows.Count)",
    "Groups exported:       $($groupRows.Count)",
    "Membership rows:       $($memberRows.Count)",
    '',
    'Before you use these files:',
    '  1. Open users.csv. Delete rows you do not want the sync script to manage,',
    '     such as break-glass or service accounts. The script never touches anyone it is not told about.',
    '  2. Licence is "yes" for anyone who currently has a licence. Check it.',
    '  3. Status is Leaver for disabled accounts that still hold a licence.',
    '  4. Existing job titles are in ExistingJobTitle for reference. The script ignores that column.',
    '     Fill in RoleTitle in memberships.csv (one row per role) and job titles will be built from that.',
    '     Until you do, job titles in Microsoft 365 are left alone.',
    '  5. Every M365 group needs an Owner row in memberships.csv.',
    '  6. Then copy the three CSVs next to Sync-M365.ps1 and do a dry run first.',
    '',
    'Notes from the export:'
)
if ($notes.Count -eq 0) { $report += '  none' }
else { foreach ($line in $notes) { $report += "  - $line" } }
Set-Content -Path (Join-Path $outDir 'export-notes.txt') -Value $report -Encoding utf8

Disconnect-MgGraph | Out-Null
Write-Host ''
Write-Host "Done. Files are in $outDir" -ForegroundColor Green
Write-Host 'Read export-notes.txt first.' -ForegroundColor Green
