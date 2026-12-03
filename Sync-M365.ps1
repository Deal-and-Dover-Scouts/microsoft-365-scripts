<#
.SYNOPSIS
    Syncs users.csv, groups.csv and memberships.csv into Microsoft 365.

.DESCRIPTION
    The CSV files are the source of truth. Running this script makes the tenant
    match them: it creates or updates users, sets profile fields (department,
    office, manager, job title), assigns licences, creates groups and Teams,
    and adds people to them.

    SAFE BY DEFAULT: without -Apply nothing is changed. It only prints what it
    would do. Always do a dry run first.

    Requires PowerShell 7 and the Microsoft Graph module:
        Install-Module Microsoft.Graph -Scope CurrentUser
    For shared mailboxes and hiding groups from the address book (-IncludeExchange):
        Install-Module ExchangeOnlineManagement -Scope CurrentUser

.PARAMETER Path
    Folder containing the three CSV files. Defaults to the script's folder.

.PARAMETER FromSharePoint
    Read the setup workbook from SharePoint instead of local CSV files. The workbook is
    downloaded to a temporary folder, turned into the four CSVs, read into memory, and the
    temporary files are deleted straight away. Needs the ImportExcel module and a
    Microsoft 365 account that can open the library. The workbook is the only place the
    user data lives.

.PARAMETER SharePointGroup
    The Microsoft 365 group whose Documents library holds the workbook. Default 'Digital Support Team'.

.PARAMETER SharePointFolder
    The folder in that library. Default 'M365 setup'.

.PARAMETER WorkbookName
    The workbook's file name. Default 'Deal-and-Dover-M365-Setup.xlsx'.

.PARAMETER SkuPartNumber
    Licence to assign to users with Licence = yes. Leave it out on the first run
    and the script lists the licences in your tenant so you can copy the right one.

.PARAMETER Domain
    Domain for shared mailbox addresses. Defaults to the domain of the first user.

.PARAMETER Apply
    Actually make the changes. Without this switch it is a dry run.

.PARAMETER Prune
    Also remove people from groups when they are no longer listed for that group
    in memberships.csv. Only ever removes users who appear in users.csv, so guests
    and anyone you have not listed are left alone. Owners are never pruned.

.PARAMETER PruneOwners
    Also remove owners who are not listed as Owner for that group in memberships.csv.
    Only ever removes users who appear in users.csv. An owner is removed only when
    every Owner the CSV wants was already an owner at the start of the run, so a
    group can never be left without one. Run once to add the new owner, again to
    remove the old ones.

.PARAMETER IncludeExchange
    Also do the things that need Exchange Online: shared mailboxes (Type = Shared),
    HideFromAddressBook, FollowInInbox (members receive the group's mail in their own
    inbox) and SendAsMembers (members can send as the group address, and anyone listed
    in users.csv who is no longer a member loses that right).

.EXAMPLE
    ./Sync-M365.ps1
    ./Sync-M365.ps1 -SkuPartNumber O365_BUSINESS_ESSENTIALS
    ./Sync-M365.ps1 -SkuPartNumber O365_BUSINESS_ESSENTIALS -Apply
    ./Sync-M365.ps1 -SkuPartNumber O365_BUSINESS_ESSENTIALS -Apply -Prune -IncludeExchange
    ./Sync-M365.ps1 -FromSharePoint -SkuPartNumber O365_BUSINESS_ESSENTIALS
#>
[CmdletBinding()]
param(
    [string]$Path = $PSScriptRoot,
    [switch]$FromSharePoint,
    [string]$SharePointGroup = 'Digital Support Team',
    [string]$SharePointFolder = 'M365 setup',
    [string]$WorkbookName = 'Deal-and-Dover-M365-Setup.xlsx',
    [string]$SkuPartNumber,
    [string]$Domain,
    [switch]$Apply,
    [switch]$Prune,
    [switch]$PruneOwners,
    [switch]$IncludeExchange
)

$ErrorActionPreference = 'Stop'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$logFile = Join-Path $Path "sync-log-$stamp.txt"

# ---------------------------------------------------------------- helpers

function Say {
    param([string]$Message, [string]$Level = 'INFO')
    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message
    $color = switch ($Level) {
        'ERROR'  { 'Red' }
        'WARN'   { 'Yellow' }
        'DONE'   { 'Green' }
        'DRYRUN' { 'Cyan' }
        default  { 'Gray' }
    }
    Write-Host $line -ForegroundColor $color
    Add-Content -Path $logFile -Value $line
}

# Runs a change, or just reports it in dry-run mode.
# Returns the action's output when applied, or $null for a dry run or a failure.
function Invoke-Change {
    param([string]$Description, [scriptblock]$Action)
    if (-not $Apply) {
        Say $Description 'DRYRUN'
        return $null
    }
    try {
        $result = & $Action
        Say $Description 'DONE'
        return $result
    }
    catch {
        Say "$Description : $($_.Exception.Message)" 'ERROR'
        return $null
    }
}

function Test-Yes { param($Value) return ("$Value".Trim().ToLower() -eq 'yes') }

function Get-UserStatus {
    param($Row)
    if ($Row.Status -and $Row.Status.Trim()) { return $Row.Status.Trim() }
    return 'Active'
}

function New-TempPassword {
    $chars = 'abcdefghijkmnopqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789'
    $bytes = [byte[]]::new(16)
    [System.Security.Cryptography.RandomNumberGenerator]::Fill($bytes)
    $pw = -join ($bytes | ForEach-Object { $chars[$_ % $chars.Length] })
    return $pw + 'Aa1!'
}

function Assert-Columns {
    param($Rows, [string]$File, [string[]]$Columns)
    if ($Rows.Count -eq 0) { throw "$File has no data rows." }
    $have = $Rows[0].PSObject.Properties.Name
    foreach ($c in $Columns) {
        if ($c -notin $have) { throw "$File is missing the column '$c'." }
    }
}

# ---------------------------------------------------------------- load and validate

$dataPath = $Path
$tempRoot = $null
if ($FromSharePoint) {
    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) "m365-setup-$stamp"
    $dataPath = Join-Path $tempRoot 'csv'
    try {
        if (-not (Get-Module -ListAvailable ImportExcel)) { throw 'Install the ImportExcel module first: Install-Module ImportExcel -Scope CurrentUser' }
        Connect-MgGraph -Scopes 'Files.Read.All', 'Group.Read.All' -NoWelcome
        $g = Invoke-MgGraphRequest -Method GET -Uri ("https://graph.microsoft.com/v1.0/groups?`$filter=" + [uri]::EscapeDataString("displayName eq '$SharePointGroup'") + "&`$select=id")
        if (@($g.value).Count -ne 1) { throw "Expected one group called '$SharePointGroup', found $(@($g.value).Count)." }
        $segments = @($SharePointFolder.Split('/') | Where-Object { $_ }) + $WorkbookName
        $itemPath = ($segments | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/'
        $null = New-Item -ItemType Directory -Path $tempRoot -Force
        $xlsx = Join-Path $tempRoot 'setup.xlsx'
        $driveId = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/groups/$($g.value[0].id)/drive?`$select=id").id
        Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/drives/$driveId/root:/${itemPath}:/content" -OutputFilePath $xlsx
        & (Join-Path $PSScriptRoot 'Convert-Setup.ps1') -ToCsv -Workbook $xlsx -OutDir $dataPath *> $null
        Say "Read '$WorkbookName' from the '$SharePointFolder' folder of '$SharePointGroup' in SharePoint"
    }
    catch {
        if (Test-Path $tempRoot) { Remove-Item -Recurse -Force $tempRoot }
        throw "Could not read the workbook from SharePoint: $($_.Exception.Message)"
    }
}

foreach ($f in 'users.csv', 'groups.csv', 'memberships.csv') {
    if (-not (Test-Path (Join-Path $dataPath $f))) { throw "Missing $f in $dataPath" }
}
$users   = @(Import-Csv (Join-Path $dataPath 'users.csv'))
$groups  = @(Import-Csv (Join-Path $dataPath 'groups.csv'))
$members = @(Import-Csv (Join-Path $dataPath 'memberships.csv'))
$contacts = @()
if (Test-Path (Join-Path $dataPath 'contacts.csv')) { $contacts = @(Import-Csv (Join-Path $dataPath 'contacts.csv') -Encoding utf8) }
if ($tempRoot -and (Test-Path $tempRoot)) { Remove-Item -Recurse -Force $tempRoot }

Assert-Columns $users   'users.csv'       @('UserPrincipalName','DisplayName','GivenName','Surname','Department','OfficeLocation','ManagerUPN','Licence','UsageLocation','Status','JobTitle')
Assert-Columns $groups  'groups.csv'      @('GroupName','Alias','Type','Visibility','CreateTeam','AllowExternalSenders','HideFromAddressBook','Description')
Assert-Columns $members 'memberships.csv' @('UserPrincipalName','GroupName','Role','RoleTitle')

$userSet = @{}
$leaverSet = @{}
$groupSet = @{}
$aliasSet = @{}
$problems = @()

foreach ($u in $users) {
    $k = $u.UserPrincipalName.Trim().ToLower()
    if (-not $k -or $k -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $problems += "users.csv: bad UserPrincipalName '$($u.UserPrincipalName)'"; continue }
    if ($u.UserPrincipalName.Trim() -cne $k) { $problems += "users.csv: UserPrincipalName '$($u.UserPrincipalName.Trim())' must be all lowercase (rule: no capital letters in email addresses)" }
    if ($userSet.ContainsKey($k)) { $problems += "users.csv: duplicate user $k" }
    $userSet[$k] = $u
    foreach ($x in @("$($u.ExtraAddresses)".Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
        if ($x -cne $x.ToLower() -or $x -notmatch '^[a-z0-9._-]+@[a-z0-9.-]+\.[a-z]+$') { $problems += "users.csv: ExtraAddresses '$x' for $k must be lowercase email addresses separated by ;" }
    }
    if ((Get-UserStatus $u) -notin 'Active', 'Leaver') { $problems += "users.csv: Status for $k must be Active or Leaver" }
    if ((Get-UserStatus $u) -eq 'Leaver') { $leaverSet[$k] = $true }
    if (-not $u.DisplayName.Trim()) { $problems += "users.csv: $k has no DisplayName" }
}

foreach ($g in $groups) {
    $n = $g.GroupName.Trim()
    if (-not $n) { $problems += 'groups.csv: a row has no GroupName'; continue }
    if ($groupSet.ContainsKey($n)) { $problems += "groups.csv: duplicate group '$n'" }
    $groupSet[$n] = $g
    if ($g.Type.Trim() -notin 'M365', 'Security', 'Shared', 'DistributionList') { $problems += "groups.csv: Type for '$n' must be M365, Security, Shared or DistributionList" }
    $pa = "$($g.PrimaryAddress)".Trim()
    if ($pa -and ($pa -cne $pa.ToLower() -or $pa -notmatch '^[a-z0-9._-]+@[a-z0-9.-]+\.[a-z]+$')) { $problems += "groups.csv: PrimaryAddress '$pa' for '$n' must be a lowercase email address" }
    $a = $g.Alias.Trim().ToLower()
    if ($g.Alias.Trim() -cne $a) { $problems += "groups.csv: Alias '$($g.Alias.Trim())' for '$n' must be all lowercase (rule: no capital letters in email addresses)" }
    elseif (-not $a -or $a -notmatch '^[a-z0-9._-]+$') { $problems += "groups.csv: Alias for '$n' must be letters, numbers, dot, dash or underscore" }
    elseif ($aliasSet.ContainsKey($a)) { $problems += "groups.csv: Alias '$a' is used twice" }
    $aliasSet[$a] = $true
}

foreach ($m in $members) {
    $k = $m.UserPrincipalName.Trim().ToLower()
    if (-not $userSet.ContainsKey($k)) { $problems += "memberships.csv: user $k is not in users.csv" }
    if (-not $groupSet.ContainsKey($m.GroupName.Trim())) { $problems += "memberships.csv: group '$($m.GroupName)' is not in groups.csv" }
    if ($m.Role.Trim() -notin 'Owner', 'Member') { $problems += "memberships.csv: Role for $k in '$($m.GroupName)' must be Owner or Member" }
}

foreach ($c in $contacts) {
    $ce = "$($c.Email)".Trim()
    if ($ce -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $problems += "contacts.csv: bad Email '$ce'"; continue }
    $cg = "$($c.GroupName)".Trim()
    if (-not $groupSet.ContainsKey($cg)) { $problems += "contacts.csv: group '$cg' is not in groups.csv" }
    elseif ($groupSet[$cg].Type.Trim() -ne 'DistributionList') { $problems += "contacts.csv: '$cg' must have Type DistributionList to hold outside contacts" }
}

foreach ($g in ($groups | Where-Object { $_.Type.Trim() -eq 'M365' })) {
    $owners = @($members | Where-Object {
        $_.GroupName.Trim() -eq $g.GroupName.Trim() -and
        $_.Role.Trim() -eq 'Owner' -and
        -not $leaverSet.ContainsKey($_.UserPrincipalName.Trim().ToLower())
    })
    if ($owners.Count -eq 0) { $problems += "groups.csv: M365 group '$($g.GroupName)' needs at least one Owner in memberships.csv" }
}

if ($problems.Count -gt 0) {
    foreach ($p in $problems) { Say $p 'ERROR' }
    throw "Fix the $($problems.Count) problem(s) above and run again. Nothing was changed."
}

# Job title is built from RoleTitle values so people with several roles are findable.
$jobTitles = @{}
foreach ($grp in ($members | Group-Object { $_.UserPrincipalName.Trim().ToLower() })) {
    $titles = @($grp.Group | Where-Object { $_.RoleTitle.Trim() } | ForEach-Object { $_.RoleTitle.Trim() } | Select-Object -Unique)
    $jobTitles[$grp.Name] = ($titles -join '; ')
}

# ---------------------------------------------------------------- connect

if ($Apply) { Say 'Mode: APPLY (changes will be made)' 'WARN' }
else        { Say 'Mode: DRY RUN (nothing will be changed, add -Apply to go live)' }

$scopes = @(
    'User.ReadWrite.All', 'Group.ReadWrite.All', 'GroupMember.ReadWrite.All',
    'Directory.ReadWrite.All', 'Organization.Read.All', 'Team.Create',
    'Channel.ReadBasic.All', 'Channel.Create', 'ChannelSettings.ReadWrite.All', 'User.RevokeSessions.All'
)
Connect-MgGraph -Scopes $scopes -NoWelcome
$ctx = Get-MgContext
Say "Connected to Microsoft Graph as $($ctx.Account)"

if (-not $Domain) { $Domain = $users[0].UserPrincipalName.Trim().Split('@')[1] }

# ---------------------------------------------------------------- licences

$sku = $null
$seatsLeft = 0
$allSkus = @(Get-MgSubscribedSku)
if ($SkuPartNumber) {
    $sku = $allSkus | Where-Object { $_.SkuPartNumber -eq $SkuPartNumber }
    if (-not $sku) { throw "No licence with SkuPartNumber '$SkuPartNumber' in this tenant. Run without -SkuPartNumber to list them." }
    $seatsLeft = $sku.PrepaidUnits.Enabled - $sku.ConsumedUnits
    Say "Licence $SkuPartNumber : $seatsLeft seat(s) free"
}
else {
    Say 'No -SkuPartNumber given, so licences will NOT be assigned. Licences in this tenant:' 'WARN'
    foreach ($s in $allSkus) {
        Say ('   {0}   used {1} of {2}' -f $s.SkuPartNumber, $s.ConsumedUnits, $s.PrepaidUnits.Enabled) 'WARN'
    }
}

# ---------------------------------------------------------------- users

Say 'Reading existing users...'
$existingUsers = @{}
Get-MgUser -All -Property 'id,userPrincipalName,displayName,givenName,surname,department,officeLocation,jobTitle,usageLocation,accountEnabled,assignedLicenses' |
    ForEach-Object { $existingUsers[$_.UserPrincipalName.ToLower()] = $_ }

$idByUpn = @{}
$credentials = @()

foreach ($u in $users) {
    $upn = $u.UserPrincipalName.Trim()
    $k = $upn.ToLower()
    $existing = $existingUsers[$k]
    if ($existing) { $idByUpn[$k] = $existing.Id }
    if ((Get-UserStatus $u) -eq 'Leaver') { continue }

    $wantTitle = ''
    if ($u.JobTitle.Trim()) { $wantTitle = $u.JobTitle.Trim() }
    elseif ($jobTitles.ContainsKey($k)) { $wantTitle = $jobTitles[$k] }
    $loc = 'GB'
    if ($u.UsageLocation.Trim()) { $loc = $u.UsageLocation.Trim() }

    if (-not $existing) {
        $pw = New-TempPassword
        $params = @{
            AccountEnabled    = $true
            DisplayName       = $u.DisplayName.Trim()
            UserPrincipalName = $upn
            MailNickname      = $upn.Split('@')[0]
            UsageLocation     = $loc
            PasswordProfile   = @{ Password = $pw; ForceChangePasswordNextSignIn = $true }
        }
        if ($u.GivenName.Trim())      { $params.GivenName      = $u.GivenName.Trim() }
        if ($u.Surname.Trim())        { $params.Surname        = $u.Surname.Trim() }
        if ($u.Department.Trim())     { $params.Department     = $u.Department.Trim() }
        if ($u.OfficeLocation.Trim()) { $params.OfficeLocation = $u.OfficeLocation.Trim() }
        if ($wantTitle)               { $params.JobTitle       = $wantTitle }

        $created = Invoke-Change "Create user $upn" { New-MgUser @params }
        if ($created) {
            $idByUpn[$k] = $created.Id
            $existingUsers[$k] = $created
            $credentials += [pscustomobject]@{ UserPrincipalName = $upn; TempPassword = $pw }
        }
        elseif (-not $Apply) {
            $idByUpn[$k] = "dryrun-$k"
        }
    }
    else {
        $desired = [ordered]@{
            DisplayName    = $u.DisplayName.Trim()
            GivenName      = $u.GivenName.Trim()
            Surname        = $u.Surname.Trim()
            Department     = $u.Department.Trim()
            OfficeLocation = $u.OfficeLocation.Trim()
            JobTitle       = $wantTitle
            UsageLocation  = $loc
        }
        $patch = @{}
        foreach ($prop in $desired.Keys) {
            $have = [string]$existing.$prop
            if ($desired[$prop] -and $have -ne $desired[$prop]) { $patch[$prop] = $desired[$prop] }
        }
        if ($patch.Count -gt 0) {
            $null = Invoke-Change ("Update $upn : " + (($patch.Keys | Sort-Object) -join ', ')) { Update-MgUser -UserId $existing.Id @patch }
        }
    }

    # licence
    if ($sku -and (Test-Yes $u.Licence)) {
        $cur = $existingUsers[$k]
        $licensed = $cur -and ($cur.AssignedLicenses.SkuId -contains $sku.SkuId)
        if (-not $licensed) {
            if ($seatsLeft -le 0) {
                Say "No free $SkuPartNumber licences left for $upn" 'ERROR'
            }
            else {
                $null = Invoke-Change "Assign $SkuPartNumber to $upn" {
                    Set-MgUserLicense -UserId $idByUpn[$k] -AddLicenses @(@{ SkuId = $sku.SkuId }) -RemoveLicenses @()
                }
                $seatsLeft--
            }
        }
    }
}

# ---------------------------------------------------------------- leavers

$leaverIds = @{}
$leaverNotes = @()
foreach ($u in ($users | Where-Object { (Get-UserStatus $_) -eq 'Leaver' })) {
    $upn = $u.UserPrincipalName.Trim()
    $existing = $existingUsers[$upn.ToLower()]
    if (-not $existing) { Say "Leaver $upn does not exist in the tenant, nothing to do" ; continue }
    $leaverIds[$existing.Id] = $true
    if ($existing.AccountEnabled) {
        $null = Invoke-Change "Block sign-in for leaver $upn" { Update-MgUser -UserId $existing.Id -AccountEnabled:$false }
        $null = Invoke-Change "Sign leaver $upn out of all sessions" { Revoke-MgUserSignInSession -UserId $existing.Id }
    }
    if ($existing.AssignedLicenses.Count -gt 0) {
        $leaverNotes += "$upn still has a licence. Decide what happens to their mailbox and files, then remove the licence by hand."
    }
}

# ---------------------------------------------------------------- managers

foreach ($u in $users) {
    if ((Get-UserStatus $u) -eq 'Leaver') { continue }
    $k = $u.UserPrincipalName.Trim().ToLower()
    $mgr = $u.ManagerUPN.Trim().ToLower()
    if (-not $mgr) { continue }
    $uid = $idByUpn[$k]
    $mid = $idByUpn[$mgr]
    if (-not $mid) { Say "Manager $mgr for $k not found, skipping" 'WARN'; continue }
    $currentMgr = $null
    if ($uid -and $uid -notlike 'dryrun-*') {
        try { $currentMgr = (Get-MgUserManager -UserId $uid -ErrorAction Stop).Id } catch { $currentMgr = $null }
    }
    if ($currentMgr -ne $mid) {
        $null = Invoke-Change "Set manager of $k to $mgr" {
            Set-MgUserManagerByRef -UserId $uid -BodyParameter @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$mid" }
        }
    }
}

# ---------------------------------------------------------------- groups

$upnById = @{}
foreach ($kv in $idByUpn.GetEnumerator()) { $upnById[$kv.Value] = $kv.Key }

Say 'Reading existing groups...'
$existingGroups = @{}
Get-MgGroup -All -Property 'id,displayName,groupTypes,resourceProvisioningOptions,visibility' | ForEach-Object {
    if ($existingGroups.ContainsKey($_.DisplayName)) { Say "Two groups in the tenant are called '$($_.DisplayName)'. Using the first." 'WARN' }
    else { $existingGroups[$_.DisplayName] = $_ }
}

$createdGroups = New-Object System.Collections.Generic.List[string]

foreach ($g in $groups) {
    $name = $g.GroupName.Trim()
    $type = $g.Type.Trim()
    if ($type -in 'Shared', 'DistributionList') { continue }

    $cur = $existingGroups[$name]
    $gid = $null
    if ($cur) { $gid = $cur.Id }
    else {
        $gp = @{ DisplayName = $name; MailNickname = $g.Alias.Trim().ToLower() }
        if ($g.Description.Trim()) { $gp.Description = $g.Description.Trim() }
        if ($type -eq 'M365') {
            $vis = 'Private'
            if ($g.Visibility.Trim()) { $vis = $g.Visibility.Trim() }
            $gp.GroupTypes = @('Unified'); $gp.MailEnabled = $true; $gp.SecurityEnabled = $false; $gp.Visibility = $vis
        }
        else {
            $gp.GroupTypes = @(); $gp.MailEnabled = $false; $gp.SecurityEnabled = $true
        }
        $made = Invoke-Change "Create $type group '$name'" { New-MgGroup @gp }
        if ($made) { $cur = $made; $gid = $made.Id; $createdGroups.Add($name) }
        elseif (-not $Apply) { $gid = "dryrun-$name" }
    }
    if (-not $gid) { continue }
    $isNew = $gid -like 'dryrun-*' -or ($cur -and -not $existingGroups.ContainsKey($name))

    # who should be in it
    $rows = @($members | Where-Object {
        $_.GroupName.Trim() -eq $name -and
        -not $leaverSet.ContainsKey($_.UserPrincipalName.Trim().ToLower())
    })
    $wantOwners  = @($rows | Where-Object { $_.Role.Trim() -eq 'Owner' } | ForEach-Object { $idByUpn[$_.UserPrincipalName.Trim().ToLower()] } | Where-Object { $_ } | Select-Object -Unique)
    # role mailboxes: owners administer the group but are not members, so they get no mail, follow or send-as
    $isRoleBox = $type -eq 'M365' -and ((Test-Yes $g.FollowInInbox) -or (Test-Yes $g.SendAsMembers))
    $wantMembers = @($rows | Where-Object { -not ($isRoleBox -or $type -eq 'Security') -or $_.Role.Trim() -ne 'Owner' } | ForEach-Object { $idByUpn[$_.UserPrincipalName.Trim().ToLower()] } | Where-Object { $_ } | Select-Object -Unique)

    # who is in it now
    $curMembers = @()
    $curOwners = @()
    if ($gid -notlike 'dryrun-*') {
        $curMembers = @(Get-MgGroupMember -GroupId $gid -All | ForEach-Object { $_.Id })
        $curOwners  = @(Get-MgGroupOwner  -GroupId $gid -All | ForEach-Object { $_.Id })
    }

    foreach ($uid in @($wantMembers | Where-Object { $_ -notin $curMembers })) {
        $who = $upnById[$uid]
        $null = Invoke-Change "Add $who to '$name' as member" {
            New-MgGroupMemberByRef -GroupId $gid -BodyParameter @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$uid" }
        }
    }
    foreach ($uid in @($wantOwners | Where-Object { $_ -notin $curOwners })) {
        $who = $upnById[$uid]
        $null = Invoke-Change "Add $who to '$name' as owner" {
            New-MgGroupOwnerByRef -GroupId $gid -BodyParameter @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$uid" }
        }
    }

    foreach ($uid in $curMembers) {
        $isLeaver = $leaverIds.ContainsKey($uid)
        $pruneIt = $Prune -and $upnById.ContainsKey($uid) -and ($wantMembers -notcontains $uid)
        if ($isLeaver -or $pruneIt) {
            $who = $upnById[$uid]
            $why = if ($isLeaver) { 'leaver' } else { 'no longer listed' }
            $null = Invoke-Change "Remove $who from '$name' ($why)" { Remove-MgGroupMemberByRef -GroupId $gid -DirectoryObjectId $uid }
        }
    }
    $ownersReady = $wantOwners.Count -gt 0 -and @($wantOwners | Where-Object { $_ -notin $curOwners }).Count -eq 0
    foreach ($uid in $curOwners) {
        if ($leaverIds.ContainsKey($uid)) {
            $who = $upnById[$uid]
            $null = Invoke-Change "Remove owner $who from '$name' (leaver)" { Remove-MgGroupOwnerByRef -GroupId $gid -DirectoryObjectId $uid }
        }
        elseif ($PruneOwners -and $ownersReady -and $upnById.ContainsKey($uid) -and ($wantOwners -notcontains $uid)) {
            $who = $upnById[$uid]
            $null = Invoke-Change "Remove owner $who from '$name' (not listed as owner)" { Remove-MgGroupOwnerByRef -GroupId $gid -DirectoryObjectId $uid }
        }
    }

    if ($type -ne 'M365') { continue }

    # allow outsiders to email the group
    $extWanted = Test-Yes $g.AllowExternalSenders
    $extJson = (@{ allowExternalSenders = $extWanted } | ConvertTo-Json -Compress)
    if ($gid -notlike 'dryrun-*') {
        $null = Invoke-Change "Set allow external senders = $extWanted on '$name'" {
            Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/groups/$gid" -Body $extJson -ContentType 'application/json'
        }
    }

    # turn the group into a Team
    if (Test-Yes $g.CreateTeam) {
        $alreadyTeam = $cur -and ($cur.ResourceProvisioningOptions -contains 'Team')
        if (-not $alreadyTeam) {
            if (-not $Apply) { Say "Turn '$name' into a Team" 'DRYRUN' }
            else {
                $done = $false
                for ($i = 1; $i -le 8 -and -not $done; $i++) {
                    try {
                        $null = Invoke-MgGraphRequest -Method PUT -Uri "https://graph.microsoft.com/v1.0/groups/$gid/team" -Body '{}' -ContentType 'application/json'
                        $done = $true
                        Say "Turn '$name' into a Team" 'DONE'
                    }
                    catch {
                        if ($i -lt 8) { Say "Team for '$name' not ready yet (attempt $i of 8), waiting 20 seconds" 'WARN'; Start-Sleep -Seconds 20 }
                        else { Say "Could not create a Team for '$name' : $($_.Exception.Message)" 'ERROR' }
                    }
                }
            }
        }

        # every Team has a General channel (its primary channel). Teams that were set up before us
        # may have renamed it. We rename it back and make a new channel with the name they had given
        # it, so the Team keeps a channel of that name. Other channels are up to each Team, so we never touch them.
        if ($alreadyTeam -and $gid -notlike 'dryrun-*') {
            $primary = $null
            try { $primary = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/teams/$gid/primaryChannel?`$select=id,displayName" }
            catch { Say "Could not read the primary channel of '$name' : $($_.Exception.Message)" 'ERROR' }
            if ($primary -and $primary.displayName -ne 'General') {
                $oldName = $primary.displayName
                $chId = $primary.id
                $renamed = Invoke-Change "Rename the '$oldName' channel of '$name' back to General" {
                    Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/teams/$gid/channels/$chId" -Body '{"displayName":"General"}' -ContentType 'application/json'
                    $true
                }
                if (-not $Apply -or $renamed) {
                    $newJson = (@{ displayName = $oldName; membershipType = 'standard' } | ConvertTo-Json -Compress)
                    $null = Invoke-Change "Add a new '$oldName' channel to '$name'" {
                        Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/teams/$gid/channels" -Body $newJson -ContentType 'application/json'
                    }
                }
            }
        }
    }
}

# ---------------------------------------------------------------- Exchange (optional)

$sharedGroups = @($groups | Where-Object { $_.Type.Trim() -eq 'Shared' })
$dlGroups = @($groups | Where-Object { $_.Type.Trim() -eq 'DistributionList' })
$hideGroups = @($groups | Where-Object { $_.Type.Trim() -eq 'M365' -and (Test-Yes $_.HideFromAddressBook) })
$roleGroups = @($groups | Where-Object { $_.Type.Trim() -eq 'M365' -and ((Test-Yes $_.FollowInInbox) -or (Test-Yes $_.SendAsMembers)) })
$showGroups = @($groups | Where-Object { $_.Type.Trim() -eq 'M365' -and -not (Test-Yes $_.HideFromAddressBook) -and $existingGroups.ContainsKey($_.GroupName.Trim()) })
$renameGroups = @($groups | Where-Object { $_.Type.Trim() -eq 'M365' -and -not (Test-Yes $_.KeepAddress) -and $existingGroups.ContainsKey($_.GroupName.Trim()) })

if ($IncludeExchange) {
    Say 'Connecting to Exchange Online...'
    Connect-ExchangeOnline -ShowBanner:$false

    # let people send from any of their own addresses (aliases), not just the primary one
    if ((Get-OrganizationConfig).SendFromAliasEnabled -ne $true) {
        $null = Invoke-Change 'Turn on sending from aliases for the organisation' { Set-OrganizationConfig -SendFromAliasEnabled $true }
    }
    # anyone who can send as a shared mailbox or role group gets the From box in Outlook on the web
    $showFrom = @{}

    foreach ($g in $sharedGroups) {
        $name = $g.GroupName.Trim()
        $addr = "$($g.Alias.Trim().ToLower())@$Domain"
        $mbx = Get-Mailbox -Identity $addr -ErrorAction SilentlyContinue
        if (-not $mbx) {
            $null = Invoke-Change "Create shared mailbox $addr" { New-Mailbox -Shared -Name $name -DisplayName $name -PrimarySmtpAddress $addr }
            if ($Apply) { Start-Sleep -Seconds 20 }
        }
        $rows = @($members | Where-Object {
            $_.GroupName.Trim() -eq $name -and
            -not $leaverSet.ContainsKey($_.UserPrincipalName.Trim().ToLower())
        })
        $haveFull = @()
        $haveSend = @()
        if ($mbx -or $Apply) {
            try {
                $haveFull = @(Get-MailboxPermission -Identity $addr | Where-Object { -not $_.IsInherited -and $_.AccessRights -contains 'FullAccess' } | ForEach-Object { "$($_.User)".ToLower() })
                $haveSend = @(Get-RecipientPermission -Identity $addr | ForEach-Object { "$($_.Trustee)".ToLower() })
            }
            catch { Say "Could not read permissions on $addr yet : $($_.Exception.Message)" 'WARN' }
        }
        foreach ($r in $rows) {
            $who = $r.UserPrincipalName.Trim().ToLower()
            $showFrom[$who] = $true
            if ($haveFull -notcontains $who) {
                $null = Invoke-Change "Give $who full access to $addr" { Add-MailboxPermission -Identity $addr -User $who -AccessRights FullAccess -AutoMapping $true -Confirm:$false }
            }
            if ($haveSend -notcontains $who) {
                $null = Invoke-Change "Give $who send-as on $addr" { Add-RecipientPermission -Identity $addr -Trustee $who -AccessRights SendAs -Confirm:$false }
            }
        }
    }

    if ($Apply -and $createdGroups.Count -gt 0 -and ($hideGroups.Count -gt 0 -or $roleGroups.Count -gt 0)) {
        Say 'Waiting 60 seconds for the new group mailboxes to appear in Exchange...'
        Start-Sleep -Seconds 60
    }

    # existing M365 groups whose address differs from the Alias in groups.csv: rename. The old
    # address stays on the group as a secondary address so mail sent to it still arrives.
    foreach ($g in $renameGroups) {
        $name = $g.GroupName.Trim()
        $cur = $existingGroups[$name]
        $alias = $g.Alias.Trim().ToLower()
        try { $ug = Get-UnifiedGroup -Identity $cur.Id -ErrorAction Stop }
        catch { Say "Could not read '$name' in Exchange yet, skipping address check : $($_.Exception.Message)" 'WARN'; continue }
        $haveAddr = "$($ug.PrimarySmtpAddress)"
        $wantAddr = "$alias@$Domain"
        if ("$($g.PrimaryAddress)".Trim()) { $wantAddr = $g.PrimaryAddress.Trim() }
        if ($haveAddr -ine $wantAddr) {
            $null = Invoke-Change "Change address of '$name' from $haveAddr to $wantAddr (old address kept as a secondary)" { Set-UnifiedGroup -Identity $cur.Id -Alias $alias -PrimarySmtpAddress $wantAddr }
        }
    }

    foreach ($g in $hideGroups) {
        $alias = $g.Alias.Trim().ToLower()
        $null = Invoke-Change "Hide '$($g.GroupName.Trim())' from the address book" { Set-UnifiedGroup -Identity $alias -HiddenFromAddressListsEnabled $true }
    }

    # extra addresses (for example on an older domain) so mail to them keeps arriving
    foreach ($u in $users) {
        $upn = $u.UserPrincipalName.Trim().ToLower()
        $want = @("$($u.ExtraAddresses)".ToLower().Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($want.Count -eq 0 -or (Get-UserStatus $u) -ne 'Active') { continue }
        $have = $null
        try { $have = @((Get-Mailbox -Identity $upn -ErrorAction Stop).EmailAddresses | ForEach-Object { "$_".ToLower() }) }
        catch { if ($Apply) { Say "Could not read the mailbox of $upn yet, skipping extra addresses (run again in a few minutes)" 'WARN'; continue } }
        foreach ($a in $want) {
            if ($have -notcontains "smtp:$a") { $null = Invoke-Change "Add address $a to $upn" { Set-Mailbox -Identity $upn -EmailAddresses @{ Add = $a } } }
        }
    }
    foreach ($g in $groups) {
        $name = $g.GroupName.Trim()
        $want = @("$($g.ExtraAddresses)".ToLower().Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($want.Count -eq 0 -or $g.Type.Trim() -ne 'M365') { continue }
        $have = $null
        if ($existingGroups.ContainsKey($name)) {
            try { $have = @((Get-UnifiedGroup -Identity $existingGroups[$name].Id -ErrorAction Stop).EmailAddresses | ForEach-Object { "$_".ToLower() }) }
            catch { Say "Could not read '$name' in Exchange yet, skipping extra addresses : $($_.Exception.Message)" 'WARN'; continue }
        }
        elseif ($Apply) { Say "'$name' is new, so its extra addresses are added on the next run" 'WARN'; continue }
        foreach ($a in $want) {
            if ($have -notcontains "smtp:$a") { $null = Invoke-Change "Add address $a to '$name'" { Set-UnifiedGroup -Identity $existingGroups[$name].Id -EmailAddresses @{ Add = $a } } }
        }
    }

    # existing groups that should be findable but are currently hidden: show them
    foreach ($g in $showGroups) {
        $name = $g.GroupName.Trim()
        $cur = $existingGroups[$name]
        try { $ug = Get-UnifiedGroup -Identity $cur.Id -ErrorAction Stop }
        catch { Say "Could not read '$name' in Exchange yet, skipping address book check : $($_.Exception.Message)" 'WARN'; continue }
        if ($ug.HiddenFromAddressListsEnabled) {
            $null = Invoke-Change "Show '$name' in the address book" { Set-UnifiedGroup -Identity $cur.Id -HiddenFromAddressListsEnabled $false }
        }
    }

    # role mailboxes: follow in inbox and send-as, kept in step with membership
    foreach ($g in $roleGroups) {
        $name = $g.GroupName.Trim()
        $alias = $g.Alias.Trim().ToLower()
        $groupExists = $existingGroups.ContainsKey($name) -or $Apply
        $wantUpns = @($members | Where-Object {
            $_.GroupName.Trim() -eq $name -and
            $_.Role.Trim() -ne 'Owner' -and
            -not $leaverSet.ContainsKey($_.UserPrincipalName.Trim().ToLower())
        } | ForEach-Object { $_.UserPrincipalName.Trim().ToLower() } | Select-Object -Unique)

        if (Test-Yes $g.FollowInInbox) {
            $null = Invoke-Change "Turn on follow in inbox for people who join '$name'" { Set-UnifiedGroup -Identity $alias -AutoSubscribeNewMembers:$true }
            $haveSubs = @()
            if ($groupExists) {
                try {
                    foreach ($s in @(Get-UnifiedGroupLinks -Identity $alias -LinkType Subscribers -ResultSize Unlimited)) {
                        $haveSubs += "$($s.PrimarySmtpAddress)".ToLower()
                        $haveSubs += "$($s.WindowsLiveID)".ToLower()
                    }
                }
                catch { Say "Could not read who follows '$name' yet : $($_.Exception.Message)" 'WARN' }
            }
            foreach ($upn in @($wantUpns | Where-Object { $_ -notin $haveSubs })) {
                $null = Invoke-Change "Make $upn follow '$name' in their inbox" { Add-UnifiedGroupLinks -Identity $alias -LinkType Subscribers -Links $upn }
            }
        }

        if (Test-Yes $g.SendAsMembers) {
            foreach ($u in $wantUpns) { $showFrom[$u] = $true }
            $haveSend = @()
            if ($groupExists) {
                try {
                    $haveSend = @(Get-RecipientPermission -Identity $alias -ErrorAction Stop |
                        Where-Object { $_.AccessRights -contains 'SendAs' -and "$($_.Trustee)" -notlike 'NT AUTHORITY*' } |
                        ForEach-Object { "$($_.Trustee)".ToLower() })
                }
                catch { Say "Could not read send-as permissions on '$name' yet : $($_.Exception.Message)" 'WARN' }
            }
            foreach ($upn in @($wantUpns | Where-Object { $_ -notin $haveSend })) {
                $null = Invoke-Change "Let $upn send as '$name'" { Add-RecipientPermission -Identity $alias -Trustee $upn -AccessRights SendAs -Confirm:$false }
            }
            # remove send-as from anyone listed in users.csv who should no longer have it
            foreach ($t in $haveSend) {
                if ($userSet.ContainsKey($t) -and ($wantUpns -notcontains $t)) {
                    $null = Invoke-Change "Remove send-as on '$name' from $t" { Remove-RecipientPermission -Identity $alias -Trustee $t -AccessRights SendAs -Confirm:$false }
                }
            }
        }
    }

    foreach ($upn in @($showFrom.Keys | Sort-Object)) {
        if (-not $userSet.ContainsKey($upn)) { continue }
        try { $cfg = Get-MailboxMessageConfiguration -Identity $upn -ErrorAction Stop }
        catch { Say "Could not read the From box setting for $upn yet : $($_.Exception.Message)" 'WARN'; continue }
        if (-not $cfg.AlwaysShowFrom) {
            $null = Invoke-Change "Show the From box in Outlook on the web for $upn" { Set-MailboxMessageConfiguration -Identity $upn -AlwaysShowFrom $true }
        }
    }

    # distribution lists: people with accounts plus outside contacts (hidden from the address book)
    foreach ($g in $dlGroups) {
        $name = $g.GroupName.Trim()
        $alias = $g.Alias.Trim().ToLower()
        $addr = "$alias@$Domain"
        if ("$($g.PrimaryAddress)".Trim()) { $addr = $g.PrimaryAddress.Trim().ToLower() }
        $wantAuth = -not (Test-Yes $g.AllowExternalSenders)
        $wantHidden = Test-Yes $g.HideFromAddressBook

        $dl = Get-DistributionGroup -Identity $alias -ErrorAction SilentlyContinue
        if (-not $dl) {
            $null = Invoke-Change "Create distribution list '$name' ($addr)" {
                New-DistributionGroup -Name $name -DisplayName $name -Alias $alias -PrimarySmtpAddress $addr -Type Distribution -MemberJoinRestriction Closed -MemberDepartRestriction Closed
            }
            if ($Apply) { Start-Sleep -Seconds 5; $dl = Get-DistributionGroup -Identity $alias -ErrorAction SilentlyContinue }
            if ($Apply -and -not $dl) { Say "Could not read the new list '$name' yet, run again in a few minutes" 'WARN'; continue }
            if (-not $Apply) { Say "Set outside senders and address book visibility on '$name'" 'DRYRUN' }
        }
        if ($dl -and ($dl.RequireSenderAuthenticationEnabled -ne $wantAuth -or $dl.HiddenFromAddressListsEnabled -ne $wantHidden)) {
            $null = Invoke-Change "Set outside senders and address book visibility on '$name'" { Set-DistributionGroup -Identity $dl.Identity -RequireSenderAuthenticationEnabled $wantAuth -HiddenFromAddressListsEnabled $wantHidden }
        }

        $have = @()
        if ($dl) { $have = @(Get-DistributionGroupMember -Identity $dl.Identity -ResultSize Unlimited | ForEach-Object { "$($_.PrimarySmtpAddress)".ToLower() }) }
        $wantPeople = @($members | Where-Object {
            $_.GroupName.Trim() -eq $name -and $_.Role.Trim() -ne 'Owner' -and
            -not $leaverSet.ContainsKey($_.UserPrincipalName.Trim().ToLower())
        } | ForEach-Object { $_.UserPrincipalName.Trim().ToLower() } | Select-Object -Unique)
        $wantContacts = @($contacts | Where-Object { "$($_.GroupName)".Trim() -eq $name } | ForEach-Object { "$($_.Email)".Trim().ToLower() } | Select-Object -Unique)

        foreach ($upn in $wantPeople) {
            if ($have -notcontains $upn) {
                $null = Invoke-Change "Add $upn to list '$name'" { Add-DistributionGroupMember -Identity $name -Member $upn -BypassSecurityGroupManagerCheck }
            }
        }
        foreach ($email in $wantContacts) {
            $row = $contacts | Where-Object { "$($_.Email)".Trim().ToLower() -eq $email -and "$($_.GroupName)".Trim() -eq $name } | Select-Object -First 1
            $dn = "$($row.DisplayName)".Trim()
            $cname = if ($dn) { "$dn ($email)" } else { $email }
            $mc = Get-MailContact -Identity $email -ErrorAction SilentlyContinue
            if (-not $mc) {
                $null = Invoke-Change "Create outside contact $email (hidden from the address book)" {
                    $new = New-MailContact -Name $cname -ExternalEmailAddress $email -DisplayName $(if ($dn) { $dn } else { $email })
                    Set-MailContact -Identity $new.Identity -HiddenFromAddressListsEnabled $true
                }
            }
            elseif (-not $mc.HiddenFromAddressListsEnabled) {
                $null = Invoke-Change "Hide outside contact $email from the address book" { Set-MailContact -Identity $mc.Identity -HiddenFromAddressListsEnabled $true }
            }
            if ($have -notcontains $email) {
                $null = Invoke-Change "Add outside contact $email to list '$name'" { Add-DistributionGroupMember -Identity $name -Member $email -BypassSecurityGroupManagerCheck }
            }
        }

        if ($Prune -and $dl) {
            $managedContacts = @($contacts | ForEach-Object { "$($_.Email)".Trim().ToLower() })
            foreach ($addrHave in $have) {
                $isPerson = $userSet.ContainsKey($addrHave)
                $isContact = $managedContacts -contains $addrHave
                if (($isPerson -and $wantPeople -notcontains $addrHave) -or ($isContact -and $wantContacts -notcontains $addrHave)) {
                    $null = Invoke-Change "Remove $addrHave from list '$name' (no longer listed)" { Remove-DistributionGroupMember -Identity $name -Member $addrHave -Confirm:$false -BypassSecurityGroupManagerCheck }
                }
            }
        }

        $wantExtra = @("$($g.ExtraAddresses)".ToLower().Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $haveAddrs = @(); if ($dl) { $haveAddrs = @($dl.EmailAddresses | ForEach-Object { "$_".ToLower() }) }
        foreach ($a in $wantExtra) {
            if ($haveAddrs -notcontains "smtp:$a") { $null = Invoke-Change "Add address $a to list '$name'" { Set-DistributionGroup -Identity $name -EmailAddresses @{ Add = $a } } }
        }
    }

    Disconnect-ExchangeOnline -Confirm:$false
}
elseif ($sharedGroups.Count -gt 0 -or $dlGroups.Count -gt 0 -or $hideGroups.Count -gt 0 -or $roleGroups.Count -gt 0 -or $renameGroups.Count -gt 0 -or $showGroups.Count -gt 0) {
    Say 'Shared mailboxes, distribution lists, HideFromAddressBook, FollowInInbox and SendAsMembers were skipped. Add -IncludeExchange to handle them.' 'WARN'
}

# ---------------------------------------------------------------- wrap up

if ($credentials.Count -gt 0) {
    $credFile = Join-Path $Path "new-user-credentials-$stamp.csv"
    $credentials | Export-Csv -Path $credFile -NoTypeInformation
    Say "Temporary passwords for $($credentials.Count) new user(s) saved to $credFile" 'WARN'
    Say 'Hand these out securely, then delete that file. Users must change the password at first sign-in.' 'WARN'
}
foreach ($n in $leaverNotes) { Say $n 'WARN' }

Disconnect-MgGraph | Out-Null
if ($Apply) { Say "Finished. Log saved to $logFile" 'DONE' }
else        { Say "Dry run finished. Nothing was changed. Log saved to $logFile. Add -Apply to make these changes." }
