<#
.SYNOPSIS
    Invites people from other organisations (or with personal email addresses) as guests
    and adds them to groups.

.DESCRIPTION
    Sync-M365.ps1 only manages the people in users.csv and leaves guests alone, so this
    script covers the guest case: a role holder who keeps their own organisation's email
    address, or volunteers who read a group's mail on a personal address.

    Give it one person with -Email and -GroupName, or many with -CsvPath (guests.csv has
    the columns Email, DisplayName, GroupName; DisplayName may be blank).

    SAFE BY DEFAULT: without -Apply nothing is changed. It only prints what it would do.

    Guests are not in users.csv, so Sync-M365.ps1 -Prune never removes them from a group.
    To take their access away, run this script again with -Remove -Apply.

.PARAMETER Email
    The guest's own email address, for example jane.guest@example.org.

.PARAMETER GroupName
    Display name of an existing group, exactly as in groups.csv.

.PARAMETER DisplayName
    Name shown in the directory. Defaults to the email address.

.PARAMETER CsvPath
    A CSV of guests (Email, DisplayName, GroupName) instead of -Email and -GroupName.

.PARAMETER AllowedDomains
    Guests must have an address on one of these domains (or a subdomain), so nobody with a
    personal address gets into the tenant. Defaults to scouts.org.uk only. To allow another
    organisation, list every domain you want on the command line, keeping scouts.org.uk if
    you still need it: -AllowedDomains scouts.org.uk,otherdistrict.org.uk. To change the
    default for good, edit the default value of this parameter in the param() block.

.PARAMETER Remove
    Take the guest out of the group instead of adding them. The guest account stays.

.PARAMETER Apply
    Actually make the changes. Without this switch it is a dry run.

.EXAMPLE
    ./Invite-Guest.ps1 -Email jane.guest@example.org -DisplayName 'Jane Guest' -GroupName 'DIST - Chairperson'
    ./Invite-Guest.ps1 -CsvPath ./guests.csv
    ./Invite-Guest.ps1 -CsvPath ./guests.csv -AllowedDomains scouts.org.uk,otherdistrict.org.uk
    ./Invite-Guest.ps1 -CsvPath ./guests.csv -Apply
#>
[CmdletBinding()]
param(
    [string]$Email,
    [string]$GroupName,
    [string]$DisplayName,
    [string]$CsvPath,
    [string[]]$AllowedDomains = @('scouts.org.uk'),
    [switch]$Remove,
    [switch]$Apply
)

$ErrorActionPreference = 'Stop'

function Say {
    param([string]$Message, [string]$Level = 'INFO')
    $colour = @{ INFO = 'Gray'; DRYRUN = 'Cyan'; DONE = 'Green'; WARN = 'Yellow'; ERROR = 'Red' }[$Level]
    Write-Host ("[{0}] {1}" -f $Level, $Message) -ForegroundColor $colour
}

if ($CsvPath) {
    $people = @(Import-Csv -Path $CsvPath -Encoding utf8)
}
elseif ($Email -and $GroupName) {
    $people = @([pscustomobject]@{ Email = $Email; DisplayName = $DisplayName; GroupName = $GroupName })
}
else { throw 'Give -Email and -GroupName, or -CsvPath.' }

foreach ($p in $people) {
    $addr = "$($p.Email)".Trim().ToLower()
    if ($addr -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "'$($p.Email)' is not an email address." }
    if (-not "$($p.GroupName)".Trim()) { throw "No GroupName for $addr." }
    $dom = $addr.Split('@')[1]
    if (-not ($AllowedDomains | Where-Object { $dom -eq $_ -or $dom.EndsWith(".$_") })) { throw "$addr is not on an allowed Scouts domain ($($AllowedDomains -join ', ')). Guests need a proper Scouts email address." }
}

Connect-MgGraph -Scopes 'User.Invite.All', 'User.Read.All', 'Group.Read.All', 'GroupMember.ReadWrite.All' -NoWelcome

$groupCache = @{}
function Get-GroupByName {
    param([string]$Name)
    if (-not $groupCache.ContainsKey($Name)) {
        $found = @(Get-MgGroup -Filter "displayName eq '$($Name.Replace("'", "''"))'" -Property 'id,displayName')
        if ($found.Count -eq 1) { $groupCache[$Name] = $found[0] }
        elseif ($found.Count -gt 1) { throw "More than one group is called '$Name'." }
        else { $groupCache[$Name] = $null }
    }
    return $groupCache[$Name]
}

foreach ($p in $people) {
    $addr = "$($p.Email)".Trim().ToLower()
    $gname = "$($p.GroupName)".Trim()
    $dname = "$($p.DisplayName)".Trim()
    if (-not $dname) { $dname = $addr }

    $group = Get-GroupByName $gname
    if (-not $group) {
        Say "No group called '$gname' yet, skipping $addr. Run Sync-M365.ps1 -Apply first if it is a new group." 'WARN'
        continue
    }

    # is this person already in the directory (a guest invited before)?
    $safe = $addr.Replace("'", "''")
    $existing = @(Get-MgUser -Filter "mail eq '$safe' or otherMails/any(c:c eq '$safe')" -ConsistencyLevel eventual -Property 'id,displayName,userType,mail')
    $guestId = $null
    if ($existing.Count -gt 0) {
        $guestId = $existing[0].Id
        Say "$addr is already in the directory as '$($existing[0].DisplayName)' ($($existing[0].UserType))."
    }

    if ($Remove) {
        if (-not $guestId) { Say "$addr is not in the directory, nothing to remove." 'WARN'; continue }
        if (-not $Apply) { Say "Remove $addr from '$gname'" 'DRYRUN'; continue }
        try { Remove-MgGroupMemberByRef -GroupId $group.Id -DirectoryObjectId $guestId; Say "Remove $addr from '$gname'" 'DONE' }
        catch { Say "Remove $addr from '$gname' : $($_.Exception.Message)" 'ERROR' }
        continue
    }

    if (-not $guestId) {
        if (-not $Apply) {
            Say "Invite $addr as a guest ('$dname'). Microsoft emails them an invitation." 'DRYRUN'
            Say "Add $addr to '$gname' as a member" 'DRYRUN'
            continue
        }
        try {
            $invite = New-MgInvitation -InvitedUserEmailAddress $addr -InvitedUserDisplayName $dname `
                -InviteRedirectUrl 'https://myapplications.microsoft.com' -SendInvitationMessage:$true
            $guestId = $invite.InvitedUser.Id
            Say "Invite $addr as a guest" 'DONE'
        }
        catch { Say "Invite $addr : $($_.Exception.Message)" 'ERROR'; continue }
    }

    $members = @(Get-MgGroupMember -GroupId $group.Id -All | ForEach-Object { $_.Id })
    if ($members -contains $guestId) { Say "$addr is already a member of '$gname'."; continue }
    if (-not $Apply) { Say "Add $addr to '$gname' as a member" 'DRYRUN'; continue }
    try { New-MgGroupMember -GroupId $group.Id -DirectoryObjectId $guestId; Say "Add $addr to '$gname' as a member" 'DONE' }
    catch { Say "Add $addr to '$gname' : $($_.Exception.Message)  (check that guests are allowed in groups: Entra > Groups > General)" 'ERROR' }
}
