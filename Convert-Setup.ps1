<#
.SYNOPSIS
    Converts the setup CSVs to one Excel workbook and back, so the team can edit them in
    Excel for the web (SharePoint or OneDrive) instead of as loose CSV files.

.DESCRIPTION
    -ToWorkbook reads users.csv, groups.csv, memberships.csv, contacts.csv and guests.csv from -Path and
    writes one workbook with a sheet per file. Each sheet is an Excel table, with a frozen
    header row, drop-down lists for the fixed values (Status, Type, Role, yes/no and so on)
    and a check that email addresses are lowercase. The first sheet explains the rules.

    contacts.csv and guests.csv are optional: if one is missing, or the workbook has no such
    sheet yet, that sheet or CSV is written empty (headers only). This is what lets you turn
    an Export-M365.ps1 folder straight into a workbook.

    -ToCsv reads the workbook and writes the five CSVs into a NEW folder, so nothing you
    already have is overwritten. Copy the CSVs next to Sync-M365.ps1 once you have looked
    at them.

    Needs the ImportExcel module (works without Excel installed, on Mac and Windows):
        Install-Module ImportExcel -Scope CurrentUser

.PARAMETER ToSharePoint
    Upload the workbook to SharePoint (the Documents library of the Microsoft 365 group
    -SharePointGroup, in the folder -SharePointFolder, created if it does not exist). Use it
    with -ToWorkbook to build and upload in one go, or on its own to upload a workbook you
    already have. It never replaces a workbook that is already there unless you add -Force
    (SharePoint's version history keeps the old one). Needs you to be able to edit that
    site, and the workbook must be under 4 MB.

.PARAMETER SharePointGroup
    The Microsoft 365 group whose Documents library receives the workbook. Default 'Digital Support Team'.

.PARAMETER SharePointFolder
    The folder in that library. Default 'M365 setup'.

.PARAMETER Path
    Folder holding the CSVs. Defaults to the script's folder.

.PARAMETER Workbook
    The workbook to write or read. Defaults to Deal-and-Dover-M365-Setup.xlsx next to the script.

.PARAMETER OutDir
    With -ToCsv: the new folder for the CSVs. Defaults to from-workbook-<timestamp>.

.PARAMETER Force
    With -ToWorkbook: replace an existing local workbook. With -ToSharePoint: replace the
    workbook already in SharePoint.

.EXAMPLE
    ./Convert-Setup.ps1 -ToWorkbook
    ./Convert-Setup.ps1 -ToWorkbook -ToSharePoint
    ./Convert-Setup.ps1 -ToSharePoint -Workbook ./Deal-and-Dover-M365-Setup.xlsx
    ./Convert-Setup.ps1 -ToCsv -Workbook ~/Downloads/Deal-and-Dover-M365-Setup.xlsx
#>
[CmdletBinding()]
param(
    [switch]$ToWorkbook,
    [switch]$ToCsv,
    [switch]$ToSharePoint,
    [string]$SharePointGroup = 'Digital Support Team',
    [string]$SharePointFolder = 'M365 setup',
    [string]$Path = $PSScriptRoot,
    [string]$Workbook = (Join-Path $PSScriptRoot 'Deal-and-Dover-M365-Setup.xlsx'),
    [string]$OutDir,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
if ($ToWorkbook -and $ToCsv) { throw 'Give only one of -ToWorkbook or -ToCsv.' }
if ($ToCsv -and $ToSharePoint) { throw '-ToSharePoint uploads a workbook, so use it with -ToWorkbook or on its own, not with -ToCsv.' }
if (-not ($ToWorkbook -or $ToCsv -or $ToSharePoint)) { throw 'Give one of -ToWorkbook, -ToCsv or -ToSharePoint.' }
if (-not (Get-Module -ListAvailable ImportExcel)) { throw 'Install the ImportExcel module first: Install-Module ImportExcel -Scope CurrentUser' }
Import-Module ImportExcel

function Send-ToSharePoint {
    if (-not (Test-Path $Workbook)) { throw "Cannot find $Workbook" }
    if ((Get-Item $Workbook).Length -gt 4MB) { throw "$Workbook is over 4 MB, which is more than this script uploads. Upload it by hand in the browser." }
    $fileName = Split-Path $Workbook -Leaf
    Connect-MgGraph -Scopes 'Files.ReadWrite.All', 'Group.Read.All' -NoWelcome
    $g = Invoke-MgGraphRequest -Method GET -Uri ("https://graph.microsoft.com/v1.0/groups?`$filter=" + [uri]::EscapeDataString("displayName eq '$SharePointGroup'") + "&`$select=id")
    if (@($g.value).Count -ne 1) { throw "Expected one group called '$SharePointGroup', found $(@($g.value).Count)." }
    $driveId = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/groups/$($g.value[0].id)/drive?`$select=id").id
    $segments = @($SharePointFolder.Split('/') | Where-Object { $_ }) + $fileName
    $itemPath = ($segments | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/'
    $uri = "https://graph.microsoft.com/v1.0/drives/$driveId/root:/${itemPath}:"

    $exists = $true
    try { $null = Invoke-MgGraphRequest -Method GET -Uri "${uri}?`$select=id" }
    catch { if ("$($_.Exception.Message)" -match 'itemNotFound|NotFound|404') { $exists = $false } else { throw } }
    if ($exists -and -not $Force) { throw "'$fileName' is already in the '$SharePointFolder' folder of '$SharePointGroup'. Nobody's changes were touched. Add -Force to replace it (the old version stays in SharePoint's version history), or edit that copy instead." }

    $item = Invoke-MgGraphRequest -Method PUT -Uri "$uri/content" -InputFilePath $Workbook -ContentType 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    Write-Host "Uploaded '$fileName' to the '$SharePointFolder' folder of '$SharePointGroup'." -ForegroundColor Green
    if ($item.webUrl) { Write-Host "Open it: $($item.webUrl)" }
}

if ($ToSharePoint -and -not $ToWorkbook) { Send-ToSharePoint; return }

$sheets = [ordered]@{
    Users       = @{ File = 'users.csv';       Table = 'tblUsers' }
    Groups      = @{ File = 'groups.csv';      Table = 'tblGroups' }
    Memberships = @{ File = 'memberships.csv'; Table = 'tblMemberships' }
    Contacts    = @{ File = 'contacts.csv';    Table = 'tblContacts'; Optional = $true; Columns = @('Email', 'DisplayName', 'GroupName') }
    Guests      = @{ File = 'guests.csv';      Table = 'tblGuests'; Optional = $true; Columns = @('Email', 'DisplayName', 'GroupName', 'Status') }
}

if ($ToCsv) {
    if (-not (Test-Path $Workbook)) { throw "Cannot find $Workbook" }
    if (-not $OutDir) { $OutDir = Join-Path $PSScriptRoot ('from-workbook-' + (Get-Date -Format 'yyyyMMdd-HHmmss')) }
    $null = New-Item -ItemType Directory -Path $OutDir
    $present = @((Get-ExcelSheetInfo -Path $Workbook).Name)
    foreach ($name in $sheets.Keys) {
        if ($sheets[$name].Optional -and $present -notcontains $name) {
            $rows = @(); $cols = $sheets[$name].Columns
        }
        else {
            $rows = @(Import-Excel -Path $Workbook -WorksheetName $name | Where-Object {
                ($_.PSObject.Properties.Value | Where-Object { "$_".Trim() }) })
            $cols = (Import-Excel -Path $Workbook -WorksheetName $name -StartRow 1 -EndRow 1 -NoHeader).PSObject.Properties.Value
        }
        $out = foreach ($r in $rows) {
            $o = [ordered]@{}
            foreach ($c in $cols) { $o[$c] = "$($r.$c)".Trim() }
            [pscustomobject]$o
        }
        $target = Join-Path $OutDir $sheets[$name].File
        if ($out) { $out | Export-Csv -Path $target -NoTypeInformation -Encoding utf8BOM }
        else { ($cols | ForEach-Object { '"' + $_ + '"' }) -join ',' | Set-Content -Path $target -Encoding utf8BOM }
        Write-Host ("{0,-16} {1} row(s) -> {2}" -f $name, @($out).Count, $target)
    }
    Write-Host "Done. Check the CSVs in $OutDir, then copy them next to Sync-M365.ps1."
    return
}

# ---- CSVs to workbook
if ((Test-Path $Workbook) -and -not $Force) { throw "$Workbook already exists. Use -Force to replace it." }
if (Test-Path $Workbook) { Remove-Item $Workbook }

function Get-ColumnLetter { param([int]$Index) $s = ''; while ($Index -gt 0) { $m = ($Index - 1) % 26; $s = [char](65 + $m) + $s; $Index = [math]::Floor(($Index - $m - 1) / 26) }; $s }

$data = @{}
foreach ($name in $sheets.Keys) {
    $f = Join-Path $Path $sheets[$name].File
    if (Test-Path $f) {
        $data[$name] = @(Import-Csv $f -Encoding utf8)
        # remember the header, so a CSV with no rows still gets its columns
        $sheets[$name].Columns = @(((Get-Content $f -TotalCount 1) -replace '^\uFEFF', '') -split ',' | ForEach-Object { $_.Trim().Trim('"') })
    }
    elseif ($sheets[$name].Optional) { $data[$name] = @() }
    else { throw "Missing $f" }
}

$readme = @(
    [pscustomobject]@{ Rule = 'What this is';       Detail = 'The people, groups and memberships that Microsoft 365 is made to match. A script reads these sheets. Changing a row here changes the tenant the next time the script is run.' }
    [pscustomobject]@{ Rule = 'Who may edit';       Detail = 'Only the Digital Support Team. Anyone who can edit this file can change who has access to what.' }
    [pscustomobject]@{ Rule = 'Email addresses';    Detail = 'All lowercase. Dots between words, no hyphens (digital.support). Scout groups include the town (15th.dover). The script refuses to run if a capital letter appears.' }
    [pscustomobject]@{ Rule = 'Do not rename';      Detail = 'Do not change a group name or a sign-in name once it is in use. The script would treat it as a new group or person. Add a new row instead.' }
    [pscustomobject]@{ Rule = 'Positions';          Detail = 'A person holds a position by being a Member of that position group. To change the holder, delete one row in Memberships and add another.' }
    [pscustomobject]@{ Rule = 'Owners';             Detail = 'The only Owner of every group is the System Administration account. Do not make people Owners.' }
    [pscustomobject]@{ Rule = 'Leavers';            Detail = 'Set Status to Leaver on the Users sheet. Do not delete the row until the script has run.' }
    [pscustomobject]@{ Rule = 'Contacts';           Detail = 'People with personal email addresses who receive a distribution list. They are not given accounts. This sheet holds personal data: keep access restricted.' }
    [pscustomobject]@{ Rule = 'Guests';             Detail = 'People from other organisations who are invited as guests and added to a group. They are not given accounts here and are never removed by the sync. Run Invite-Guest.ps1 -FromSharePoint to invite them (it only allows addresses on approved domains). To take a guest out of a group, set Status to Remove and run it again; delete the row afterwards. This sheet holds personal data: keep access restricted.' }
    [pscustomobject]@{ Rule = 'After editing';      Detail = 'Download the workbook, run ./Convert-Setup.ps1 -ToCsv, check the CSVs, then run Sync-M365.ps1 as a dry run before -Apply.' }
)

$pkg = $readme | Export-Excel -Path $Workbook -WorksheetName 'Read me' -TableName 'tblReadMe' -TableStyle Medium2 -PassThru
$ws = $pkg.Workbook.Worksheets['Read me']; $ws.Column(1).Width = 20; $ws.Column(2).Width = 120
$ws.Cells['B2:B20'].Style.WrapText = $true

$widths = @{ UserPrincipalName = 44; DisplayName = 28; GroupName = 40; Alias = 28; Description = 60; Email = 40; PrimaryAddress = 36; ExtraAddresses = 44; RoleTitle = 40; Department = 30; ManagerUPN = 36 }

foreach ($name in $sheets.Keys) {
    $rows = $data[$name]
    if ($rows.Count -eq 0) {
        # an empty table still needs its header row, so write one blank row (ignored by -ToCsv)
        $blank = [ordered]@{}; foreach ($c in $sheets[$name].Columns) { $blank[$c] = '' }
        $rows = @([pscustomobject]$blank)
    }
    $pkg = $rows | Export-Excel -ExcelPackage $pkg -WorksheetName $name -TableName $sheets[$name].Table -TableStyle Medium2 -FreezeTopRow -NoNumberConversion * -PassThru
    $ws = $pkg.Workbook.Worksheets[$name]
    $cols = @($rows[0].PSObject.Properties.Name)
    for ($i = 1; $i -le $cols.Count; $i++) {
        $w = 16; if ($widths.ContainsKey($cols[$i - 1])) { $w = $widths[$cols[$i - 1]] }
        $ws.Column($i).Width = $w
    }
    $last = 1000
    $lower = @('UserPrincipalName', 'ManagerUPN', 'Alias', 'PrimaryAddress', 'ExtraAddresses')
    $yesno = @('Licence', 'CreateTeam', 'AllowExternalSenders', 'HideFromAddressBook', 'FollowInInbox', 'SendAsMembers', 'KeepAddress')
    $lists = @{
        Status     = 'Active,Leaver'
        Type       = 'M365,Security,Shared,DistributionList'
        Visibility = 'Public,Private'
        Role       = 'Owner,Member'
    }
    for ($i = 1; $i -le $cols.Count; $i++) {
        $col = $cols[$i - 1]; $L = Get-ColumnLetter $i; $range = "${L}2:${L}$last"
        if ($name -eq 'Guests' -and $col -eq 'Status') { Add-ExcelDataValidationRule -Worksheet $ws -Range $range -ValidationType List -ValueSet @('Active', 'Remove') -ShowErrorMessage -ErrorTitle 'Value' -ErrorBody 'Choose Active or Remove (blank means Active).' }
        elseif ($yesno -contains $col) { Add-ExcelDataValidationRule -Worksheet $ws -Range $range -ValidationType List -ValueSet @('yes', 'no') -ShowErrorMessage -ErrorTitle 'Value' -ErrorBody 'Choose yes or no.' }
        elseif ($lists.ContainsKey($col)) { Add-ExcelDataValidationRule -Worksheet $ws -Range $range -ValidationType List -ValueSet ($lists[$col] -split ',') -ShowErrorMessage -ErrorTitle 'Value' -ErrorBody "Choose one of: $($lists[$col])." }
        if ($name -in 'Memberships', 'Contacts', 'Guests' -and $col -eq 'GroupName') { Add-ExcelDataValidationRule -Worksheet $ws -Range $range -ValidationType List -Formula 'Groups!$A$2:$A$1000' -ShowErrorMessage -ErrorTitle 'Group' -ErrorBody 'Pick a group from the Groups sheet.' }
        if ($name -eq 'Memberships' -and $col -eq 'UserPrincipalName') { Add-ExcelDataValidationRule -Worksheet $ws -Range $range -ValidationType List -Formula 'Users!$A$2:$A$1000' -ShowErrorMessage -ErrorTitle 'Person' -ErrorBody 'Pick a person from the Users sheet.' }
        if ($lower -contains $col -and $name -ne 'Memberships') { Add-ExcelDataValidationRule -Worksheet $ws -Range $range -ValidationType Custom -Formula "EXACT(${L}2,LOWER(${L}2))" -ShowErrorMessage -ErrorTitle 'Lowercase only' -ErrorBody 'Email addresses must be all lowercase.' }
    }
}

$pkg.Workbook.Worksheets['Read me'].Select()
Close-ExcelPackage $pkg
Write-Host "Wrote $Workbook ($($sheets.Count) sheets plus a Read me)."
if ($ToSharePoint) { Send-ToSharePoint }
