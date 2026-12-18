<#
.SYNOPSIS
    Resets the External Access and Teams Meeting policies to Global (org-wide default)
    for users in CSV file.

.DESCRIPTION
    For each user, the script runs:
        Grant-CsExternalAccessPolicy -Identity <user> -PolicyName $null
        Grant-CsTeamsMeetingPolicy   -Identity <user> -PolicyName $null
    It records the previous policies and the result for each user in a CSV report.

.PARAMETER CsvPath
    CSV file with the user email addresses (UPNs).

.PARAMETER EmailColumn
    Column with the email addresses. Default: Email. Alias: -ColumnName

.PARAMETER WhatIf
    Shows the current policies only. Makes no changes.

.PARAMETER OutputPath
    Path to the result CSV.

.EXAMPLE
    .\Reset-TeamsPolicies.ps1 -CsvPath .\users.csv -EmailColumn "User principal name" -WhatIf

.EXAMPLE
    .\Reset-TeamsPolicies.ps1 -CsvPath .\users.csv -EmailColumn "User principal name"

.NOTES
    Module: MicrosoftTeams. Role: Teams Administrator.
    Run in a NEW PowerShell window (no Graph or Exchange modules loaded).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ -PathType Leaf })]
    [string]$CsvPath,

    [Alias('ColumnName')]
    [string]$EmailColumn = 'Email',

    [switch]$WhatIf,

    [string]$OutputPath = ".\ResetTeamsPolicies_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
)

$ErrorActionPreference = 'Stop'

# Read the CSV
$rows = @(Import-Csv -Path $CsvPath)
if ($rows.Count -eq 0) { throw "The CSV file is empty: $CsvPath" }
if ($rows[0].PSObject.Properties.Name -notcontains $EmailColumn) {
    throw "Column '$EmailColumn' is not in the CSV. Columns found: $($rows[0].PSObject.Properties.Name -join ', ')"
}
$emails = @($rows | ForEach-Object { "$($_.$EmailColumn)".Trim() } | Where-Object { $_ } | Sort-Object -Unique)
Write-Host "Users in CSV: $($emails.Count)" -ForegroundColor Cyan

# Connect
$conflict = @(Get-Module Microsoft.Graph*, ExchangeOnlineManagement, PnP.PowerShell | Select-Object -ExpandProperty Name -Unique)
if ($conflict.Count) {
    Write-Host "WARNING: $($conflict -join ', ') loaded in this session. Connect-MicrosoftTeams can fail. Use a NEW PowerShell window." -ForegroundColor Yellow
}
Import-Module MicrosoftTeams
try { $null = Get-CsTenant -ErrorAction Stop } catch { Connect-MicrosoftTeams | Out-Null }

function Get-PolicyName {
    param($Value)
    if ($Value -and $Value.PSObject.Properties['Name']) { $Value = $Value.Name }
    $v = ([string]$Value) -replace '^Tag:', ''
    if ($v) { $v } else { 'Global' }
}

# Reset
$i = 0
$results = foreach ($e in $emails) {
    $i++
    Write-Progress -Activity 'Resetting Teams policies' -Status "$i of $($emails.Count) $e" -PercentComplete (($i / $emails.Count) * 100)

    $r = [ordered]@{
        User                   = $e
        PreviousExternalAccess = ''
        PreviousMeetingPolicy  = ''
        ExternalAccessResult   = ''
        MeetingPolicyResult    = ''
    }

    try {
        $u = Get-CsOnlineUser -Identity $e -ErrorAction Stop
        $r.PreviousExternalAccess = Get-PolicyName $u.ExternalAccessPolicy
        $r.PreviousMeetingPolicy  = Get-PolicyName $u.TeamsMeetingPolicy
    }
    catch {
        $r.ExternalAccessResult = $r.MeetingPolicyResult = "User not found: $($_.Exception.Message)"
        [pscustomobject]$r
        continue
    }

    if ($WhatIf) {
        $r.ExternalAccessResult = $r.MeetingPolicyResult = 'WhatIf (no change)'
        [pscustomobject]$r
        continue
    }

    if ($r.PreviousExternalAccess -eq 'Global') { $r.ExternalAccessResult = 'Already Global' }
    else {
        try   { Grant-CsExternalAccessPolicy -Identity $e -PolicyName $null -ErrorAction Stop; $r.ExternalAccessResult = 'Reset to Global' }
        catch { $r.ExternalAccessResult = "ERROR: $($_.Exception.Message)" }
    }

    if ($r.PreviousMeetingPolicy -eq 'Global') { $r.MeetingPolicyResult = 'Already Global' }
    else {
        try   { Grant-CsTeamsMeetingPolicy -Identity $e -PolicyName $null -ErrorAction Stop; $r.MeetingPolicyResult = 'Reset to Global' }
        catch { $r.MeetingPolicyResult = "ERROR: $($_.Exception.Message)" }
    }

    [pscustomobject]$r
}
Write-Progress -Activity 'Resetting Teams policies' -Completed

# Report
$results | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
Write-Host "`nReport: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green

Write-Host "`nExternal Access policy:" -ForegroundColor Cyan
$results | Group-Object ExternalAccessResult | ForEach-Object { Write-Host ("  {0,-40} {1,6}" -f $_.Name, $_.Count) }
Write-Host "`nTeams Meeting policy:" -ForegroundColor Cyan
$results | Group-Object MeetingPolicyResult | ForEach-Object { Write-Host ("  {0,-40} {1,6}" -f $_.Name, $_.Count) }

$errors = @($results | Where-Object { $_.ExternalAccessResult -like 'ERROR*' -or $_.MeetingPolicyResult -like 'ERROR*' -or $_.ExternalAccessResult -like 'User not found*' })
if ($errors.Count) { Write-Host "`n$($errors.Count) user(s) had errors. See the report." -ForegroundColor Yellow }
if (-not $WhatIf) { Write-Host "`nNote: Teams can take up to 24 hours to apply the change." }