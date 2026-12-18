<#
.SYNOPSIS
    Reports all Windows Autopilot devices and the best available date that each device was added.
 
.DESCRIPTION
    The Autopilot device object in Graph has NO "imported" or "created" date.
    Thus, the script collects the date from three sources and shows all of them:
 
      1. Intune audit log    - The first Autopilot event for the device (import, upload,
                               OEM/partner registration). Most accurate. Intune keeps
                               audit data for approximately one year only.
      2. Entra device object - Autopilot registration creates an Entra device object.
                               Its registration date is usually near the import date.
                               After the device joins, this date can change to the join date.
      3. Profile assigned    - The date Intune assigned the Autopilot deployment profile.
                               This occurs after the import (usually minutes to hours).
 
    The "AddedDate" column shows the earliest of these dates. "AddedDateSource" shows the source.
 
.PARAMETER AuditDays
    Number of days of Intune audit log to read. Default: 365. Maximum: 365.
 
.PARAMETER SkipAudit
    Optional. Does not read the audit log. The script runs faster.
 
.PARAMETER GroupTag
    Optional. Includes only devices with this group tag.
 
.PARAMETER OutputPath
    Path to the output CSV report.
 
.EXAMPLE
    .\Get-AutopilotDeviceReport.ps1
 
.EXAMPLE
    .\Get-AutopilotDeviceReport.ps1 -GroupTag "Corp-Laptop" -OutputPath .\autopilot.csv
 
.NOTES
    Requires: Microsoft.Graph.Authentication only (the script uses Invoke-MgGraphRequest).
    Scopes:   DeviceManagementServiceConfig.Read.All, Device.Read.All
    Role:     Intune Administrator, or Intune read-only role, plus Global Reader (minimum)
    Dates are in local time.
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 365)]
    [int]$AuditDays = 365,
 
    [switch]$SkipAudit,
 
    [string]$GroupTag,
 
    [string]$OutputPath = ".\AutopilotDevices_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
)
 
$ErrorActionPreference = 'Stop'
 
# Connect to Microsoft Graph
$requiredScopes = 'DeviceManagementServiceConfig.Read.All', 'Device.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}
 
# Helper functions
function Get-AllPages {
    param([string]$Uri)
    $list = [System.Collections.Generic.List[object]]::new()
    while ($Uri) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        foreach ($v in @($resp.value)) { if ($null -ne $v) { $list.Add($v) } }
        $Uri = $resp.'@odata.nextLink'
    }
    $list
}
function ConvertTo-UtcDate {
    param($Value)
    if (-not $Value) { return $null }
    $d = if ($Value -is [datetime]) { $Value } else { [datetime]::Parse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind) }
    if ($d.Year -lt 1900) { return $null }   # 0001-01-01 means "never"
    if ($d.Kind -eq [DateTimeKind]::Unspecified) { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc) }
    $d.ToUniversalTime()
}
function Format-LocalDate {
    param($UtcDate)
    if ($UtcDate) { $UtcDate.ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { '' }
}
 
# Get autopilot devices
Write-Host 'Getting Autopilot devices...' -ForegroundColor Cyan
$apDevices = @(Get-AllPages 'https://graph.microsoft.com/beta/deviceManagement/windowsAutopilotDeviceIdentities')
if ($GroupTag) { $apDevices = @($apDevices | Where-Object { $_.groupTag -eq $GroupTag }) }
if ($apDevices.Count -eq 0) { throw 'No Autopilot devices found.' }
Write-Host "Autopilot devices: $($apDevices.Count)" -ForegroundColor Cyan
 
# Indexes for audit match
$apById     = @{}
$apBySerial = @{}
foreach ($ap in $apDevices) {
    $apById[[string]$ap.id] = $ap
    if ($ap.serialNumber) { $apBySerial[([string]$ap.serialNumber).Trim().ToUpperInvariant()] = $ap }
}
 
# Get Entra devices
Write-Host 'Getting Entra device objects...' -ForegroundColor Cyan
$entraByDeviceId = @{}
foreach ($d in Get-AllPages 'https://graph.microsoft.com/v1.0/devices?$select=id,deviceId,displayName,registrationDateTime,approximateLastSignInDateTime,trustType&$top=999') {
    if ($d.deviceId) { $entraByDeviceId[[string]$d.deviceId] = $d }
}
 
# Read Intune audit log
$firstEvent = @{}   # earliest event
$lastEvent  = @{}   # latest event
if (-not $SkipAudit) {
    $since = (Get-Date).ToUniversalTime().AddDays(-$AuditDays).ToString('yyyy-MM-ddTHH:mm:ssZ')
    Write-Host "Reading the Intune audit log since $since (this can take some minutes)..." -ForegroundColor Cyan
    try {
        $events = Get-AllPages "https://graph.microsoft.com/v1.0/deviceManagement/auditEvents?`$filter=activityDateTime ge $since"
        $apEvents = @($events | Where-Object {
            ("$($_.activityType) $($_.activity) $($_.displayName) $(@($_.resources | ForEach-Object { $_.type }) -join ' ')") -match 'autopilot'
        })
        Write-Host "Audit events read: $(@($events).Count) | Autopilot events: $($apEvents.Count)" -ForegroundColor Cyan
 
        foreach ($ev in $apEvents) {
            $evUtc = ConvertTo-UtcDate $ev.activityDateTime
            $hits  = @{}
            foreach ($res in @($ev.resources)) {
                if ($res.resourceId -and $apById.ContainsKey([string]$res.resourceId)) { $hits[[string]$res.resourceId] = $true }
                $vals = @($res.displayName) + @($res.modifiedProperties | ForEach-Object { $_.newValue; $_.oldValue })
                foreach ($v in $vals) {
                    if (-not $v) { continue }
                    $k = ([string]$v).Trim('"', ' ').ToUpperInvariant()
                    if ($apBySerial.ContainsKey($k)) { $hits[[string]$apBySerial[$k].id] = $true }
                }
            }
            $actor = if ($ev.actor.userPrincipalName) { $ev.actor.userPrincipalName }
                     elseif ($ev.actor.applicationDisplayName) { $ev.actor.applicationDisplayName }
                     else { '' }
            $info = [pscustomobject]@{ Utc = $evUtc; Activity = "$($ev.activityType)"; Actor = $actor }
            foreach ($id in $hits.Keys) {
                if (-not $firstEvent.ContainsKey($id) -or $evUtc -lt $firstEvent[$id].Utc) { $firstEvent[$id] = $info }
                if (-not $lastEvent.ContainsKey($id)  -or $evUtc -gt $lastEvent[$id].Utc)  { $lastEvent[$id]  = $info }
            }
        }
    }
    catch {
        Write-Host "WARNING: Cannot read the Intune audit log: $($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host '         The report uses the Entra and profile dates only.' -ForegroundColor Yellow
    }
}
 
# Build report
$report = foreach ($ap in $apDevices) {
    $id      = [string]$ap.id
    $aadId   = if ($ap.azureActiveDirectoryDeviceId) { [string]$ap.azureActiveDirectoryDeviceId } else { [string]$ap.azureAdDeviceId }
    $entra   = if ($aadId) { $entraByDeviceId[$aadId] } else { $null }
 
    $auditUtc   = if ($firstEvent.ContainsKey($id)) { $firstEvent[$id].Utc } else { $null }
    $entraUtc   = if ($entra) { ConvertTo-UtcDate $entra.registrationDateTime } else { $null }
    $profileUtc = ConvertTo-UtcDate $ap.deploymentProfileAssignedDateTime
 
    # Earliest available date
    $cands = @()
    if ($auditUtc)   { $cands += [pscustomobject]@{ D = $auditUtc;   S = 'Audit log' } }
    if ($entraUtc)   { $cands += [pscustomobject]@{ D = $entraUtc;   S = 'Entra object' } }
    if ($profileUtc) { $cands += [pscustomobject]@{ D = $profileUtc; S = 'Profile assigned' } }
    $best = $cands | Sort-Object D | Select-Object -First 1
 
    $notes = @()
    if (-not $auditUtc -and -not $SkipAudit) { $notes += "No Autopilot audit event in the last $AuditDays days." }
    if (-not $entra) { $notes += 'No Entra device object found.' }
 
    [pscustomobject][ordered]@{
        SerialNumber          = $ap.serialNumber
        Manufacturer          = $ap.manufacturer
        Model                 = $ap.model
        GroupTag              = $ap.groupTag
        PurchaseOrder         = $ap.purchaseOrderIdentifier
        AddedDate             = if ($best) { Format-LocalDate $best.D } else { '' }
        AddedDateSource       = if ($best) { $best.S } else { 'Unknown' }
        AuditFirstEvent       = Format-LocalDate $auditUtc
        AuditFirstActivity    = if ($firstEvent.ContainsKey($id)) { $firstEvent[$id].Activity } else { '' }
        AuditFirstActor       = if ($firstEvent.ContainsKey($id)) { $firstEvent[$id].Actor } else { '' }
        AuditLastEvent        = if ($lastEvent.ContainsKey($id)) { Format-LocalDate $lastEvent[$id].Utc } else { '' }
        EntraObjectRegistered = Format-LocalDate $entraUtc
        ProfileAssigned       = Format-LocalDate $profileUtc
        ProfileStatus         = $ap.deploymentProfileAssignmentStatus
        EnrollmentState       = $ap.enrollmentState
        LastContacted         = Format-LocalDate (ConvertTo-UtcDate $ap.lastContactedDateTime)
        EntraDeviceName       = if ($entra) { $entra.displayName } else { '' }
        EntraLastActivity     = if ($entra) { Format-LocalDate (ConvertTo-UtcDate $entra.approximateLastSignInDateTime) } else { '' }
        AssignedUser          = $ap.userPrincipalName
        AutopilotId           = $id
        EntraDeviceId         = $aadId
        IntuneDeviceId        = if ($ap.managedDeviceId -and $ap.managedDeviceId -ne '00000000-0000-0000-0000-000000000000') { $ap.managedDeviceId } else { '' }
        Notes                 = $notes -join ' '
    }
}
 
# Export and show a summary
$report | Sort-Object { if ($_.AddedDate) { $_.AddedDate } else { '9999' } } |
    Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
 
Write-Host "`nReport written to: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green
 
Write-Host "`nAdded date source:" -ForegroundColor Cyan
$report | Group-Object AddedDateSource | Select-Object Name, Count | Sort-Object Name |
    Format-Table -AutoSize | Out-String | Write-Host
 
Write-Host 'Devices added by month:' -ForegroundColor Cyan
$report | Where-Object AddedDate | Group-Object { $_.AddedDate.Substring(0, 7) } |
    Select-Object @{n = 'Month'; e = { $_.Name } }, Count | Sort-Object Month |
    Format-Table -AutoSize | Out-String | Write-Host
 
Write-Host 'Enrollment state:' -ForegroundColor Cyan
$report | Group-Object EnrollmentState | Select-Object Name, Count | Sort-Object Name |
    Format-Table -AutoSize | Out-String | Write-Host