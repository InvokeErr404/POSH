<#
.SYNOPSIS
    Compares Windows devices in Active Directory, Entra ID, and Intune for device cleanup audits.
 
.DESCRIPTION
    1. The script gets all Windows devices from:
         - Active Directory  (computer objects)
         - Entra ID          (device objects)
         - Intune            (managed devices)
    2. The script matches the same device across the sources:
         - AD objectGUID       = Entra deviceId           (hybrid-joined devices)
         - Entra deviceId      = Intune azureADDeviceId
         - Device name         (only for Intune records with no ID match)
    3. For each device, the script shows the last activity in each source,
       the most recent activity of all sources, a stale status, and recommendations.
    4. The script writes the result to a CSV report.
 
    Activity dates used:
      AD     : The later of lastLogonTimestamp and pwdLastSet.
               (lastLogonTimestamp can be up to 14 days old because of replication.
                Computers change their password every 30 days by default.)
      Entra  : approximateLastSignInDateTime
      Intune : lastSyncDateTime
 
.PARAMETER StaleDays
    Number of days without activity before a source is "stale". Default: 90.
 
.PARAMETER SearchBase
    Optional. AD OU to search. Default: the whole domain.
 
.PARAMETER Server
    Optional. AD domain controller or domain name.
 
.PARAMETER ExcludeServers
    Optional. Excludes Windows Server operating systems from all sources.
 
.PARAMETER SkipAD
    Optional. Does not read Active Directory (for example, on a computer without RSAT).
 
.PARAMETER OutputPath
    Path to the output CSV report.
 
.EXAMPLE
    .\Get-WindowsDeviceCleanupReport.ps1
 
.EXAMPLE
    .\Get-WindowsDeviceCleanupReport.ps1 -StaleDays 60 -ExcludeServers -SearchBase "OU=Workstations,DC=corp,DC=local"
 
.NOTES
    Requires: Microsoft.Graph.Authentication, ActiveDirectory module (RSAT)
    Scopes:   Device.Read.All, DeviceManagementManagedDevices.Read.All
    Run on a domain-joined computer with RSAT, or use -SkipAD.
    Dates are in local time. The script makes no changes.
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 3650)]
    [int]$StaleDays = 90,
 
    [string]$SearchBase,
 
    [string]$Server,
 
    [switch]$ExcludeServers,
 
    [switch]$SkipAD,
 
    [string]$OutputPath = ".\WindowsDeviceCleanup_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
)
 
$ErrorActionPreference = 'Stop'
$nowUtc   = (Get-Date).ToUniversalTime()
$emptyId  = '00000000-0000-0000-0000-000000000000'
 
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
    if ($d.Year -lt 1900) { return $null }
    if ($d.Kind -eq [DateTimeKind]::Unspecified) { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc) }
    $d.ToUniversalTime()
}
function Format-LocalDate {
    param($UtcDate)
    if ($UtcDate) { $UtcDate.ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { '' }
}
function Get-DaysSince {
    param($UtcDate)
    if ($UtcDate) { [int][math]::Floor(($nowUtc - $UtcDate).TotalDays) } else { $null }
}
function Get-Latest {
    param([object[]]$Dates)
    @($Dates | Where-Object { $_ }) | Sort-Object -Descending | Select-Object -First 1
}
function Get-JoinType {
    param([string]$TrustType)
    switch ($TrustType) {
        'AzureAd'   { 'Entra joined' }
        'ServerAd'  { 'Hybrid joined' }
        'Workplace' { 'Entra registered' }
        default     { $TrustType }
    }
}
function Test-IsServer { param([string]$Os) $Os -match 'server' }
 
# Active Directory
$adComputers = @()
if (-not $SkipAD) {
    if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
        Write-Host 'WARNING: The ActiveDirectory module is not installed. The report has no AD data. (Use -SkipAD to hide this warning.)' -ForegroundColor Yellow
        $SkipAD = $true
    }
    else {
        Import-Module ActiveDirectory
        Write-Host 'Getting AD computers...' -ForegroundColor Cyan
        $adArgs = @{
            Filter     = "OperatingSystem -like '*Windows*'"
            Properties = 'OperatingSystem', 'OperatingSystemVersion', 'LastLogonTimestamp', 'pwdLastSet',
                         'whenCreated', 'Enabled', 'DistinguishedName', 'objectGUID', 'Description', 'DNSHostName'
        }
        if ($SearchBase) { $adArgs.SearchBase = $SearchBase }
        if ($Server)     { $adArgs.Server     = $Server }
        $adComputers = @(Get-ADComputer @adArgs)
        if ($ExcludeServers) { $adComputers = @($adComputers | Where-Object { -not (Test-IsServer $_.OperatingSystem) }) }
        Write-Host "AD computers: $($adComputers.Count)" -ForegroundColor Cyan
    }
}
 
# Connect to Microsoft Graph
$requiredScopes = 'Device.Read.All', 'DeviceManagementManagedDevices.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}
 
# Entra ID
Write-Host 'Getting Entra devices...' -ForegroundColor Cyan
$entraSelect = 'id,deviceId,displayName,accountEnabled,approximateLastSignInDateTime,registrationDateTime,' +
               'trustType,operatingSystem,operatingSystemVersion,isManaged,isCompliant,onPremisesSyncEnabled,onPremisesLastSyncDateTime'
$entraDevices = @(Get-AllPages "https://graph.microsoft.com/v1.0/devices?`$select=$entraSelect&`$top=999" |
                  Where-Object { $_.operatingSystem -match 'windows' })
if ($ExcludeServers) { $entraDevices = @($entraDevices | Where-Object { -not (Test-IsServer "$($_.operatingSystem) $($_.operatingSystemVersion)") }) }
Write-Host "Entra Windows devices: $($entraDevices.Count)" -ForegroundColor Cyan
 
# Intune
Write-Host 'Getting Intune devices...' -ForegroundColor Cyan
$intuneSelect = 'id,deviceName,operatingSystem,osVersion,lastSyncDateTime,enrolledDateTime,azureADDeviceId,' +
                'serialNumber,complianceState,userPrincipalName,managedDeviceOwnerType,model,manufacturer'
$intuneDevices = @(Get-AllPages "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$filter=operatingSystem eq 'Windows'&`$select=$intuneSelect" |
                   Where-Object { $_.operatingSystem -match 'windows' })
# Note: Intune has no server flag. Servers are rarely enrolled in Intune, so -ExcludeServers does not filter Intune.
Write-Host "Intune Windows devices: $($intuneDevices.Count)" -ForegroundColor Cyan
 
# Match the devices
$records    = [System.Collections.Generic.List[object]]::new()
$byAdGuid   = @{}
$byEntraId  = @{}
 
function New-Record { [pscustomobject]@{ AD = $null; Entra = $null; Intune = [System.Collections.Generic.List[object]]::new(); Match = [System.Collections.Generic.List[string]]::new() } }
 
foreach ($c in $adComputers) {
    $r = New-Record; $r.AD = $c
    $records.Add($r)
    $byAdGuid[([string]$c.objectGUID).ToLowerInvariant()] = $r
}
 
foreach ($e in $entraDevices) {
    $did = ([string]$e.deviceId).ToLowerInvariant()
    if ($did -and $byAdGuid.ContainsKey($did) -and -not $byAdGuid[$did].Entra) {
        $r = $byAdGuid[$did]; $r.Entra = $e; $r.Match.Add('AD-Entra by ID')
    }
    else {
        $r = New-Record; $r.Entra = $e; $records.Add($r)
    }
    if ($did) { $byEntraId[$did] = $r }
}
 
$intuneNoMatch = [System.Collections.Generic.List[object]]::new()
foreach ($m in $intuneDevices) {
    $aid = ([string]$m.azureADDeviceId).ToLowerInvariant()
    if ($aid -and $aid -ne $emptyId -and $byEntraId.ContainsKey($aid)) {
        $r = $byEntraId[$aid]; $r.Intune.Add($m); if ($r.Match -notcontains 'Entra-Intune by ID') { $r.Match.Add('Entra-Intune by ID') }
    }
    elseif ($aid -and $aid -ne $emptyId -and $byAdGuid.ContainsKey($aid)) {
        $r = $byAdGuid[$aid]; $r.Intune.Add($m); if ($r.Match -notcontains 'AD-Intune by ID') { $r.Match.Add('AD-Intune by ID') }
    }
    else { $intuneNoMatch.Add($m) }
}
 
# Name fallback for Intune records with no ID match (only if exactly one record has the name and no Intune record)
function Get-RecordName {
    param($R)
    if ($R.AD) { return ([string]$R.AD.Name).ToUpperInvariant() }
    if ($R.Entra) { return ([string]$R.Entra.displayName).ToUpperInvariant() }
    if ($R.Intune.Count) { return ([string]$R.Intune[0].deviceName).ToUpperInvariant() }
    ''
}
$byName = @{}
foreach ($r in $records) {
    $n = Get-RecordName $r
    if (-not $byName.ContainsKey($n)) { $byName[$n] = [System.Collections.Generic.List[object]]::new() }
    $byName[$n].Add($r)
}
foreach ($m in $intuneNoMatch) {
    $n = ([string]$m.deviceName).ToUpperInvariant()
    $cands = @(if ($byName.ContainsKey($n)) { $byName[$n] | Where-Object { $_.Intune.Count -eq 0 } })
    if ($cands.Count -eq 1) {
        $cands[0].Intune.Add($m); $cands[0].Match.Add('Intune by name')
    }
    else {
        $r = New-Record; $r.Intune.Add($m); $records.Add($r)
        if (-not $byName.ContainsKey($n)) { $byName[$n] = [System.Collections.Generic.List[object]]::new() }
        $byName[$n].Add($r)
    }
}
 
# Build report
Write-Host "Building the report for $($records.Count) devices..." -ForegroundColor Cyan
$report = foreach ($r in $records) {
    $ad = $r.AD
    $e  = $r.Entra
    $im = $r.Intune | Sort-Object { ConvertTo-UtcDate $_.lastSyncDateTime } -Descending | Select-Object -First 1
 
    # Activity per source
    $adLogonUtc = if ($ad -and $ad.LastLogonTimestamp) { [datetime]::FromFileTimeUtc([int64]$ad.LastLogonTimestamp) } else { $null }
    $adPwdUtc   = if ($ad -and $ad.pwdLastSet -and [int64]$ad.pwdLastSet -gt 0) { [datetime]::FromFileTimeUtc([int64]$ad.pwdLastSet) } else { $null }
    $adUtc      = Get-Latest @($adLogonUtc, $adPwdUtc)
    $entraUtc   = if ($e)  { ConvertTo-UtcDate $e.approximateLastSignInDateTime } else { $null }
    $intuneUtc  = if ($im) { ConvertTo-UtcDate $im.lastSyncDateTime } else { $null }
 
    $adDays     = Get-DaysSince $adUtc
    $entraDays  = Get-DaysSince $entraUtc
    $intuneDays = Get-DaysSince $intuneUtc
 
    $allDates = @()
    if ($adUtc)     { $allDates += [pscustomobject]@{ D = $adUtc;     S = 'AD' } }
    if ($entraUtc)  { $allDates += [pscustomobject]@{ D = $entraUtc;  S = 'Entra' } }
    if ($intuneUtc) { $allDates += [pscustomobject]@{ D = $intuneUtc; S = 'Intune' } }
    $latest   = $allDates | Sort-Object D -Descending | Select-Object -First 1
    $lastDays = if ($latest) { Get-DaysSince $latest.D } else { $null }
 
    # Stale per source (present and stale, or present with no activity)
    $staleSrc = @()
    if ($ad -and ($null -eq $adDays     -or $adDays     -gt $StaleDays)) { $staleSrc += 'AD' }
    if ($e  -and ($null -eq $entraDays  -or $entraDays  -gt $StaleDays)) { $staleSrc += 'Entra' }
    if ($im -and ($null -eq $intuneDays -or $intuneDays -gt $StaleDays)) { $staleSrc += 'Intune' }
    $presentCount = @($ad, $e, $im | Where-Object { $_ }).Count
 
    $status = if (-not $latest)                     { 'No activity recorded' }
              elseif ($lastDays -gt $StaleDays)     { 'Stale' }
              elseif ($staleSrc.Count)              { 'Partially stale' }
              else                                  { 'Active' }
 
    # Recommendations
    $rec = [System.Collections.Generic.List[string]]::new()
    $joinType = if ($e) { Get-JoinType $e.trustType } else { '' }
    if ($status -eq 'Stale') {
        $rec.Add("No activity in any source for $lastDays days: disable, then delete after the hold period")
    }
    elseif ($status -eq 'No activity recorded') {
        $rec.Add('No activity recorded in any source: review, then delete')
    }
    else {
        foreach ($s in $staleSrc) { $rec.Add("$s object is stale but the device is active in another source: review $s object") }
    }
    if ($e -and $e.trustType -eq 'ServerAd' -and -not $ad -and -not $SkipAD) {
        $rec.Add('Hybrid-joined Entra object has no AD computer (deleted on-premises or out of sync scope)')
    }
    if ($ad -and -not $e -and $status -ne 'Stale') {
        $rec.Add('AD computer has no Entra object (not hybrid joined or not in sync scope)')
    }
    if ($im -and -not $e) { $rec.Add('Intune record has no Entra object: retire or delete in Intune') }
    if ($e -and -not $im -and $e.trustType -in 'AzureAd', 'ServerAd' -and $status -eq 'Active') { $rec.Add('Not managed by Intune') }
    if ($e -and $e.trustType -eq 'Workplace') { $rec.Add('Entra registered Windows device: often a duplicate of a joined device') }
    if ($r.Intune.Count -gt 1) { $rec.Add("$($r.Intune.Count) Intune records for this device: remove the older records") }
    if ($ad -and -not $ad.Enabled -and $status -ne 'Stale') { $rec.Add('AD computer is disabled but has recent activity in another source') }
 
    $name = if ($ad) { $ad.Name } elseif ($e) { $e.displayName } elseif ($im) { $im.deviceName } else { '' }
    $sameName = if ($byName.ContainsKey(([string]$name).ToUpperInvariant())) { $byName[([string]$name).ToUpperInvariant()].Count } else { 1 }
    if ($sameName -gt 1) { $rec.Add("Name is on $sameName records: check for duplicates") }
 
    $os = if ($ad) { $ad.OperatingSystem } elseif ($im) { "Windows $($im.osVersion)" } elseif ($e) { "Windows $($e.operatingSystemVersion)" } else { '' }
 
    [pscustomobject][ordered]@{
        DeviceName          = $name
        Status              = $status
        DaysSinceActivity   = $lastDays
        LastActivity        = if ($latest) { Format-LocalDate $latest.D } else { '' }
        LastActivitySource  = if ($latest) { $latest.S } else { '' }
        StaleSources        = $staleSrc -join ', '
        InAD                = [bool]$ad
        InEntra             = [bool]$e
        InIntune            = [bool]$im
        Sources             = $presentCount
        MatchMethod         = $r.Match -join ', '
        OS                  = $os
        AD_Enabled          = if ($ad) { $ad.Enabled } else { '' }
        AD_LastLogon        = Format-LocalDate $adLogonUtc
        AD_PwdLastSet       = Format-LocalDate $adPwdUtc
        AD_DaysSince        = $adDays
        AD_Created          = if ($ad -and $ad.whenCreated) { Format-LocalDate (ConvertTo-UtcDate $ad.whenCreated) } else { '' }
        AD_OU               = if ($ad) { ($ad.DistinguishedName -replace '^CN=[^,]+,', '') } else { '' }
        AD_Description      = if ($ad) { $ad.Description } else { '' }
        Entra_Enabled       = if ($e) { $e.accountEnabled } else { '' }
        Entra_JoinType      = $joinType
        Entra_LastActivity  = Format-LocalDate $entraUtc
        Entra_DaysSince     = $entraDays
        Entra_Registered    = if ($e) { Format-LocalDate (ConvertTo-UtcDate $e.registrationDateTime) } else { '' }
        Entra_Compliant     = if ($e) { $e.isCompliant } else { '' }
        Intune_LastSync     = Format-LocalDate $intuneUtc
        Intune_DaysSince    = $intuneDays
        Intune_Enrolled     = if ($im) { Format-LocalDate (ConvertTo-UtcDate $im.enrolledDateTime) } else { '' }
        Intune_Compliance   = if ($im) { $im.complianceState } else { '' }
        Intune_PrimaryUser  = if ($im) { $im.userPrincipalName } else { '' }
        Intune_Ownership    = if ($im) { $im.managedDeviceOwnerType } else { '' }
        SerialNumber        = if ($im) { $im.serialNumber } else { '' }
        Model               = if ($im) { "$($im.manufacturer) $($im.model)".Trim() } else { '' }
        Recommendation      = $rec -join ' | '
        AD_ObjectGUID       = if ($ad) { [string]$ad.objectGUID } else { '' }
        Entra_DeviceId      = if ($e) { $e.deviceId } else { '' }
        Entra_ObjectId      = if ($e) { $e.id } else { '' }
        Intune_DeviceId     = if ($im) { $im.id } else { '' }
    }
}
 
# Export and show a summary
$report | Sort-Object @{ e = { switch ($_.Status) { 'Stale' { 0 } 'No activity recorded' { 1 } 'Partially stale' { 2 } default { 3 } } } },
                      @{ e = { if ($null -eq $_.DaysSinceActivity) { [int]::MaxValue } else { $_.DaysSinceActivity } }; Descending = $true },
                      DeviceName |
    Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
 
Write-Host "`nReport written to: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green
 
Write-Host "`nStatus (stale after $StaleDays days):" -ForegroundColor Cyan
$report | Group-Object Status | Select-Object Name, Count | Sort-Object Name |
    Format-Table -AutoSize | Out-String | Write-Host
 
Write-Host 'Source presence:' -ForegroundColor Cyan
$report | Group-Object { "AD=$(if ($_.InAD) { 'Y' } else { '-' })  Entra=$(if ($_.InEntra) { 'Y' } else { '-' })  Intune=$(if ($_.InIntune) { 'Y' } else { '-' })" } |
    Select-Object @{ n = 'Presence'; e = { $_.Name } }, Count | Sort-Object Presence -Descending |
    Format-Table -AutoSize | Out-String | Write-Host
 
if ($SkipAD) { Write-Host 'NOTE: AD data is not in this report.' -ForegroundColor Yellow }