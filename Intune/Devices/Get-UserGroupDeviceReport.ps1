<#
.SYNOPSIS
    Reports devices registered to each user in an Entra ID group (Windows and Apple by default).
 
.DESCRIPTION
    1. Connects to Microsoft Graph.
    2. Finds the group by name or object ID. If more than one group
       has the name, the script shows a menu.
    3. The script gets all members of the group (nested groups included,
       unless you use -DirectMembersOnly).
    4. For each user, gets devices from:
         - Entra ID: devices where the user is the registered user or the owner.
         - Intune:   managed devices where the user is the primary user.
       The script will merges a device found in both sources into one row.
    5. The script filters the devices by platform and creates a CSV report.
       Users with no devices get a row with "No devices".
 
.PARAMETER Group
    Group display name or object ID.
 
.PARAMETER Platform
    Platforms to include. Default: Windows, macOS, iOS (Windows and Apple).
    Values: Windows, macOS, iOS, Android, Linux, Other, All.
 
.PARAMETER Source
    Device source. Entra, Intune, or Both. Default: Both.
 
.PARAMETER DirectMembersOnly
    Optional. Includes only direct members. By default, members of nested groups are included.
 
.PARAMETER OutputPath
    Path to the output CSV report.
 
.EXAMPLE
    .\Get-GroupUserDeviceReport.ps1 -Group "Group-Name"
 
.EXAMPLE
    .\Get-GroupUserDeviceReport.ps1 -Group 1a2b3c4d-0000-0000-0000-000000000000 -Platform macOS, iOS -OutputPath .\apple.csv
 
.NOTES
    Requires: Microsoft.Graph.Authentication, Microsoft.Graph.Groups,
              Microsoft.Graph.Users, Microsoft.Graph.DeviceManagement
    Scopes:   GroupMember.Read.All, User.Read.All, Device.Read.All,
              DeviceManagementManagedDevices.Read.All (for Intune)
    Hybrid-joined Windows devices often have no registered owner in Entra ID.
    Use -Source Both or -Source Intune to find them through Intunes primary user.
    Dates are in local time.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$Group,
 
    [ValidateSet('Windows', 'macOS', 'iOS', 'Android', 'Linux', 'Other', 'All')]
    [string[]]$Platform = @('Windows', 'macOS', 'iOS'),
 
    [ValidateSet('Entra', 'Intune', 'Both')]
    [string]$Source = 'Both',
 
    [switch]$DirectMembersOnly,
 
    [string]$OutputPath = ".\GroupUserDevices_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
)
 
$ErrorActionPreference = 'Stop'
$useEntra  = $Source -in 'Entra', 'Both'
$useIntune = $Source -in 'Intune', 'Both'
 
# Connect to Microsoft Graph
$requiredScopes = @('GroupMember.Read.All', 'User.Read.All', 'Device.Read.All')
if ($useIntune) { $requiredScopes += 'DeviceManagementManagedDevices.Read.All' }
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}
 
# Helper functions
function Get-PlatformName {
    param([string]$Os)
    switch -Regex ($Os) {
        '^\s*$'                   { 'Other'; break }
        'windows'                 { 'Windows'; break }
        'mac'                     { 'macOS'; break }           # macOS, MacMDM, Mac OS X
        'ios|ipad|iphone'         { 'iOS'; break }             # iOS, iPadOS, IPhone, IPad
        'android'                 { 'Android'; break }
        'linux|ubuntu|rhel'       { 'Linux'; break }
        default                   { 'Other' }
    }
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
function Format-LocalDate {
    param($Value)
    if (-not $Value) { return '' }
    $d = [datetime]$Value
    if ($d.Year -lt 1900) { return '' }   # 0001-01-01 means "never"
    if ($d.Kind -eq [DateTimeKind]::Unspecified) { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc) }
    $d.ToLocalTime().ToString('yyyy-MM-dd HH:mm')
}
function Get-Prop {
    # Reads properties from a directoryObject (AdditionalProperties) or a typed object.
    param($Obj, [string]$Name)
    if ($null -eq $Obj) { return $null }
    if ($Obj.AdditionalProperties -and $Obj.AdditionalProperties.ContainsKey($Name)) { return $Obj.AdditionalProperties[$Name] }
    $p = $Obj.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    $null
}
 
# Find the group
if ($Group -match '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
    $grp = Get-MgGroup -GroupId $Group -Property id, displayName
}
else {
    $safe    = $Group.Replace("'", "''")
    $matches2 = @(Get-MgGroup -Filter "displayName eq '$safe'" -Property id, displayName, description -All)
    if ($matches2.Count -eq 0) { throw "No group has the name '$Group'." }
    if ($matches2.Count -eq 1) { $grp = $matches2[0] }
    else {
        Write-Host "`n$($matches2.Count) groups have the name '$Group':`n" -ForegroundColor Yellow
        for ($n = 0; $n -lt $matches2.Count; $n++) {
            Write-Host ("  {0,2}. {1}  ({2})  {3}" -f ($n + 1), $matches2[$n].DisplayName, $matches2[$n].Id, $matches2[$n].Description)
        }
        while ($true) {
            $a = (Read-Host "`nType the number of the group (Q to quit)").Trim()
            if ($a -match '^[Qq]$') { Write-Host 'Stopped by the user.'; exit 0 }
            if ($a -match '^\d+$' -and [int]$a -ge 1 -and [int]$a -le $matches2.Count) { $grp = $matches2[[int]$a - 1]; break }
            Write-Host "Not a valid selection: $a. Try again." -ForegroundColor Yellow
        }
    }
}
Write-Host "`nGroup: $($grp.DisplayName) ($($grp.Id))" -ForegroundColor Cyan
 
# Get the user members
$members = if ($DirectMembersOnly) { Get-MgGroupMember -GroupId $grp.Id -All }
           else                    { Get-MgGroupTransitiveMember -GroupId $grp.Id -All }
$users = @($members | Where-Object { (Get-Prop $_ '@odata.type') -eq '#microsoft.graph.user' } |
           Sort-Object Id -Unique)
if ($users.Count -eq 0) { throw "The group '$($grp.DisplayName)' has no user members." }
Write-Host "User members: $($users.Count) | Platforms: $($Platform -join ', ') | Source: $Source" -ForegroundColor Cyan
 
# Get the Intune devices (one call for the tenant)
$intuneByUser     = @{}   # userId          -> list of managed devices
$intuneByEntraId  = @{}   # azureADDeviceId -> managed device
if ($useIntune) {
    Write-Host 'Getting Intune managed devices...' -ForegroundColor Cyan
    try {
        $intuneProps = 'id', 'deviceName', 'operatingSystem', 'osVersion', 'manufacturer', 'model',
                       'serialNumber', 'complianceState', 'lastSyncDateTime', 'enrolledDateTime',
                       'managedDeviceOwnerType', 'azureADDeviceId', 'userId', 'userPrincipalName',
                       'managementAgent', 'joinType'
        $allManaged = @(Get-MgDeviceManagementManagedDevice -All -Property $intuneProps)
        foreach ($md in $allManaged) {
            if ($md.UserId) {
                if (-not $intuneByUser.ContainsKey($md.UserId)) { $intuneByUser[$md.UserId] = [System.Collections.Generic.List[object]]::new() }
                $intuneByUser[$md.UserId].Add($md)
            }
            if ($md.AzureAdDeviceId -and $md.AzureAdDeviceId -ne '00000000-0000-0000-0000-000000000000') {
                $intuneByEntraId[[string]$md.AzureAdDeviceId] = $md
            }
        }
        Write-Host "Intune managed devices in tenant: $($allManaged.Count)" -ForegroundColor Cyan
    }
    catch {
        Write-Host "WARNING: Cannot read Intune devices: $($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host '         The report uses Entra ID devices only.' -ForegroundColor Yellow
        $useIntune = $false
        $useEntra  = $true
    }
}
 
# Build the report
$userProps = 'id', 'displayName', 'userPrincipalName', 'accountEnabled'
$total  = $users.Count
$i      = 0
 
$report = foreach ($m in $users) {
    $i++
    $upnHint = Get-Prop $m 'userPrincipalName'
    Write-Progress -Activity 'Checking users' -Status "$i of $total $upnHint" -PercentComplete (($i / $total) * 100)
 
    try { $u = Get-MgUser -UserId $m.Id -Property $userProps }
    catch {
        [pscustomobject]@{ Group = $grp.DisplayName; UserPrincipalName = $upnHint; DeviceName = ''; Notes = "User lookup error: $($_.Exception.Message)" }
        continue
    }
    $acct = if ($u.AccountEnabled) { 'Enabled' } else { 'Disabled' }
 
    # Device list for this user, key = Entra deviceId (or Intune id if no Entra object)
    $devices = [ordered]@{}
 
    # 6a. Entra ID devices (registered user and owner)
    if ($useEntra) {
        $entraObjs = @{}   # object id -> device
        $relMap    = @{}   # object id -> list of relationships
        try {
            foreach ($d in Get-MgUserRegisteredDevice -UserId $u.Id -All) {
                $entraObjs[$d.Id] = $d
                $relMap[$d.Id]    = @('Registered user')
            }
            foreach ($d in Get-MgUserOwnedDevice -UserId $u.Id -All) {
                $entraObjs[$d.Id] = $d
                if ($relMap.ContainsKey($d.Id)) { $relMap[$d.Id] += 'Owner' } else { $relMap[$d.Id] = @('Owner') }
            }
        }
        catch { Write-Host "WARNING: Entra device lookup failed for $($u.UserPrincipalName): $($_.Exception.Message)" -ForegroundColor Yellow }
 
        foreach ($k in @($entraObjs.Keys)) {
            $d = $entraObjs[$k]
            if ((Get-Prop $d '@odata.type') -ne '#microsoft.graph.device') { continue }
            $entraDeviceId = [string](Get-Prop $d 'deviceId')
            $key = if ($entraDeviceId) { $entraDeviceId } else { "entra_$k" }
            $devices[$key] = [ordered]@{
                Relationship = ($relMap[$k] | Sort-Object -Unique) -join ' + '
                Entra        = $d
                Intune       = if ($useIntune -and $entraDeviceId) { $intuneByEntraId[$entraDeviceId] } else { $null }
            }
        }
    }
 
    # 6b. Intune devices (primary user)
    if ($useIntune -and $intuneByUser.ContainsKey($u.Id)) {
        foreach ($md in $intuneByUser[$u.Id]) {
            $key = [string]$md.AzureAdDeviceId
            if ($key -and $key -ne '00000000-0000-0000-0000-000000000000' -and $devices.Contains($key)) {
                $devices[$key].Intune = $md
                $devices[$key].Relationship = (@($devices[$key].Relationship -split ' \+ ') + 'Intune primary user' | Sort-Object -Unique) -join ' + '
            }
            else {
                $devices["intune_$($md.Id)"] = [ordered]@{ Relationship = 'Intune primary user'; Entra = $null; Intune = $md }
            }
        }
    }
 
    # 6c. Make rows and filter by platform
    $rowsForUser = foreach ($entry in $devices.Values) {
        $e  = $entry.Entra
        $md = $entry.Intune
        $os = if ($md -and $md.OperatingSystem) { $md.OperatingSystem } else { Get-Prop $e 'operatingSystem' }
        $plat = Get-PlatformName $os
        if ($Platform -notcontains 'All' -and $Platform -notcontains $plat) { continue }
 
        [pscustomobject][ordered]@{
            Group             = $grp.DisplayName
            UserDisplayName   = $u.DisplayName
            UserPrincipalName = $u.UserPrincipalName
            AccountStatus     = $acct
            DeviceName        = if ($md) { $md.DeviceName } else { Get-Prop $e 'displayName' }
            Platform          = $plat
            OperatingSystem   = $os
            OSVersion         = if ($md -and $md.OsVersion) { $md.OsVersion } else { Get-Prop $e 'operatingSystemVersion' }
            Manufacturer      = if ($md) { $md.Manufacturer } else { Get-Prop $e 'manufacturer' }
            Model             = if ($md) { $md.Model } else { Get-Prop $e 'model' }
            SerialNumber      = if ($md) { $md.SerialNumber } else { '' }
            Relationship      = $entry.Relationship
            JoinType          = if ($e) { Get-JoinType (Get-Prop $e 'trustType') } else { '' }
            InEntra           = [bool]$e
            InIntune          = [bool]$md
            EntraEnabled      = if ($e) { Get-Prop $e 'accountEnabled' } else { '' }
            Compliance        = if ($md) { [string]$md.ComplianceState } elseif ($e) { $c = Get-Prop $e 'isCompliant'; if ($null -eq $c) { '' } else { if ($c) { 'compliant' } else { 'noncompliant' } } } else { '' }
            Ownership         = if ($md) { [string]$md.ManagedDeviceOwnerType } else { Get-Prop $e 'deviceOwnership' }
            Registered        = if ($e) { Format-LocalDate (Get-Prop $e 'registrationDateTime') } else { '' }
            Enrolled          = if ($md) { Format-LocalDate $md.EnrolledDateTime } else { '' }
            LastEntraActivity = if ($e) { Format-LocalDate (Get-Prop $e 'approximateLastSignInDateTime') } else { '' }
            LastIntuneSync    = if ($md) { Format-LocalDate $md.LastSyncDateTime } else { '' }
            EntraDeviceId     = if ($e) { Get-Prop $e 'deviceId' }
                                elseif ($md -and $md.AzureAdDeviceId -ne '00000000-0000-0000-0000-000000000000') { $md.AzureAdDeviceId }
                                else { '' }
            IntuneDeviceId    = if ($md) { $md.Id } else { '' }
            Notes             = ''
        }
    }
 
    if (@($rowsForUser).Count -eq 0) {
        [pscustomobject][ordered]@{
            Group = $grp.DisplayName; UserDisplayName = $u.DisplayName; UserPrincipalName = $u.UserPrincipalName
            AccountStatus = $acct; DeviceName = ''; Platform = ''; OperatingSystem = ''; OSVersion = ''
            Manufacturer = ''; Model = ''; SerialNumber = ''; Relationship = ''; JoinType = ''
            InEntra = ''; InIntune = ''; EntraEnabled = ''; Compliance = ''; Ownership = ''
            Registered = ''; Enrolled = ''; LastEntraActivity = ''; LastIntuneSync = ''
            EntraDeviceId = ''; IntuneDeviceId = ''
            Notes = "No devices ($($Platform -join ', '))"
        }
    }
    else { $rowsForUser }
}
Write-Progress -Activity 'Checking users' -Completed
 
# Export and show a summary
$report | Sort-Object UserPrincipalName, Platform, DeviceName |
    Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
 
Write-Host "`nReport written to: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green
 
$devRows = @($report | Where-Object { $_.DeviceName })
Write-Host "`nDevices by platform:" -ForegroundColor Cyan
$devRows | Group-Object Platform | Select-Object Name, Count | Sort-Object Name |
    Format-Table -AutoSize | Out-String | Write-Host
 
$noDev = @($report | Where-Object { $_.Notes -like 'No devices*' })
Write-Host "Users: $total | Users with devices: $($total - $noDev.Count) | Users with no devices: $($noDev.Count)" -ForegroundColor Cyan