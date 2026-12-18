<#
.SYNOPSIS
    Audits a list of users for personal/non-company device use and external sharing, invites, and email forwarding.
 
.DESCRIPTION
    For each user in the CSV, the script runs these reports (all by default):
 
      SignInDevices     Entra sign-in logs (interactive and non-interactive). Groups the
                        sign-ins by device and classifies each device as Corporate, Personal
                        (Entra registered / Intune personal), or Unregistered.
                        Retention: 30 days.
      RegisteredDevices Devices in Entra ID (registered user / owner) and Intune (primary user).
                        Flags Entra registered (BYOD) and Intune "personal" devices.
      ExternalInvites   Entra directory audit log. Events started by the user that invite guests,
                        create guest users, or add guests to groups. Retention: 30 days.
      ExternalSharing   Purview unified audit log. SharePoint/OneDrive sharing (links, invitations)
                        and Teams guest additions by the user. Shows the recipient where the log
                        has it. Retention: 180 days (Audit Standard).
      MailForwarding    Current mailbox forwarding and inbox rules that forward or redirect
                        mail to external addresses.
 
    Output: A folder with one CSV for each section and a Summary.csv (one row for each user
    with counts and risk flags).
 
.PARAMETER CsvPath
    Path to the input CSV file.
 
.PARAMETER EmailColumn
    Name of the column that contains the email addresses. Default: Email. Alias: -ColumnName
 
.PARAMETER OutputPath
    Folder for the report files. The script creates it. Default: .\UserSecurityAudit_<date>
 
.PARAMETER Sections
    Sections to run. Default: All.
 
.PARAMETER Days
    Days of Entra sign-in and directory audit logs to read. Default: 30. Maximum: 30.
 
.PARAMETER AuditDays
    Days of Purview unified audit log to read. Default: 90. Maximum: 180.
 
.PARAMETER InteractiveOnly
    Optional. Reads only interactive sign-ins. Non-interactive sign-ins can be very large.
 
.PARAMETER MaxSignInsPerUser
    Maximum sign-in records to read for each user and each sign-in type. Default: 50000.
 
.EXAMPLE
    .\Invoke-UserSecurityAudit.ps1 -CsvPath .\users.csv -EmailColumn "User principal name"
 
.EXAMPLE
    .\Invoke-UserSecurityAudit.ps1 -CsvPath C:\temp\users.csv -Sections SignInDevices, ExternalSharing -AuditDays 180
 
.NOTES
    Requires:  Microsoft.Graph.Authentication
               ExchangeOnlineManagement (for ExternalSharing and MailForwarding)
    Scopes:    User.Read.All, AuditLog.Read.All, Device.Read.All,
               DeviceManagementManagedDevices.Read.All, Organization.Read.All
    Roles:     Global Reader + Security Reader (or Reports Reader) for Entra logs.
               Purview "View-Only Audit Logs" or "Audit Logs" for the unified audit log.
               Exchange "View-Only Recipients" (or Global Reader) for mailbox data.
    License:   Entra ID P1/P2 for sign-in and audit logs through Graph.
    The script makes no changes. Dates are in local time.
 
    The Graph and Exchange Online modules use different versions of the MSAL sign-in
    library, and one PowerShell session can load only one version. Thus, the script runs
    the Exchange Online part in a separate PowerShell process. You sign in two times:
    first to Graph, then to Exchange Online.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ -PathType Leaf })]
    [string]$CsvPath,
 
    [Alias('ColumnName')]
    [string]$EmailColumn = 'Email',
 
    [string]$OutputPath = ".\UserSecurityAudit_$(Get-Date -Format 'yyyyMMdd_HHmm')",
 
    [ValidateSet('All', 'SignInDevices', 'RegisteredDevices', 'ExternalInvites', 'ExternalSharing', 'MailForwarding')]
    [string[]]$Sections = @('All'),
 
    [ValidateRange(1, 30)]
    [int]$Days = 30,
 
    [ValidateRange(1, 180)]
    [int]$AuditDays = 90,
 
    [switch]$InteractiveOnly,
 
    [ValidateRange(100, 1000000)]
    [int]$MaxSignInsPerUser = 50000,
 
    # Internal use only: the script starts itself again with these to run the Exchange Online part.
    [Parameter(DontShow)][switch]$ExoWorker,
    [Parameter(DontShow)][string]$WorkerFile
)
 
$ErrorActionPreference = 'Stop'
$nowUtc = (Get-Date).ToUniversalTime()
function Test-Section { param([string]$Name) $Sections -contains 'All' -or $Sections -contains $Name }
 

# Exchange Online worker (runs in a separate process)

if ($ExoWorker) {
    $job    = Get-Content -Raw -Path $WorkerFile | ConvertFrom-Json
    $result = [ordered]@{ AcceptedDomains = @(); UalEnabled = $null; Users = @{}; Error = '' }
    try {
        Import-Module ExchangeOnlineManagement
        Connect-ExchangeOnline -ShowBanner:$false
        $result.AcceptedDomains = @(Get-AcceptedDomain | ForEach-Object { [string]$_.DomainName })
        if ($job.DoSharing) { $result.UalEnabled = [bool](Get-AdminAuditLogConfig).UnifiedAuditLogIngestionEnabled }
        $start = [datetime]$job.Start
        $end   = [datetime]$job.End
        $ops   = @($job.Ops)
        $upns  = @($job.Upns)
        $n = 0
        foreach ($upn in $upns) {
            $n++
            Write-Host "  [Exchange $n/$($upns.Count)] $upn"
            $r = [ordered]@{ Audit = @(); Mailbox = $null; Rules = @(); Errors = @() }
 
            if ($job.DoSharing) {
                $records = [System.Collections.Generic.List[object]]::new()
                $sid = [guid]::NewGuid().ToString()
                try {
                    while ($true) {
                        $page = @(Search-UnifiedAuditLog -StartDate $start -EndDate $end -UserIds $upn -Operations $ops `
                                                         -SessionId $sid -SessionCommand ReturnLargeSet -ResultSize 5000)
                        if ($page.Count -eq 0) { break }
                        $records.AddRange([object[]]$page)
                        if ($records.Count -ge $page[0].ResultCount -or $records.Count -ge 50000) { break }
                    }
                }
                catch { $r.Errors += "Unified audit log error: $($_.Exception.Message)" }
                $r.Audit = @($records | Sort-Object Identity -Unique | ForEach-Object { [string]$_.AuditData })
            }
 
            if ($job.DoForwarding) {
                try {
                    $mbx = Get-EXOMailbox -Identity $upn -Properties ForwardingSmtpAddress, ForwardingAddress, DeliverToMailboxAndForward -ErrorAction Stop
                    $fwdAddr = ''
                    if ($mbx.ForwardingAddress) {
                        try   { $fwdAddr = [string](Get-Recipient -Identity $mbx.ForwardingAddress).PrimarySmtpAddress }
                        catch { $fwdAddr = [string]$mbx.ForwardingAddress }
                    }
                    $r.Mailbox = [ordered]@{
                        ForwardingSmtpAddress = ([string]$mbx.ForwardingSmtpAddress) -replace '^smtp:', ''
                        ForwardingAddress     = $fwdAddr
                        KeepCopy              = [bool]$mbx.DeliverToMailboxAndForward
                    }
                    $r.Rules = @(Get-InboxRule -Mailbox $upn -IncludeHidden -ErrorAction Stop | ForEach-Object {
                        [ordered]@{
                            Name                  = [string]$_.Name
                            Enabled               = [bool]$_.Enabled
                            ForwardTo             = @($_.ForwardTo             | ForEach-Object { [string]$_ })
                            ForwardAsAttachmentTo = @($_.ForwardAsAttachmentTo | ForEach-Object { [string]$_ })
                            RedirectTo            = @($_.RedirectTo            | ForEach-Object { [string]$_ })
                            Description           = [string]$_.Description
                        }
                    })
                }
                catch { $r.Errors += "Mailbox read error: $($_.Exception.Message)" }
            }
            $result.Users[$upn] = $r
        }
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
    }
    catch { $result.Error = $_.Exception.Message }
    $result | ConvertTo-Json -Depth 8 -Compress | Set-Content -Path "$WorkerFile.out" -Encoding UTF8
    exit 0
}
 
# Input
$rows = @(Import-Csv -Path $CsvPath)
if ($rows.Count -eq 0) { throw "The CSV file is empty: $CsvPath" }
if ($rows[0].PSObject.Properties.Name -notcontains $EmailColumn) {
    throw "Column '$EmailColumn' is not in the CSV. Columns found: " + ($rows[0].PSObject.Properties.Name -join ', ')
}
$emails = @($rows | ForEach-Object { "$($_.$EmailColumn)".Trim() } | Where-Object { $_ } | Sort-Object -Unique)
Write-Host "Users in CSV: $($emails.Count)" -ForegroundColor Cyan
 
New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
 
# Helper functions
function Get-AllPages {
    param([string]$Uri, [int]$Max = [int]::MaxValue)
    $list = [System.Collections.Generic.List[object]]::new()
    $truncated = $false
    while ($Uri) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        foreach ($v in @($resp.value)) { if ($null -ne $v) { $list.Add($v) } }
        $Uri = $resp.'@odata.nextLink'
        if ($list.Count -ge $Max) { $truncated = $true; break }
    }
    [pscustomobject]@{ Items = $list; Truncated = $truncated }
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
function Join-Top {
    # Joins up to $Max distinct values, and adds "(+N more)".
    param($Values, [int]$Max = 10)
    $v = @($Values | Where-Object { $_ } | Sort-Object -Unique)
    if ($v.Count -le $Max) { return $v -join '; ' }
    (($v | Select-Object -First $Max) -join '; ') + " (+$($v.Count - $Max) more)"
}
function Get-EmailDomain { param([string]$Address) if ($Address -match '@([^@\s>\]]+)$') { $Matches[1].ToLowerInvariant() } else { '' } }
function ConvertFrom-GuestUpn {
    # john_contoso.com#EXT#@tenant.onmicrosoft.com -> john@contoso.com
    param([string]$Upn)
    if ($Upn -match '^(.+)#EXT#@') { $p = $Matches[1]; $i = $p.LastIndexOf('_'); if ($i -gt 0) { return $p.Substring(0, $i) + '@' + $p.Substring($i + 1) } }
    $Upn
}
 
# Connect to Microsoft Graph
if (Get-Module ExchangeOnlineManagement) {
    Write-Host 'WARNING: The ExchangeOnlineManagement module is loaded in this session. The Graph sign-in can fail.' -ForegroundColor Yellow
    Write-Host '         If it fails, open a NEW PowerShell window and run the script again.' -ForegroundColor Yellow
}
$requiredScopes = 'User.Read.All', 'AuditLog.Read.All', 'Device.Read.All',
                  'DeviceManagementManagedDevices.Read.All', 'Organization.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}
 
# Internal domains from Entra (used to find external addresses)
$internalDomains = @{}
try {
    $org = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/organization?$select=verifiedDomains' -OutputType PSObject
    foreach ($d in @($org.value[0].verifiedDomains)) { $internalDomains[([string]$d.name).ToLowerInvariant()] = $true }
}
catch { Write-Host "WARNING: Cannot read the tenant domains: $($_.Exception.Message)" -ForegroundColor Yellow }
function Test-External {
    param([string]$Address)
    if (-not $Address) { return $false }
    if ($Address -match '#EXT#') { return $true }
    $dom = Get-EmailDomain $Address
    if (-not $dom) { return $false }
    -not $internalDomains.ContainsKey($dom)
}
Write-Host "Internal domains: $($internalDomains.Keys -join ', ')" -ForegroundColor Cyan
 
# 4. Intune devices (one call, used by SignInDevices and RegisteredDevices)
$intuneByEntraId = @{}
$intuneByUser    = @{}
if ((Test-Section 'SignInDevices') -or (Test-Section 'RegisteredDevices')) {
    Write-Host 'Getting Intune devices...' -ForegroundColor Cyan
    try {
        $sel = 'id,deviceName,operatingSystem,osVersion,managedDeviceOwnerType,azureADDeviceId,userId,userPrincipalName,' +
               'lastSyncDateTime,enrolledDateTime,complianceState,model,manufacturer,serialNumber'
        foreach ($m in (Get-AllPages "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$select=$sel").Items) {
            if ($m.azureADDeviceId -and $m.azureADDeviceId -ne '00000000-0000-0000-0000-000000000000') {
                $intuneByEntraId[([string]$m.azureADDeviceId).ToLowerInvariant()] = $m
            }
            if ($m.userId) {
                if (-not $intuneByUser.ContainsKey($m.userId)) { $intuneByUser[$m.userId] = [System.Collections.Generic.List[object]]::new() }
                $intuneByUser[$m.userId].Add($m)
            }
        }
        Write-Host "Intune devices: $($intuneByEntraId.Count)" -ForegroundColor Cyan
    }
    catch { Write-Host "WARNING: Cannot read Intune devices: $($_.Exception.Message)" -ForegroundColor Yellow }
}
 
function Get-DeviceCategory {
    param($DeviceDetail)
    $id = [string]$DeviceDetail.deviceId
    if (-not $id) { return 'Unregistered device' }
    $im = $intuneByEntraId[$id.ToLowerInvariant()]
    if ($im -and $im.managedDeviceOwnerType -eq 'personal') { return 'Personal (Intune personal)' }
    $tt = [string]$DeviceDetail.trustType
    if ($tt -match 'registered')  { return 'Personal (Entra registered)' }
    if ($tt -match 'joined') {
        if ($DeviceDetail.isManaged -or $im) { return 'Corporate' }
        return 'Corporate join, not managed'
    }
    'Registered device, unknown type'
}
 
# 5. Main loop (Graph sections)
$sinceLogs = $nowUtc.AddDays(-$Days).ToString('yyyy-MM-ddTHH:mm:ssZ')
$ualStart  = (Get-Date).AddDays(-$AuditDays)
$ualEnd    = Get-Date
 
$outSignIn   = [System.Collections.Generic.List[object]]::new()
$outRegDev   = [System.Collections.Generic.List[object]]::new()
$outInvites  = [System.Collections.Generic.List[object]]::new()
$outSharing  = [System.Collections.Generic.List[object]]::new()
$outForward  = [System.Collections.Generic.List[object]]::new()
$outSummary  = [System.Collections.Generic.List[object]]::new()
$states      = [System.Collections.Generic.List[object]]::new()   # one entry for each user, finished after the Exchange part
 
$sharingOps = @('SharingSet', 'SharingInvitationCreated', 'SharingInvitationUpdated', 'AddedToSecureLink',
                'SecureLinkCreated', 'SecureLinkUpdated', 'AnonymousLinkCreated', 'AnonymousLinkUpdated',
                'CompanyLinkCreated', 'AddedToGroup', 'MemberAdded')
 
$i = 0
foreach ($email in $emails) {
    $i++
    Write-Progress -Activity 'Auditing users' -Status "$i of $($emails.Count) $email" -PercentComplete (($i / $emails.Count) * 100)
    Write-Host "[$i/$($emails.Count)] $email" -ForegroundColor White
 
    $sum = [ordered]@{
        InputEmail                  = $email
        Found                       = $false
        DisplayName                 = ''
        UserPrincipalName           = ''
        AccountStatus               = ''
        SignInsRead                 = ''
        CorporateDevices            = ''
        PersonalDevicesSignedIn     = ''
        UnregisteredDevicesSignedIn = ''
        PersonalDevicesRegistered   = ''
        ExternalInviteEvents        = ''
        ExternalSharingEvents       = ''
        AnyoneLinksCreated          = ''
        ExternalForwarding          = ''
        RiskFlags                   = ''
        Notes                       = ''
    }
    $flags = [System.Collections.Generic.List[string]]::new()
    $notes = [System.Collections.Generic.List[string]]::new()
 
    # Find user
    $safe = $email.Replace("'", "''")
    try {
        $u = @((Get-AllPages "https://graph.microsoft.com/v1.0/users?`$filter=userPrincipalName eq '$safe' or mail eq '$safe'&`$select=id,displayName,userPrincipalName,accountEnabled").Items)
        if ($u.Count -eq 0) {
            $u = @((Get-AllPages "https://graph.microsoft.com/v1.0/users?`$filter=proxyAddresses/any(p:p eq 'smtp:$safe')&`$select=id,displayName,userPrincipalName,accountEnabled").Items)
        }
    }
    catch { $u = @(); $notes.Add("Lookup error: $($_.Exception.Message)") }
    if ($u.Count -eq 0) {
        $sum.AccountStatus = 'Not found'
        $states.Add([pscustomobject]@{ Upn = $null; Sum = $sum; Flags = $flags; Notes = $notes }); continue
    }
    $user = $u[0]
    $upn  = [string]$user.userPrincipalName
    $sum.Found = $true; $sum.DisplayName = $user.displayName; $sum.UserPrincipalName = $upn
    $sum.AccountStatus = if ($user.accountEnabled) { 'Enabled' } else { 'Disabled' }
 
    # Sign-in devices
    if (Test-Section 'SignInDevices') {
        $types = @('interactiveUser'); if (-not $InteractiveOnly) { $types += 'nonInteractiveUser' }
        $groups = @{}
        $read = 0
        foreach ($t in $types) {
            $flt = "userId eq '$($user.id)' and createdDateTime ge $sinceLogs and signInEventTypes/any(x: x eq '$t')"
            try {
                $res = Get-AllPages -Uri "https://graph.microsoft.com/beta/auditLogs/signIns?`$filter=$([uri]::EscapeDataString($flt))&`$top=999" -Max $MaxSignInsPerUser
                if ($res.Truncated) { $notes.Add("$t sign-ins stopped at $MaxSignInsPerUser records.") }
            }
            catch { $notes.Add("$t sign-in read error: $($_.Exception.Message)"); continue }
            $read += $res.Items.Count
            foreach ($s in $res.Items) {
                $dd  = $s.deviceDetail
                $key = if ($dd.deviceId) { "id:$($dd.deviceId)" } else { "u:$($dd.operatingSystem)|$($dd.browser)" }
                if (-not $groups.ContainsKey($key)) {
                    $groups[$key] = [pscustomobject]@{
                        DD = $dd; Count = 0; Ok = 0; Fail = 0; First = $null; Last = $null
                        Apps = [System.Collections.Generic.HashSet[string]]::new()
                        Clients = [System.Collections.Generic.HashSet[string]]::new()
                        IPs = [System.Collections.Generic.HashSet[string]]::new()
                        Locs = [System.Collections.Generic.HashSet[string]]::new()
                        Types = [System.Collections.Generic.HashSet[string]]::new()
                    }
                }
                $g = $groups[$key]
                $g.Count++
                if ($s.status.errorCode -eq 0) { $g.Ok++ } else { $g.Fail++ }
                $dt = ConvertTo-UtcDate $s.createdDateTime
                if ($dt -and (-not $g.First -or $dt -lt $g.First)) { $g.First = $dt }
                if ($dt -and (-not $g.Last  -or $dt -gt $g.Last))  { $g.Last  = $dt; if ($dd.displayName) { $g.DD = $dd } }
                [void]$g.Apps.Add([string]$s.appDisplayName)
                [void]$g.Clients.Add([string]$s.clientAppUsed)
                [void]$g.IPs.Add([string]$s.ipAddress)
                [void]$g.Locs.Add(((@($s.location.city, $s.location.state, $s.location.countryOrRegion) | Where-Object { $_ }) -join ', '))
                [void]$g.Types.Add($(if ($t -eq 'interactiveUser') { 'Interactive' } else { 'Non-interactive' }))
            }
        }
        $sum.SignInsRead = $read
 
        $cat = @{}
        foreach ($g in $groups.Values) {
            $c  = Get-DeviceCategory $g.DD
            $cat[$c] = 1 + [int]$cat[$c]
            $im = if ($g.DD.deviceId) { $intuneByEntraId[([string]$g.DD.deviceId).ToLowerInvariant()] } else { $null }
            $outSignIn.Add([pscustomobject][ordered]@{
                UserPrincipalName = $upn
                DeviceCategory    = $c
                IsCompanyDevice   = ($c -eq 'Corporate')
                DeviceName        = $g.DD.displayName
                OperatingSystem   = $g.DD.operatingSystem
                Browser           = $g.DD.browser
                TrustType         = $g.DD.trustType
                IsManaged         = $g.DD.isManaged
                IsCompliant       = $g.DD.isCompliant
                IntuneOwnership   = if ($im) { $im.managedDeviceOwnerType } else { '' }
                SignInCount       = $g.Count
                Success           = $g.Ok
                Failure           = $g.Fail
                FirstSeen         = Format-LocalDate $g.First
                LastSeen          = Format-LocalDate $g.Last
                SignInTypes       = Join-Top $g.Types
                Apps              = Join-Top $g.Apps 8
                ClientApps        = Join-Top $g.Clients 5
                IPAddresses       = Join-Top $g.IPs 10
                Locations         = Join-Top $g.Locs 8
                EntraDeviceId     = $g.DD.deviceId
            })
        }
        $sum.CorporateDevices            = [int]$cat['Corporate']
        $sum.PersonalDevicesSignedIn     = [int]$cat['Personal (Entra registered)'] + [int]$cat['Personal (Intune personal)']
        $sum.UnregisteredDevicesSignedIn = [int]$cat['Unregistered device']
        if ($sum.PersonalDevicesSignedIn)     { $flags.Add('Sign-in from personal device') }
        if ($sum.UnregisteredDevicesSignedIn) { $flags.Add('Sign-in from unregistered device') }
        if ($cat['Corporate join, not managed']) { $flags.Add('Sign-in from joined device not managed') }
    }
 
    # Registered devices
    if (Test-Section 'RegisteredDevices') {
        $personal = 0
        $seen = @{}
        $sel = 'id,deviceId,displayName,operatingSystem,operatingSystemVersion,trustType,isManaged,isCompliant,registrationDateTime,approximateLastSignInDateTime,accountEnabled'
        foreach ($rel in 'registeredDevices', 'ownedDevices') {
            try {
                foreach ($d in (Get-AllPages "https://graph.microsoft.com/v1.0/users/$($user.id)/$rel/microsoft.graph.device?`$select=$sel").Items) {
                    if ($seen.ContainsKey($d.id)) { $seen[$d.id].Relationship += ' + Owner'; continue }
                    $im  = if ($d.deviceId) { $intuneByEntraId[([string]$d.deviceId).ToLowerInvariant()] } else { $null }
                    $isP = ($d.trustType -eq 'Workplace') -or ($im -and $im.managedDeviceOwnerType -eq 'personal')
                    if ($isP) { $personal++ }
                    $row = [pscustomobject][ordered]@{
                        UserPrincipalName = $upn
                        Source            = if ($im) { 'Entra + Intune' } else { 'Entra' }
                        Relationship      = if ($rel -eq 'registeredDevices') { 'Registered user' } else { 'Owner' }
                        IsPersonal        = $isP
                        DeviceName        = $d.displayName
                        OperatingSystem   = "$($d.operatingSystem) $($d.operatingSystemVersion)".Trim()
                        JoinType          = switch ($d.trustType) { 'AzureAd' { 'Entra joined' } 'ServerAd' { 'Hybrid joined' } 'Workplace' { 'Entra registered' } default { $d.trustType } }
                        IntuneOwnership   = if ($im) { $im.managedDeviceOwnerType } else { '' }
                        Model             = if ($im) { "$($im.manufacturer) $($im.model)".Trim() } else { '' }
                        SerialNumber      = if ($im) { $im.serialNumber } else { '' }
                        IsManaged         = $d.isManaged
                        IsCompliant       = $d.isCompliant
                        Registered        = Format-LocalDate (ConvertTo-UtcDate $d.registrationDateTime)
                        LastActivity      = Format-LocalDate (ConvertTo-UtcDate $d.approximateLastSignInDateTime)
                        LastIntuneSync    = if ($im) { Format-LocalDate (ConvertTo-UtcDate $im.lastSyncDateTime) } else { '' }
                        EntraDeviceId     = $d.deviceId
                    }
                    $seen[$d.id] = $row
                    $outRegDev.Add($row)
                }
            }
            catch { $notes.Add("$rel read error: $($_.Exception.Message)") }
        }
        # Intune devices with this primary user and no Entra link to the user
        $entraIds = @($seen.Values | ForEach-Object { ([string]$_.EntraDeviceId).ToLowerInvariant() })
        if ($intuneByUser.ContainsKey($user.id)) {
            foreach ($im in $intuneByUser[$user.id]) {
                if ($im.azureADDeviceId -and $entraIds -contains ([string]$im.azureADDeviceId).ToLowerInvariant()) { continue }
                $isP = $im.managedDeviceOwnerType -eq 'personal'
                if ($isP) { $personal++ }
                $outRegDev.Add([pscustomobject][ordered]@{
                    UserPrincipalName = $upn; Source = 'Intune'; Relationship = 'Intune primary user'; IsPersonal = $isP
                    DeviceName = $im.deviceName; OperatingSystem = "$($im.operatingSystem) $($im.osVersion)".Trim(); JoinType = ''
                    IntuneOwnership = $im.managedDeviceOwnerType; Model = "$($im.manufacturer) $($im.model)".Trim(); SerialNumber = $im.serialNumber
                    IsManaged = $true; IsCompliant = $im.complianceState; Registered = Format-LocalDate (ConvertTo-UtcDate $im.enrolledDateTime)
                    LastActivity = ''; LastIntuneSync = Format-LocalDate (ConvertTo-UtcDate $im.lastSyncDateTime); EntraDeviceId = $im.azureADDeviceId
                })
            }
        }
        $sum.PersonalDevicesRegistered = $personal
        if ($personal) { $flags.Add('Personal device registered') }
    }
 
    # External invites (Entra directory audit)
    if (Test-Section 'ExternalInvites') {
        $cnt = 0
        $flt = "initiatedBy/user/id eq '$($user.id)' and activityDateTime ge $sinceLogs"
        try {
            foreach ($ev in (Get-AllPages "https://graph.microsoft.com/v1.0/auditLogs/directoryAudits?`$filter=$([uri]::EscapeDataString($flt))").Items) {
                $targets  = @($ev.targetResources)
                $tUpns    = @($targets | ForEach-Object { $_.userPrincipalName } | Where-Object { $_ })
                $modText  = (@($targets | ForEach-Object { $_.modifiedProperties | ForEach-Object { "$($_.newValue)" } }) -join ' ')
                $isExtEvt = ($ev.activityDisplayName -match 'invite|guest|external') -or
                            (@($tUpns | Where-Object { $_ -match '#EXT#' }).Count -gt 0) -or
                            ($modText -match '#EXT#|"Guest"')
                if (-not $isExtEvt) { continue }
                $cnt++
                $guest = @($tUpns | Where-Object { $_ -match '#EXT#' } | ForEach-Object { ConvertFrom-GuestUpn $_ })
                if (-not $guest -and $modText -match '([\w\.\-+]+@[\w\.\-]+)') { $guest = @($Matches[1]) }
                $outInvites.Add([pscustomobject][ordered]@{
                    UserPrincipalName = $upn
                    Time              = Format-LocalDate (ConvertTo-UtcDate $ev.activityDateTime)
                    Activity          = $ev.activityDisplayName
                    Result            = $ev.result
                    ExternalUser      = Join-Top $guest
                    TargetNames       = Join-Top ($targets | ForEach-Object { $_.displayName })
                    TargetTypes       = Join-Top ($targets | ForEach-Object { $_.type })
                    Category          = $ev.category
                    Service           = $ev.loggedByService
                    CorrelationId     = $ev.correlationId
                })
            }
        }
        catch { $notes.Add("Directory audit read error: $($_.Exception.Message)") }
        $sum.ExternalInviteEvents = $cnt
        if ($cnt) { $flags.Add('External invite / guest activity') }
    }
 
    $states.Add([pscustomobject]@{ Upn = $upn; Sum = $sum; Flags = $flags; Notes = $notes })
}
Write-Progress -Activity 'Auditing users' -Completed
 
# Exchange Online part (separate PowerShell process)
$doSharing = Test-Section 'ExternalSharing'
$doFwd     = Test-Section 'MailForwarding'
$exoOk     = $false
$upns      = @($states | Where-Object { $_.Upn } | ForEach-Object { $_.Upn })
 
if (($doSharing -or $doFwd) -and $upns.Count) {
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-Host 'WARNING: The ExchangeOnlineManagement module is not installed. ExternalSharing and MailForwarding are skipped.' -ForegroundColor Yellow
        Write-Host '         To install it: Install-Module ExchangeOnlineManagement -Scope CurrentUser' -ForegroundColor Yellow
    }
    else {
        Write-Host "`nStarting the Exchange Online part in a separate PowerShell process." -ForegroundColor Cyan
        Write-Host 'Sign in to Exchange Online when the sign-in window opens.' -ForegroundColor Cyan
        $outFull = (Resolve-Path $OutputPath).Path
        $wf      = Join-Path $outFull '_exo_worker.json'
        [ordered]@{
            Upns = $upns; Start = $ualStart.ToString('o'); End = $ualEnd.ToString('o')
            Ops = $sharingOps; DoSharing = [bool]$doSharing; DoForwarding = [bool]$doFwd
        } | ConvertTo-Json -Depth 4 | Set-Content -Path $wf -Encoding UTF8
 
        $exe = (Get-Process -Id $PID).Path
        & $exe -NoProfile -File $PSCommandPath -CsvPath (Resolve-Path $CsvPath).Path -ExoWorker -WorkerFile $wf
 
        if (Test-Path "$wf.out") {
            $exo = Get-Content -Raw -Path "$wf.out" | ConvertFrom-Json
            if ($exo.Error) { Write-Host "WARNING: Exchange Online part failed: $($exo.Error)" -ForegroundColor Yellow }
            else { $exoOk = $true }
        }
        else { Write-Host 'WARNING: The Exchange Online part did not return data.' -ForegroundColor Yellow }
        Remove-Item -Path $wf, "$wf.out" -ErrorAction SilentlyContinue
    }
}
 
if ($exoOk) {
    foreach ($d in @($exo.AcceptedDomains)) { if ($d) { $internalDomains[([string]$d).ToLowerInvariant()] = $true } }
    if ($doSharing -and $exo.UalEnabled -eq $false) {
        Write-Host 'WARNING: The unified audit log is OFF in this tenant. ExternalSharing has no data.' -ForegroundColor Yellow
    }
 
    foreach ($st in ($states | Where-Object { $_.Upn })) {
        $upn = $st.Upn; $sum = $st.Sum; $flags = $st.Flags; $notes = $st.Notes
        $prop = $exo.Users.PSObject.Properties[$upn]
        if (-not $prop) { $notes.Add('No Exchange data returned.'); continue }
        $d = $prop.Value
        foreach ($err in @($d.Errors)) { if ($err) { $notes.Add([string]$err) } }
 
        # External sharing
        if ($doSharing) {
            $ext = 0; $anyone = 0
            foreach ($raw in @($d.Audit)) {
                if (-not $raw) { continue }
                try { $a = $raw | ConvertFrom-Json } catch { continue }
                $time = Format-LocalDate (ConvertTo-UtcDate $a.CreationTime)
 
                if ($a.Operation -eq 'MemberAdded') {
                    # Teams: report external members only
                    foreach ($mbr in @($a.Members)) {
                        if (-not (Test-External ([string]$mbr.UPN))) { continue }
                        $ext++
                        $outSharing.Add([pscustomobject][ordered]@{
                            UserPrincipalName = $upn; Time = $time; Workload = $a.Workload; Operation = $a.Operation
                            Scope = 'External (Teams guest)'; IsExternal = $true
                            Recipient = ConvertFrom-GuestUpn ([string]$mbr.UPN); RecipientType = 'Guest'
                            Item = "Team: $($a.TeamName)"; Site = ''; Permission = "Role $($mbr.Role)"; ClientIP = $a.ClientIP
                        })
                    }
                    continue
                }
 
                $target = [string]$a.TargetUserOrGroupName
                $ttype  = [string]$a.TargetUserOrGroupType
                if ($a.Operation -match '^Anonymous') { $scope = 'Anyone link (no sign-in)'; $isExt = $true; $anyone++ }
                elseif ($a.Operation -eq 'CompanyLinkCreated') { $scope = 'Organization link'; $isExt = $false }
                elseif ($ttype -eq 'Guest' -or (Test-External $target)) { $scope = 'External person'; $isExt = $true }
                elseif (-not $target) { $scope = 'Unknown recipient'; $isExt = $null }
                else { $scope = 'Internal'; $isExt = $false }
                if ($isExt) { $ext++ }
 
                $perm = if ($a.EventData -match '<PermissionsGranted>([^<]+)<') { $Matches[1] } else { '' }
                $outSharing.Add([pscustomobject][ordered]@{
                    UserPrincipalName = $upn; Time = $time; Workload = $a.Workload; Operation = $a.Operation
                    Scope = $scope; IsExternal = $isExt
                    Recipient = if ($target -match '#EXT#') { ConvertFrom-GuestUpn $target } else { $target }
                    RecipientType = $ttype
                    Item = if ($a.SourceFileName) { "$($a.SourceRelativeUrl)/$($a.SourceFileName)".TrimStart('/') } else { $a.ObjectId }
                    Site = $a.SiteUrl; Permission = $perm; ClientIP = $a.ClientIP
                })
            }
            $sum.ExternalSharingEvents = $ext
            $sum.AnyoneLinksCreated    = $anyone
            if ($ext)    { $flags.Add('External sharing') }
            if ($anyone) { $flags.Add('Anyone links created') }
        }
 
        # Mail forwarding
        if ($doFwd -and $d.Mailbox) {
            $extFwd = $false
            $mbx = $d.Mailbox
            foreach ($t in @($mbx.ForwardingSmtpAddress, $mbx.ForwardingAddress) | Where-Object { $_ }) {
                $x = Test-External $t; if ($x) { $extFwd = $true }
                $outForward.Add([pscustomobject][ordered]@{
                    UserPrincipalName = $upn; Type = 'Mailbox forwarding'; RuleName = ''; Enabled = $true
                    ForwardTo = $t; IsExternal = $x; KeepCopy = $mbx.KeepCopy; Conditions = 'All mail'
                })
            }
            foreach ($rule in @($d.Rules)) {
                if (-not $rule) { continue }
                $all = @(@($rule.ForwardTo) + @($rule.ForwardAsAttachmentTo) + @($rule.RedirectTo) | Where-Object { $_ })
                if (-not $all.Count) { continue }
                $addrs = @($all | ForEach-Object { if ("$_" -match '([\w\.\-+'']+@[\w\.\-]+)') { $Matches[1] } else { "$_" } })
                $x = @($addrs | Where-Object { Test-External $_ }).Count -gt 0
                if ($x -and $rule.Enabled) { $extFwd = $true }
                $type = @()
                if (@($rule.ForwardTo | Where-Object { $_ }).Count)             { $type += 'Forward' }
                if (@($rule.ForwardAsAttachmentTo | Where-Object { $_ }).Count) { $type += 'Forward as attachment' }
                if (@($rule.RedirectTo | Where-Object { $_ }).Count)            { $type += 'Redirect' }
                $outForward.Add([pscustomobject][ordered]@{
                    UserPrincipalName = $upn; Type = "Inbox rule ($($type -join ', '))"; RuleName = $rule.Name; Enabled = $rule.Enabled
                    ForwardTo = $addrs -join '; '; IsExternal = $x; KeepCopy = ''; Conditions = ([string]$rule.Description -replace '\s+', ' ').Trim()
                })
            }
            $sum.ExternalForwarding = $extFwd
            if ($extFwd) { $flags.Add('External mail forwarding') }
        }
    }
}
 
# Finish summary
foreach ($st in $states) {
    $st.Sum.RiskFlags = $st.Flags -join '; '
    $st.Sum.Notes     = $st.Notes -join ' '
    $outSummary.Add([pscustomobject]$st.Sum)
}
 
# Export
function Export-Section {
    param($Data, [string]$Name)
    $path = Join-Path $OutputPath "$Name.csv"
    if ($Data.Count) { $Data | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8 }
    else { "No records" | Set-Content -Path $path -Encoding UTF8 }
    Write-Host ("  {0,-22} {1,6} rows" -f "$Name.csv", $Data.Count)
}
Write-Host "`nReport folder: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green
Export-Section $outSummary 'Summary'
if (Test-Section 'SignInDevices')     { Export-Section ($outSignIn  | Sort-Object UserPrincipalName, IsCompanyDevice, DeviceCategory) 'SignInDevices' }
if (Test-Section 'RegisteredDevices') { Export-Section ($outRegDev  | Sort-Object UserPrincipalName, @{ e = 'IsPersonal'; Descending = $true }) 'RegisteredDevices' }
if (Test-Section 'ExternalInvites')   { Export-Section ($outInvites | Sort-Object UserPrincipalName, Time) 'ExternalInvites' }
if ((Test-Section 'ExternalSharing') -and $exoOk) { Export-Section ($outSharing | Sort-Object UserPrincipalName, Time) 'ExternalSharing' }
if ((Test-Section 'MailForwarding')  -and $exoOk) { Export-Section ($outForward | Sort-Object UserPrincipalName) 'MailForwarding' }
 
$flagged = @($outSummary | Where-Object { $_.RiskFlags })
Write-Host "`nUsers with one or more risk flags: $($flagged.Count) of $($outSummary.Count)" -ForegroundColor $(if ($flagged.Count) { 'Yellow' } else { 'Green' })
$flagged | Select-Object UserPrincipalName, RiskFlags | Format-Table -AutoSize -Wrap | Out-String | Write-Host
 
Write-Host "Data windows: Entra sign-ins and directory audit = last $Days days. Unified audit log = last $AuditDays days. Forwarding = current configuration." -ForegroundColor Cyan