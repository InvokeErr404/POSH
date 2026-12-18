<#
.SYNOPSIS
    Finds disabled and inactive users that still have access to shared mailboxes,
    SharePoint sites/libraries/folders/files, and non-dynamic groups.
 
.DESCRIPTION
    A user is "flagged" if one or more of these is true:
      - The account is disabled.
      - No sign-in (interactive AND non-interactive) for more than -InactiveDays (default 60).
      - The account never signed in and is older than -InactiveDays.
 
    The script then finds where flagged users still have access:
 
      Groups           All non-dynamic Entra groups (Microsoft 365, security, mail-enabled
                       security, distribution). Members and owners.              [Graph]
      SharedMailboxes  FullAccess, SendAs, and SendOnBehalf on all shared mailboxes.
                       Groups that have access are expanded to their members.
                       Unresolved trustees (deleted accounts) are also reported.  [Exchange]
      SharePoint       For each site: site collection admins, site and subsite permissions,
                       SharePoint groups (including sharing-link groups), and unique
                       permissions on document libraries, folders, and files.
                       Entra groups that have access are expanded.               [PnP]
 
    Because Graph, Exchange Online, and PnP use different versions of the MSAL sign-in
    library, the script runs Exchange and PnP in separate PowerShell processes.
    You sign in four times: Graph, Exchange Online, SharePoint admin center, SharePoint.
    The SharePoint sign-in is used for ALL sites (no sign-in for each site).
 
    SITE ACCESS (-SiteAccess)
      A SharePoint admin role does not give access to site content.
      TempAdmin  (default) If you are not a site collection admin, the script adds you,
                 scans the site, and removes you. Every add and remove is logged in
                 TempSiteAdminLog.csv. THIS MAKES CHANGES.
      ReportOnly Sites you cannot read are reported as "Access denied".
 
.PARAMETER InactiveDays
    Days without sign-in before a user is flagged. Default: 60.
 
.PARAMETER Sections
    All (default), Groups, SharedMailboxes, SharePoint.
 
.PARAMETER PnPClientId
    Client ID of your PnP PowerShell app registration. Required for the SharePoint section.
 
.PARAMETER SharePointTenant
    Optional. Tenant name, for example "contoso" for contoso.sharepoint.com.
    Default: from the tenant's initial onmicrosoft.com domain.
 
.PARAMETER SiteAccess
    TempAdmin (default) or ReportOnly. See above.
 
.PARAMETER SiteUrl
    Optional. Scans only these site URLs. Use this for a first test.
 
.PARAMETER IncludeOneDrive
    Optional. Also scans OneDrive sites. This can be very slow.
 
.PARAMETER ExcludeGuests
    Optional. Does not flag guest accounts.
 
.PARAMETER MaxItemsPerLibrary
    Optional. Maximum items to check in each library. 0 = no limit (default).
 
.PARAMETER OutputPath
    Folder for the report files.
 
.PARAMETER CleanupTempAdminLog
    Path to a TempSiteAdminLog.csv from a run that stopped. The script removes you as
    site collection admin from each site where the log shows an add but no removal.
    Needs -PnPClientId. Does nothing else.
 
.EXAMPLE
    # Replace app id with your organizations Pnp.Powershell app/client id
    .\Get-StaleAccessReport.ps1 -PnPClientId 00000000-0000-0000-0000-000000000000
 
.EXAMPLE
    .\Get-StaleAccessReport.ps1 -PnPClientId 00000000-0000-0000-0000-000000000000 -CleanupTempAdminLog .\StaleAccessReport_20261109_1000\TempSiteAdminLog.csv
 
.EXAMPLE
    .\Get-StaleAccessReport.ps1 -PnPClientId 00000000-0000-0000-0000-000000000000 -SiteUrl https://contoso.sharepoint.com/sites/siteName -Sections SharePoint
 
.NOTES
    Run in PowerShell 7.4 or later (PnP.PowerShell requires it).
    Modules:  Microsoft.Graph.Authentication, ExchangeOnlineManagement, PnP.PowerShell
    Graph:    User.Read.All, AuditLog.Read.All, GroupMember.Read.All, Organization.Read.All
    Roles:    Global Reader (or User/Groups Administrator) + Reports Reader for sign-in data,
              Exchange Recipient Administrator or View-Only Organization Management,
              SharePoint Administrator (for TempAdmin).
    License:  Entra ID P1/P2 for signInActivity.
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 60,
 
    [ValidateSet('All', 'Groups', 'SharedMailboxes', 'SharePoint')]
    [string[]]$Sections = @('All'),
 
    [string]$PnPClientId,
 
    [string]$SharePointTenant,
 
    [ValidateSet('TempAdmin', 'ReportOnly')]
    [string]$SiteAccess = 'TempAdmin',
 
    [string[]]$SiteUrl,
 
    [switch]$IncludeOneDrive,
 
    [switch]$ExcludeGuests,
 
    [ValidateRange(0, 10000000)]
    [int]$MaxItemsPerLibrary = 0,
 
    [string]$OutputPath = ".\StaleAccessReport_$(Get-Date -Format 'yyyyMMdd_HHmm')",
 
    [string]$CleanupTempAdminLog,
 
    # Internal use only
    [Parameter(DontShow)][ValidateSet('', 'Exo', 'Pnp')][string]$Worker = '',
    [Parameter(DontShow)][string]$WorkerFile
)
 
$ErrorActionPreference = 'Stop'
function Test-Section { param([string]$Name) $Sections -contains 'All' -or $Sections -contains $Name }
$guidRx = '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'
 

# WORKER: Exchange Online (separate process)
if ($Worker -eq 'Exo') {
    $result = [ordered]@{ Error = ''; SharedMailboxes = @(); ResourceIds = @(); Permissions = @() }
    try {
        Import-Module ExchangeOnlineManagement
        Connect-ExchangeOnline -ShowBanner:$false
 
        $cache = @{}
        function Resolve-Trustee {
            param([string]$Identity)
            if ($cache.ContainsKey($Identity)) { return $cache[$Identity] }
            $o = [ordered]@{ Raw = $Identity; Id = ''; Smtp = ''; Type = 'Unresolved'; Name = $Identity }
            try {
                $r = Get-Recipient -Identity $Identity -ErrorAction Stop
                $o.Id = [string]$r.ExternalDirectoryObjectId; $o.Smtp = [string]$r.PrimarySmtpAddress
                $o.Type = [string]$r.RecipientTypeDetails; $o.Name = [string]$r.DisplayName
            }
            catch {
                try {
                    $g = Get-Group -Identity $Identity -ErrorAction Stop
                    $o.Id = [string]$g.ExternalDirectoryObjectId; $o.Type = [string]$g.RecipientTypeDetails; $o.Name = [string]$g.DisplayName
                }
                catch { }
            }
            $cache[$Identity] = $o
            $o
        }
 
        Write-Host '  Getting shared and resource mailboxes...'
        $mbxs = @(Get-EXOMailbox -RecipientTypeDetails SharedMailbox, RoomMailbox, EquipmentMailbox -ResultSize Unlimited `
                                 -Properties GrantSendOnBehalfTo, ExternalDirectoryObjectId)
        $result.ResourceIds = @($mbxs | ForEach-Object { [string]$_.ExternalDirectoryObjectId })
        $shared = @($mbxs | Where-Object { $_.RecipientTypeDetails -eq 'SharedMailbox' })
        $result.SharedMailboxes = @($shared | ForEach-Object {
            [ordered]@{ Id = [string]$_.ExternalDirectoryObjectId; Smtp = [string]$_.PrimarySmtpAddress; Name = [string]$_.DisplayName }
        })
 
        $perms = [System.Collections.Generic.List[object]]::new()
        $n = 0
        foreach ($m in $shared) {
            $n++
            Write-Host "  [Mailbox $n/$($shared.Count)] $($m.PrimarySmtpAddress)"
            $id = [string]$m.PrimarySmtpAddress
            try {
                foreach ($p in Get-EXOMailboxPermission -Identity $id -ErrorAction Stop) {
                    if ($p.IsInherited -or $p.Deny -or $p.User -match '^NT AUTHORITY\\' -or $p.AccessRights -notcontains 'FullAccess') { continue }
                    $t = Resolve-Trustee ([string]$p.User)
                    $perms.Add([ordered]@{ Mailbox = $id; MailboxName = [string]$m.DisplayName; Permission = 'FullAccess'; Trustee = $t })
                }
            }
            catch { $perms.Add([ordered]@{ Mailbox = $id; MailboxName = [string]$m.DisplayName; Permission = 'ERROR FullAccess'; Trustee = @{ Raw = $_.Exception.Message } }) }
            try {
                foreach ($p in Get-EXORecipientPermission -Identity $id -AccessRights SendAs -ErrorAction Stop) {
                    if ($p.IsInherited -or $p.AccessControlType -ne 'Allow' -or $p.Trustee -match '^NT AUTHORITY\\') { continue }
                    $t = Resolve-Trustee ([string]$p.Trustee)
                    $perms.Add([ordered]@{ Mailbox = $id; MailboxName = [string]$m.DisplayName; Permission = 'SendAs'; Trustee = $t })
                }
            }
            catch { $perms.Add([ordered]@{ Mailbox = $id; MailboxName = [string]$m.DisplayName; Permission = 'ERROR SendAs'; Trustee = @{ Raw = $_.Exception.Message } }) }
            foreach ($sob in @($m.GrantSendOnBehalfTo)) {
                if (-not $sob) { continue }
                $t = Resolve-Trustee ([string]$sob)
                $perms.Add([ordered]@{ Mailbox = $id; MailboxName = [string]$m.DisplayName; Permission = 'SendOnBehalf'; Trustee = $t })
            }
        }
        $result.Permissions = $perms
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
    }
    catch { $result.Error = $_.Exception.Message }
    $result | ConvertTo-Json -Depth 8 -Compress | Set-Content -Path "$WorkerFile.out" -Encoding UTF8
    exit 0
}
 
# WORKER: SharePoint / PnP (separate process)
if ($Worker -eq 'Pnp') {
    $job      = Get-Content -Raw -Path $WorkerFile | ConvertFrom-Json
    $rowsFile = "$WorkerFile.rows.csv"
    $logFile  = "$WorkerFile.sites.csv"
    $tempLog  = $job.TempAdminLog
    $status   = [ordered]@{ Error = '' }
    $flagged  = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($f in @($job.Flagged)) { [void]$flagged.Add([string]$f) }
    $me = [string]$job.Me
 
    $skipTemplates = 'SRCHCEN#0', 'SPSMSITEHOST#0', 'APPCATALOG#0', 'REDIRECTSITE#0', 'EDISC#0', 'POINTPUBLISHINGHUB#0', 'POINTPUBLISHINGTOPIC#0'
    $skipLibraries = 'Form Templates', 'Style Library', 'Preservation Hold Library', 'Site Collection Images', 'Site Collection Documents'
    $skipLogins    = 'c:0(.s|true', 'c:0-.f|rolemanager|spo-grid-all-users', 'SHAREPOINT\system', 'c:0!.s|windows', 'app@sharepoint'
 
    function Write-Row {
        param($Ctx, $Scope, $ObjectPath, $Permission, $Via, $Kind, $Login, $Upn, $Email, $Title, $GroupId, $OwnersOnly)
        [pscustomobject][ordered]@{
            SiteTitle = $Ctx.Title; SiteUrl = $Ctx.Url; Scope = $Scope; ObjectPath = $ObjectPath; Permission = $Permission
            Via = $(if ($Via) { $Via } else { 'Direct' }); PrincipalKind = $Kind; Login = $Login; Upn = $Upn; Email = $Email
            Title = $Title; GroupId = $GroupId; OwnersOnly = [bool]$OwnersOnly
        } | Export-Csv -Path $rowsFile -Append -NoTypeInformation -Encoding UTF8
    }
    function Get-Results {
        # Handles both REST formats: nometadata (plain array) and verbose ({ results = [...] }).
        param($X)
        if ($null -eq $X) { return @() }
        if ($X -is [System.Collections.IEnumerable] -and $X -isnot [string]) { return @($X | Where-Object { $null -ne $_ }) }
        if ($X.PSObject.Properties['results']) { return @($X.results) }
        @($X)
    }
    function Get-Single  { param($X) if ($X.d) { $X.d } else { $X } }
    function Write-SiteLog {
        param($Url, $Title, $Status, $Detail)
        [pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); SiteUrl = $Url; Title = $Title; Status = $Status; Detail = $Detail } |
            Export-Csv -Path $logFile -Append -NoTypeInformation -Encoding UTF8
    }
    function Write-TempLog {
        param($Url, $Action, $Result)
        [pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); SiteUrl = $Url; Account = $me; Action = $Action; Result = $Result } |
            Export-Csv -Path $tempLog -Append -NoTypeInformation -Encoding UTF8
    }
    # One connection for each SharePoint host. REST calls use absolute URLs, so one
    # connection works for ALL sites on that host (no continuous sign-ins for each site).
    function Get-ConnFor {
        param([string]$Url)
        if ($Url -match '^https://[^/]+-my\.sharepoint\.com') {
            if (-not $script:myConn) {
                Write-Host "  Connecting to $($job.MyUrl) (one sign-in for all OneDrive sites)..."
                $script:myConn = Connect-PnPOnline -Url $job.MyUrl -Interactive -ClientId $job.ClientId -ReturnConnection
            }
            return $script:myConn
        }
        $script:rootConn
    }
    function Invoke-SPGet {
        param([string]$Url)
        $conn = Get-ConnFor $Url
        for ($try = 1; ; $try++) {
            try { return Invoke-PnPSPRestMethod -Url $Url -Method Get -Connection $conn }
            catch {
                $msg = $_.Exception.Message
                if ($try -lt 6 -and $msg -match '429|503|throttl|Too many requests|Server Unavailable') {
                    $wait = 10 * $try
                    Write-Host "  SharePoint throttling. Waiting $wait seconds..." -ForegroundColor Yellow
                    Start-Sleep -Seconds $wait
                    continue
                }
                throw
            }
        }
    }
    # Adds or removes a site collection admin through the tenant admin connection.
    function Set-TempSiteAdmin {
        param([string]$SiteUrl, [bool]$On)
        $ctx = Get-PnPContext -Connection $script:adminConn
        $tenant = New-Object Microsoft.Online.SharePoint.TenantAdministration.Tenant($ctx)
        $tenant.SetSiteAdmin($SiteUrl, "i:0#.f|membership|$me", $On)
        $ctx.ExecuteQuery()
    }
    function Get-SPRest {
        param([string]$Url, [int]$Max = 0)
        $all = [System.Collections.Generic.List[object]]::new()
        while ($Url) {
            $r = Invoke-SPGet $Url
            $vals = if ($null -ne $r.value) { $r.value } elseif ($r.d -and $null -ne $r.d.results) { $r.d.results } elseif ($r.d) { @($r.d) } else { @() }
            foreach ($v in @($vals)) { if ($null -ne $v) { $all.Add($v) } }
            $Url = if ($r.'odata.nextLink') { $r.'odata.nextLink' } elseif ($r.'@odata.nextLink') { $r.'@odata.nextLink' } elseif ($r.d -and $r.d.__next) { $r.d.__next } else { $null }
            if ($Max -gt 0 -and $all.Count -ge $Max) { break }
        }
        $all
    }
    function Get-Upn { param([string]$Login) if ($Login -match '\|([^|]+@[^|]+)$') { $Matches[1] } else { '' } }
 
    # Emits rows for one principal. SharePoint groups are expanded with $SpGroups.
    function Add-Principal {
        param($Member, [string]$Scope, [string]$ObjectPath, [string]$Permission, [string]$Via, $Ctx, $SpGroups)
        $login = [string]$Member.LoginName
        foreach ($s in $skipLogins) { if ($login -like "$s*") { return } }
        $ptype = [int]$Member.PrincipalType
 
        if ($ptype -eq 8) {
            # SharePoint group: expand
            $g = $SpGroups[[int]$Member.Id]
            $title = [string]$Member.Title
            $via2 = if ($title -like 'SharingLinks.*') { "Sharing link ($title)" } else { "SharePoint group: $title" }
            if ($Via) { $via2 = "$Via > $via2" }
            foreach ($u in @($g)) { if ($u) { Add-Principal -Member $u -Scope $Scope -ObjectPath $ObjectPath -Permission $Permission -Via $via2 -Ctx $Ctx -SpGroups @{} } }
            return
        }
        if ($ptype -eq 1) {
            $upn = Get-Upn $login
            $email = [string]$Member.Email
            if (-not ($flagged.Contains($upn) -or ($email -and $flagged.Contains($email)))) { return }
            Write-Row -Ctx $Ctx -Scope $Scope -ObjectPath $ObjectPath -Permission $Permission -Via $Via -Kind 'User' -Login $login -Upn $upn -Email $email -Title ([string]$Member.Title) -GroupId '' -OwnersOnly $false
            return
        }
        if ($ptype -eq 4 -and $login -match $guidRx) {
            $gid = $Matches[0]
            Write-Row -Ctx $Ctx -Scope $Scope -ObjectPath $ObjectPath -Permission $Permission -Via $Via -Kind 'EntraGroup' -Login $login -Upn '' -Email '' -Title ([string]$Member.Title) -GroupId $gid -OwnersOnly ($login -match '_o$')
        }
    }
 
    function Add-RoleAssignments {
        param([string]$ApiUrl, [string]$Scope, [string]$ObjectPath, $Ctx, $SpGroups)
        foreach ($ra in Get-SPRest "$ApiUrl/roleassignments?`$expand=Member,RoleDefinitionBindings") {
            $roles = @(Get-Results $ra.RoleDefinitionBindings | ForEach-Object { $_.Name } | Where-Object { $_ -and $_ -notmatch 'Limited Access' })
            if (-not $roles.Count) { continue }
            Add-Principal -Member $ra.Member -Scope $Scope -ObjectPath $ObjectPath -Permission ($roles -join ', ') -Via '' -Ctx $Ctx -SpGroups $SpGroups
        }
    }
 
    function Invoke-ScanWeb {
        param([string]$WebUrl, $Ctx, [bool]$IsRoot)
        $web = Get-Single (Invoke-SPGet "$WebUrl/_api/web?`$select=Title,Url,HasUniqueRoleAssignments")
        $wctx = @{ Title = $Ctx.Title; Url = $Ctx.Url }
 
        # SharePoint groups (site collection level) with members
        $spGroups = @{}
        foreach ($g in Get-SPRest "$WebUrl/_api/web/sitegroups?`$expand=Users") {
            $spGroups[[int]$g.Id] = @(Get-Results $g.Users)
        }
 
        if ($IsRoot) {
            foreach ($a in Get-SPRest "$WebUrl/_api/web/siteusers?`$filter=IsSiteAdmin eq true") {
                if ((Get-Upn ([string]$a.LoginName)) -eq $me -and $Ctx.TempAdded) { continue }
                Add-Principal -Member $a -Scope 'Site collection admin' -ObjectPath $WebUrl -Permission 'Site collection admin' -Via '' -Ctx $wctx -SpGroups $spGroups
            }
        }
        if ($IsRoot -or $web.HasUniqueRoleAssignments) {
            Add-RoleAssignments -ApiUrl "$WebUrl/_api/web" -Scope $(if ($IsRoot) { 'Site' } else { 'Subsite' }) -ObjectPath $WebUrl -Ctx $wctx -SpGroups $spGroups
        }
 
        # Document libraries
        $lists = Get-SPRest "$WebUrl/_api/web/lists?`$select=Id,Title,Hidden,BaseTemplate,BaseType,HasUniqueRoleAssignments,ItemCount,RootFolder/ServerRelativeUrl&`$expand=RootFolder"
        foreach ($l in $lists) {
            if ($l.Hidden -or [int]$l.BaseType -ne 1 -or $skipLibraries -contains $l.Title) { continue }
            $libPath = [string]$l.RootFolder.ServerRelativeUrl
            if ($l.HasUniqueRoleAssignments) {
                Add-RoleAssignments -ApiUrl "$WebUrl/_api/web/lists(guid'$($l.Id)')" -Scope 'Library' -ObjectPath $libPath -Ctx $wctx -SpGroups $spGroups
            }
            $items = Get-SPRest -Url "$WebUrl/_api/web/lists(guid'$($l.Id)')/items?`$select=Id,FileRef,FileSystemObjectType,HasUniqueRoleAssignments&`$top=5000" -Max $job.MaxItems
            foreach ($it in $items) {
                if (-not $it.HasUniqueRoleAssignments) { continue }
                $scope = if ([int]$it.FileSystemObjectType -eq 1) { 'Folder' } else { 'File' }
                Add-RoleAssignments -ApiUrl "$WebUrl/_api/web/lists(guid'$($l.Id)')/items($($it.Id))" -Scope $scope -ObjectPath ([string]$it.FileRef) -Ctx $wctx -SpGroups $spGroups
            }
        }
 
        # Subsites
        foreach ($sw in Get-SPRest "$WebUrl/_api/web/webs?`$select=Url") {
            Invoke-ScanWeb -WebUrl ([string]$sw.Url) -Ctx $Ctx -IsRoot $false
        }
    }
 
    try {
        Import-Module PnP.PowerShell
        # Sign-in 1 of 2: SharePoint admin center (site list, temporary admin add/remove)
        Write-Host "  Connecting to $($job.AdminUrl)..."
        $script:adminConn = Connect-PnPOnline -Url $job.AdminUrl -Interactive -ClientId $job.ClientId -ReturnConnection
 
        # Cleanup mode: remove temporary admins that a stopped run left behind
        if ($job.Cleanup) {
            $log = @(Import-Csv -Path $tempLog)
            $open = foreach ($grp in ($log | Group-Object SiteUrl)) {
                $last = $grp.Group | Select-Object -Last 1
                if ($last.Action -like 'Add*' -or $last.Result -like 'FAILED*') { $grp.Name }
            }
            Write-Host "  Sites with a temporary admin to remove: $(@($open).Count)"
            foreach ($u in @($open)) {
                try   { Set-TempSiteAdmin -SiteUrl $u -On $false; Write-TempLog $u 'Remove site collection admin' 'Done (cleanup)'; Write-Host "  Removed: $u" }
                catch { Write-TempLog $u 'Remove site collection admin' "FAILED: $($_.Exception.Message)"; Write-Host "  FAILED: $u  $($_.Exception.Message)" -ForegroundColor Red }
            }
            $status | ConvertTo-Json | Set-Content -Path "$WorkerFile.out" -Encoding UTF8
            exit 0
        }
 
        # Sign-in 2 of 2: SharePoint root site. This one connection reads ALL sites.
        Write-Host "  Connecting to $($job.RootUrl) (one sign-in for all sites)..."
        $script:rootConn = Connect-PnPOnline -Url $job.RootUrl -Interactive -ClientId $job.ClientId -ReturnConnection
        $script:myConn = $null
 
        $sites = @(Get-PnPTenantSite -Connection $script:adminConn -IncludeOneDriveSites:([bool]$job.IncludeOneDrive) |
                   Where-Object { $skipTemplates -notcontains $_.Template -and $_.LockState -ne 'NoAccess' })
        if (-not $job.IncludeOneDrive) { $sites = @($sites | Where-Object { $_.Url -notmatch '-my\.sharepoint\.com' }) }
        if (@($job.SiteUrls).Count) {
            $want = @($job.SiteUrls | ForEach-Object { ([string]$_).TrimEnd('/') })
            $sites = @($sites | Where-Object { $want -contains $_.Url.TrimEnd('/') })
        }
        Write-Host "  Sites to scan: $($sites.Count)"
 
        $n = 0
        foreach ($s in $sites) {
            $n++
            $url = $s.Url.TrimEnd('/')
            Write-Host "  [Site $n/$($sites.Count)] $url"
            $added = $false
            try {
                $isAdmin = $false
                try { $isAdmin = [bool](Get-Single (Invoke-SPGet "$url/_api/web/currentuser?`$select=IsSiteAdmin")).IsSiteAdmin } catch { }
 
                if (-not $isAdmin) {
                    if ($job.SiteAccess -ne 'TempAdmin') { Write-SiteLog $url $s.Title 'Access denied' 'Not a site collection admin (ReportOnly)'; continue }
                    Write-TempLog $url 'Add site collection admin' 'Started'
                    Set-TempSiteAdmin -SiteUrl $url -On $true
                    $added = $true
                    Write-TempLog $url 'Add site collection admin' 'Done'
                    Start-Sleep -Seconds 5   # Let the permission apply
                }
 
                Invoke-ScanWeb -WebUrl $url -Ctx @{ Title = $s.Title; Url = $url; TempAdded = $added } -IsRoot $true
                Write-SiteLog $url $s.Title 'Scanned' $(if ($added) { 'Temporary admin used' } else { '' })
            }
            catch {
                Write-SiteLog $url $s.Title 'Error' $_.Exception.Message
            }
            finally {
                if ($added) {
                    try {
                        Set-TempSiteAdmin -SiteUrl $url -On $false
                        Write-TempLog $url 'Remove site collection admin' 'Done'
                    }
                    catch {
                        Write-TempLog $url 'Remove site collection admin' "FAILED: $($_.Exception.Message)"
                        Write-Host "  WARNING: Could not remove you as admin from $url. Run the script with -CleanupTempAdminLog." -ForegroundColor Yellow
                    }
                }
            }
        }
    }
    catch { $status.Error = $_.Exception.Message }
    $status | ConvertTo-Json | Set-Content -Path "$WorkerFile.out" -Encoding UTF8
    exit 0
}
 

# MAIN
if ($CleanupTempAdminLog) {
    $CleanupTempAdminLog = (Resolve-Path $CleanupTempAdminLog).Path
    $OutputPath = Split-Path -Parent $CleanupTempAdminLog
    $Sections = @('SharePoint')
}
New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
$OutputPath = (Resolve-Path $OutputPath).Path
$nowUtc     = (Get-Date).ToUniversalTime()
 
if ((Test-Section 'SharePoint') -and -not $PnPClientId) {
    throw 'The SharePoint section needs -PnPClientId. Use -Sections Groups, SharedMailboxes to run without SharePoint.'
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
function Invoke-GraphBatch {
    # $Requests: list of @{ id = '...'; url = '/groups/...' }. Returns hashtable id -> list of items (or $null on error).
    param([object[]]$Requests)
    $out = @{}
    $queue = [System.Collections.Generic.Queue[object]]::new()
    foreach ($r in $Requests) { $queue.Enqueue($r) }
    $tries = @{}
    while ($queue.Count) {
        $chunk = @(); while ($queue.Count -and $chunk.Count -lt 20) { $chunk += $queue.Dequeue() }
        $body = @{ requests = @($chunk | ForEach-Object { @{ id = $_.id; method = 'GET'; url = $_.url } }) } | ConvertTo-Json -Depth 5
        $resp = Invoke-MgGraphRequest -Method POST -Uri 'https://graph.microsoft.com/v1.0/$batch' -Body $body -ContentType 'application/json' -OutputType PSObject
        $wait = 0
        foreach ($r in @($resp.responses)) {
            $req = $chunk | Where-Object { $_.id -eq $r.id } | Select-Object -First 1
            if ([int]$r.status -in 429, 503, 504) {
                $tries[$r.id] = 1 + [int]$tries[$r.id]
                if ($tries[$r.id] -le 6) { $queue.Enqueue($req); $wait = [math]::Max($wait, 5) } else { $out[$r.id] = $null }
                continue
            }
            if ([int]$r.status -ne 200) { $out[$r.id] = $null; continue }
            $items = [System.Collections.Generic.List[object]]::new()
            foreach ($v in @($r.body.value)) { if ($null -ne $v) { $items.Add($v) } }
            if ($r.body.'@odata.nextLink') { foreach ($v in Get-AllPages $r.body.'@odata.nextLink') { $items.Add($v) } }
            $out[$r.id] = $items
        }
        if ($wait) { Start-Sleep -Seconds $wait }
    }
    $out
}
function ConvertTo-UtcDate {
    param($Value)
    if (-not $Value) { return $null }
    $d = if ($Value -is [datetime]) { $Value } else { [datetime]::Parse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind) }
    if ($d.Year -lt 1900) { return $null }
    if ($d.Kind -eq [DateTimeKind]::Unspecified) { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc) }
    $d.ToUniversalTime()
}
function Format-LocalDate { param($UtcDate) if ($UtcDate) { $UtcDate.ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { '' } }
function Start-Worker {
    # Starts this script again in a new process. Returns the path of the job file.
    param([string]$Kind, [hashtable]$Job, [string]$Exe)
    $wf = Join-Path $OutputPath "_worker_$Kind.json"
    $Job | ConvertTo-Json -Depth 5 | Set-Content -Path $wf -Encoding UTF8
    & $Exe -NoProfile -File $PSCommandPath -Worker $Kind -WorkerFile $wf | Out-Host   # Out-Host: keep the worker output on screen, not in the return value
    $wf
}
 
# Cleanup mode: remove temporary site admins left by a stopped run
if ($CleanupTempAdminLog) {
    $pwsh = (Get-Command pwsh -ErrorAction SilentlyContinue).Source
    if (-not $pwsh) { throw 'PowerShell 7 (pwsh) is required for PnP.PowerShell.' }
    $log  = @(Import-Csv -Path $CleanupTempAdminLog)
    if (-not $log.Count) { Write-Host 'The log is empty. Nothing to clean up.'; return }
    $tenantName = ([uri]$log[0].SiteUrl).Host -replace '(-my)?\.sharepoint\.com$', ''
    $job = @{
        AdminUrl = "https://$tenantName-admin.sharepoint.com"; RootUrl = "https://$tenantName.sharepoint.com"
        MyUrl = "https://$tenantName-my.sharepoint.com"; ClientId = $PnPClientId; Me = [string]$log[0].Account
        Cleanup = $true; TempAdminLog = $CleanupTempAdminLog; Flagged = @(); SiteUrls = @()
    }
    Write-Host "Cleanup: removing temporary site admin '$($job.Me)' where the log shows no removal. Sign in when asked." -ForegroundColor Cyan
    $wf = Start-Worker -Kind 'Pnp' -Job $job -Exe $pwsh
    $st = if (Test-Path "$wf.out") { Get-Content -Raw "$wf.out" | ConvertFrom-Json } else { [pscustomobject]@{ Error = 'No data returned' } }
    Remove-Item "$wf", "$wf.out" -ErrorAction SilentlyContinue
    if ($st.Error) { Write-Host "ERROR: $($st.Error)" -ForegroundColor Red } else { Write-Host "Cleanup finished. See $CleanupTempAdminLog" -ForegroundColor Green }
    return
}
 
# Connect to Graph and get the users
foreach ($m in 'ExchangeOnlineManagement', 'PnP.PowerShell') {
    if (Get-Module $m) {
        Write-Host "WARNING: $m is loaded in this session. The Graph sign-in can fail. If it fails, open a NEW PowerShell window." -ForegroundColor Yellow
    }
}
$requiredScopes = 'User.Read.All', 'AuditLog.Read.All', 'GroupMember.Read.All', 'Organization.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
    $ctx = Get-MgContext
}
$me = ([string]$ctx.Account).ToLowerInvariant()
 
if (-not $SharePointTenant) {
    $org = (Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/organization?$select=verifiedDomains' -OutputType PSObject).value[0]
    $initial = @($org.verifiedDomains | Where-Object { $_.isInitial })[0].name
    $SharePointTenant = ($initial -split '\.')[0]
}
 
Write-Host 'Getting users and sign-in activity (this can take some minutes)...' -ForegroundColor Cyan
$sel = 'id,displayName,userPrincipalName,mail,accountEnabled,userType,createdDateTime,signInActivity,onPremisesSyncEnabled'
try   { $allUsers = Get-AllPages "https://graph.microsoft.com/v1.0/users?`$select=$sel&`$top=999" }
catch { $allUsers = Get-AllPages "https://graph.microsoft.com/v1.0/users?`$select=$sel&`$top=120" }
Write-Host "Users: $($allUsers.Count)" -ForegroundColor Cyan
 
$usersById = @{}
$flagged   = @{}   # id -> info
foreach ($u in $allUsers) {
    $usersById[[string]$u.id] = $u
    if ($ExcludeGuests -and $u.userType -eq 'Guest') { continue }
    $int  = ConvertTo-UtcDate $u.signInActivity.lastSignInDateTime
    $non  = ConvertTo-UtcDate $u.signInActivity.lastNonInteractiveSignInDateTime
    $last = @($int, $non | Where-Object { $_ }) | Sort-Object -Descending | Select-Object -First 1
    $created = ConvertTo-UtcDate $u.createdDateTime
    $reasons = @()
    if (-not $u.accountEnabled) { $reasons += 'Disabled' }
    if ($last) {
        $days = [int][math]::Floor(($nowUtc - $last).TotalDays)
        if ($days -gt $InactiveDays) { $reasons += "No sign-in for $days days" }
    }
    elseif (-not $created -or ($nowUtc - $created).TotalDays -gt $InactiveDays) { $reasons += 'Never signed in' }
    if (-not $reasons.Count) { continue }
    $flagged[[string]$u.id] = [pscustomobject][ordered]@{
        UserPrincipalName       = $u.userPrincipalName
        DisplayName             = $u.displayName
        UserType                = $u.userType
        AccountEnabled          = $u.accountEnabled
        Source                  = if ($u.onPremisesSyncEnabled) { 'Synced (AD)' } else { 'Cloud' }
        Reason                  = $reasons -join '; '
        LastInteractiveSignIn   = Format-LocalDate $int
        LastNonInteractiveSignIn= Format-LocalDate $non
        DaysSinceLastSignIn     = if ($last) { [int][math]::Floor(($nowUtc - $last).TotalDays) } else { '' }
        Created                 = Format-LocalDate $created
        IsResourceMailbox       = $false
        Id                      = [string]$u.id
    }
}
Write-Host "Flagged users (disabled or no sign-in for $InactiveDays days): $($flagged.Count)" -ForegroundColor Yellow
 
# Group expansion (transitive users), cached
$groupCache = @{}
function Get-GroupUsers {
    param([string]$GroupId, [bool]$OwnersOnly = $false)
    $key = "$GroupId|$OwnersOnly"
    if (-not $groupCache.ContainsKey($key)) {
        $rel = if ($OwnersOnly) { 'owners' } else { 'transitiveMembers' }
        try   { $groupCache[$key] = @(Get-AllPages "https://graph.microsoft.com/v1.0/groups/$GroupId/$rel/microsoft.graph.user?`$select=id" | ForEach-Object { [string]$_.id }) }
        catch { $groupCache[$key] = @() }
    }
    $groupCache[$key]
}
$groupNameCache = @{}
function Get-GroupName {
    param([string]$GroupId)
    if (-not $groupNameCache.ContainsKey($GroupId)) {
        try   { $groupNameCache[$GroupId] = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/groups/$GroupId`?`$select=displayName" -OutputType PSObject).displayName }
        catch { $groupNameCache[$GroupId] = $GroupId }
    }
    $groupNameCache[$GroupId]
}
 
$outMailbox = [System.Collections.Generic.List[object]]::new()
$outGroups  = [System.Collections.Generic.List[object]]::new()
$outSP      = [System.Collections.Generic.List[object]]::new()
$exe        = (Get-Process -Id $PID).Path
 
# Shared mailboxes (Exchange worker)
if (Test-Section 'SharedMailboxes') {
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {
        Write-Host 'WARNING: ExchangeOnlineManagement is not installed. SharedMailboxes is skipped.' -ForegroundColor Yellow
    }
    else {
        Write-Host "`nShared mailboxes: starting Exchange Online in a separate process. Sign in when asked." -ForegroundColor Cyan
        $wf = Start-Worker -Kind 'Exo' -Job @{} -Exe $exe
        $exo = if (Test-Path "$wf.out") { Get-Content -Raw "$wf.out" | ConvertFrom-Json } else { [pscustomobject]@{ Error = 'No data returned' } }
        Remove-Item "$wf*" -ErrorAction SilentlyContinue
        if ($exo.Error) { Write-Host "WARNING: Exchange part failed: $($exo.Error)" -ForegroundColor Yellow }
        else {
            # Shared/room/equipment mailbox accounts are disabled by design: mark them
            foreach ($rid in @($exo.ResourceIds)) { if ($rid -and $flagged.ContainsKey($rid)) { $flagged[$rid].IsResourceMailbox = $true } }
 
            function New-MbxRow {
                param($P, $Upn, $Name, $Reason, $Via, $Trustee)
                [pscustomobject][ordered]@{
                    SharedMailbox = $P.Mailbox; MailboxName = $P.MailboxName; Permission = $P.Permission
                    UserPrincipalName = $Upn; DisplayName = $Name; Reason = $Reason; Via = $Via; Trustee = $Trustee
                }
            }
            foreach ($p in @($exo.Permissions)) {
                $t = $p.Trustee
                if ($p.Permission -like 'ERROR*') {
                    $outMailbox.Add((New-MbxRow $p '' '' "Read error: $($t.Raw)" '' '')); continue
                }
                if ($t.Type -eq 'Unresolved') {
                    $outMailbox.Add((New-MbxRow $p '' '' 'Unresolved trustee (probably a deleted account)' 'Direct' $t.Raw)); continue
                }
                $ids = @(); $via = 'Direct'
                if ($t.Type -match 'Group') { $ids = Get-GroupUsers $t.Id; $via = "Group: $($t.Name)" }
                elseif ($t.Id) { $ids = @($t.Id) }
                foreach ($id in $ids) {
                    if (-not $flagged.ContainsKey($id) -or $flagged[$id].IsResourceMailbox) { continue }
                    $f = $flagged[$id]
                    $outMailbox.Add((New-MbxRow $p $f.UserPrincipalName $f.DisplayName $f.Reason $via $t.Raw))
                }
            }
            Write-Host "Shared mailboxes checked: $(@($exo.SharedMailboxes).Count) | Findings: $($outMailbox.Count)" -ForegroundColor Cyan
        }
    }
}
$activeFlagged = @{}
foreach ($k in $flagged.Keys) { if (-not $flagged[$k].IsResourceMailbox) { $activeFlagged[$k] = $flagged[$k] } }
 
# Non-dynamic groups (Graph)
if (Test-Section 'Groups') {
    Write-Host "`nGetting groups..." -ForegroundColor Cyan
    $groups = @(Get-AllPages 'https://graph.microsoft.com/v1.0/groups?$select=id,displayName,groupTypes,mailEnabled,securityEnabled,onPremisesSyncEnabled,mail&$top=999' |
                Where-Object { @($_.groupTypes) -notcontains 'DynamicMembership' })
    Write-Host "Non-dynamic groups: $($groups.Count)" -ForegroundColor Cyan
    $reqs = foreach ($g in $groups) {
        @{ id = "m_$($g.id)"; url = "/groups/$($g.id)/members/microsoft.graph.user?`$select=id&`$top=999" }
        @{ id = "o_$($g.id)"; url = "/groups/$($g.id)/owners/microsoft.graph.user?`$select=id&`$top=999" }
    }
    $res = Invoke-GraphBatch -Requests @($reqs)
    foreach ($g in $groups) {
        $type = if (@($g.groupTypes) -contains 'Unified') { 'Microsoft 365' }
                elseif ($g.mailEnabled -and $g.securityEnabled) { 'Mail-enabled security' }
                elseif ($g.securityEnabled) { 'Security' } else { 'Distribution' }
        foreach ($role in 'Member', 'Owner') {
            $items = $res["$(if ($role -eq 'Member') { 'm' } else { 'o' })_$($g.id)"]
            foreach ($it in @($items)) {
                if (-not $it) { continue }
                $id = [string]$it.id
                if (-not $activeFlagged.ContainsKey($id)) { continue }
                $f = $activeFlagged[$id]
                $outGroups.Add([pscustomobject][ordered]@{
                    GroupName = $g.displayName; GroupType = $type; GroupSource = $(if ($g.onPremisesSyncEnabled) { 'Synced (AD)' } else { 'Cloud' })
                    GroupMail = $g.mail; Role = $role
                    UserPrincipalName = $f.UserPrincipalName; DisplayName = $f.DisplayName; Reason = $f.Reason
                    DaysSinceLastSignIn = $f.DaysSinceLastSignIn; GroupId = $g.id
                })
            }
        }
    }
    Write-Host "Group findings: $($outGroups.Count)" -ForegroundColor Cyan
}
 
# SharePoint (PnP worker)
if (Test-Section 'SharePoint') {
    $pwsh = (Get-Command pwsh -ErrorAction SilentlyContinue).Source
    if (-not $pwsh) { Write-Host 'WARNING: PowerShell 7 (pwsh) is not installed. PnP.PowerShell needs it. SharePoint is skipped.' -ForegroundColor Yellow }
    else {
        $flagList = [System.Collections.Generic.List[string]]::new()
        foreach ($f in $activeFlagged.Values) {
            $flagList.Add(([string]$f.UserPrincipalName).ToLowerInvariant())
            $u = $usersById[$f.Id]; if ($u.mail) { $flagList.Add(([string]$u.mail).ToLowerInvariant()) }
        }
        $tempLog = Join-Path $OutputPath 'TempSiteAdminLog.csv'
        $job = @{
            AdminUrl = "https://$SharePointTenant-admin.sharepoint.com"; RootUrl = "https://$SharePointTenant.sharepoint.com"
            MyUrl = "https://$SharePointTenant-my.sharepoint.com"; ClientId = $PnPClientId; Me = $me; Cleanup = $false
            SiteAccess = $SiteAccess; SiteUrls = @($SiteUrl | Where-Object { $_ }); IncludeOneDrive = [bool]$IncludeOneDrive
            MaxItems = $MaxItemsPerLibrary; Flagged = $flagList; TempAdminLog = $tempLog
        }
        Write-Host "`nSharePoint: starting PnP in a separate process. Sign in when asked." -ForegroundColor Cyan
        if ($SiteAccess -eq 'TempAdmin') { Write-Host "TempAdmin is ON: you are added as site collection admin where needed, then removed. Log: $tempLog" -ForegroundColor Yellow }
        $wf = Start-Worker -Kind 'Pnp' -Job $job -Exe $pwsh
        $st = if (Test-Path "$wf.out") { Get-Content -Raw "$wf.out" | ConvertFrom-Json } else { [pscustomobject]@{ Error = 'No data returned' } }
        if ($st.Error) { Write-Host "WARNING: SharePoint part failed: $($st.Error)" -ForegroundColor Yellow }
        if (Test-Path "$wf.sites.csv") { Move-Item "$wf.sites.csv" (Join-Path $OutputPath 'SharePointScanLog.csv') -Force }
 
        if (Test-Path "$wf.rows.csv") {
            $byUpn = @{}
            foreach ($f in $activeFlagged.Values) {
                $byUpn[([string]$f.UserPrincipalName).ToLowerInvariant()] = $f
                $u = $usersById[$f.Id]; if ($u.mail) { $byUpn[([string]$u.mail).ToLowerInvariant()] = $f }
            }
            foreach ($r in Import-Csv "$wf.rows.csv") {
                $hits = @()
                if ($r.PrincipalKind -eq 'User') {
                    $f = $byUpn[([string]$r.Upn).ToLowerInvariant()]; if (-not $f -and $r.Email) { $f = $byUpn[([string]$r.Email).ToLowerInvariant()] }
                    if ($f) { $hits += [pscustomobject]@{ F = $f; Via = $r.Via } }
                }
                else {
                    $gname = Get-GroupName $r.GroupId
                    $kind = if ($r.OwnersOnly -eq 'True') { 'owners' } else { 'members' }
                    foreach ($id in Get-GroupUsers $r.GroupId ($r.OwnersOnly -eq 'True')) {
                        if ($activeFlagged.ContainsKey($id)) {
                            $via = if ($r.Via -and $r.Via -ne 'Direct') { "$($r.Via) > Entra group: $gname ($kind)" } else { "Entra group: $gname ($kind)" }
                            $hits += [pscustomobject]@{ F = $activeFlagged[$id]; Via = $via }
                        }
                    }
                }
                foreach ($h in $hits) {
                    $outSP.Add([pscustomobject][ordered]@{
                        SiteTitle = $r.SiteTitle; SiteUrl = $r.SiteUrl; Scope = $r.Scope; ObjectPath = $r.ObjectPath; Permission = $r.Permission
                        UserPrincipalName = $h.F.UserPrincipalName; DisplayName = $h.F.DisplayName; Reason = $h.F.Reason; Via = $h.Via
                    })
                }
            }
        }
        Remove-Item "$wf", "$wf.out", "$wf.rows.csv" -ErrorAction SilentlyContinue
        Write-Host "SharePoint findings: $($outSP.Count)" -ForegroundColor Cyan
 
        if (Test-Path $tempLog) {
            $failed = @(Import-Csv $tempLog | Where-Object { $_.Result -like 'FAILED*' })
            if ($failed.Count) { Write-Host "WARNING: $($failed.Count) temporary admin removal(s) FAILED. Run the script again with: -PnPClientId $PnPClientId -CleanupTempAdminLog `"$tempLog`"" -ForegroundColor Red }
        }
    }
}
 
# Export
$outSP = @($outSP | Sort-Object SiteUrl, ObjectPath, UserPrincipalName, Via -Unique)
$summary = foreach ($f in $flagged.Values) {
    $upn = $f.UserPrincipalName
    $f | Select-Object *,
        @{ n = 'GroupFindings';         e = { @($outGroups  | Where-Object UserPrincipalName -eq $upn).Count } },
        @{ n = 'SharedMailboxFindings'; e = { @($outMailbox | Where-Object UserPrincipalName -eq $upn).Count } },
        @{ n = 'SharePointFindings';    e = { @($outSP      | Where-Object UserPrincipalName -eq $upn).Count } }
}
 
function Export-Part {
    param($Data, [string]$Name)
    $path = Join-Path $OutputPath "$Name.csv"
    $arr = @($Data)
    if ($arr.Count) { $arr | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8 } else { 'No records' | Set-Content -Path $path -Encoding UTF8 }
    Write-Host ("  {0,-30} {1,7} rows" -f "$Name.csv", $arr.Count)
}
Write-Host "`nReport folder: $OutputPath" -ForegroundColor Green
Export-Part ($summary | Sort-Object @{ e = { $_.GroupFindings + $_.SharedMailboxFindings + $_.SharePointFindings }; Descending = $true }, UserPrincipalName) 'FlaggedUsers'
if (Test-Section 'Groups')          { Export-Part ($outGroups  | Sort-Object GroupName, Role, UserPrincipalName) 'GroupMemberships' }
if (Test-Section 'SharedMailboxes') { Export-Part ($outMailbox | Sort-Object SharedMailbox, Permission, UserPrincipalName) 'SharedMailboxPermissions' }
if (Test-Section 'SharePoint')      { Export-Part $outSP 'SharePointPermissions' }
 
Write-Host "`nNote: Shared, room, and equipment mailbox accounts are in FlaggedUsers.csv (IsResourceMailbox = True) but are not used in the findings." -ForegroundColor Cyan
 