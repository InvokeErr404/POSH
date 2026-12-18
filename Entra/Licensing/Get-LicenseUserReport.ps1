<#
.SYNOPSIS
    Reports user account status and license assignment (direct or group).
 
.DESCRIPTION
    1. The script connects to Microsoft Graph.
    2. The script shows a license menu. You select one or more licenses.
    3. For each email address in the CSV, the script:
         - Finds the user in Entra ID (by UPN, then mail, then proxyAddresses).
         - Reports if the account is enabled or disabled.
         - Reports if each selected license is assigned directly, through a group, or both.
         - Reports the names of the assigning groups and any assignment errors.
    4. The script writes one row for each user and each selected license to a CSV report.
 
.PARAMETER CsvPath
    Path to the input CSV file.
 
.PARAMETER EmailColumn
    Name of the column that contains the email addresses. Default: Email.
 
.PARAMETER License
    Optional. Skips the menu. Use one or more of these values:
    M365E3, O365E3, M365E5, O365E5, M365F3, O365F3, EXOP1, EXOP2
 
.PARAMETER OutputPath
    Path to the output CSV report.
 
.EXAMPLE
    .\Get-LicenseReport.ps1 -CsvPath .\users.csv
    Shows the license menu.
 
.EXAMPLE
    .\Get-LicenseReport.ps1 -CsvPath .\users.csv -License M365E3, EXOP2
    Runs without the menu.
 
.NOTES
    Requires: Microsoft.Graph.Authentication, Microsoft.Graph.Users,
              Microsoft.Graph.Groups, Microsoft.Graph.Identity.DirectoryManagement
    Scopes:   User.Read.All, Group.Read.All, Organization.Read.All
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ -PathType Leaf })]
    [string]$CsvPath,
 
    [string]$EmailColumn = 'Email',
 
    [ValidateSet('M365E3', 'O365E3', 'M365E5', 'O365E5', 'M365F3', 'O365F3', 'EXOP1', 'EXOP2')]
    [string[]]$License,
 
    [string]$OutputPath = ".\LicenseReport_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
)
 
$ErrorActionPreference = 'Stop'
 
# License catalog
# Each entry can map to more than one SKU part number (for example, "no Teams" versions).
# To add a license, add a line below. Get part numbers with: Get-MgSubscribedSku | Select SkuPartNumber
$catalog = @(
    [pscustomobject]@{ Key = 'M365E3'; Name = 'Microsoft 365 E3';         Skus = @('SPE_E3', 'Microsoft_365_E3_(no_Teams)') }
    [pscustomobject]@{ Key = 'O365E3'; Name = 'Office 365 E3';            Skus = @('ENTERPRISEPACK', 'Office_365_E3_(no_Teams)') }
    [pscustomobject]@{ Key = 'M365E5'; Name = 'Microsoft 365 E5';         Skus = @('SPE_E5', 'Microsoft_365_E5_(no_Teams)') }
    [pscustomobject]@{ Key = 'O365E5'; Name = 'Office 365 E5';            Skus = @('ENTERPRISEPREMIUM', 'ENTERPRISEPREMIUM_NOPSTNCONF', 'Office_365_E5_(no_Teams)') }
    [pscustomobject]@{ Key = 'M365F3'; Name = 'Microsoft 365 F3';         Skus = @('SPE_F1') }
    [pscustomobject]@{ Key = 'O365F3'; Name = 'Office 365 F3';            Skus = @('DESKLESSPACK') }
    [pscustomobject]@{ Key = 'EXOP1';  Name = 'Exchange Online (Plan 1)'; Skus = @('EXCHANGESTANDARD') }
    [pscustomobject]@{ Key = 'EXOP2';  Name = 'Exchange Online (Plan 2)'; Skus = @('EXCHANGEENTERPRISE') }
)
 
# Connect to Microsoft Graph
$requiredScopes = 'User.Read.All', 'Group.Read.All', 'Organization.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}
 
# Read the CSV (validate before the menu)
$rows = @(Import-Csv -Path $CsvPath)
if ($rows.Count -eq 0) { throw "The CSV file is empty: $CsvPath" }
if ($rows[0].PSObject.Properties.Name -notcontains $EmailColumn) {
    throw "Column '$EmailColumn' is not in the CSV. Columns found: " +
          ($rows[0].PSObject.Properties.Name -join ', ')
}
 
# Match the catalog to the tenant SKUs
$tenantSkus = @(Get-MgSubscribedSku -All)
foreach ($entry in $catalog) {
    $found = @($tenantSkus | Where-Object { $entry.Skus -contains $_.SkuPartNumber })
    $entry | Add-Member -NotePropertyName TenantSkus -NotePropertyValue $found
    $entry | Add-Member -NotePropertyName InTenant   -NotePropertyValue ($found.Count -gt 0)
    $entry | Add-Member -NotePropertyName Units      -NotePropertyValue $(
        if ($found.Count) {
            $used  = ($found | Measure-Object -Property ConsumedUnits -Sum).Sum
            $total = ($found | ForEach-Object { $_.PrepaidUnits.Enabled } | Measure-Object -Sum).Sum
            "$used / $total used"
        } else { 'Not in tenant' })
}
 
# License selection
function Show-LicenseMenu {
    Write-Host "`nSelect the license(s) to check:`n" -ForegroundColor Cyan
    for ($n = 0; $n -lt $catalog.Count; $n++) {
        $e = $catalog[$n]
        $color = if ($e.InTenant) { 'White' } else { 'DarkGray' }
        Write-Host ("  {0,2}. {1,-26} {2}" -f ($n + 1), $e.Name, $e.Units) -ForegroundColor $color
    }
    Write-Host ("  {0,2}. {1}" -f 'A', 'All licenses in the tenant from this list')
    Write-Host ("  {0,2}. {1}" -f 'Q', 'Quit')
 
    while ($true) {
        $answer = (Read-Host "`nType one or more numbers, separated by commas (example: 1,7)").Trim()
        if ($answer -match '^[Qq]$') { Write-Host 'Stopped by the user.'; exit 0 }
        if ($answer -match '^[Aa]$') { return @($catalog | Where-Object InTenant) }
 
        $picks = @($answer -split '[,\s]+' | Where-Object { $_ })
        $bad   = @($picks | Where-Object { $_ -notmatch '^\d+$' -or [int]$_ -lt 1 -or [int]$_ -gt $catalog.Count })
        if ($picks.Count -eq 0 -or $bad.Count) {
            Write-Host "Not a valid selection: $($bad -join ', '). Try again." -ForegroundColor Yellow
            continue
        }
        return @($picks | Sort-Object { [int]$_ } -Unique | ForEach-Object { $catalog[[int]$_ - 1] })
    }
}
 
$selected = if ($License) {
    @($catalog | Where-Object { $License -contains $_.Key })
} else {
    Show-LicenseMenu
}
 
$missing  = @($selected | Where-Object { -not $_.InTenant })
foreach ($m in $missing) {
    Write-Host "WARNING: '$($m.Name)' is not in this tenant. The report shows 'Not assigned' for it." -ForegroundColor Yellow
}
if ($selected.Count -eq 0) { throw 'No license selected.' }
 
# SkuId -> catalog entry and part number
$skuMap = @{}
foreach ($e in $selected) {
    foreach ($s in $e.TenantSkus) {
        $skuMap[[string]$s.SkuId] = [pscustomobject]@{ Key = $e.Key; PartNumber = $s.SkuPartNumber }
    }
}
Write-Host "`nChecking: $(($selected.Name) -join ', ')" -ForegroundColor Cyan
 
# Helper functions
$groupCache = @{}
function Get-GroupName {
    param([string]$GroupId)
    if (-not $groupCache.ContainsKey($GroupId)) {
        try   { $groupCache[$GroupId] = (Get-MgGroup -GroupId $GroupId -Property displayName).DisplayName }
        catch { $groupCache[$GroupId] = "<unknown group $GroupId>" }
    }
    $groupCache[$GroupId]
}
 
$userProps = 'id', 'displayName', 'userPrincipalName', 'mail', 'accountEnabled',
             'onPremisesSyncEnabled', 'licenseAssignmentStates'
 
function Find-User {
    param([string]$Email)
    $safe = $Email.Replace("'", "''")
 
    # UPN or primary mail
    $u = @(Get-MgUser -Filter "userPrincipalName eq '$safe' or mail eq '$safe'" -Property $userProps -All)
    if ($u.Count -gt 0) { return $u }
 
    # Alias in proxyAddresses
    $u = @(Get-MgUser -Filter "proxyAddresses/any(p:p eq 'smtp:$safe')" -Property $userProps `
                      -ConsistencyLevel eventual -CountVariable cnt -All)
    return $u
}
 
function Get-PathName {
    param($State)
    if ($State.AssignedByGroup) { Get-GroupName $State.AssignedByGroup } else { 'Direct' }
}
 
# Build the report
$total  = $rows.Count
$i      = 0
$report = foreach ($row in $rows) {
    $i++
    $email = "$($row.$EmailColumn)".Trim()
    Write-Progress -Activity 'Checking users' -Status $email -PercentComplete (($i / $total) * 100)
    if (-not $email) { continue }
 
    # User lookup (once for each email)
    $user       = $null
    $userNote   = ''
    $lookupFail = $false
    try {
        $found = @(Find-User -Email $email)
        if ($found.Count -gt 1) { $userNote = "$($found.Count) users match this address. Report shows the first match." }
        if ($found.Count -ge 1) { $user = $found[0] }
    }
    catch {
        $lookupFail = $true
        $userNote   = "Lookup error: $($_.Exception.Message)"
    }
 
    # One row for each selected license
    foreach ($lic in $selected) {
        $result = [ordered]@{
            InputEmail        = $email
            Found             = [bool]$user
            DisplayName       = ''
            UserPrincipalName = ''
            AccountStatus     = ''
            Source            = ''
            License           = $lic.Name
            Assigned          = $false
            SkuPartNumber     = ''
            AssignmentType    = ''
            AssigningGroups   = ''
            AssignmentState   = ''
            AssignmentError   = ''
            Notes             = $userNote
        }
 
        if ($lookupFail) {
            $result.AccountStatus  = 'Lookup error'
            $result.AssignmentType = 'N/A'
            [pscustomobject]$result
            continue
        }
        if (-not $user) {
            $result.AccountStatus  = 'Not found'
            $result.AssignmentType = 'N/A'
            [pscustomobject]$result
            continue
        }
 
        $result.DisplayName       = $user.DisplayName
        $result.UserPrincipalName = $user.UserPrincipalName
        $result.AccountStatus     = if ($user.AccountEnabled) { 'Enabled' } else { 'Disabled' }
        $result.Source            = if ($user.OnPremisesSyncEnabled) { 'Synced (AD)' } else { 'Cloud' }
 
        # One entry exists for each assignment path (direct / each group).
        $states = @($user.LicenseAssignmentStates | Where-Object {
            $skuMap.ContainsKey([string]$_.SkuId) -and $skuMap[[string]$_.SkuId].Key -eq $lic.Key
        })
 
        if ($states.Count -eq 0) {
            $result.AssignmentType = 'Not assigned'
            if (-not $lic.InTenant) {
                $result.Notes = (($result.Notes, 'License is not in the tenant.') | Where-Object { $_ }) -join ' '
            }
            [pscustomobject]$result
            continue
        }
 
        $direct   = @($states | Where-Object { [string]::IsNullOrEmpty($_.AssignedByGroup) })
        $viaGroup = @($states | Where-Object { -not [string]::IsNullOrEmpty($_.AssignedByGroup) })
 
        $result.Assigned        = $true
        $result.SkuPartNumber   = ($states | ForEach-Object { $skuMap[[string]$_.SkuId].PartNumber } | Sort-Object -Unique) -join '; '
        $result.AssignmentType  = if     ($direct.Count -and $viaGroup.Count) { 'Direct + Group' }
                                  elseif ($direct.Count)                      { 'Direct' }
                                  else                                        { 'Group' }
        $result.AssigningGroups = ($viaGroup | ForEach-Object { Get-GroupName $_.AssignedByGroup } | Sort-Object -Unique) -join '; '
        $result.AssignmentState = ($states | ForEach-Object { "$(Get-PathName $_): $($_.State)" }) -join '; '
        $result.AssignmentError = ($states | Where-Object { $_.Error -and $_.Error -ne 'None' } |
                                   ForEach-Object { "$(Get-PathName $_): $($_.Error)" }) -join '; '
 
        if ($result.AccountStatus -eq 'Disabled') {
            $result.Notes = (($result.Notes, 'Disabled account uses this license.') | Where-Object { $_ }) -join ' '
        }
 
        [pscustomobject]$result
    }
}
Write-Progress -Activity 'Checking users' -Completed
 
# Export and show a summary
$report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
 
Write-Host "`nReport written to: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green
 
Write-Host "`nAccount status (unique users):" -ForegroundColor Cyan
$report | Sort-Object InputEmail -Unique | Group-Object AccountStatus |
    Select-Object Name, Count | Format-Table -AutoSize | Out-String | Write-Host
 
Write-Host "Assignment type by license:" -ForegroundColor Cyan
$report | Group-Object License, AssignmentType | ForEach-Object {
    [pscustomobject]@{ License = $_.Group[0].License; AssignmentType = $_.Group[0].AssignmentType; Count = $_.Count }
} | Sort-Object License, AssignmentType | Format-Table -AutoSize | Out-String | Write-Host
 
$errs = @($report | Where-Object { $_.AssignmentError })
if ($errs.Count) {
    Write-Host "$($errs.Count) row(s) have license assignment errors. See the AssignmentError column." -ForegroundColor Yellow
}
 