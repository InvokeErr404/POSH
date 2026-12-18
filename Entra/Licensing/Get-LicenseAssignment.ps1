<#
.SYNOPSIS
    Reports which users have E3, E5, or F3 licenses, and whether each license is
    assigned directly, through a group, or both.
 
.DESCRIPTION
    Uses the Microsoft Graph PowerShell SDK. Reads each user's
    licenseAssignmentStates property:
      - assignedByGroup = $null  -> direct assignment
      - assignedByGroup = <id>   -> group-based assignment
    A user can have the same SKU from both paths. The script reports "Both".
 
    Output:
      1. Detail CSV  - one row for each user and each matched SKU
      2. Summary CSV - one row for each user
      3. Console summary of counts
 
.PARAMETER OutputFolder
    Folder for the CSV files. Default is the current folder.
 
.PARAMETER IncludeCompliance
    Also report E5 Compliance and Teams Premium SKUs (related to meeting
    sensitivity labels).
 
.PARAMETER ListTenantSkus
    Show all SKUs in the tenant only
 
.EXAMPLE
    .\Get-LicenseAssignments.ps1
    .\Get-LicenseAssignments.ps1 -IncludeCompliance -OutputFolder C:\Reports
    .\Get-LicenseAssignments.ps1 -ListTenantSkus
 
.NOTES
    Requires:  Install-Module Microsoft.Graph -Scope CurrentUser
    Scopes:    User.Read.All, Group.Read.All, Organization.Read.All
    Read-only. The script does not change any license.
#>
 
[CmdletBinding()]
param(
    [string]$OutputFolder = (Get-Location).Path,
    [switch]$IncludeCompliance,
    [switch]$ListTenantSkus
)
 
$ErrorActionPreference = 'Stop'
 
# SKU part numbers to match
# Friendly name for each known SKU part number. Add to this list if -ListTenantSkus shows a SKU that is not here.
$TargetSkus = @{
    # E3
    'ENTERPRISEPACK'                  = 'Office 365 E3'
    'ENTERPRISEPACK_USGOV_GCCHIGH'    = 'Office 365 E3 (GCC High)'
    'ENTERPRISEPACK_GOV'              = 'Office 365 G3'
    'SPE_E3'                          = 'Microsoft 365 E3'
    'SPE_E3_USGOV_GCCHIGH'            = 'Microsoft 365 E3 (GCC High)'
    'O365_w/o_Teams_Bundle_M3'        = 'Microsoft 365 E3 (no Teams)'
    'Microsoft_365_E3_(no_Teams)'     = 'Microsoft 365 E3 (no Teams)'
    'Office_365_E3_(no_Teams)'        = 'Office 365 E3 (no Teams)'
    'O365_E3_(no_Teams)'              = 'Office 365 E3 (no Teams)'
    # E5
    'ENTERPRISEPREMIUM'               = 'Office 365 E5'
    'ENTERPRISEPREMIUM_NOPSTNCONF'    = 'Office 365 E5 (no Audio Conferencing)'
    'SPE_E5'                          = 'Microsoft 365 E5'
    'SPE_E5_USGOV_GCCHIGH'            = 'Microsoft 365 E5 (GCC High)'
    'O365_w/o_Teams_Bundle_M5'        = 'Microsoft 365 E5 (no Teams)'
    'Microsoft_365_E5_(no_Teams)'     = 'Microsoft 365 E5 (no Teams)'
    'Office_365_E5_(no_Teams)'        = 'Office 365 E5 (no Teams)'
    'O365_E5_(no_Teams)'              = 'Office 365 E5 (no Teams)'
    # F3
    'DESKLESSPACK'                    = 'Office 365 F3'
    'SPE_F1'                          = 'Microsoft 365 F3'
    'M365_F1'                         = 'Microsoft 365 F1'
}
 
if ($IncludeCompliance) {
    $TargetSkus['INFORMATION_PROTECTION_COMPLIANCE'] = 'Microsoft 365 E5 Compliance'
    $TargetSkus['M365_E5_COMPLIANCE']                = 'Microsoft 365 E5 Compliance'
    $TargetSkus['SPE_F5_COMPSEC']                    = 'Microsoft 365 F5 Security + Compliance'
    $TargetSkus['SPE_F5_COMP']                       = 'Microsoft 365 F5 Compliance'
    $TargetSkus['Microsoft_Teams_Premium']           = 'Teams Premium'
}
 
# Fallback: catch SKUs with E3/E5/F3 in the name that the list does not have.
$FallbackPattern = '(^|[_\W])(E3|E5|F3)([_\W]|$)'
 
# Connect
$scopes = 'User.Read.All', 'Group.Read.All', 'Organization.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($scopes | Where-Object { $_ -notin $ctx.Scopes })) {
    Connect-MgGraph -Scopes $scopes -NoWelcome
}
 
# Get tenant SKUs
Write-Host 'Reading tenant SKUs...' -ForegroundColor Cyan
$tenantSkus = Get-MgSubscribedSku -All
 
if ($ListTenantSkus) {
    $tenantSkus |
        Select-Object SkuPartNumber, SkuId,
            @{n='Enabled';  e={$_.PrepaidUnits.Enabled}},
            ConsumedUnits |
        Sort-Object SkuPartNumber |
        Format-Table -AutoSize
    return
}
 
# Map SkuId -> friendly name, only for SKUs report
$SkuMap = @{}
foreach ($s in $tenantSkus) {
    $name = $null
    if ($TargetSkus.ContainsKey($s.SkuPartNumber)) {
        $name = $TargetSkus[$s.SkuPartNumber]
    }
    elseif ($s.SkuPartNumber -match $FallbackPattern) {
        $name = "$($s.SkuPartNumber) (pattern match)"
    }
    if ($name) {
        $SkuMap[[string]$s.SkuId] = [pscustomobject]@{
            PartNumber = $s.SkuPartNumber
            Name       = $name
        }
    }
}
 
if ($SkuMap.Count -eq 0) {
    Write-Warning 'The tenant has no E3, E5, or F3 SKUs. Run with -ListTenantSkus to see all SKUs.'
    return
}
 
Write-Host "SKUs in scope:" -ForegroundColor Cyan
$SkuMap.Values | Sort-Object Name | ForEach-Object { Write-Host "  $($_.Name)  [$($_.PartNumber)]" }
 
# Get users
Write-Host 'Reading users (this can take some minutes)...' -ForegroundColor Cyan
$users = Get-MgUser -All -PageSize 999 -Property `
    'id,displayName,userPrincipalName,accountEnabled,userType,department,licenseAssignmentStates'
 
Write-Host "Users read: $($users.Count)" -ForegroundColor Cyan
 
# Cache group names
$GroupNames = @{}
function Get-GroupName([string]$GroupId) {
    if (-not $GroupNames.ContainsKey($GroupId)) {
        try   { $GroupNames[$GroupId] = (Get-MgGroup -GroupId $GroupId -Property displayName).DisplayName }
        catch { $GroupNames[$GroupId] = "<unknown group $GroupId>" }
    }
    return $GroupNames[$GroupId]
}
 
# Build report
$detail = [System.Collections.Generic.List[object]]::new()
 
foreach ($u in $users) {
    $states = $u.LicenseAssignmentStates | Where-Object { $SkuMap.ContainsKey([string]$_.SkuId) }
    if (-not $states) { continue }
 
    foreach ($skuGroup in ($states | Group-Object { [string]$_.SkuId })) {
        $sku     = $SkuMap[$skuGroup.Name]
        $direct  = @($skuGroup.Group | Where-Object { -not $_.AssignedByGroup })
        $viaGrp  = @($skuGroup.Group | Where-Object { $_.AssignedByGroup })
 
        $type = if ($direct -and $viaGrp) { 'Both' }
                elseif ($direct)          { 'Direct' }
                else                      { 'Group' }
 
        $groups = ($viaGrp | ForEach-Object { Get-GroupName $_.AssignedByGroup }) -join '; '
        $stateText = ($skuGroup.Group | ForEach-Object {
            $src = if ($_.AssignedByGroup) { 'Group' } else { 'Direct' }
            $err = if ($_.Error -and $_.Error -ne 'None') { " ($($_.Error))" } else { '' }
            "$src=$($_.State)$err"
        }) -join '; '
 
        $detail.Add([pscustomobject]@{
            UserPrincipalName = $u.UserPrincipalName
            DisplayName       = $u.DisplayName
            Department        = $u.Department
            AccountEnabled    = $u.AccountEnabled
            UserType          = $u.UserType
            License           = $sku.Name
            SkuPartNumber     = $sku.PartNumber
            AssignmentType    = $type
            AssigningGroups   = $groups
            State             = $stateText
        })
    }
}
 
$summary = $detail | Group-Object UserPrincipalName | ForEach-Object {
    $first = $_.Group[0]
    [pscustomobject]@{
        UserPrincipalName = $first.UserPrincipalName
        DisplayName       = $first.DisplayName
        Department        = $first.Department
        AccountEnabled    = $first.AccountEnabled
        UserType          = $first.UserType
        Licenses          = ($_.Group | ForEach-Object { "$($_.License) [$($_.AssignmentType)]" }) -join '; '
        HasDirect         = [bool]($_.Group | Where-Object { $_.AssignmentType -in 'Direct','Both' })
        HasGroup          = [bool]($_.Group | Where-Object { $_.AssignmentType -in 'Group','Both' })
        MultipleSkus      = ($_.Group.Count -gt 1)
    }
}
 
# Export
$stamp       = Get-Date -Format 'yyyyMMdd-HHmm'
$detailPath  = Join-Path $OutputFolder "Entra-LicenseAssignments-Detail-$stamp.csv"
$summaryPath = Join-Path $OutputFolder "Entra-LicenseAssignments-Summary-$stamp.csv"
 
$detail  | Sort-Object UserPrincipalName, License | Export-Csv $detailPath  -NoTypeInformation -Encoding UTF8
$summary | Sort-Object UserPrincipalName          | Export-Csv $summaryPath -NoTypeInformation -Encoding UTF8
 
# Console summary
Write-Host ''
Write-Host '=== Licenses by assignment type ===' -ForegroundColor Green
$detail | Group-Object License, AssignmentType |
    Select-Object @{n='License / Type'; e={$_.Name}}, Count |
    Sort-Object 'License / Type' | Format-Table -AutoSize
 
Write-Host '=== Items to examine ===' -ForegroundColor Yellow
[pscustomobject]@{
    'Users with a matched license'           = $summary.Count
    'SKU assigned both direct and by group'  = @($detail  | Where-Object AssignmentType -eq 'Both').Count
    'Users with more than one matched SKU'   = @($summary | Where-Object MultipleSkus).Count
    'Disabled accounts with a license'       = @($summary | Where-Object { -not $_.AccountEnabled }).Count
    'Assignments in error state'             = @($detail  | Where-Object { $_.State -match '\(' }).Count
} | Format-List
 
Write-Host "Detail:  $detailPath"
Write-Host "Summary: $summaryPath"
 