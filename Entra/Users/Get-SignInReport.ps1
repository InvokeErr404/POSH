<#
.SYNOPSIS
    Reports last sign-in (interactive, non-interactive, or both).
 
.DESCRIPTION
    1. Connects to Microsoft Graph.
    2. Shows a sign-in type menu (Interactive, Non-interactive, Both).
       Use -SignInType to skip the menu.
    3. For each email address in the CSV, the script:
         - Finds the user in Entra ID (by UPN, then mail, then proxyAddresses).
         - Reports if the account is enabled or disabled.
         - Reads signInActivity: last interactive, last non-interactive,
           and last successful sign-in date.
         - Calculates the days since the last sign-in and an activity status.
         - With -IncludeDetails: gets the app, IP address, location, client,
           and result of the last sign-in from the sign-in logs.
    4. The script writes the result to a CSV report.
 
    signInActivity keeps the dates for all time (since April 2020).
    The sign-in logs (-IncludeDetails) keep data for 30 days only.
 
.PARAMETER CsvPath
    Path to the input CSV file.
 
.PARAMETER EmailColumn
    Name of the column that contains the email addresses. Default: Email.
    Alias: -ColumnName
 
.PARAMETER SignInType
    Optional. Skips the menu. Interactive, NonInteractive, or Both.
 
.PARAMETER InactiveDays
    Number of days without a sign-in before the status is "Inactive". Default: 90.
 
.PARAMETER IncludeDetails
    Optional. Gets the details of the last sign-in from the sign-in logs.
    Requires the Microsoft.Graph.Beta.Reports module. This option is slower.
 
.PARAMETER OutputPath
    Path to the output CSV report.
 
.EXAMPLE
    .\Get-SignInReport.ps1 -CsvPath .\users.csv -EmailColumn "User principal name"
    Shows the sign-in type menu.
 
.EXAMPLE
    .\Get-SignInReport.ps1 -CsvPath .\users.csv -EmailColumn "User principal name" -SignInType Both -IncludeDetails
    Runs without the menu and adds the last sign-in details.
 
.NOTES
    Requires: Microsoft.Graph.Authentication, Microsoft.Graph.Users
              (Microsoft.Graph.Beta.Reports for -IncludeDetails)
    Scopes:   User.Read.All, AuditLog.Read.All
    Role:     Reports Reader, Security Reader, or Global Reader (minimum)
    License:  Entra ID P1 or P2 (included in Microsoft 365 E3/E5)
    Dates are in local time.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ -PathType Leaf })]
    [string]$CsvPath,
 
    [Alias('ColumnName')]
    [string]$EmailColumn = 'Email',
 
    [ValidateSet('Interactive', 'NonInteractive', 'Both')]
    [string]$SignInType,
 
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 90,
 
    [switch]$IncludeDetails,
 
    [string]$OutputPath = ".\SignInReport_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
)
 
$ErrorActionPreference = 'Stop'
 
# Read the CSV
$rows = @(Import-Csv -Path $CsvPath)
if ($rows.Count -eq 0) { throw "The CSV file is empty: $CsvPath" }
if ($rows[0].PSObject.Properties.Name -notcontains $EmailColumn) {
    throw "Column '$EmailColumn' is not in the CSV. Columns found: " +
          ($rows[0].PSObject.Properties.Name -join ', ')
}
 
# Sign-in type selection
if (-not $SignInType) {
    Write-Host "`nSelect the sign-in type to report:`n" -ForegroundColor Cyan
    Write-Host '   1. Interactive       (user typed credentials or used MFA)'
    Write-Host '   2. Non-interactive   (token refresh by apps and clients for the user)'
    Write-Host '   3. Both              (default)'
    Write-Host '   Q. Quit'
    while ($true) {
        $answer = (Read-Host "`nType 1, 2, or 3 (press Enter for 3)").Trim()
        switch -Regex ($answer) {
            '^1$'      { $SignInType = 'Interactive' }
            '^2$'      { $SignInType = 'NonInteractive' }
            '^(3|)$'   { $SignInType = 'Both' }
            '^[Qq]$'   { Write-Host 'Stopped by the user.'; exit 0 }
            default    { Write-Host "Not a valid selection: $answer. Try again." -ForegroundColor Yellow }
        }
        if ($SignInType) { break }
    }
}
$wantInteractive    = $SignInType -in 'Interactive', 'Both'
$wantNonInteractive = $SignInType -in 'NonInteractive', 'Both'
 
# Detail module check
if ($IncludeDetails -and -not (Get-Command Get-MgBetaAuditLogSignIn -ErrorAction SilentlyContinue)) {
    Write-Host 'WARNING: -IncludeDetails needs the Microsoft.Graph.Beta.Reports module. The report has no details.' -ForegroundColor Yellow
    Write-Host '         To install it: Install-Module Microsoft.Graph.Beta.Reports -Scope CurrentUser' -ForegroundColor Yellow
    $IncludeDetails = $false
}
 
# Connect to Microsoft Graph
$requiredScopes = 'User.Read.All', 'AuditLog.Read.All'
$ctx = Get-MgContext
if (-not $ctx -or ($requiredScopes | Where-Object { $ctx.Scopes -notcontains $_ })) {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}
Write-Host "`nSign-in type: $SignInType | Inactive after: $InactiveDays days | Details: $([bool]$IncludeDetails)" -ForegroundColor Cyan
 
# Helper functions
$nowUtc = (Get-Date).ToUniversalTime()
 
function ConvertTo-UtcDate {
    param($Value)
    if (-not $Value) { return $null }
    $d = [datetime]$Value
    if ($d.Kind -eq [DateTimeKind]::Unspecified) { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc) }
    $d.ToUniversalTime()
}
function Format-LocalDate {
    param($UtcDate)
    if ($UtcDate) { $UtcDate.ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { '' }
}
function Get-DaysSince {
    param($UtcDate)
    if ($UtcDate) { [int][math]::Floor(($nowUtc - $UtcDate).TotalDays) } else { '' }
}
 
$findProps = 'id', 'displayName', 'userPrincipalName', 'mail', 'accountEnabled',
             'onPremisesSyncEnabled', 'createdDateTime'
 
function Find-User {
    param([string]$Email)
    $safe = $Email.Replace("'", "''")
 
    # UPN or primary mail
    $u = @(Get-MgUser -Filter "userPrincipalName eq '$safe' or mail eq '$safe'" -Property $findProps -All)
    if ($u.Count -gt 0) { return $u }
 
    # Alias in proxyAddresses
    $u = @(Get-MgUser -Filter "proxyAddresses/any(p:p eq 'smtp:$safe')" -Property $findProps `
                      -ConsistencyLevel eventual -CountVariable cnt -All)
    return $u
}
 
function Get-LastSignInDetail {
    param([string]$UserId, [string]$EventType)   # interactiveUser | nonInteractiveUser
    $s = Get-MgBetaAuditLogSignIn -Top 1 `
            -Filter "userId eq '$UserId' and signInEventTypes/any(t: t eq '$EventType')"
    if (-not $s) { return $null }
    $s = @($s)[0]
    $loc = (@($s.Location.City, $s.Location.State, $s.Location.CountryOrRegion) | Where-Object { $_ }) -join ', '
    [pscustomobject]@{
        App    = $s.AppDisplayName
        IP     = $s.IPAddress
        Loc    = $loc
        Client = $s.ClientAppUsed
        Result = if ($s.Status.ErrorCode -eq 0) { 'Success' } else { "Failure $($s.Status.ErrorCode): $($s.Status.FailureReason)" }
    }
}
 
# Build the report
$total  = $rows.Count
$i      = 0
$report = foreach ($row in $rows) {
    $i++
    $email = "$($row.$EmailColumn)".Trim()
    Write-Progress -Activity 'Checking users' -Status "$i of $total $email" -PercentComplete (($i / $total) * 100)
    if (-not $email) { continue }   # Skip empty rows
 
    $r = [ordered]@{
        InputEmail        = $email
        Found             = $false
        DisplayName       = ''
        UserPrincipalName = ''
        AccountStatus     = ''
        Source            = ''
        Created           = ''
    }
    if ($wantInteractive) {
        $r.LastInteractiveSignIn    = ''
        $r.DaysSinceInteractive     = ''
    }
    if ($wantNonInteractive) {
        $r.LastNonInteractiveSignIn = ''
        $r.DaysSinceNonInteractive  = ''
    }
    $r.LastSuccessfulSignIn = ''
    $r.LastSignIn           = ''
    $r.DaysSinceLastSignIn  = ''
    $r.ActivityStatus       = ''
    if ($IncludeDetails) {
        foreach ($p in $(if ($wantInteractive) { 'Int' }), $(if ($wantNonInteractive) { 'NonInt' })) {
            if (-not $p) { continue }
            foreach ($f in 'App', 'IP', 'Location', 'Client', 'Result') { $r["Last${p}$f"] = '' }
        }
    }
    $r.Notes = ''
 
    # Find the user
    try {
        $found = @(Find-User -Email $email)
    }
    catch {
        $r.AccountStatus = 'Lookup error'
        $r.Notes         = "Lookup error: $($_.Exception.Message)"
        [pscustomobject]$r
        continue
    }
    if ($found.Count -eq 0) {
        $r.AccountStatus  = 'Not found'
        $r.ActivityStatus = 'N/A'
        [pscustomobject]$r
        continue
    }
    if ($found.Count -gt 1) { $r.Notes = "$($found.Count) users match this address. Report shows the first match." }
 
    $user = $found[0]
    $r.Found             = $true
    $r.DisplayName       = $user.DisplayName
    $r.UserPrincipalName = $user.UserPrincipalName
    $r.AccountStatus     = if ($user.AccountEnabled) { 'Enabled' } else { 'Disabled' }
    $r.Source            = if ($user.OnPremisesSyncEnabled) { 'Synced (AD)' } else { 'Cloud' }
    $r.Created           = Format-LocalDate (ConvertTo-UtcDate $user.CreatedDateTime)
 
    # Sign-in activity
    try {
        $act = (Get-MgUser -UserId $user.Id -Property 'id', 'signInActivity').SignInActivity
    }
    catch {
        $r.ActivityStatus = 'Error'
        $r.Notes = (($r.Notes, "signInActivity error: $($_.Exception.Message)") | Where-Object { $_ }) -join ' '
        [pscustomobject]$r
        continue
    }
 
    $intUtc    = ConvertTo-UtcDate $act.LastSignInDateTime
    $nonIntUtc = ConvertTo-UtcDate $act.LastNonInteractiveSignInDateTime
    $succUtc   = ConvertTo-UtcDate $act.LastSuccessfulSignInDateTime
 
    if ($wantInteractive) {
        $r.LastInteractiveSignIn = Format-LocalDate $intUtc
        $r.DaysSinceInteractive  = Get-DaysSince $intUtc
    }
    if ($wantNonInteractive) {
        $r.LastNonInteractiveSignIn = Format-LocalDate $nonIntUtc
        $r.DaysSinceNonInteractive  = Get-DaysSince $nonIntUtc
    }
    $r.LastSuccessfulSignIn = Format-LocalDate $succUtc
 
    # Most recent sign-in of the selected type(s)
    $candidates = @()
    if ($wantInteractive -and $intUtc)       { $candidates += $intUtc }
    if ($wantNonInteractive -and $nonIntUtc) { $candidates += $nonIntUtc }
    $lastUtc = $candidates | Sort-Object -Descending | Select-Object -First 1
 
    $r.LastSignIn          = Format-LocalDate $lastUtc
    $r.DaysSinceLastSignIn = Get-DaysSince $lastUtc
    $r.ActivityStatus      = if (-not $lastUtc)                         { 'Never signed in' }
                             elseif ($r.DaysSinceLastSignIn -gt $InactiveDays) { "Inactive (>$InactiveDays days)" }
                             else                                       { 'Active' }
 
    if ($r.ActivityStatus -like 'Inactive*' -and $r.AccountStatus -eq 'Enabled') {
        $r.Notes = (($r.Notes, 'Enabled account with no recent sign-in.') | Where-Object { $_ }) -join ' '
    }
 
    # Details from the sign-in logs (last 30 days)
    if ($IncludeDetails) {
        $jobs = @()
        if ($wantInteractive)    { $jobs += [pscustomobject]@{ P = 'Int';    T = 'interactiveUser';    D = $intUtc } }
        if ($wantNonInteractive) { $jobs += [pscustomobject]@{ P = 'NonInt'; T = 'nonInteractiveUser'; D = $nonIntUtc } }
        foreach ($j in $jobs) {
            if (-not $j.D) {
                $r["Last$($j.P)Result"] = 'No sign-in recorded'
                continue
            }
            if (($nowUtc - $j.D).TotalDays -gt 30) {
                $r["Last$($j.P)Result"] = 'No log (older than 30 days)'
                continue
            }
            try {
                $d = Get-LastSignInDetail -UserId $user.Id -EventType $j.T
                if ($d) {
                    $r["Last$($j.P)App"]      = $d.App
                    $r["Last$($j.P)IP"]       = $d.IP
                    $r["Last$($j.P)Location"] = $d.Loc
                    $r["Last$($j.P)Client"]   = $d.Client
                    $r["Last$($j.P)Result"]   = $d.Result
                }
                else { $r["Last$($j.P)Result"] = 'No log found' }
            }
            catch { $r["Last$($j.P)Result"] = "Error: $($_.Exception.Message)" }
        }
    }
 
    [pscustomobject]$r
}
Write-Progress -Activity 'Checking users' -Completed
 
# Export and show a summary
$report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
 
Write-Host "`nReport written to: $((Resolve-Path $OutputPath).Path)" -ForegroundColor Green
 
Write-Host "`nActivity status ($SignInType sign-ins):" -ForegroundColor Cyan
$report | Group-Object AccountStatus, ActivityStatus | ForEach-Object {
    [pscustomobject]@{ AccountStatus = $_.Group[0].AccountStatus; ActivityStatus = $_.Group[0].ActivityStatus; Count = $_.Count }
} | Sort-Object AccountStatus, ActivityStatus | Format-Table -AutoSize | Out-String | Write-Host
 
$stale = @($report | Where-Object { $_.AccountStatus -eq 'Enabled' -and $_.ActivityStatus -ne 'Active' })
if ($stale.Count) {
    Write-Host "$($stale.Count) enabled account(s) are inactive or never signed in. See the Notes column." -ForegroundColor Yellow
}
 