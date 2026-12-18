<#
.SYNOPSIS
    Exports Microsoft 365 unified audit log records to a CSV file.
        (Unified audit logs are a centralized record of user and administrator activities across Microsoft's Exchange, SharePoint, OneDrive, Teams, Microsoft Entra ID, and Microsoft Purview services)
    This script searches Entra ID logs only

.DESCRIPTION
    Searches only one record type (default: AzureActiveDirectory). These are Entra ID's logs
    Splits the date range into time intervals (default: 60 minutes).
    Reads each interval in pages from up to 5000 records (ReturnLargeSet).

.PARAMETER (set at the top of the script)
    $start / $end      Date range to search (default: last 24 hours, UTC).
    $record            Audit record type to search.
    $resultSize        Number of records in each page (maximum 5000).
    $intervalMinutes   Length of each search interval, in minutes.
    $outputFile        CSV file for the records.
    $logFile           Log file for the script progress.

.TIME SETTINGS
    $start             Start of the search period (UTC).
                       Default: 24 hours before the script runs.
    $end               End of the search period (UTC).
                       Default: the time that the script runs.
    $intervalMinutes   Length of each search interval, in minutes.
                       Splits the period from $start to $end into
                       intervals of this length. Default is 60 minutes.

    Examples:
      $intervalMinutes = 15     Use for a larger tenants/larger logs. Each search returns fewer records.
      $intervalMinutes = 1440   Use for a smaller tenants. Each search returns larger record sets with fewer queried searches.

    Notes:
      - All times are UTC.
      - Each search session can return a maximum of 50,000 records.
        Use a shorter interval if a search reaches this limit.
      - You can search only inside the audit log retention period of your license.    

.NOTES
    Requires the ExchangeOnlineManagement module. The script connects to Exchange Online.
    Account needs View-Only Audit Logs role or the Audit Logs role.
#>


# Modify the values for the following variables to configure the audit log search.
$logFile = "C:\temp\AuditLogSearchLog.txt"
$outputFile = "C:\Temp\AuditLogRecords.csv"
[DateTime]$start = [DateTime]::UtcNow.AddDays(-1)
[DateTime]$end = [DateTime]::UtcNow
$record = "AzureActiveDirectory"
$resultSize = 5000
$intervalMinutes = 60

# Stop on errors so the script does not continue after a failed command
$ErrorActionPreference = "Stop"

# Make sure log and output folders exist
foreach ($file in @($logFile, $outputFile)) {
    $folder = Split-Path -Path $file -Parent
    if (-not (Test-Path $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
}

# Install and load the Exchange Online module
if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force
}
Import-Module ExchangeOnlineManagement -ErrorAction Stop

# Connect to Exchange Online if there is no active connection
if (-not (Get-ConnectionInformation | Where-Object { $_.State -eq "Connected" })) {
    Connect-ExchangeOnline -ShowBanner:$false
}

# Start script
[DateTime]$currentStart = $start
[DateTime]$currentEnd = $end

Function Write-LogFile ([String]$Message)
{
    $final = [DateTime]::Now.ToUniversalTime().ToString("s") + ":" + $Message
    $final | Out-File $logFile -Append
}

Write-LogFile "BEGIN: Retrieving audit records between $($start) and $($end), RecordType=$record, PageSize=$resultSize."
Write-Host "Retrieving audit records for the date range between $($start) and $($end), RecordType=$record, ResultsSize=$resultSize"

$totalCount = 0
while ($true)
{
    $currentEnd = $currentStart.AddMinutes($intervalMinutes)
    if ($currentEnd -gt $end)
    {
        $currentEnd = $end
    }

if ($currentStart -eq $currentEnd)
    {
        break
    }

$sessionID = [Guid]::NewGuid().ToString() + "_" +  "ExtractLogs" + (Get-Date).ToString("yyyyMMddHHmmssfff")
    Write-LogFile "INFO: Retrieving audit records for activities performed between $($currentStart) and $($currentEnd)"
    Write-Host "Retrieving audit records for activities performed between $($currentStart) and $($currentEnd)"
    $currentCount = 0

$sw = [Diagnostics.StopWatch]::StartNew()
    do
    {
        $results = Search-UnifiedAuditLog -StartDate $currentStart -EndDate $currentEnd -RecordType $record -SessionId $sessionID -SessionCommand ReturnLargeSet -ResultSize $resultSize

if (($results | Measure-Object).Count -ne 0)
        {
            $results | export-csv -Path $outputFile -Append -NoTypeInformation

$currentTotal = $results[0].ResultCount
            $totalCount += $results.Count
            $currentCount += $results.Count
            Write-LogFile "INFO: Retrieved $($currentCount) audit records out of the total $($currentTotal)"

if ($currentTotal -eq $results[$results.Count - 1].ResultIndex)
            {
                $message = "INFO: Successfully retrieved $($currentTotal) audit records for the current time range. Moving on!"
                Write-LogFile $message
                Write-Host "Successfully retrieved $($currentTotal) audit records for the current time range. Moving on to the next interval." -foregroundColor Yellow
                ""
                break
            }
        }
    }
    while (($results | Measure-Object).Count -ne 0)

$currentStart = $currentEnd
}

Write-LogFile "END: Retrieving audit records between $($start) and $($end), RecordType=$record, PageSize=$resultSize, total count: $totalCount."
Write-Host "Script complete! Finished retrieving audit records for the date range between $($start) and $($end). Total count: $totalCount" -foregroundColor Green

# Close the Exchange Online session
Disconnect-ExchangeOnline -Confirm:$false