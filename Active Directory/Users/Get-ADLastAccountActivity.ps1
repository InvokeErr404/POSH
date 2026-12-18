<#
.SYNOPSIS
    Script will search entire local domain to find the values within the [PSCustomObject] list below
    Creates output folder C:\Reports if it doesn't exist. Creates reportas AD_User_Report.csv

.NOTES
    Requirements: ActiveDirectory module (RSAT) must be installed.
#>

Import-Module ActiveDirectory

# Output file
$OutputFile = "C:\Reports\AD_User_Report.csv"

# Create output directory if it doesn't exist
$OutputDir = Split-Path $OutputFile
if (!(Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir | Out-Null
}

# Get all users
$Users = Get-ADUser -Filter * -Properties `
    DisplayName,
    LastLogonDate,
    PasswordLastSet,
    Enabled,
    PasswordNeverExpires

$Report = foreach ($User in $Users) {

    $PasswordAge = if ($User.PasswordLastSet) {
        (New-TimeSpan -Start $User.PasswordLastSet -End (Get-Date)).Days
    } else {
        $null
    }

    [PSCustomObject]@{
        Name                  = $User.DisplayName
        Username              = $User.SamAccountName
        Enabled               = $User.Enabled
        LastLogon             = $User.LastLogonDate
        PasswordLastChanged   = $User.PasswordLastSet
        PasswordAgeDays       = $PasswordAge
        PasswordNeverExpires  = $User.PasswordNeverExpires
    }
}

$Report |
    Sort-Object Name |
    Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host "Report complete."
Write-Host "Saved to: $OutputFile"