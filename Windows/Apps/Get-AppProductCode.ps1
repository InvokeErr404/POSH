<#
.SYNOPSIS
    Finds installed applications by name and shows their product code (GUID),
    version, and uninstall commands.

.DESCRIPTION
    Use this script to get the information for an Intune Win32 app:
    detection rule (MSI product code) and uninstall command.
    The script does these steps:
      1. Asks for the application name (or uses -Name).
      2. Searches the 64-bit, 32-bit, and per-user Uninstall registry keys.
      3. Shows each matching application with its product code and commands.
      4. Optionally copies the result to the clipboard or exports it to CSV.

.PARAMETER Name
    The application name, or part of the name, as it shows in
    Apps > Installed apps. The search is not case-sensitive.
    If you do not give a name, the script asks for one.

.PARAMETER ExportPath
    Optional. A CSV file path for the results.

.PARAMETER PassThru
    Optional. Also returns the results as objects, for use in a pipeline.

.EXAMPLE
    .\Get-AppProductCode.ps1
    .\Get-AppProductCode.ps1 -Name "Adobe Acrobat"
    .\Get-AppProductCode.ps1 -Name "Zoom" -ExportPath C:\Temp\zoom.csv
    .\Get-AppProductCode.ps1 -Name "7-Zip" -PassThru | Select-Object ProductCode

.NOTES
    Where it searches
      HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall              (64-bit)
      HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall  (32-bit)
      HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall              (per-user)

    How to read the result
      - IsMSI = True: the ProductCode is an MSI product code. Use it in an Intune
        MSI detection rule, or uninstall with: msiexec /x {GUID} /qn
      - IsMSI = False: the application does not use MSI. Use QuietUninstallString
        or UninstallString (add the silent switch of the installer if necessary).
      - Per-user applications are found only for the user who runs the script.

    Requirements
      - No administrator rights are necessary.
#>

[CmdletBinding()]
param(
    [string] $Name,
    [string] $ExportPath,
    [switch] $PassThru
)

# Get application name
while ([string]::IsNullOrWhiteSpace($Name)) {
    $Name = Read-Host 'Enter the application name (or part of the name)'
}
$Name = $Name.Trim()

# Search Uninstall keys
$searchKeys = @(
    @{ Path = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*';             Scope = '64-bit (Machine)' }
    @{ Path = 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'; Scope = '32-bit (Machine)' }
    @{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*';             Scope = 'Per-user' }
)

$guidPattern = '^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$'

$results = foreach ($key in $searchKeys) {
    Get-ItemProperty -Path $key.Path -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -and $_.DisplayName -like "*$Name*" } |
        ForEach-Object {
            $keyName = $_.PSChildName
            $isGuid  = $keyName -match $guidPattern
            $isMsi   = $isGuid -and ($_.WindowsInstaller -eq 1 -or $_.UninstallString -match 'msiexec')

            [pscustomobject]@{
                DisplayName          = $_.DisplayName
                DisplayVersion       = $_.DisplayVersion
                Publisher            = $_.Publisher
                Scope                = $key.Scope
                IsMSI                = $isMsi
                ProductCode          = if ($isGuid) { $keyName.ToUpper() } else { '' }
                MsiUninstallCommand  = if ($isMsi) { "msiexec /x $($keyName.ToUpper()) /qn" } else { '' }
                QuietUninstallString = $_.QuietUninstallString
                UninstallString      = $_.UninstallString
                InstallDate          = $_.InstallDate
                RegistryKey          = $_.PSPath -replace '^Microsoft\.PowerShell\.Core\\Registry::', ''
            }
        }
}

$results = @($results | Sort-Object DisplayName, Scope)

# Show the results
if ($results.Count -eq 0) {
    Write-Host "No installed application matches '$Name'." -ForegroundColor Yellow
    Write-Host 'Try a shorter name, or check the name in Apps > Installed apps.'
    return
}

Write-Host ''
Write-Host "Found $($results.Count) application(s) that match '$Name':" -ForegroundColor Green

$i = 0
foreach ($r in $results) {
    $i++
    Write-Host ''
    Write-Host "[$i] $($r.DisplayName)" -ForegroundColor Cyan
    Write-Host "    Version       : $($r.DisplayVersion)"
    Write-Host "    Publisher     : $($r.Publisher)"
    Write-Host "    Scope         : $($r.Scope)"
    Write-Host "    MSI           : $($r.IsMSI)"
    if ($r.ProductCode) {
        Write-Host "    Product code  : $($r.ProductCode)" -ForegroundColor White
    }
    if ($r.MsiUninstallCommand) {
        Write-Host "    MSI uninstall : $($r.MsiUninstallCommand)"
    }
    if ($r.QuietUninstallString) {
        Write-Host "    Quiet uninstall: $($r.QuietUninstallString)"
    }
    if ($r.UninstallString) {
        Write-Host "    Uninstall     : $($r.UninstallString)"
    }
    Write-Host "    Registry key  : $($r.RegistryKey)" -ForegroundColor DarkGray
}

# Optional: export or copy
if ($ExportPath) {
    $results | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
    Write-Host ''
    Write-Host "Results exported to $ExportPath" -ForegroundColor Green
}

$codes = @($results | Where-Object ProductCode | Select-Object -ExpandProperty ProductCode -Unique)
if ($codes.Count -gt 0) {
    Write-Host ''
    $answer = Read-Host 'Copy the product code(s) to the clipboard? (Y/N)'
    if ($answer -match '^[Yy]') {
        $codes -join [Environment]::NewLine | Set-Clipboard
        Write-Host "Copied $($codes.Count) product code(s) to the clipboard." -ForegroundColor Green
    }
}

# Return the objects only when -PassThru is used (prevents duplicate console output)
if ($PassThru) { $results }
