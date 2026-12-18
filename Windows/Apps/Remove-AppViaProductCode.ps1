<#
.SYNOPSIS
    This script removes an installed software that is specified by product code.
 
.DESCRIPTION
    The script searches the registry for a specified product code.
    If the item is installed, the script removes it with msiexec.exe.
    The script writes all actions to a log file.
 
.PARAMETER ProductCode
    The GUID of the software, in the format {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}.
 
.NOTES
    Exit codes:
        0    = Success, or item not installed
        3010 = Success, but restart necessary
        Other codes = Likely an error occurred. See log file for more details.
#>
 
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^\{[0-9A-Fa-f]{8}-([0-9A-Fa-f]{4}-){3}[0-9A-Fa-f]{12}\}$')]
    [string]$ProductCode
)
 
$LogFile = Join-Path $env:TEMP "Uninstall-$($ProductCode.Trim('{','}')).log"
 
function Write-Log {
    param([string]$Message)
    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$Timestamp  $Message" | Out-File -FilePath $LogFile -Append -Encoding utf8
}
 
Write-Log "Script start. Product code: $ProductCode"
 
try {
    $InstalledProduct = Get-ItemProperty `
        "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*" `
        -ErrorAction Stop |
        Where-Object { $_.PSChildName -eq $ProductCode }
}
catch {
    Write-Log "ERROR: Registry search failed. $_"
    exit 1
}
 
if (!$InstalledProduct) {
    Write-Log "Item not found. No action necessary. Exit code 0."
    exit 0
}
 
Write-Log "Item found: $($InstalledProduct.DisplayName)"
Write-Log "Uninstall starting."
 
$MsiExecPath = Join-Path $env:SystemRoot "System32\msiexec.exe"
$Arguments   = "/x $ProductCode /qn /norestart"
 
try {
    $Process = Start-Process -FilePath $MsiExecPath -ArgumentList $Arguments `
        -Wait -PassThru -NoNewWindow -ErrorAction Stop
}
catch {
    Write-Log "ERROR: Failed to start msiexec.exe. $_"
    exit 1
}
 
$ExitCode = $Process.ExitCode
 
switch ($ExitCode) {
    0    { Write-Log "Uninstall complete. Success." }
    3010 { Write-Log "Uninstall complete. A restart is necessary." }
    default { Write-Log "Uninstall finished with exit code $ExitCode. Check for errors." }
}
 
exit $ExitCode