<#
.SYNOPSIS
    This script stops the Group Policy service, clears Group Policy cache, restarts the service, and runs GPUpdate.
    (created due to machines having stuck group policies after being migrated to entra/intune cloud only)

.NOTES
    OPTION 1: PLATFORM SCRIPT (runs one time)
    1. Open Intune admin center > Devices > Windows > Scripts and remediations > Platform scripts
    2. Select Add > Windows 10 and later
    3. Enter a name and a description
    4. Upload .ps1 file
    5. Set the options:
       - Run this script using the logged on credentials: No = run as SYSTEM
       - Enforce script signature check: Yes only if the script is signed
       - Run script in 64-bit PowerShell Host: Yes for 64-bit
    6. Assign the script to a device group or a user group
    7. Create

    OPTION 2: WIN32 APP (use for repeat runs and reports) (see https://github.com/InvokeErr404/POSH/tree/main/Intune/AppPackages/Windows compiling instructions)
    1. Put this script in a source folder.
    2. Make an .intunewin file with IntuneWinAppUtil.exe.
    3. Add a Windows app (Win32) in Intune. Upload the .intunewin file.
    4. Install command:
       powershell.exe -ExecutionPolicy Bypass -File .\install.ps1
    5. Set an uninstall command.
    6. Add a detection rule (file, registry key, or custom script).
    7. Assign the app.

    NOTES
    - A platform script runs one time for each device or user.
      It runs again only if you change the script.
    - The Intune Management Extension (IME) runs the script.
    - For a scheduled run, use Remediations (a detection script and a remediation script).
#>

Function Clear-GpCache {
    try {
        Write-Host "Stopping Group Policy service..." -ForegroundColor Cyan
        Stop-Service gpsvc -Force -ErrorAction SilentlyContinue

        Write-Host "Deleting Group Policy cache..." -ForegroundColor Cyan
        # Ensure path exists and remove contents
        $gpPath = "$env:windir\System32\GroupPolicy"
        if (Test-Path $gpPath) {
            Remove-Item "$gpPath\*" -Recurse -Force -ErrorAction SilentlyContinue
        }

        Write-Host "Restarting Group Policy service..." -ForegroundColor Cyan
        Start-Service gpsvc -ErrorAction SilentlyContinue

        Write-Host "Group Policy cache cleared successfully." -ForegroundColor Green
    } catch {
        Write-Error "Error clearing Group Policy cache: $_"
    }
}

Function Invoke-GpUpdate {
    try {
        Write-Host "Running GPUpdate..." -ForegroundColor Cyan
        gpupdate /force /wait:60 | Out-Null
        Write-Host "Group Policy update completed." -ForegroundColor Green
    } catch {
        Write-Error "Error performing GPUpdate: $_"
    }
}

# Run functions
Write-Host "Starting Group Policy reset process..." -ForegroundColor Yellow
Clear-GpCache
Invoke-GpUpdate
Write-Host "Process finished successfully." -ForegroundColor Yellow

# Exit script with status code
exit 0