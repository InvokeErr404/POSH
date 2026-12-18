<#
.SYNOPSIS
    Deploys printer to devices via Intune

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
    - Log file for errors:
      C:\temp\PrinterDeploy.log
    - For a scheduled run, use Remediations (a detection script and a remediation script).
#>

# Add TCP/IP printers with the Microsoft IPP Class Driver
# Log file: C:\temp\PrinterDeploy.log

$ErrorActionPreference = "Stop"
$LogFile = "C:\temp\PrinterDeploy.log"
$DriverName = "Microsoft IPP Class Driver"

$Printers = @(
    @{ Name = "NAME1"; IP = "IP1" },
    @{ Name = "NAME2"; IP = "IP2" }
)

function Write-Log ($Message) {
    "$(Get-Date -Format s) $Message" | Out-File -FilePath $LogFile -Append
}

try {
    # Make sure the Print Spooler runs
    $Spooler = Get-Service -Name Spooler
    if ($Spooler.Status -ne "Running") {
        Start-Service -Name Spooler
        Start-Sleep -Seconds 5
    }

    # Make sure the driver is installed
    if (-not (Get-PrinterDriver -Name $DriverName -ErrorAction SilentlyContinue)) {
        Write-Log "Driver not found. Install driver."
        Add-PrinterDriver -Name $DriverName
    }

    foreach ($P in $Printers) {
        $PortName = "$($P.IP)_Intune"

        # Add the port only if it does not exist
        if (-not (Get-PrinterPort -Name $PortName -ErrorAction SilentlyContinue)) {
            Add-PrinterPort -Name $PortName -PrinterHostAddress $P.IP
            Write-Log "Port added: $PortName"
        }

        # Add the printer only if it does not exist
        if (-not (Get-Printer -Name $P.Name -ErrorAction SilentlyContinue)) {
            Add-Printer -Name $P.Name -DriverName $DriverName -PortName $PortName
            Write-Log "Printer added: $($P.Name)"
        }
    }
    exit 0
}
catch {
    Write-Log "ERROR: $($_.Exception.Message)"
    exit 1
}