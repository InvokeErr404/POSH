<#
.SYNOPSIS
    Uploads the hardware hash of a device to Windows Autopilot in Intune

.DESCRIPTION
    Use this script at OOBE to register a new or refreshed device in Autopilot
    The script does the following:
      1. Sets TLS 1.2 for PowerShell Gallery connection
      2. Installs NuGet package provider
      3. Sets PowerShell Gallery as a trusted repository
      4. Installs Get-WindowsAutopilotInfo script from Microsoft
      5. Runs Get-WindowsAutopilotInfo -Online in a new PowerShell process
         This reads the hardware hash, sign in to Microsoft Graph as an admin,
         then imports the device and waits for the import to complete

.NOTES
    Where to run
      - At OOBE: press Shift+F10, then run the script

    Requirements
      - Internet access to the PowerShell Gallery and Microsoft Graph.
      - Intune Admin account

    Known items
      - Disconnect-MgGraph has no effect. The sign-in occurs in the child
        PowerShell process that Start-Process opens, and that process closes
        when the import completes
      - If the device is already registered in Autopilot, the import fails
        An Intune administrator must verify/delete the old record first if needed
#>

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force
Set-PSRepository -Name 'PSGallery' -InstallationPolicy Trusted
Install-Script -Name Get-WindowsAutopilotInfo -Force
Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -Command & { Get-WindowsAutopilotInfo -Online }" -Wait
Disconnect-MgGraph