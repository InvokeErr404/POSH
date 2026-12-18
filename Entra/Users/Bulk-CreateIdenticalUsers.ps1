<#
.SYNOPSIS
    Entra ID Bulk User Creation (such as temp vendor accounts) adds users to group with role assignments
    Creates users, assigns to group, exports credentials

 .NOTES
    Requirements: Microsoft.Graph.Users and Microsoft.Graph.Groups modules must be installed
    (script installs all Microsoft.Graph modules)
#>

# Check for Microsoft.Graph module, install if not present
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph)) {
    Install-Module Microsoft.Graph -Scope CurrentUser -Force
}

Import-Module Microsoft.Graph

Connect-MgGraph -Scopes "User.ReadWrite.All","Group.ReadWrite.All"

# CONFIG

$Domain       = "contoso.com"
$GroupName    = "VENDOR"
$UserPrefix   = "VENDOR"
$UserCount    = 6
$OutputFile   = "C:\temp\VENDOR_Accounts.csv"

# FUNCTIONS

# Generate secure random password
function New-RandomPassword {
    $length = 16
    $chars = 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789!@#$%^&*()'.ToCharArray()

    $bytes = New-Object byte[] $length
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)

    $password = for ($i = 0; $i -lt $length; $i++) {
        $chars[$bytes[$i] % $chars.Length]
    }

    -join $password
}

# GET GROUP

$Group = Get-MgGroup -Filter "displayName eq '$GroupName'"

if (-not $Group) {
    Write-Error "Group '$GroupName' not found. Exiting."
    return
}

$GroupId = $Group.Id

# CREATE USERS

$Results = @()

for ($i = 1; $i -le $UserCount; $i++) {

    $UserName = "{0}{1:D2}" -f $UserPrefix, $i
    $UPN      = "$UserName@$Domain"
    $Password = New-RandomPassword

    Write-Host "Creating user: $UPN"

    $PasswordProfile = @{
        Password = $Password
        ForceChangePasswordNextSignIn = $false
    }

    try {
        # Create user
        $User = New-MgUser `
            -AccountEnabled:$true `
            -DisplayName $UserName `
            -MailNickname $UserName `
            -UserPrincipalName $UPN `
            -PasswordProfile $PasswordProfile

        # Add to group
        New-MgGroupMember `
            -GroupId $GroupId `
            -DirectoryObjectId $User.Id

        # Track output
        $Results += [PSCustomObject]@{
            Username = $UserName
            UPN      = $UPN
            Password = $Password
        }

        Write-Host "SUCCESS: $UPN created and added to group"

    } catch {
        Write-Host "FAILED: $UPN"
        Write-Host $_
    }
}

# EXPORT RESULTS

$Results | Export-Csv -Path $OutputFile -NoTypeInformation

Write-Host "Completed. Output saved to $OutputFile"