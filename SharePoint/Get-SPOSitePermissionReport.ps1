<#
.SYNOPSIS
    Creates a CSV report of SharePoint Online permissions for specified site.

.FUNCTIONALITY
    Get-Permissions
        Takes one object (site, list, library, folder, file, or list item).
        Finds the object type, title, and URL.
        Reads the role assignments of the object.
        Ignores "Limited Access" permissions.
        Expands SharePoint groups into their member names.
        Adds one row for each role assignment to the CSV file.

    Generate-SPOSitePermissionRpt
        Main function. Connects to the site with PnP (interactive sign-in and Client ID).
        Writes the Site Collection Administrators as the first row.
        Starts the scan of the site.
        Writes errors to the console.
        Parameters used in script (end of file):
          -Recursive                    Scan subsites.
          -ScanItemLevel                Scan files, folders, and list items.
          -ScanAllItems                 $true = report every item. $false = report only items with unique permissions.
          -IncludeInheritedPermissions  Report objects that inherit permissions.
          -BatchSize                    Number of items to read in each page (default 200).

    Get-SPOWebPermission  (inside main function)
        Reads the permissions of a site. Then scans its lists and libraries.
        Calls itself for subsites when -Recursive is set.

    Get-SPOListPermission  (inside main function)
        Goes through each visible list and library.
        Skips system lists, such as "Site Pages" and "Style Library".
        Skips item scans of "Teams Wiki Data" but still reports its library permissions.
        Reports the permissions of each list or library.

    Get-SPOListItemsPermission  (inside main function)
        Reads the items of a list in pages, so memory use stays low.
        Calls Get-Permissions for each item.
        Shows a progress bar.
        Skips items that cause errors and continues.

.RUN
    The RUN block at the bottom always runs with these settings:
    -Recursive -ScanItemLevel -ScanAllItems $true
    The script does not accept command-line parameters.

.OUTPUTS
    CSV columns: Object, Title, URL, HasUniquePermissions, Users, Type, Permissions, GrantedThrough

.NOTES
    Requires: Powershell module PnP.PowerShell
    Requires Entra Registered App: https://pnp.github.io/powershell/articles/registerapplication.html
#>

Import-Module PnP.PowerShell -ErrorAction Stop

#  PARAMETERS 
$SiteURL    = "https://contoso.sharepoint.com/sites/siteName"
$ReportFile = "C:\Temp\SitePermissionRpt.csv"
$BatchSize  = 500

# App (client) ID of your PnP PowerShell app registration in Entra ID. Replace placeholder with your own
$ClientId = "00000000-0000-0000-0000-000000000000"

#  HELPERS 

Function Invoke-Query {
    # Runs pending CSOM requests with automatic retry on throttling
    Invoke-PnPQuery -RetryCount 10
}

Function Write-Skipped {
    Param([string]$ObjectType, [string]$Url, [string]$Stage, [string]$Message)

    $script:SkippedCount++
    Write-Host -ForegroundColor DarkYellow "  Skipped $ObjectType '$Url' ($Stage) - $Message"

    [PSCustomObject]@{
        Object = $ObjectType
        URL    = $Url
        Stage  = $Stage
        Error  = $Message
    } | Export-Csv $script:SkippedFile -NoTypeInformation -Append
}

Function Get-GroupMemberNames {
    Param([string]$LoginName)

    If (-not $script:GroupCache.ContainsKey($LoginName)) {
        Try {
            $Group = $script:Ctx.Web.SiteGroups.GetByName($LoginName)
            $Users = $Group.Users
            $script:Ctx.Load($Users)
            Invoke-Query
            $script:GroupCache[$LoginName] = ($Users | Select-Object -ExpandProperty Title) -join ","
        }
        Catch {
            $script:GroupCache[$LoginName] = "<members not readable: $($_.Exception.Message)>"
        }
    }

    Return $script:GroupCache[$LoginName]
}

Function Get-ObjectInfo {
    Param([Microsoft.SharePoint.Client.SecurableObject]$Object)

    Switch ($Object.TypedObject.ToString()) {
        "Microsoft.SharePoint.Client.Web" {
            Return @{ Type = "Site"; Title = $Object.Title; Url = $Object.Url }
        }

        "Microsoft.SharePoint.Client.ListItem" {
            $FileRef  = $Object["FileRef"]
            $LeafName = $Object["FileLeafRef"]
            $IsFolder = ($Object.FileSystemObjectType -eq "Folder") -or ("$($Object['FSObjType'])" -eq "1")

            If ($IsFolder) {
                Return @{ Type = "Folder"; Title = $LeafName; Url = "$($script:RootUrl)$FileRef" }
            }
            ElseIf ($script:CurrentListIsLibrary) {
                Return @{ Type = "File"; Title = $LeafName; Url = "$($script:RootUrl)$FileRef" }
            }
            Else {
                Return @{
                    Type  = "List Item"
                    Title = $Object["Title"]
                    Url   = "$($script:RootUrl)$($script:CurrentListDisplayForm)?ID=$($Object.Id)"
                }
            }
        }

        Default {
            $RootFolder = Get-PnPProperty -ClientObject $Object -Property RootFolder
            Return @{
                Type  = "List or Library"
                Title = $Object.Title
                Url   = "$($script:RootUrl)$($RootFolder.ServerRelativeUrl)"
            }
        }
    }
}

Function Get-Permissions {
    Param(
        [Parameter(Mandatory = $true)]
        [Microsoft.SharePoint.Client.SecurableObject]$Object,

        [Parameter(Mandatory = $false)]
        [hashtable]$Info
    )

    If (-not $Info) { $Info = Get-ObjectInfo -Object $Object }

    # One server call for both properties
    Get-PnPProperty -ClientObject $Object -Property HasUniqueRoleAssignments, RoleAssignments | Out-Null
    $HasUniquePermissions = $Object.HasUniqueRoleAssignments

    $Rows = [System.Collections.Generic.List[object]]::new()

    Foreach ($RoleAssignment in $Object.RoleAssignments) {
        # One server call for member and permission levels
        Get-PnPProperty -ClientObject $RoleAssignment -Property Member, RoleDefinitionBindings | Out-Null

        $PermissionLevels = ($RoleAssignment.RoleDefinitionBindings |
            Select-Object -ExpandProperty Name |
            Where-Object { $_ -ne "Limited Access" }) -join ","

        If (-not $PermissionLevels) { Continue }

        $PermissionType = $RoleAssignment.Member.PrincipalType

        If ("$PermissionType" -eq "SharePointGroup") {
            $GroupUsers = Get-GroupMemberNames -LoginName $RoleAssignment.Member.LoginName
            If (-not $GroupUsers) { Continue }   # Empty group

            $Users          = $GroupUsers
            $GrantedThrough = "SharePoint Group: $($RoleAssignment.Member.LoginName)"
        }
        Else {
            $Users          = $RoleAssignment.Member.Title
            $GrantedThrough = "Direct Permissions"
        }

        $Rows.Add([PSCustomObject]@{
            Object               = $Info.Type
            Title                = $Info.Title
            URL                  = $Info.Url
            HasUniquePermissions = $HasUniquePermissions
            Users                = $Users
            Type                 = $PermissionType
            Permissions          = $PermissionLevels
            GrantedThrough       = $GrantedThrough
        })
    }

    If ($Rows.Count -gt 0) {
        $Rows | Export-Csv $script:ReportFile -NoTypeInformation -Append
    }
}

#  SCAN FUNCTIONS 

Function Get-SPOListItemsPermission {
    Param([Microsoft.SharePoint.Client.List]$List)

    Write-Host -ForegroundColor Yellow "`t`tScanning items in: $($List.Title) ($($List.ItemCount) items)"

    $Query = New-Object Microsoft.SharePoint.Client.CamlQuery
    $Query.ViewXml = @"
<View Scope='RecursiveAll'>
  <Query><OrderBy><FieldRef Name='ID' Ascending='TRUE'/></OrderBy></Query>
  <ViewFields>
    <FieldRef Name='ID'/><FieldRef Name='Title'/><FieldRef Name='FileRef'/>
    <FieldRef Name='FileLeafRef'/><FieldRef Name='FSObjType'/>
  </ViewFields>
  <RowLimit Paged='TRUE'>$($script:BatchSize)</RowLimit>
</View>
"@

    $Counter = 0
    Do {
        Try {
            $Items = $List.GetItems($Query)
            $script:Ctx.Load($Items)
            Invoke-Query
        }
        Catch {
            Write-Skipped -ObjectType "List" -Url $List.Title -Stage "Read items" -Message $_.Exception.Message
            Break
        }

        $Query.ListItemCollectionPosition = $Items.ListItemCollectionPosition

        ForEach ($Item in $Items) {
            $Counter++
            $ItemUrl = "$($script:RootUrl)$($Item['FileRef'])"

            Try {
                If ($script:ScanAllItems -or $script:IncludeInheritedPermissions) {
                    Get-Permissions -Object $Item
                }
                Else {
                    $Unique = Get-PnPProperty -ClientObject $Item -Property HasUniqueRoleAssignments
                    If ($Unique) { Get-Permissions -Object $Item }
                }
            }
            Catch {
                Write-Skipped -ObjectType "Item" -Url $ItemUrl -Stage "Permissions" -Message $_.Exception.Message
            }

            If ($List.ItemCount -gt 0) {
                Write-Progress -Id 2 -Activity "Scanning '$($List.Title)'" `
                    -Status "$Counter of $($List.ItemCount)" `
                    -PercentComplete ([Math]::Min(100, ($Counter / $List.ItemCount) * 100))
            }
        }
    } While ($null -ne $Query.ListItemCollectionPosition)

    Write-Progress -Id 2 -Activity "Scanning '$($List.Title)'" -Completed
}

Function Get-SPOListPermission {
    Param([Microsoft.SharePoint.Client.Web]$Web)

    $Lists = Get-PnPProperty -ClientObject $Web -Property Lists

    $ExcludedLists = @(
        "Access Requests", "App Packages", "appdata", "appfiles", "Apps in Testing",
        "Cache Profiles", "Composed Looks", "Content and Structure Reports",
        "Content type publishing error log", "Converted Forms", "Device Channels",
        "Form Templates", "fpdatasources", "Get started with Apps for Office and SharePoint",
        "List Template Gallery", "Long Running Operation Status", "Maintenance Log Library",
        "Images", "site collection images", "Master Docs", "Master Page Gallery", "MicroFeed",
        "NintexFormXml", "Quick Deploy Items", "Relationships List", "Reusable Content",
        "Reporting Metadata", "Reporting Templates", "Search Config List", "Site Assets",
        "Preservation Hold Library", "Site Pages", "Solution Gallery", "Style Library",
        "Suggested Content Browser Locations", "Theme Gallery", "TaxonomyHiddenList",
        "User Information List", "Web Part Gallery", "wfpub", "wfsvc", "Workflow History",
        "Workflow Tasks", "Pages"
    )

    # Libraries whose ITEMS are not scanned (library permissions are still reported)
    $ItemScanSkipLists = @("Teams Wiki Data")

    $Counter = 0
    ForEach ($List in $Lists) {
        If ($List.Hidden -or $ExcludedLists -contains $List.Title) { Continue }

        $Counter++
        Write-Progress -Id 1 -Activity "Lists in $($Web.Url)" `
            -Status "$Counter : $($List.Title)" `
            -PercentComplete ([Math]::Min(100, ($Counter / $Lists.Count) * 100))

        Try {
            # Information used by Get-ObjectInfo for items in this list
            $script:CurrentListIsLibrary   = ("$($List.BaseType)" -eq "DocumentLibrary")
            $script:CurrentListDisplayForm = Get-PnPProperty -ClientObject $List -Property DefaultDisplayFormUrl

            If ($script:ScanItemLevel -and $ItemScanSkipLists -notcontains $List.Title) {
                Get-SPOListItemsPermission -List $List
            }

            If ($script:IncludeInheritedPermissions) {
                Get-Permissions -Object $List
            }
            Else {
                $Unique = Get-PnPProperty -ClientObject $List -Property HasUniqueRoleAssignments
                If ($Unique) { Get-Permissions -Object $List }
            }
        }
        Catch {
            Write-Skipped -ObjectType "List" -Url "$($Web.Url) : $($List.Title)" -Stage "List" -Message $_.Exception.Message
        }
    }

    Write-Progress -Id 1 -Activity "Lists" -Completed
}

Function Get-SPOWebPermission {
    Param([Microsoft.SharePoint.Client.Web]$Web)

    Write-Host -ForegroundColor Yellow "Getting Permissions of the Web: $($Web.Url)..."

    Try {
        Get-Permissions -Object $Web
    }
    Catch {
        Write-Skipped -ObjectType "Site" -Url $Web.Url -Stage "Site permissions" -Message $_.Exception.Message
    }

    Write-Host -ForegroundColor Yellow "`tGetting Permissions of Lists and Libraries..."
    Get-SPOListPermission -Web $Web

    If ($script:Recursive) {
        $Subwebs = Get-PnPProperty -ClientObject $Web -Property Webs

        Foreach ($Subweb in $Subwebs) {
            Try {
                If ($script:IncludeInheritedPermissions) {
                    Get-SPOWebPermission -Web $Subweb
                }
                Else {
                    $Unique = Get-PnPProperty -ClientObject $Subweb -Property HasUniqueRoleAssignments
                    If ($Unique) { Get-SPOWebPermission -Web $Subweb }
                }
            }
            Catch {
                Write-Skipped -ObjectType "Site" -Url $Subweb.Url -Stage "Subsite" -Message $_.Exception.Message
            }
        }
    }
}

#  MAIN 

Function Generate-SPOSitePermissionRpt {
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory = $true)]  [String]$SiteURL,
        [Parameter(Mandatory = $true)]  [String]$ReportFile,
        [Parameter(Mandatory = $true)]  [String]$ClientId,
        [switch]$Recursive,
        [switch]$ScanItemLevel,
        [switch]$IncludeInheritedPermissions,
        # $true  = report EVERY file/folder/item
        # $false = report only items with unique permissions (much faster)
        [bool]$ScanAllItems = $false,
        [Int]$BatchSize = 500
    )

    $script:ReportFile                  = $ReportFile
    $script:SkippedFile                 = [IO.Path]::ChangeExtension($ReportFile, $null).TrimEnd('.') + "_Skipped.csv"
    $script:BatchSize                   = $BatchSize
    $script:ScanAllItems                = $ScanAllItems
    $script:ScanItemLevel               = $ScanItemLevel.IsPresent
    $script:Recursive                   = $Recursive.IsPresent
    $script:IncludeInheritedPermissions = $IncludeInheritedPermissions.IsPresent
    $script:GroupCache                  = @{}
    $script:SkippedCount                = 0

    Try {
        $ReportFolder = Split-Path -Path $ReportFile -Parent
        If (-not (Test-Path $ReportFolder)) {
            New-Item -ItemType Directory -Path $ReportFolder -Force | Out-Null
        }
        Remove-Item $ReportFile, $script:SkippedFile -ErrorAction SilentlyContinue

        Connect-PnPOnline -Url $SiteURL -Interactive -ClientId $ClientId

        $script:Ctx = Get-PnPContext
        If ($null -eq $script:Ctx) { Throw "Failed to get the PnP context." }

        $Web     = Get-PnPWeb -Includes Title, Url, ServerRelativeUrl
        $RootWeb = Get-PnPProperty -ClientObject $script:Ctx.Site -Property RootWeb
        Get-PnPProperty -ClientObject $RootWeb -Property Title, Url | Out-Null

        $script:RootUrl = ([uri]$Web.Url).GetLeftPart([System.UriPartial]::Authority)

        Write-Host -ForegroundColor Yellow "Getting Site Collection Administrators..."
        $SiteCollectionAdmins = (Get-PnPSiteCollectionAdmin | Select-Object -ExpandProperty Title) -join ","

        [PSCustomObject]@{
            Object               = "Site Collection"
            Title                = $RootWeb.Title
            URL                  = $RootWeb.Url
            HasUniquePermissions = "TRUE"
            Users                = $SiteCollectionAdmins
            Type                 = "Site Collection Administrators"
            Permissions          = "Site Owner"
            GrantedThrough       = "Direct Permissions"
        } | Export-Csv $ReportFile -NoTypeInformation

        Get-SPOWebPermission -Web $Web

        Write-Host -ForegroundColor Green "`n*** Site Permission Report Generated Successfully! ***"
        Write-Host -ForegroundColor Green "Report saved to: $ReportFile"

        If ($script:SkippedCount -gt 0) {
            Write-Host -ForegroundColor DarkYellow "$($script:SkippedCount) object(s) were skipped. See: $($script:SkippedFile)"
        }
    }
    Catch {
        Write-Host -ForegroundColor Red "Error Generating Site Permission Report!"
        Write-Host -ForegroundColor Red $_.Exception.Message
        Write-Host -ForegroundColor DarkRed $_.ScriptStackTrace
    }
}

#  RUN 
# -ScanAllItems $true  -> one row set for EVERY file/folder/item (slow, large report)
# -ScanAllItems $false -> only files/folders/items with unique permissions (fast)
Generate-SPOSitePermissionRpt `
    -SiteURL $SiteURL `
    -ReportFile $ReportFile `
    -ClientId $ClientId `
    -Recursive `
    -ScanItemLevel `
    -ScanAllItems $true `
    -BatchSize $BatchSize

# Add -IncludeInheritedPermissions to also report lists and subsites that inherit permissions.