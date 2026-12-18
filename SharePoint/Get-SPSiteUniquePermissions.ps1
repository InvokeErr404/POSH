# Requires:
# Install-Module PnP.PowerShell -Scope CurrentUser
# PnP Entra App: https://pnp.github.io/powershell/articles/registerapplication.html
#
# Delegated Permissions on App:
# Microsoft Graph: Group.ReadWrite.All, User.ReadWrite.All, AllSites.FullControl
# SharePoint     : AllSites.FullControl, TermStore.ReadWrite.All, User.ReadWrite.All
#
# THIS SCRIPT IS READ ONLY. Full Control is needed due to how permissions are pulled from tenant/site.
#
# NOTE: This version uses Get-PnPProperty instead of raw
# $Ctx.Retrieve() / $Ctx.ExecuteQuery() queries. Mixing raw CSOM ExecuteQuery with
# objects returned by Get-PnPListItem causes "Invalid request" on every item,
# because those items are bound to the paging query's context, not $script:Ctx.

Import-Module PnP.PowerShell -ErrorAction Stop

Function Get-Permissions {
    Param(
        [Parameter(Mandatory = $true)]
        [Microsoft.SharePoint.Client.SecurableObject]$Object
    )

    Switch ($Object.TypedObject.ToString()) {
        "Microsoft.SharePoint.Client.Web" {
            $ObjectType  = "Site"
            $ObjectURL   = $Object.Url
            $ObjectTitle = $Object.Title
        }

        "Microsoft.SharePoint.Client.ListItem" {
            If ($Object.FileSystemObjectType -eq "Folder") {
                $ObjectType = "Folder"

                Get-PnPProperty -ClientObject $Object -Property Folder | Out-Null

                $ObjectTitle = $Object.Folder.Name
                $ObjectURL = "{0}{1}" -f $script:WebUrl.Replace($script:WebServerRelativeUrl, ""), $Object.Folder.ServerRelativeUrl
            }
            Else {
                Get-PnPProperty -ClientObject $Object -Property File, ParentList | Out-Null

                If ($null -ne $Object.File.Name) {
                    $ObjectType  = "File"
                    $ObjectTitle = $Object.File.Name
                    $ObjectURL   = "{0}{1}" -f $script:WebUrl.Replace($script:WebServerRelativeUrl, ""), $Object.File.ServerRelativeUrl
                }
                Else {
                    $ObjectType  = "List Item"
                    $ObjectTitle = $Object["Title"]

                    $DefaultDisplayFormUrl = Get-PnPProperty -ClientObject $Object.ParentList -Property DefaultDisplayFormUrl
                    $ObjectURL = "{0}{1}?ID={2}" -f $script:WebUrl.Replace($script:WebServerRelativeUrl, ""), $DefaultDisplayFormUrl, $Object.ID
                }
            }
        }

        Default {
            $ObjectType  = "List or Library"
            $ObjectTitle = $Object.Title

            $RootFolder = Get-PnPProperty -ClientObject $Object -Property RootFolder
            $ObjectURL = "{0}{1}" -f $script:WebUrl.Replace($script:WebServerRelativeUrl, ""), $RootFolder.ServerRelativeUrl
        }
    }

    Get-PnPProperty -ClientObject $Object -Property HasUniqueRoleAssignments, RoleAssignments | Out-Null
    $HasUniquePermissions = $Object.HasUniqueRoleAssignments

    $PermissionCollection = @()

    Foreach ($RoleAssignment in $Object.RoleAssignments) {
        Get-PnPProperty -ClientObject $RoleAssignment -Property RoleDefinitionBindings, Member | Out-Null

        $PermissionType = $RoleAssignment.Member.PrincipalType

        $PermissionLevels = $RoleAssignment.RoleDefinitionBindings | Select-Object -ExpandProperty Name
        $PermissionLevels = ($PermissionLevels | Where-Object { $_ -ne "Limited Access" }) -join ","

        If (-not $PermissionLevels) {
            Continue
        }

        If ($PermissionType -eq "SharePointGroup") {
            $GroupMembers = Get-PnPGroupMember -Identity $RoleAssignment.Member.LoginName -ErrorAction SilentlyContinue

            If (-not $GroupMembers -or $GroupMembers.Count -eq 0) {
                Continue
            }

            $GroupUsers = ($GroupMembers | Select-Object -ExpandProperty Title) -join ","

            $Permissions = [PSCustomObject]@{
                Object               = $ObjectType
                Title                = $ObjectTitle
                URL                  = $ObjectURL
                HasUniquePermissions = $HasUniquePermissions
                Users                = $GroupUsers
                Type                 = $PermissionType
                Permissions          = $PermissionLevels
                GrantedThrough       = "SharePoint Group: $($RoleAssignment.Member.LoginName)"
            }

            $PermissionCollection += $Permissions
        }
        Else {
            $Permissions = [PSCustomObject]@{
                Object               = $ObjectType
                Title                = $ObjectTitle
                URL                  = $ObjectURL
                HasUniquePermissions = $HasUniquePermissions
                Users                = $RoleAssignment.Member.Title
                Type                 = $PermissionType
                Permissions          = $PermissionLevels
                GrantedThrough       = "Direct Permissions"
            }

            $PermissionCollection += $Permissions
        }
    }

    If ($PermissionCollection.Count -gt 0) {
        $PermissionCollection | Export-Csv $script:ReportFile -NoTypeInformation -Append
    }
}

Function Generate-SPOSitePermissionRpt {
    [CmdletBinding()]

    Param(
        [Parameter(Mandatory = $true)]
        [String]$SiteURL,

        [Parameter(Mandatory = $true)]
        [String]$ReportFile,

        [Parameter(Mandatory = $false)]
        [switch]$Recursive,

        [Parameter(Mandatory = $false)]
        [switch]$ScanItemLevel,

        [Parameter(Mandatory = $false)]
        [switch]$IncludeInheritedPermissions,

        # $true  = report EVERY file/folder (true per-file audit)
        # $false = report only items with broken inheritance (unique permissions)
        [Parameter(Mandatory = $false)]
        [bool]$ScanAllItems = $true,

        [Parameter(Mandatory = $false)]
        [String]$ClientId,

        [Parameter(Mandatory = $false)]
        [Int]$BatchSize = 200
    )

    Try {
        $script:ReportFile                  = $ReportFile
        $script:BatchSize                   = $BatchSize
        $script:ScanAllItems                = $ScanAllItems
        $script:IncludeInheritedPermissions = $IncludeInheritedPermissions.IsPresent
        $script:ItemCounter                 = 0
        $script:CurrentListTitle            = ""
        $script:CurrentListTotal            = 0

        $ReportFolder = Split-Path -Path $ReportFile -Parent

        If (-not (Test-Path $ReportFolder)) {
            New-Item -ItemType Directory -Path $ReportFolder -Force | Out-Null
        }

        If (-not $ClientId) {
            Connect-PnPOnline -Url $SiteURL -Interactive
        }
        Else {
            Connect-PnPOnline -Url $SiteURL -Interactive -ClientId $ClientId
        }

        $script:Ctx = Get-PnPContext
        if ($null -eq $script:Ctx) {
            Throw "Failed to acquire PnP context. Connection may have failed."
        }

        $Web     = Get-PnPWeb
        $RootWeb = Get-PnPProperty -ClientObject (Get-PnPSite) -Property RootWeb

        # Capture web URL parts once for building object URLs
        $script:WebUrl              = $Web.Url
        $script:WebServerRelativeUrl = $Web.ServerRelativeUrl

        Write-Host -ForegroundColor Yellow "Getting Site Collection Administrators..."

        $SiteAdmins = Get-PnPSiteCollectionAdmin
        $SiteCollectionAdmins = ($SiteAdmins | Select-Object -ExpandProperty Title) -join ","

        $Permissions = [PSCustomObject]@{
            Object               = "Site Collection"
            Title                = $RootWeb.Title
            URL                  = $RootWeb.Url
            HasUniquePermissions = "TRUE"
            Users                = $SiteCollectionAdmins
            Type                 = "Site Collection Administrators"
            Permissions          = "Site Owner"
            GrantedThrough       = "Direct Permissions"
        }

        $Permissions | Export-Csv $ReportFile -NoTypeInformation

        # --- Item-level scan: streams items in batches (does NOT load whole library into memory) ---
        Function Get-SPOListItemsPermission {
            Param(
                [Parameter(Mandatory = $true)]
                [Microsoft.SharePoint.Client.List]$List
            )

            Write-Host -ForegroundColor Yellow "`t`tScanning items in list: $($List.Title)"

            Try {
                Get-PnPListItem -List $List -PageSize $script:BatchSize -ScriptBlock {
                    Param($items)

                    ForEach ($ListItem in $items) {
                        $script:ItemCounter++

                        Try {
                            If ($script:IncludeInheritedPermissions -or $script:ScanAllItems) {
                                Get-Permissions -Object $ListItem
                            }
                            Else {
                                $hasUnique = Get-PnPProperty -ClientObject $ListItem -Property HasUniqueRoleAssignments
                                If ($hasUnique -eq $true) {
                                    Get-Permissions -Object $ListItem
                                }
                            }
                        }
                        Catch {
                            Write-Host -ForegroundColor DarkYellow "  Skipped item #$($script:ItemCounter) in '$($script:CurrentListTitle)' - $($_.Exception.Message)"
                        }

                        If ($script:CurrentListTotal -gt 0) {
                            $pct = (($script:ItemCounter / $script:CurrentListTotal) * 100)
                            If ($pct -gt 100) { $pct = 100 }
                            Write-Progress -Id 2 `
                                -PercentComplete $pct `
                                -Activity "Scanning '$($script:CurrentListTitle)' ($($script:ItemCounter) of $($script:CurrentListTotal))" `
                                -Status "Checking item-level permissions"
                        }
                    }
                } | Out-Null
            }
            Catch {
                Write-Host -ForegroundColor DarkYellow "  Could not enumerate '$($List.Title)' - $($_.Exception.Message)"
            }

            Write-Progress -Id 2 -Activity "Scanning '$($List.Title)'" -Completed
        }

        Function Get-SPOListPermission {
            Param(
                [Parameter(Mandatory = $true)]
                [Microsoft.SharePoint.Client.Web]$Web
            )

            $Lists = Get-PnPProperty -ClientObject $Web -Property Lists

            # System lists to skip entirely.
            # These error out and fail script. Most use cases do not need these scanned

            $ExcludedLists = @(
                "Access Requests",
                "App Packages",
                "appdata",
                "appfiles",
                "Apps in Testing",
                "Cache Profiles",
                "Composed Looks",
                "Content and Structure Reports",
                "Content type publishing error log",
                "Converted Forms",
                "Device Channels",
                "Form Templates",
                "fpdatasources",
                "Get started with Apps for Office and SharePoint",
                "List Template Gallery",
                "Long Running Operation Status",
                "Maintenance Log Library",
                "Images",
                "site collection images",
                "Master Docs",
                "Master Page Gallery",
                "MicroFeed",
                "NintexFormXml",
                "Quick Deploy Items",
                "Relationships List",
                "Reusable Content",
                "Reporting Metadata",
                "Reporting Templates",
                "Search Config List",
                "Site Assets",
                "Preservation Hold Library",
                "Site Pages",
                "Solution Gallery",
                "Style Library",
                "Suggested Content Browser Locations",
                "Theme Gallery",
                "TaxonomyHiddenList",
                "Teams Wiki Gallery"
                "User Information List",
                "Web Part Gallery",
                "wfpub",
                "wfsvc",
                "Workflow History",
                "Workflow Tasks",
                "Pages"
            )

            # Libraries where item-level scanning is unsafe (enumeration throws).
            $ItemScanSkipLists = @("Teams Wiki Data")

            $Counter = 0

            ForEach ($List in $Lists) {
                If ($List.Hidden -eq $false -and $ExcludedLists -notcontains $List.Title) {
                    $Counter++

                    Write-Progress -Id 1 `
                        -PercentComplete (($Counter / $Lists.Count) * 100) `
                        -Activity "Processing Lists $Counter of $($Lists.Count) in $($Web.Url)" `
                        -Status "Exporting Permissions from List '$($List.Title)'"

                    Try {
                        # Item-level scan (skip unsafe libraries like Teams Wiki Data)
                        If ($ScanItemLevel -and $ItemScanSkipLists -notcontains $List.Title) {
                            $script:ItemCounter      = 0
                            $script:CurrentListTitle = $List.Title
                            $script:CurrentListTotal = $List.ItemCount
                            Get-SPOListItemsPermission -List $List
                        }

                        # Library-level permissions (evaluated for ALL lists, including Teams Wiki Data)
                        If ($IncludeInheritedPermissions) {
                            Get-Permissions -Object $List
                        }
                        Else {
                            $hasUnique = Get-PnPProperty -ClientObject $List -Property HasUniqueRoleAssignments
                            If ($hasUnique -eq $true) {
                                Get-Permissions -Object $List
                            }
                        }
                    }
                    Catch {
                        Write-Host -ForegroundColor DarkYellow "  Skipped list '$($List.Title)' - $($_.Exception.Message)"
                    }
                }
            }
        }

        Function Get-SPOWebPermission {
            Param(
                [Parameter(Mandatory = $true)]
                [Microsoft.SharePoint.Client.Web]$Web
            )

            $Subwebs = Get-PnPProperty -ClientObject $Web -Property Webs

            Write-Host -ForegroundColor Yellow "Getting Permissions of the Web: $($Web.Url)..."

            Get-Permissions -Object $Web

            Write-Host -ForegroundColor Yellow "`tGetting Permissions of Lists and Libraries..."

            Get-SPOListPermission -Web $Web

            If ($Recursive) {
                Foreach ($Subweb in $Subwebs) {
                    If ($IncludeInheritedPermissions) {
                        Get-SPOWebPermission -Web $Subweb
                    }
                    Else {
                        $hasUnique = Get-PnPProperty -ClientObject $Subweb -Property HasUniqueRoleAssignments
                        If ($hasUnique -eq $true) {
                            Get-SPOWebPermission -Web $Subweb
                        }
                    }
                }
            }
        }

        Get-SPOWebPermission -Web $Web

        Write-Host -ForegroundColor Green "`n*** Site Permission Report Generated Successfully! ***"
        Write-Host -ForegroundColor Green "Report saved to: $ReportFile"
    }
    Catch {
        Write-Host -ForegroundColor Red "Error Generating Site Permission Report!"
        Write-Host -ForegroundColor Red $_.Exception.Message
        Write-Host -ForegroundColor DarkRed $_.ScriptStackTrace
    }
}

# ===================== PARAMETERS =====================
$SiteURL    = "https://domain.sharepoint.com/sites/DocumentsURL"
$ReportFile = "C:\Temp\SitePermissionRptTest.csv"
$BatchSize  = 200

$ClientId = "PnP-SharePointAppID"


# Clear any stale report if running multiple audits (backup previous reports!)
Remove-Item $ReportFile -ErrorAction SilentlyContinue

# ===================== RUN =====================
# -ScanAllItems $true  = one row PER file/folder (full audit)
# -ScanAllItems $false = only files/folders with broken inheritance
# -IncludeInheritedPermissions = add to include full permission audit (not just explicit defined/broken inheritance)
Generate-SPOSitePermissionRpt `
    -SiteURL $SiteURL `
    -ReportFile $ReportFile `
    -Recursive `
    -ScanItemLevel `
    -ScanAllItems $true `
    -BatchSize $BatchSize `
    -ClientId $ClientId

# 
