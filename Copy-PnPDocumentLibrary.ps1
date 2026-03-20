<#
.SYNOPSIS
    Copies a SharePoint document library structure (without content) from a source site to a target site.

.DESCRIPTION
    Copies a document library's schema including:
      - Library settings (title, description, versioning, etc.)
      - Site columns and content types
      - Local columns (defined on the list itself)
      - Views
      - Folder structure (without files)

    Will NOT overwrite an existing library or existing folders on the target site.

.PARAMETER SourceConnection
    A PnPConnection object pointing to the source SharePoint site.

.PARAMETER TargetConnection
    A PnPConnection object pointing to the target SharePoint site.

.PARAMETER SourceLibraryName
    The title (or internal name) of the source document library.

.PARAMETER TargetLibraryName
    The title to use for the library on the target site.
    Defaults to the source library name if not specified.

.EXAMPLE
    $srcConn = Connect-PnPOnline -Url "https://tenant.sharepoint.com/sites/source" -Interactive -ReturnConnection
    $tgtConn = Connect-PnPOnline -Url "https://tenant.sharepoint.com/sites/target" -Interactive -ReturnConnection

    Copy-PnPDocumentLibrary `
        -SourceConnection $srcConn `
        -TargetConnection $tgtConn `
        -SourceLibraryName "My Documents" `
        -TargetLibraryName "My Documents"
#>
function Copy-PnPDocumentLibrary {
    [CmdletBinding(SupportsShouldProcess)]
    param (
        [Parameter(Mandatory)]
        [PnP.PowerShell.Commands.Base.PnPConnection] $SourceConnection,

        [Parameter(Mandatory)]
        [PnP.PowerShell.Commands.Base.PnPConnection] $TargetConnection,

        [Parameter(Mandatory)]
        [string] $SourceLibraryName,

        [Parameter()]
        [string] $TargetLibraryName
    )

    # ── Defaults ──────────────────────────────────────────────────────────────
    if (-not $TargetLibraryName) {
        $TargetLibraryName = $SourceLibraryName
    }

    # ── 1. Retrieve source library ────────────────────────────────────────────
    Write-Verbose "Retrieving source library '$SourceLibraryName'..."
    $sourceLib = Get-PnPList -Identity $SourceLibraryName `
                             -Connection $SourceConnection `
                             -Includes ContentTypes, Fields, Views, RootFolder `
                             -ErrorAction Stop

    if ($null -eq $sourceLib) {
        throw "Source library '$SourceLibraryName' was not found."
    }
    if ($sourceLib.BaseTemplate -ne 101) {
        throw "'$SourceLibraryName' is not a document library (BaseTemplate=$($sourceLib.BaseTemplate))."
    }

    # ── 2. Check whether library already exists on target ─────────────────────
    Write-Verbose "Checking target site for existing library '$TargetLibraryName'..."
    $targetLib = Get-PnPList -Identity $TargetLibraryName `
                             -Connection $TargetConnection `
                             -ErrorAction SilentlyContinue

    if ($null -ne $targetLib) {
        Write-Warning "Library '$TargetLibraryName' already exists on the target site. Skipping library creation."
    }
    else {
        # ── 3. Create the library ─────────────────────────────────────────────
        Write-Verbose "Creating library '$TargetLibraryName' on target site..."
        if ($PSCmdlet.ShouldProcess("Target site", "Create library '$TargetLibraryName'")) {
            $newListParams = @{
                Title              = $TargetLibraryName
                Template           = "DocumentLibrary"
                Connection         = $TargetConnection
                OnQuickLaunch      = $sourceLib.OnQuickLaunch
            }
            $targetLib = New-PnPList @newListParams

            # Apply description
            if ($sourceLib.Description) {
                Set-PnPList -Identity $targetLib.Id `
                            -Description $sourceLib.Description `
                            -Connection $TargetConnection | Out-Null
            }

            # ── 3a. Versioning settings ───────────────────────────────────────
            Write-Verbose "Applying versioning settings..."
            Set-PnPList -Identity $targetLib.Id `
                        -EnableVersioning         $sourceLib.EnableVersioning `
                        -EnableMinorVersions      $sourceLib.EnableMinorVersions `
                        -MajorVersions            $sourceLib.MajorVersionLimit `
                        -MinorVersions            $sourceLib.MajorWithMinorVersionsLimit `
                        -Connection $TargetConnection | Out-Null

            # ── 3b. Content types ─────────────────────────────────────────────
            # Enable content-type management only if the source uses it
            if ($sourceLib.ContentTypesEnabled) {
                Write-Verbose "Enabling content type management on target library..."
                Set-PnPList -Identity $targetLib.Id `
                            -EnableContentTypes $true `
                            -Connection $TargetConnection | Out-Null

                foreach ($ct in $sourceLib.ContentTypes) {
                    # Skip the hidden "Folder" and system content types
                    if ($ct.Hidden -or $ct.Name -eq "Folder") { continue }

                    Write-Verbose "  Adding content type '$($ct.Name)'..."
                    Add-PnPContentTypeToList -List $targetLib.Id `
                                             -ContentType $ct.Name `
                                             -Connection $TargetConnection `
                                             -ErrorAction SilentlyContinue
                }
            }

            # ── 3c. Copy local (non-built-in) fields ──────────────────────────
            Write-Verbose "Copying local fields..."

            # Internal names of fields that are always present on every list
            $builtInFields = @(
                'ID','Title','Modified','Created','Author','Editor',
                '_UIVersionString','Attachments','Edit','LinkTitleNoMenu',
                'LinkTitle','DocIcon','_HasCopyDestinations','_CopySource',
                'ContentType','_ModerationStatus','_ModerationComments',
                'FileRef','FileDirRef','Last_x0020_Modified','Created_x0020_Date',
                'File_x0020_Size','FSObjType','SortBehavior','FileLeafRef',
                'UniqueId','SyncClientId','ProgId','ScopeId','HTML_x0020_File_x0020_Type',
                '_EditMenuTableStart','_EditMenuTableStart2','_EditMenuTableEnd',
                'LinkFilenameNoMenu','LinkFilename','LinkFilename2','DocConcurrence',
                'ItemChildCount','FolderChildCount','Restricted','OriginatorId',
                'NoExecute','ContentVersion','_ComplianceFlags','_ComplianceTag',
                '_ComplianceTagWrittenTime','_ComplianceTagUserId','_IsRecord',
                '_ColorTag','_DisplayName','SMTotalSize','SMLastSummaryUpdate',
                'SMTotalFileStreamSize','SMTotalFileCount','CheckoutUser',
                'IsCheckedoutToLocal','CheckedOutUserId','SMLastSummaryUpdateTime',
                'File_x0020_Type','_CheckinComment','LinkCheckedOutTitle',
                'Exists','Combine','RepairDocument','_Level','_IsCurrentVersion',
                'TemplateUrl','xd_ProgID','xd_Signature','MetaInfo','owshiddenversion',
                'WorkflowVersion','ParentVersionString','ParentLeafName',
                'SharedWithUsers','SharedWithDetails','SharingPermissions',
                '_ip_UnifiedCompliancePolicyUIAction','TriggerFlowInfo',
                '_vti_ItemDeclaredRecord','AccessPolicy','AppAuthor','AppEditor'
            )

            foreach ($field in $sourceLib.Fields) {
                if ($field.InternalName -in $builtInFields) { continue }
                if ($field.Hidden)                          { continue }
                if ($field.FromBaseType)                    { continue }

                Write-Verbose "  Adding field '$($field.InternalName)' ($($field.FieldTypeKind))..."
                try {
                    Add-PnPField -List $targetLib.Id `
                                 -Field $field.InternalName `
                                 -Connection $TargetConnection `
                                 -ErrorAction SilentlyContinue | Out-Null
                }
                catch {
                    # Field may be a site column not present on the target — add by schema
                    try {
                        Add-PnPFieldFromXml -List $targetLib.Id `
                                            -FieldXml $field.SchemaXml `
                                            -Connection $TargetConnection `
                                            -ErrorAction SilentlyContinue | Out-Null
                    }
                    catch {
                        Write-Warning "  Could not copy field '$($field.InternalName)': $_"
                    }
                }
            }

            # ── 3d. Copy views (skip default hidden views) ────────────────────
            Write-Verbose "Copying views..."
            $defaultViewTitle = $sourceLib.DefaultView.Title

            foreach ($view in $sourceLib.Views) {
                if ($view.Hidden)   { continue }
                if ($view.Personal) { continue }

                Write-Verbose "  Creating view '$($view.Title)'..."
                try {
                    $viewFields = $view.ViewFields.ToArray()
                    $addViewParams = @{
                        List           = $targetLib.Id
                        Title          = $view.Title
                        Fields         = $viewFields
                        ViewType       = $view.ViewType
                        RowLimit       = $view.RowLimit
                        Paged          = $view.Paged
                        Query          = $view.ViewQuery
                        Connection     = $TargetConnection
                        SetAsDefault   = ($view.Title -eq $defaultViewTitle)
                    }
                    Add-PnPView @addViewParams -ErrorAction SilentlyContinue | Out-Null
                }
                catch {
                    Write-Warning "  Could not copy view '$($view.Title)': $_"
                }
            }
        }
    }

    # ── 4. Recreate folder structure (no files) ───────────────────────────────
    Write-Verbose "Retrieving folder structure from source library..."

    # Get all folders recursively, sorted shallow-to-deep so parents are
    # created before their children.
    $sourceFolders = Get-PnPFolderItem -FolderSiteRelativeUrl $sourceLib.RootFolder.ServerRelativeUrl `
                                       -ItemType Folder `
                                       -Recursive `
                                       -Connection $SourceConnection

    if ($sourceFolders.Count -gt 0) {
        Write-Verbose "Copying $($sourceFolders.Count) folder(s)..."

        # Determine the root-relative prefix so we can rebuild paths under the
        # new library name.
        $sourceRootRelUrl = $sourceLib.RootFolder.ServerRelativeUrl.TrimEnd('/')

        # Retrieve target root URL
        $targetLibRefreshed = Get-PnPList -Identity $TargetLibraryName `
                                          -Connection $TargetConnection `
                                          -Includes RootFolder
        $targetRootRelUrl   = $targetLibRefreshed.RootFolder.ServerRelativeUrl.TrimEnd('/')

        # Sort by URL length to guarantee parent-first order
        $sortedFolders = $sourceFolders | Sort-Object { $_.ServerRelativeUrl.Length }

        foreach ($folder in $sortedFolders) {
            # Build the relative sub-path beneath the library root
            $subPath = $folder.ServerRelativeUrl.TrimEnd('/').Substring($sourceRootRelUrl.Length).TrimStart('/')

            if ([string]::IsNullOrWhiteSpace($subPath)) { continue }  # Skip root itself

            # Check if folder already exists on target
            $targetFolderUrl = "$targetRootRelUrl/$subPath"
            $existingFolder  = Get-PnPFolder -Url $targetFolderUrl `
                                             -Connection $TargetConnection `
                                             -ErrorAction SilentlyContinue

            if ($null -ne $existingFolder) {
                Write-Verbose "  Folder already exists, skipping: $subPath"
                continue
            }

            Write-Verbose "  Creating folder: $subPath"
            if ($PSCmdlet.ShouldProcess("Target library", "Create folder '$subPath'")) {
                try {
                    # Resolve the parent folder path
                    $parentPath = $targetRootRelUrl
                    $folderName = $subPath
                    if ($subPath -match '/') {
                        $lastSlash  = $subPath.LastIndexOf('/')
                        $parentSub  = $subPath.Substring(0, $lastSlash)
                        $folderName = $subPath.Substring($lastSlash + 1)
                        $parentPath = "$targetRootRelUrl/$parentSub"
                    }

                    Add-PnPFolder -Name $folderName `
                                  -Folder $parentPath `
                                  -Connection $TargetConnection | Out-Null
                }
                catch {
                    Write-Warning "  Could not create folder '$subPath': $_"
                }
            }
        }
    }
    else {
        Write-Verbose "No subfolders found in source library."
    }

    Write-Verbose "Copy complete. Library '$TargetLibraryName' is ready on the target site."
    return (Get-PnPList -Identity $TargetLibraryName -Connection $TargetConnection)
}
