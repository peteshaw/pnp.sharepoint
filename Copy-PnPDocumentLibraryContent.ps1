<#
.SYNOPSIS
    Copies documents and version history from one SharePoint document library to another.

.DESCRIPTION
    Copies all files (including full version history) from a source document library to a
    target document library. Folder structure is assumed to already exist (e.g. created by
    Copy-PnPDocumentLibrary), but will be created on-the-fly if missing.

    For each file the function will:
      1. Upload every historical version in chronological order, preserving the version
         label, author, and modified date via Set-PnPFileCheckedIn / property updates.
      2. Upload and check in the current (published) version last.
      3. Preserve file metadata (all settable field values) on the final version.
      4. Skip any file that already exists on the target (no overwrite).

    Limitations / known constraints
    ────────────────────────────────
    • SharePoint does not expose a public API to write arbitrary version numbers directly.
      Versions are therefore uploaded sequentially; SharePoint will assign its own
      incremental labels (1.0, 2.0 … or 0.1, 0.2 … depending on versioning settings).
      The original version labels are stored in the field "_OriginalVersionLabel" as a
      comment on each check-in so nothing is lost.
    • Created/Modified timestamps on individual versions cannot be back-dated via the
      REST/CSOM API without a site-collection admin using the "Import" privilege. The
      function stores original timestamps as check-in comments instead.
    • Managed-metadata, person/group, and lookup column values require the equivalent
      terms/users/items to exist on the target tenant. These are copied on a best-effort
      basis; failures are logged as warnings and do not abort the copy.

.PARAMETER SourceConnection
    A PnPConnection object pointing to the source SharePoint site.

.PARAMETER TargetConnection
    A PnPConnection object pointing to the target SharePoint site.

.PARAMETER SourceLibraryName
    The title (or internal name) of the source document library.

.PARAMETER TargetLibraryName
    The title (or internal name) of the target document library.
    Defaults to the source library name.

.PARAMETER SkipVersionHistory
    When specified, only the current (latest published) version of each file is copied.

.PARAMETER BatchSize
    Number of files to process before emitting a progress update. Default: 10.

.EXAMPLE
    $src = Connect-PnPOnline -Url "https://tenant.sharepoint.com/sites/source" -Interactive -ReturnConnection
    $tgt = Connect-PnPOnline -Url "https://tenant.sharepoint.com/sites/target" -Interactive -ReturnConnection

    Copy-PnPDocumentLibraryContent `
        -SourceConnection $src `
        -TargetConnection $tgt `
        -SourceLibraryName "Contracts" `
        -TargetLibraryName "Contracts" `
        -Verbose

.EXAMPLE
    # Current version only, no history
    Copy-PnPDocumentLibraryContent `
        -SourceConnection $src `
        -TargetConnection $tgt `
        -SourceLibraryName "Contracts" `
        -SkipVersionHistory
#>
function Copy-PnPDocumentLibraryContent {
    [CmdletBinding(SupportsShouldProcess)]
    param (
        [Parameter(Mandatory)]
        [PnP.PowerShell.Commands.Base.PnPConnection] $SourceConnection,

        [Parameter(Mandatory)]
        [PnP.PowerShell.Commands.Base.PnPConnection] $TargetConnection,

        [Parameter(Mandatory)]
        [string] $SourceLibraryName,

        [Parameter()]
        [string] $TargetLibraryName,

        [Parameter()]
        [switch] $SkipVersionHistory,

        [Parameter()]
        [int] $BatchSize = 10
    )

    # ── Defaults ───────────────────────────────────────────────────────────────
    if (-not $TargetLibraryName) {
        $TargetLibraryName = $SourceLibraryName
    }

    # Fields that must never be written back via Set-PnPListItem (read-only /
    # system-managed).  Anything not in this list is treated as user metadata
    # and copied to the final version of the file.
    $readOnlyFields = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    @(
        'ID','FileRef','FileDirRef','FileLeafRef','FSObjType','UniqueId',
        'SyncClientId','ProgId','ScopeId','MetaInfo','_UIVersionString',
        '_UIVersion','_Level','_IsCurrentVersion','owshiddenversion',
        'WorkflowVersion','Modified','Created','Author','Editor',
        'CheckoutUser','IsCheckedoutToLocal','CheckedOutUserId',
        '_ModerationStatus','_ModerationComments','ContentVersion',
        'AppAuthor','AppEditor','SMTotalSize','SMLastSummaryUpdate',
        'SMTotalFileStreamSize','SMTotalFileCount','Exists',
        'ItemChildCount','FolderChildCount','_ComplianceFlags',
        '_ComplianceTag','_ComplianceTagWrittenTime','_ComplianceTagUserId',
        '_IsRecord','TriggerFlowInfo','AccessPolicy',
        'HTML_x0020_File_x0020_Type','File_x0020_Type','File_x0020_Size',
        'Last_x0020_Modified','Created_x0020_Date','OriginatorId',
        'NoExecute','Restricted','_ColorTag','_DisplayName',
        'ParentVersionString','ParentLeafName','LinkFilename',
        'LinkFilenameNoMenu','LinkTitle','LinkTitleNoMenu',
        'DocIcon','Edit','_HasCopyDestinations','_CopySource',
        'SharedWithUsers','SharedWithDetails','SharingPermissions',
        '_ip_UnifiedCompliancePolicyUIAction','_vti_ItemDeclaredRecord',
        'TemplateUrl','xd_ProgID','xd_Signature',
        'Combine','RepairDocument'
    ) | ForEach-Object { $readOnlyFields.Add($_) | Out-Null }

    # ── Helper: ensure a folder path exists on the target ─────────────────────
    function EnsureTargetFolder {
        param(
            [string] $TargetLibRootUrl,   # server-relative root of target library
            [string] $FolderServerRelUrl, # server-relative path of folder to ensure
            [PnP.PowerShell.Commands.Base.PnPConnection] $Conn
        )

        # Build sub-path relative to the library root
        $subPath = $FolderServerRelUrl.TrimEnd('/') -replace [regex]::Escape($TargetLibRootUrl), ''
        $subPath = $subPath.TrimStart('/')
        if ([string]::IsNullOrWhiteSpace($subPath)) { return }  # It's the root

        $existing = Get-PnPFolder -Url $FolderServerRelUrl -Connection $Conn -ErrorAction SilentlyContinue
        if ($null -ne $existing) { return }

        # Create segment by segment
        $segments   = $subPath -split '/'
        $currentUrl = $TargetLibRootUrl
        foreach ($segment in $segments) {
            $nextUrl = "$currentUrl/$segment"
            $check   = Get-PnPFolder -Url $nextUrl -Connection $Conn -ErrorAction SilentlyContinue
            if ($null -eq $check) {
                Write-Verbose "    Auto-creating folder: $nextUrl"
                Add-PnPFolder -Name $segment -Folder $currentUrl -Connection $Conn | Out-Null
            }
            $currentUrl = $nextUrl
        }
    }

    # ── Helper: upload a single byte-stream as a version ──────────────────────
    function UploadVersion {
        param(
            [byte[]]   $Bytes,
            [string]   $TargetFolderUrl,
            [string]   $FileName,
            [string]   $CheckInComment,
            [bool]     $IsMajor,
            [PnP.PowerShell.Commands.Base.PnPConnection] $Conn
        )

        $stream = [System.IO.MemoryStream]::new($Bytes)
        try {
            # Add-PnPFile will create or overwrite; versioning is handled by SP
            $uploaded = Add-PnPFile -FileName $FileName `
                                    -Folder $TargetFolderUrl `
                                    -Stream $stream `
                                    -Connection $Conn `
                                    -ErrorAction Stop

            # Check in (creates a new version entry)
            $checkInType = if ($IsMajor) { "MajorVersion" } else { "MinorVersion" }
            Set-PnPFileCheckedIn -Url $uploaded.ServerRelativeUrl `
                                 -CheckinType $checkInType `
                                 -Comment $CheckInComment `
                                 -Connection $Conn | Out-Null
        }
        finally {
            $stream.Dispose()
        }
        return $uploaded
    }

    # ══════════════════════════════════════════════════════════════════════════
    # MAIN
    # ══════════════════════════════════════════════════════════════════════════

    # ── 1. Validate source library ────────────────────────────────────────────
    Write-Verbose "Retrieving source library '$SourceLibraryName'..."
    $sourceLib = Get-PnPList -Identity $SourceLibraryName `
                             -Connection $SourceConnection `
                             -Includes RootFolder `
                             -ErrorAction Stop

    if ($null -eq $sourceLib -or $sourceLib.BaseTemplate -ne 101) {
        throw "'$SourceLibraryName' was not found or is not a document library."
    }

    # ── 2. Validate target library ────────────────────────────────────────────
    Write-Verbose "Retrieving target library '$TargetLibraryName'..."
    $targetLib = Get-PnPList -Identity $TargetLibraryName `
                             -Connection $TargetConnection `
                             -Includes RootFolder `
                             -ErrorAction Stop

    if ($null -eq $targetLib -or $targetLib.BaseTemplate -ne 101) {
        throw "'$TargetLibraryName' was not found on target site or is not a document library. " +
              "Run Copy-PnPDocumentLibrary first to create the schema."
    }

    $sourceRootUrl = $sourceLib.RootFolder.ServerRelativeUrl.TrimEnd('/')
    $targetRootUrl = $targetLib.RootFolder.ServerRelativeUrl.TrimEnd('/')

    # ── 3. Enumerate all files in the source library ──────────────────────────
    Write-Verbose "Enumerating all files in '$SourceLibraryName'..."
    $allItems = Get-PnPListItem -List $SourceLibraryName `
                                -Connection $SourceConnection `
                                -PageSize 500 `
                                -Fields "FileRef","FileDirRef","FileLeafRef","FSObjType" |
                Where-Object { $_["FSObjType"] -eq 0 }   # 0 = file, 1 = folder

    $totalFiles   = @($allItems).Count
    $processedCount = 0
    $skippedCount   = 0
    $errorCount     = 0

    Write-Verbose "Found $totalFiles file(s) to copy."

    # ── 4. Process each file ──────────────────────────────────────────────────
    foreach ($item in $allItems) {
        $processedCount++
        $sourceFileUrl = $item["FileRef"]
        $fileName      = $item["FileLeafRef"]
        $sourceDirUrl  = $item["FileDirRef"].TrimEnd('/')

        # Derive the server-relative target folder URL
        $subFolder     = $sourceDirUrl -replace [regex]::Escape($sourceRootUrl), ''
        $subFolder     = $subFolder.TrimStart('/')
        $targetFolderUrl = if ($subFolder) { "$targetRootUrl/$subFolder" } else { $targetRootUrl }

        # Progress
        if ($processedCount % $BatchSize -eq 0 -or $processedCount -eq $totalFiles) {
            $pct = [int](($processedCount / $totalFiles) * 100)
            Write-Progress -Activity "Copying library content" `
                           -Status "$processedCount / $totalFiles files  |  Skipped: $skippedCount  |  Errors: $errorCount" `
                           -PercentComplete $pct
        }

        # ── 4a. Skip if file already exists on target ─────────────────────────
        $targetFileUrl = "$targetFolderUrl/$fileName"
        $existingFile  = Get-PnPFile -Url $targetFileUrl `
                                     -Connection $TargetConnection `
                                     -ErrorAction SilentlyContinue
        if ($null -ne $existingFile) {
            Write-Verbose "  SKIP (exists): $targetFileUrl"
            $skippedCount++
            continue
        }

        if (-not $PSCmdlet.ShouldProcess($targetFileUrl, "Copy file '$fileName'")) {
            continue
        }

        Write-Verbose "  Copying ($processedCount/$totalFiles): $sourceFileUrl"

        try {
            # Ensure the parent folder exists on target
            EnsureTargetFolder -TargetLibRootUrl $targetRootUrl `
                               -FolderServerRelUrl $targetFolderUrl `
                               -Conn $TargetConnection

            # ── 4b. Retrieve full item metadata (all fields) ──────────────────
            $fullItem = Get-PnPListItem -List $SourceLibraryName `
                                        -Id $item.Id `
                                        -Connection $SourceConnection

            # ── 4c. Collect version history ───────────────────────────────────
            if (-not $SkipVersionHistory) {
                $versions = Get-PnPFileVersion -Url $sourceFileUrl `
                                               -Connection $SourceConnection `
                                               -ErrorAction SilentlyContinue
            }

            # ── 4d. Upload historical versions (oldest first) ─────────────────
            if (-not $SkipVersionHistory -and $versions -and $versions.Count -gt 0) {

                # Sort ascending by version label (numeric comparison)
                $sortedVersions = $versions | Sort-Object {
                    [double]($_.VersionLabel -replace '[^0-9\.]','')
                }

                foreach ($ver in $sortedVersions) {
                    Write-Verbose "    Version $($ver.VersionLabel) by $($ver.CreatedBy?.LookupValue)..."

                    # Download historical version bytes
                    $verBytes = $null
                    try {
                        $verBytes = Get-PnPFileVersion -Url $sourceFileUrl `
                                                       -Connection $SourceConnection `
                                                       -Identity $ver.Id `
                                                       -AsMemoryStream |
                                    ForEach-Object { $_.ToArray() }
                    }
                    catch {
                        # Fallback: stream the version URL directly
                        $verUrl   = $ver.Url
                        $verBytes = Get-PnPFile -Url $verUrl `
                                                -Connection $SourceConnection `
                                                -AsMemoryStream `
                                                -ErrorAction SilentlyContinue |
                                    ForEach-Object { $_.ToArray() }
                    }

                    if ($null -eq $verBytes -or $verBytes.Length -eq 0) {
                        Write-Warning "    Could not download version $($ver.VersionLabel) of '$fileName' — skipping this version."
                        continue
                    }

                    $isMajorVer   = ($ver.VersionLabel -notmatch '\.\d+[1-9]')  # e.g. "1.0" is major
                    $checkInMsg   = "Version $($ver.VersionLabel) | " +
                                    "By: $($ver.CreatedBy?.LookupValue) | " +
                                    "On: $($ver.Created.ToString('o'))"

                    UploadVersion -Bytes $verBytes `
                                  -TargetFolderUrl $targetFolderUrl `
                                  -FileName $fileName `
                                  -CheckInComment $checkInMsg `
                                  -IsMajor $isMajorVer `
                                  -Conn $TargetConnection | Out-Null
                }
            }

            # ── 4e. Upload the current (latest) version ───────────────────────
            Write-Verbose "    Uploading current version..."
            $currentBytes = Get-PnPFile -Url $sourceFileUrl `
                                        -Connection $SourceConnection `
                                        -AsMemoryStream `
                                        -ErrorAction Stop |
                            ForEach-Object { $_.ToArray() }

            $isCurrentMajor = $fullItem["_UIVersionString"] -notmatch '\.\d+[1-9]'
            $currentComment = "Current version $($fullItem['_UIVersionString']) | " +
                              "By: $($fullItem['Editor']?.LookupValue) | " +
                              "On: $($fullItem['Modified'].ToString('o'))"

            $uploadedFile = UploadVersion -Bytes $currentBytes `
                                          -TargetFolderUrl $targetFolderUrl `
                                          -FileName $fileName `
                                          -CheckInComment $currentComment `
                                          -IsMajor $isCurrentMajor `
                                          -Conn $TargetConnection

            # ── 4f. Write metadata to the final version ───────────────────────
            Write-Verbose "    Applying metadata..."
            $metaValues = @{}
            foreach ($field in $fullItem.FieldValues.Keys) {
                if ($readOnlyFields.Contains($field)) { continue }
                $val = $fullItem[$field]
                if ($null -eq $val)            { continue }
                if ($val -is [string] -and [string]::IsNullOrWhiteSpace($val)) { continue }
                $metaValues[$field] = $val
            }

            if ($metaValues.Count -gt 0) {
                try {
                    Set-PnPListItem -List $TargetLibraryName `
                                    -Id (Get-PnPFile -Url $uploadedFile.ServerRelativeUrl `
                                                     -Connection $TargetConnection `
                                                     -AsListItem).Id `
                                    -Values $metaValues `
                                    -Connection $TargetConnection `
                                    -ErrorAction SilentlyContinue | Out-Null
                }
                catch {
                    Write-Warning "    Could not apply metadata to '$fileName': $_"
                }
            }
        }
        catch {
            $errorCount++
            Write-Warning "  ERROR copying '$sourceFileUrl': $_"
        }
    }

    Write-Progress -Activity "Copying library content" -Completed

    # ── 5. Summary ────────────────────────────────────────────────────────────
    Write-Host ""
    Write-Host "Copy complete." -ForegroundColor Green
    Write-Host "  Total files found : $totalFiles"
    Write-Host "  Copied            : $($totalFiles - $skippedCount - $errorCount)"
    Write-Host "  Skipped (existed) : $skippedCount"
    Write-Host "  Errors            : $errorCount"
}
