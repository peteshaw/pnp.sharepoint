Claude finished the response

Hello, I need you to write me a powershell script that can extract all of the embedded attachments from the infopath forms that are in this SharePoint forms library.  There are more than 5000 forms in this library.
Thought for 11s

Q: Is this SharePoint Online (Microsoft 365) or an on-premises SharePoint Server (2013/2016/2019)?
A: SharePoint Online (M365)
Architected detection logic and engineered SharePoint automation solution

Good — I found the exact, community-verified InfoPath attachment binary format (confirmed against Microsoft's own encoder/decoder documentation and a widely-used production script), so I can give you an accurate decoder rather than guessing at the byte layout. Here's a SharePoint Online version built with PnP PowerShell, designed for large libraries (5000+ items) with resumable downloads and progress tracking.
Created a file, read a file

How it works:

    Download phase — connects via PnP.PowerShell (Connect-PnPOnline -Interactive), enumerates the library with Get-PnPListItem -PageSize so it pages through all 5000+ items safely, and downloads each .xml form. Already-downloaded files are skipped automatically, so if it gets interrupted (or throttled) partway through 5000 forms, you can just re-run it and it'll pick up where it left off.
    Extraction phase — for each XML file, it scans every field for base64-looking data (long, no spaces, valid base64 length), decodes it, and checks for the InfoPath attachment signature (bytes 199,73,70,65). If present, it pulls the embedded filename and file bytes out per the header format and writes the file to a subfolder named after the source form. If a field has base64 data but no header (e.g. a pasted image), it saves it as-is rather than skipping it.

To run it:
powershell

.\Extract-InfoPathAttachments.ps1 -SiteUrl "https://yourtenant.sharepoint.com/sites/YourSite" `
    -LibraryName "Your Forms Library" `
    -DownloadPath "C:\InfoPathWork\raw" `
    -OutputPath "C:\InfoPathWork\attachments"

A few things worth knowing given your library size:

    It'll prompt an interactive browser login. If you'd rather run this unattended, let me know and I can add app-only auth (Azure AD app registration with a client secret/cert).
    Progress is reported every 100 files so you can track it against 5000+ items.
    If you hit SharePoint throttling, the download step already retries with backoff, but you can also lower -PageSize (e.g. to 500) if requests start timing out.
    You can re-run with -SkipDownload to just re-process already-downloaded XML if you tweak the extraction logic later, without re-pulling everything from SharePoint.

Want me to add app-only authentication for unattended/scheduled runs, or a CSV log of exactly which form → which attachment filename got extracted (handy for auditing 5000 forms)?
Extract-InfoPathAttachments.ps1
 
Want to be notified when Claude responds?


Claude is AI and can make mistakes. Please double-check cited sources.
<#
.SYNOPSIS
    Extracts embedded file attachments from InfoPath form XML files stored in a SharePoint Online forms library.
 
.DESCRIPTION
    Two-phase script for SharePoint Online:
      Phase 1 (Download): Uses PnP.PowerShell to enumerate every item in the forms library (paged, so it
                           safely handles 5,000+ items) and downloads each InfoPath .xml form to a local folder.
                           Downloads are resumable - already-downloaded files are skipped unless -ForceRedownload
                           is used.
      Phase 2 (Extract):   Parses each downloaded XML file, finds any field containing an InfoPath file
                           attachment (base64 data with the InfoPath attachment header), decodes it, and
                           writes the original file out to disk with its original filename.
 
    InfoPath attachment binary format (per Microsoft's own encoder/decoder documentation):
      Bytes 0-3   : Signature - decimal 199,73,70,65 (0xC7 0x49 0x46 0x41). If this doesn't match, the
                    base64 blob is raw image data (not a full attachment envelope) and is saved as-is.
      Byte 20     : Filename length in characters (multiply by 2 for UTF-16 byte length).
      Bytes 24..  : Filename, UTF-16LE encoded, null-terminated.
      Remaining   : Raw file content.
 
.PARAMETER SiteUrl
    URL of the SharePoint Online site containing the forms library, e.g. https://contoso.sharepoint.com/sites/HR
 
.PARAMETER LibraryName
    Display name (or internal list title) of the InfoPath forms library.
 
.PARAMETER DownloadPath
    Local folder where raw XML form files will be downloaded. Will be created if it doesn't exist.
 
.PARAMETER OutputPath
    Local folder where extracted attachments will be saved (organized into one subfolder per form).
 
.PARAMETER ClientId
    Optional Azure AD App Registration Client ID for app-only / non-interactive auth. If omitted, the script
    uses interactive browser login (Connect-PnPOnline -Interactive), which is fine for a one-off run.
 
.PARAMETER SkipDownload
    Skip Phase 1 entirely and just process XML files already sitting in -DownloadPath.
 
.PARAMETER SkipExtraction
    Skip Phase 2 - only download the raw XML files.
 
.PARAMETER ForceRedownload
    Re-download files even if a same-named file already exists in -DownloadPath.
 
.PARAMETER PageSize
    Number of items fetched per page from SharePoint. Default 2000. Lower this (e.g. 500) if you hit timeouts.
 
.EXAMPLE
    .\Extract-InfoPathAttachments.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/HR" `
        -LibraryName "Expense Forms" -DownloadPath "C:\InfoPathWork\raw" -OutputPath "C:\InfoPathWork\attachments"
 
.EXAMPLE
    # Resume: skip download, just re-run extraction against files already downloaded
    .\Extract-InfoPathAttachments.ps1 -LibraryName "Expense Forms" -DownloadPath "C:\InfoPathWork\raw" `
        -OutputPath "C:\InfoPathWork\attachments" -SkipDownload
#>
 
[CmdletBinding()]
param(
    [string]$SiteUrl,
    [Parameter(Mandatory = $true)][string]$LibraryName,
    [Parameter(Mandatory = $true)][string]$DownloadPath,
    [Parameter(Mandatory = $true)][string]$OutputPath,
    [string]$ClientId,
    [switch]$SkipDownload,
    [switch]$SkipExtraction,
    [switch]$ForceRedownload,
    [int]$PageSize = 2000
)
 
$ErrorActionPreference = "Stop"
 
# ----------------------------------------------------------------------------------
# Setup
# ----------------------------------------------------------------------------------
if (-not (Test-Path $DownloadPath)) { New-Item -ItemType Directory -Path $DownloadPath -Force | Out-Null }
if (-not (Test-Path $OutputPath))   { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }
 
$InvalidFileChars = [Regex]::Escape([string]([IO.Path]::GetInvalidFileNameChars() -join ''))
$InvalidCharsRegex = "[$InvalidFileChars]"
 
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $stamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Write-Host "[$stamp] [$Level] $Message"
}
 
# ----------------------------------------------------------------------------------
# Phase 1: Download raw XML forms from SharePoint Online
# ----------------------------------------------------------------------------------
if (-not $SkipDownload) {
 
    if (-not $SiteUrl) {
        $SiteUrl = Read-Host "Enter the SharePoint site URL (e.g. https://contoso.sharepoint.com/sites/HR)"
    }
 
    if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
        Write-Log "PnP.PowerShell module not found. Installing for current user..." "WARN"
        Install-Module PnP.PowerShell -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module PnP.PowerShell -ErrorAction Stop
 
    Write-Log "Connecting to $SiteUrl ..."
    if ($ClientId) {
        Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive
    } else {
        Connect-PnPOnline -Url $SiteUrl -Interactive
    }
 
    $list = Get-PnPList -Identity $LibraryName -ErrorAction SilentlyContinue
    if (-not $list) {
        Write-Log "Could not find library '$LibraryName' on $SiteUrl" "ERROR"
        throw "Library not found."
    }
 
    Write-Log "Enumerating items in '$LibraryName' (this may take a while for large libraries)..."
 
    # Get-PnPListItem with -PageSize handles paging internally and safely supports 5000+ item libraries
    # without tripping the list view threshold, since we're not filtering/sorting on non-indexed columns.
    $items = Get-PnPListItem -List $list -PageSize $PageSize -Fields "ID", "FileLeafRef", "FileRef"
 
    $total = $items.Count
    Write-Log "Found $total items. Beginning download to $DownloadPath"
 
    $downloaded = 0
    $skipped = 0
    $failed = 0
    $counter = 0
 
    foreach ($item in $items) {
        $counter++
        $fileName = $item.FieldValues["FileLeafRef"]
        $serverRelUrl = $item.FieldValues["FileRef"]
 
        if (-not $fileName -or $fileName -notlike "*.xml") {
            $skipped++
            continue
        }
 
        $localFilePath = Join-Path $DownloadPath $fileName
 
        if ((Test-Path $localFilePath) -and -not $ForceRedownload) {
            $skipped++
        } else {
            $retries = 0
            $success = $false
            while (-not $success -and $retries -lt 4) {
                try {
                    Get-PnPFile -Url $serverRelUrl -Path $DownloadPath -FileName $fileName -AsFile -Force | Out-Null
                    $success = $true
                    $downloaded++
                } catch {
                    $retries++
                    if ($retries -ge 4) {
                        Write-Log "FAILED to download '$fileName' after 4 attempts: $($_.Exception.Message)" "ERROR"
                        $failed++
                    } else {
                        # Backoff in case of SharePoint Online throttling (HTTP 429/503)
                        Start-Sleep -Seconds (2 * $retries)
                    }
                }
            }
        }
 
        if ($counter % 100 -eq 0 -or $counter -eq $total) {
            Write-Progress -Activity "Downloading InfoPath forms" `
                -Status "$counter of $total (downloaded: $downloaded, skipped: $skipped, failed: $failed)" `
                -PercentComplete (($counter / $total) * 100)
        }
    }
 
    Write-Progress -Activity "Downloading InfoPath forms" -Completed
    Write-Log "Download complete. Downloaded: $downloaded | Skipped (already present/non-xml): $skipped | Failed: $failed"
 
    Disconnect-PnPOnline
}
 
# ----------------------------------------------------------------------------------
# Phase 2: Parse each XML form and extract embedded attachments
# ----------------------------------------------------------------------------------
if (-not $SkipExtraction) {
 
    function Get-InfoPathAttachment {
        <#
            Decodes a base64 InfoPath attachment blob. Returns a hashtable with FileName and Bytes,
            or $null if the input doesn't look like a valid attachment blob.
        #>
        param([byte[]]$Bytes)
 
        if ($Bytes.Length -lt 24) { return $null }
 
        $hasHeader = ($Bytes[0] -eq 199 -and $Bytes[1] -eq 73 -and $Bytes[2] -eq 70 -and $Bytes[3] -eq 65)
 
        if (-not $hasHeader) {
            # Raw pasted image / no attachment envelope - the whole blob IS the file content.
            return @{ FileName = "uploadedImage.jpg"; Bytes = $Bytes }
        }
 
        # Byte 20 = filename length in characters; x2 for UTF-16 byte length. Header is 24 bytes total.
        $fileNameByteLen = [int]$Bytes[20] * 2
        $headerLen = 24
 
        if ($Bytes.Length -lt ($headerLen + $fileNameByteLen)) { return $null }
 
        $nameBytes = $Bytes[$headerLen..($headerLen + $fileNameByteLen - 1)]
        try {
            $fileName = [System.Text.Encoding]::Unicode.GetString($nameBytes)
        } catch {
            return $null
        }
        # Trim the trailing null terminator character
        if ($fileName.Length -gt 0) { $fileName = $fileName.Substring(0, $fileName.Length - 1) }
 
        $contentStart = $headerLen + $fileNameByteLen
        $contentBytes = $Bytes[$contentStart..($Bytes.Length - 1)]
 
        return @{ FileName = $fileName; Bytes = $contentBytes }
    }
 
    $xmlFiles = Get-ChildItem -Path $DownloadPath -Filter "*.xml" -File
    $totalFiles = $xmlFiles.Count
    Write-Log "Found $totalFiles downloaded XML forms to process for attachments."
 
    $fileCounter = 0
    $attachmentsExtracted = 0
    $filesWithErrors = 0
 
    foreach ($xmlFile in $xmlFiles) {
        $fileCounter++
        if ($fileCounter % 100 -eq 0 -or $fileCounter -eq $totalFiles) {
            Write-Progress -Activity "Extracting attachments" `
                -Status "$fileCounter of $totalFiles (attachments extracted: $attachmentsExtracted)" `
                -PercentComplete (($fileCounter / $totalFiles) * 100)
        }
 
        try {
            [xml]$xmlContent = Get-Content -Path $xmlFile.FullName -Raw -ErrorAction Stop
        } catch {
            try {
                # Some forms contain stray invalid XML characters (e.g. section sign) - strip and retry once.
                $raw = Get-Content -Path $xmlFile.FullName -Raw
                $cleaned = $raw -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
                [xml]$xmlContent = $cleaned
            } catch {
                Write-Log "Could not parse '$($xmlFile.Name)' as XML: $($_.Exception.Message)" "ERROR"
                $filesWithErrors++
                continue
            }
        }
 
        $baseName = $xmlFile.BaseName
        $formOutputFolder = Join-Path $OutputPath ($baseName -replace $InvalidCharsRegex, '_')
        $folderCreated = $false
 
        $allNodes = $xmlContent.SelectNodes("//*")
        $fieldIndex = 0
 
        foreach ($node in $allNodes) {
            $fieldIndex++
            $text = $node.InnerText
 
            # Heuristic for "this looks like base64 data, not a normal text value":
            # long, no whitespace, length is a multiple of 4 (valid base64 padding), not a URL.
            if (-not $text -or
                $text.Length -le 100 -or
                $text.Contains(" ") -or
                ($text.Length % 4) -ne 0 -or
                $text.StartsWith("http://") -or
                $text.StartsWith("https://")) {
                continue
            }
 
            try {
                $bytes = [Convert]::FromBase64String($text)
            } catch {
                continue
            }
 
            if ($bytes.Length -eq 0) { continue }
 
            $attachment = Get-InfoPathAttachment -Bytes $bytes
            if (-not $attachment) { continue }
 
            $fieldName = $node.LocalName
            $cleanFileName = $attachment.FileName.Trim() -replace $InvalidCharsRegex, '_'
            if ([string]::IsNullOrWhiteSpace($cleanFileName)) {
                $cleanFileName = "attachment_$fieldIndex.dat"
            }
            $outFileName = "$baseName-$fieldName-$cleanFileName"
 
            if (-not $folderCreated) {
                if (-not (Test-Path $formOutputFolder)) {
                    New-Item -ItemType Directory -Path $formOutputFolder -Force | Out-Null
                }
                $folderCreated = $true
            }
 
            $outFullPath = Join-Path $formOutputFolder $outFileName
 
            # Avoid overwriting if a duplicate name somehow occurs
            $dupCounter = 1
            while (Test-Path $outFullPath) {
                $ext = [IO.Path]::GetExtension($outFileName)
                $stem = [IO.Path]::GetFileNameWithoutExtension($outFileName)
                $outFullPath = Join-Path $formOutputFolder "$stem($dupCounter)$ext"
                $dupCounter++
            }
 
            try {
                [IO.File]::WriteAllBytes($outFullPath, $attachment.Bytes)
                $attachmentsExtracted++
            } catch {
                Write-Log "Failed to write attachment for '$($xmlFile.Name)' field '$fieldName': $($_.Exception.Message)" "ERROR"
            }
        }
    }
 
    Write-Progress -Activity "Extracting attachments" -Completed
    Write-Log "Extraction complete."
    Write-Log "Forms processed: $totalFiles | Attachments extracted: $attachmentsExtracted | Forms with parse errors: $filesWithErrors"
}
 
Write-Log "All done."
