# Import required module
Import-Module PnP.PowerShell -Force

# Parameters
$SiteUrl = "https://yourtenant.sharepoint.com/sites/yoursite"
$FieldName = "YourFieldName"  # Replace with the internal name of the field

# Connect to SharePoint Online
Connect-PnPOnline -Url $SiteUrl -Interactive

# Get all lists in the site
$Lists = Get-PnPList -Includes Id, Title, BaseType, Hidden

Write-Host "Processing lists on site: $SiteUrl" -ForegroundColor Green
Write-Host "Looking for field: '$FieldName'" -ForegroundColor Yellow
Write-Host "=" * 50

$TotalLists = 0
$ListsWithField = 0
$FieldsRemoved = 0
$FailedRemovals = 0

foreach ($List in $Lists) {
    $TotalLists++
    
    # Skip hidden lists and system lists
    if ($List.Hidden -eq $true) {
        Write-Host "Skipping hidden list: $($List.Title)" -ForegroundColor Gray
        continue
    }
    
    # Skip certain system lists
    if ($List.BaseType -eq "GenericList" -or $List.BaseType -eq "DocumentLibrary") {
        try {
            # Check if field exists in the list
            $Fields = Get-PnPField -List $List.Id
            
            $Field = $Fields | Where-Object { $_.InternalName -eq $FieldName -or $_.Title -eq $FieldName }
            
            if ($Field) {
                $ListsWithField++
                Write-Host "Found field in list: '$($List.Title)' (ID: $($List.Id))" -ForegroundColor Cyan
                
                try {
                    # Remove the field from the list
                    Remove-PnPField -List $List.Id -Identity $Field.Id -Force
                    $FieldsRemoved++
                    Write-Host "  ✓ Successfully removed field from list" -ForegroundColor Green
                }
                catch {
                    $FailedRemovals++
                    Write-Host "  ✗ Failed to remove field: $_" -ForegroundColor Red
                }
            }
        }
        catch {
            Write-Host "Error processing list '$($List.Title)': $_" -ForegroundColor Red
        }
    }
}

Write-Host "=" * 50
Write-Host "Summary:" -ForegroundColor Yellow
Write-Host "  Total lists processed: $TotalLists" -ForegroundColor White
Write-Host "  Lists containing the field: $ListsWithField" -ForegroundColor White
Write-Host "  Fields successfully removed: $FieldsRemoved" -ForegroundColor Green
Write-Host "  Failed removals: $FailedRemovals" -ForegroundColor Red

# Disconnect
Disconnect-PnPOnline
