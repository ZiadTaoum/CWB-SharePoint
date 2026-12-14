# PowerShell script to remove ImagePickerForm Form Customizer from a SharePoint list using PnP
# Requires: Install-Module -Name PnP.PowerShell

# Configuration
$siteUrl = "https://neweratechnology.sharepoint.com/sites/DubaiHealth/English"
$listTitle = "Offers"
$componentId = "22ac1e38-0418-4c36-a900-0321db47d699"  # Component ID to remove

# Connect to SharePoint
Write-Host "Connecting to SharePoint site..." -ForegroundColor Cyan
Connect-PnPOnline -Url $siteUrl -Interactive

try {
    # Get the list
    Write-Host "Getting list '$listTitle'..." -ForegroundColor Cyan
    $list = Get-PnPList -Identity $listTitle -ErrorAction Stop
    Write-Host "✅ List found: $($list.Title)" -ForegroundColor Green

    # Get content types for the list
    Write-Host "Getting content types..." -ForegroundColor Cyan
    $contentTypes = Get-PnPContentType -List $list
    
    if ($contentTypes.Count -eq 0) {
        Write-Host "⚠️  No content types found." -ForegroundColor Yellow
        return
    }

    # Filter out sealed/read-only content types
    $updatableContentTypes = $contentTypes | Where-Object { -not $_.Sealed -and -not $_.ReadOnly }

    Write-Host "`nFound $($contentTypes.Count) content type(s):" -ForegroundColor Cyan
    foreach ($ct in $contentTypes) {
        $status = if ($ct.Sealed -or $ct.ReadOnly) { " (sealed/read-only - skipped)" } else { "" }
        Write-Host "   - $($ct.Name)$status" -ForegroundColor Gray
    }

    if ($updatableContentTypes.Count -eq 0) {
        Write-Host "`n⚠️  No updatable content types found. Nothing to remove." -ForegroundColor Yellow
        return
    }

    # Remove Form Customizer from each content type
    $removedCount = 0
    foreach ($contentType in $updatableContentTypes) {
        Write-Host "`nRemoving Form Customizer from: $($contentType.Name)..." -ForegroundColor Cyan
        
        try {
            Set-PnPContentType -List $list -Identity $contentType.Id `
                -NewFormClientSideComponentId $null `
                -EditFormClientSideComponentId $null `
                -DisplayFormClientSideComponentId $null `
                -NewFormClientSideComponentProperties $null `
                -EditFormClientSideComponentProperties $null `
                -DisplayFormClientSideComponentProperties $null
            
            Write-Host "✅ Successfully removed from '$($contentType.Name)'" -ForegroundColor Green
            $removedCount++
        } catch {
            Write-Host "⚠️  Failed to remove from '$($contentType.Name)': $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    Write-Host "`n✅ Form Customizer removal complete!" -ForegroundColor Green
    Write-Host "   Removed from $removedCount content type(s)" -ForegroundColor Gray
    Write-Host "   Component ID removed: $componentId" -ForegroundColor Gray
    Write-Host "`n📝 Next steps:" -ForegroundColor Cyan
    Write-Host "   1. Go to your list: $siteUrl/Lists/$listTitle" -ForegroundColor Gray
    Write-Host "   2. Try creating a new item or editing an existing one" -ForegroundColor Gray
    Write-Host "   3. You should see the default SharePoint form" -ForegroundColor Gray

} catch {
    Write-Host "`n❌ Error: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "`nTroubleshooting:" -ForegroundColor Yellow
    Write-Host "  1. Ensure you have permissions to modify the list" -ForegroundColor Gray
    Write-Host "  2. Verify the list '$listTitle' exists" -ForegroundColor Gray
} finally {
    Disconnect-PnPOnline
}

