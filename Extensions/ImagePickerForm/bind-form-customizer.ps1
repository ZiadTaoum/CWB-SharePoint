# PowerShell script to bind ImagePickerForm Form Customizer to a SharePoint list using PnP
# Requires: Install-Module -Name PnP.PowerShell

# Configuration
$siteUrl = "https://neweratechnology.sharepoint.com/sites/DubaiHealth/English"
$listTitle = "Offers"
$libraryTitle = "Images1"
$imageFieldInternalName = "PhotoPicker"
$componentId = "22ac1e38-0418-4c36-a900-0321db47d699"  # From manifest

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
        Write-Host "⚠️  No content types found. Using default Item content type." -ForegroundColor Yellow
        $contentTypes = @(Get-PnPContentType -List $list -Identity "Item")
    }

    # Component properties
    $componentProperties = @{
        libraryTitle = $libraryTitle
        imageFieldInternalName = $imageFieldInternalName
    }
    $propertiesJson = ($componentProperties | ConvertTo-Json -Compress)

    # Update each content type
    foreach ($contentType in $contentTypes) {
        Write-Host "`nUpdating content type: $($contentType.Name)..." -ForegroundColor Cyan
        
        Set-PnPContentType -List $list -Identity $contentType.Id `
            -NewFormClientSideComponentId $componentId `
            -EditFormClientSideComponentId $componentId `
            -DisplayFormClientSideComponentId $componentId `
            -NewFormClientSideComponentProperties $propertiesJson `
            -EditFormClientSideComponentProperties $propertiesJson `
            -DisplayFormClientSideComponentProperties $propertiesJson
        
        Write-Host "✅ Successfully updated '$($contentType.Name)'" -ForegroundColor Green
    }

    Write-Host "`n✅ Form Customizer binding complete!" -ForegroundColor Green
    Write-Host "   Component ID: $componentId" -ForegroundColor Gray
    Write-Host "   Image Library: $libraryTitle" -ForegroundColor Gray
    Write-Host "   Image Field: $imageFieldInternalName" -ForegroundColor Gray
    Write-Host "`n📝 Next steps:" -ForegroundColor Cyan
    Write-Host "   1. Go to your list: $siteUrl/Lists/$listTitle" -ForegroundColor Gray
    Write-Host "   2. Try creating a new item or editing an existing one" -ForegroundColor Gray
    Write-Host "   3. You should see the custom ImagePickerForm" -ForegroundColor Gray

} catch {
    Write-Host "`n❌ Error: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "`nTroubleshooting:" -ForegroundColor Yellow
    Write-Host "  1. Make sure ImagePickerForm extension is deployed to App Catalog" -ForegroundColor Gray
    Write-Host "  2. Ensure you have permissions to modify the list" -ForegroundColor Gray
    Write-Host "  3. Verify the list '$listTitle' exists" -ForegroundColor Gray
    Write-Host "  4. Verify the library '$libraryTitle' exists" -ForegroundColor Gray
} finally {
    Disconnect-PnPOnline
}

