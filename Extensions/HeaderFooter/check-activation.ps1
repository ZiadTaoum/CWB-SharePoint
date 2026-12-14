# PowerShell script to check if HeaderFooter extension is activated on a web

# Connect to the problematic web
$webUrl = "https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/Cases"
$componentId = "b46c6eee-1919-43d4-a74c-df1be478590a"

Write-Host "Connecting to: $webUrl" -ForegroundColor Cyan
Connect-PnPOnline -Url $webUrl -Interactive

Write-Host "`nChecking for HeaderFooter Custom Actions..." -ForegroundColor Yellow
$customActions = Get-PnPCustomAction | Where-Object { 
    $_.Title -like "*HeaderFooter*" -or 
    $_.ClientSideComponentId -eq $componentId 
}

if ($customActions) {
    Write-Host "✅ HeaderFooter Custom Action found:" -ForegroundColor Green
    $customActions | Format-Table Title, Location, ClientSideComponentId, Scope, Enabled
    
    $disabled = $customActions | Where-Object { $_.Enabled -eq $false }
    if ($disabled) {
        Write-Host "⚠️ WARNING: Some Custom Actions are DISABLED!" -ForegroundColor Red
        Write-Host "Run this to enable: Enable-PnPCustomAction -Identity <Id>" -ForegroundColor Yellow
    }
} else {
    Write-Host "❌ HeaderFooter Custom Action NOT found on this web!" -ForegroundColor Red
    Write-Host "`nThe extension needs to be activated on this web." -ForegroundColor Yellow
    Write-Host "Try activating the feature at Site Settings > Site Features" -ForegroundColor Yellow
}

Write-Host "`nChecking Site Features..." -ForegroundColor Yellow
$features = Get-PnPSiteFeature
$headerFooterFeature = $features | Where-Object { $_.DefinitionId -like "*d78713b8-3475-4ca6-aec2-065a879e442f*" }
if ($headerFooterFeature) {
    Write-Host "✅ HeaderFooter feature found:" -ForegroundColor Green
    $headerFooterFeature | Format-Table DefinitionId, DisplayName
} else {
    Write-Host "❌ HeaderFooter feature not found in Site Features" -ForegroundColor Red
}

Write-Host "`nDone!" -ForegroundColor Cyan

