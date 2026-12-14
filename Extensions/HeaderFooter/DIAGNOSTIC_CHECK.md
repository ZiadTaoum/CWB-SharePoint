# HeaderFooter Extension Diagnostic Check

## IMPORTANT: Subsite Scope Issue

**If you're on a subsite** (like `/English/admin/Cases/`) and the extension isn't loading, this is likely a **scope issue**.

The extension was configured with **Web scope** (default), which means it only works on the specific web where it's deployed. For it to work on **all subsites**, it needs **Site Collection scope**.

### Fix Applied:
- ✅ Added `Scope="Site"` to `elements.xml` 
- This makes the extension work across the entire site collection

### IMPORTANT: If Extension Works on Some Subsites But Not Others

If the extension works on `/English/It/` but NOT on `/English/admin/Cases/`, this means:
- ✅ The extension IS activated at site collection level (scope is correct)
- ❌ BUT that specific web might need custom scripts enabled OR the extension needs activation on that web

**Check these on the problematic web (`/English/admin/Cases/`):**

1. **Enable Custom Scripts** (most common issue):
   - Go to the **problematic web** (`/English/admin/Cases/`)
   - Site Settings → Site Collection Administration → Site collection features
   - OR use SharePoint Admin Center to enable custom scripts for that site
   - OR PowerShell: `Set-SPOSite -Identity "https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/Cases" -DenyAddAndCustomizePages $false`

2. **Check Web-Scoped Features**:
   - Go to `/English/admin/Cases/` → Site Settings → **Site Features** (not Site Collection Features)
   - Look for "sp-header-footer-extension-client-side-solution"
   - If present but not activated, activate it
   - If not present, it should inherit from site collection, but sometimes needs manual activation

3. **Verify Custom Actions** on that web:
   ```powershell
   Connect-PnPOnline -Url "https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/Cases" -Interactive
   Get-PnPCustomAction | Where-Object { $_.Title -like "*HeaderFooter*" }
   ```

### After Making Scope Change:
1. **Rebuild the solution**: `gulp build` or `gulp bundle --ship`
2. **Package it**: `gulp package-solution --ship`
3. **Re-deploy** the `.sppkg` file to the App Catalog
4. **Update/Upgrade** the solution on your site
5. **Verify activation** at Site Collection level (Site Settings > Site Collection Features)

## If Other Extensions Work But HeaderFooter Doesn't

**If Breadcrumb and SideNav show errors (meaning they're loading), but HeaderFooter shows NO logs:**

This means:
- ✅ Custom scripts ARE enabled (otherwise other extensions wouldn't load)
- ✅ Extension bundle loading mechanism works
- ❌ HeaderFooter extension is **not activated/registered** on that specific web

### Quick Check:

1. **In Browser Console**, run:
   ```javascript
   console.log('HeaderFooter module loaded?', window.headerFooterExtensionLoaded);
   ```
   - If `undefined`: Bundle isn't loading (extension not registered)
   - If `true`: Bundle loaded but onInit() not called (check for errors)

2. **Check Network Tab**:
   - Filter by "b46c6eee" or "headerfooter"
   - See if extension bundle JS files are being requested
   - Check for 404 errors

3. **Use PowerShell** (see `check-activation.ps1`):
   ```powershell
   .\check-activation.ps1
   ```
   Or manually:
   ```powershell
   Connect-PnPOnline -Url "https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/Cases" -Interactive
   Get-PnPCustomAction | Where-Object { $_.Title -like "*HeaderFooter*" -or $_.ClientSideComponentId -eq "b46c6eee-1919-43d4-a74c-df1be478590a" }
   ```

4. **Check Site Features** on that web:
   - Go to `/English/admin/Cases/` → Site Settings → **Site Features**
   - Look for "sp-header-footer-extension-client-side-solution"
   - Activate if present but not activated

## If NO logs appear in console:

This means the extension is **not loading at all**. Here's how to verify and fix:

### Step 1: Check if Extension Bundle is Loaded
Run this in the browser console on the page:

```javascript
// Check if extension module was loaded
console.log('Extension loaded?', window.headerFooterExtensionLoaded);

// Check if extension is registered
const loader = window.__WEBPACK_LOADER__ || window.__SPFX_LOADER__;
console.log('SPFx Loader:', loader);

// Check for any registered extensions
const componentManifests = window.__WEBPACK_REQUIRE__?.cache || {};
console.log('Registered components:', Object.keys(componentManifests).filter(k => k.includes('HeaderFooter')));
```

### Step 2: Verify Extension is Activated
1. Go to **Site Settings** > **Site Collection Features** (or **Site Features** if it's Web-scoped)
2. Look for "sp-header-footer-extension-client-side-solution"
3. Make sure it's **Activated**

OR use PowerShell:

```powershell
# Connect to SharePoint
Connect-PnPOnline -Url "https://yourtenant.sharepoint.com/sites/yoursite" -Interactive

# Check if extension is activated
Get-PnPCustomAction | Where-Object { $_.Title -like "*HeaderFooter*" }

# If not activated, activate it (Component ID: b46c6eee-1919-43d4-a74c-df1be478590a)
Add-PnPCustomAction -Location "ClientSideExtension.ApplicationCustomizer" -ClientSideComponentId "b46c6eee-1919-43d4-a74c-df1be478590a" -Title "HeaderFooterExtension"
```

### Step 3: Check Browser Console for Errors
Look for:
- JavaScript errors (red errors)
- 404 errors for the extension bundle JS files
- CSP (Content Security Policy) errors

### Step 4: Verify Extension is Deployed
1. Check **Site Contents** > **Apps for SharePoint**
2. Look for "sp-header-footer-extension-client-side-solution"
3. Verify it's installed and enabled

### Step 5: Check Network Tab
1. Open browser DevTools > Network tab
2. Filter by "JS" or search for "headerfooter" or "b46c6eee"
3. Check if the extension bundle files are being loaded
4. If 404, the extension is not deployed properly

### Common Issues:

1. **Extension not deployed to that site**: Re-deploy the .sppkg file
2. **Extension not activated**: Activate via Site Features or PowerShell
3. **Extension deployed but not to this web**: If using ClientSideInstance.xml, it should auto-activate, but verify
4. **JavaScript errors preventing load**: Check console for errors before extension loads
5. **Wrong site collection/web**: Extension might be activated on parent site but not subsite

### Quick Fix - Re-activate Extension:

If the extension shows in Site Contents but doesn't work:

1. Deactivate the feature
2. Reactivate the feature
3. Clear browser cache
4. Refresh the page

