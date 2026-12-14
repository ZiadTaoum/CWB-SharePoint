# ImagePickerField Field Customizer - Troubleshooting

## Field Customizers Only Work in LIST VIEWS

**Important:** Field Customizers customize how fields appear in the **list view grid**, NOT in forms.

- ✅ **Works:** List view page (AllItems.aspx) - the grid showing all items
- ❌ **Doesn't work:** Form pages (New/Edit/Display forms)

## Step-by-Step Troubleshooting

### 1. Verify Field Customizer is Bound

Run `check-field-customizer.js` in browser console to verify:
- Field Customizer component ID is set
- Field is not hidden
- Properties are configured

### 2. Check Column Visibility

**Most Common Issue:** The PhotoPicker column is not visible in your current view.

**Fix:**
1. Go to your list
2. Click "..." menu → "View settings" or "Edit current view"
3. In the "Columns" section, find "PhotoPicker"
4. **Check the box** to show it
5. Save the view
6. Refresh the page

### 3. Verify You're on the Right Page

- ✅ **Correct:** `https://yoursite/Lists/Offers/AllItems.aspx` (list view)
- ❌ **Wrong:** `https://yoursite/_layouts/15/SPListForm.aspx` (form page)

Field Customizers only appear in list views!

### 4. Check Solution Deployment

1. Go to SharePoint App Catalog
2. Verify `image-picker-field.sppkg` is uploaded
3. Verify it's **Deployed** (not just uploaded)
4. Check if it's installed on your site (if required)

### 5. Clear Cache

1. Clear browser cache: `Ctrl+Shift+Delete`
2. Hard refresh: `Ctrl+F5`
3. Wait 5-10 minutes for SharePoint cache to clear

### 6. Check Browser Console

Open browser console (F12) and look for:
- Errors loading the Field Customizer
- Missing manifest errors
- JavaScript errors

## Quick Test

1. Run `check-field-customizer.js` - verify it's bound
2. Go to list view (AllItems.aspx)
3. Make sure PhotoPicker column is visible
4. Refresh page (Ctrl+F5)
5. You should see a dropdown in the PhotoPicker column

## Still Not Working?

1. Verify the solution is built: `npm run build`
2. Redeploy the `.sppkg` to App Catalog
3. Run `bind-field-customizer.js` again
4. Check browser console for errors
5. Verify you're on the LIST VIEW page, not form page

