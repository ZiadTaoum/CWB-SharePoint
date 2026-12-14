# ImagePickerForm Form Customizer

## Scripts

### 1. Add Form Customizer (`bind-form-customizer.js`)
Associates the ImagePickerForm Form Customizer with your list's content types.

**Usage:**
1. Deploy the `.sppkg` to App Catalog
2. Go to your list page
3. Open browser console (F12)
4. Copy and paste the script from `bind-form-customizer.js`
5. Update `listTitle` and `libraryTitle` if needed
6. Run it

**What it does:**
- Associates Form Customizer with "Item" and "Process Flow Content Type"
- Configures it to use your image library
- Makes custom forms appear when creating/editing items

### 2. Remove Form Customizer (`remove-form-customizer.js`)
Removes the Form Customizer association from content types (keeps the content types intact).

**Usage:**
1. Go to your list page
2. Open browser console (F12)
3. Copy and paste the script from `remove-form-customizer.js`
4. Update `listTitle` if needed
5. Run it
6. Clear browser cache (Ctrl+Shift+Delete)
7. Hard refresh (Ctrl+F5)

**What it does:**
- Removes Form Customizer from "Item" and "Process Flow Content Type"
- **Keeps the content types** - they still exist
- Forms revert to default SharePoint forms

## Important Notes

- **Content types are NOT deleted** - only the Form Customizer association is removed
- After removing, clear browser cache and wait 5-10 minutes for SharePoint cache
- If you get "manifest not found" error, run the remove script immediately

## Configuration

Before running scripts, update these variables:
- `listTitle`: Your list name (e.g., "Offers")
- `libraryTitle`: Your image library name (e.g., "Image Library")
- `imageFieldInternalName`: Field to store image URL (e.g., "PhotoPicker")

