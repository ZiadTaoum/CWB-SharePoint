// Script to bind ImagePickerField Field Customizer to a SharePoint list field
// Field Customizers customize how a field appears in LIST VIEWS (not forms)
// Run this in the browser console on the list page

(async () => {
  const siteUrl = _spPageContextInfo.webAbsoluteUrl.replace(/\/$/, '');
  const listTitle = "Offers";  // Display name of your list
  const fieldInternalName = "PhotoPicker";  // Field to customize
  const libraryTitle = "Image Library";  // Your image library name

  const escapeApostrophe = (value) => value.replace(/'/g, "''");
  
  // Get fresh form digest
  let digest = document.querySelector('input[name="__REQUESTDIGEST"]')?.value || _spPageContextInfo.formDigestValue;
  
  // If no digest found, get a fresh one
  if (!digest) {
    try {
      const digestResponse = await fetch(`${siteUrl}/_api/contextinfo`, {
        method: 'POST',
        headers: { 'Accept': 'application/json;odata=nometadata' }
      });
      const digestData = await digestResponse.json();
      digest = digestData.FormDigestValue;
    } catch (e) {
      console.error('Could not get digest:', e);
    }
  }

  // Field Customizer component ID
  const componentId = 'e77abe45-c7a5-4af3-a6d0-660ef5e99769';
  
  // Properties matching the manifest structure
  const componentProperties = {
    libraryTitle: libraryTitle,
    maxItems: 200  // Maximum number of images to load
  };

  try {
    console.log('Step 1: Getting field information...');
    
    // Get the field
    const fieldUrl = `${siteUrl}/_api/web/lists/getByTitle('${escapeApostrophe(listTitle)}')/fields/getByInternalNameOrTitle('${escapeApostrophe(fieldInternalName)}')`;
    
    const fieldResponse = await fetch(fieldUrl, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'X-RequestDigest': digest
      }
    });

    if (!fieldResponse.ok) {
      const errorText = await fieldResponse.text();
      throw new Error(`Failed to get field: ${fieldResponse.status} - ${errorText}`);
    }

    const fieldData = await fieldResponse.json();
    console.log('✅ Field found:', fieldData.Title, '(InternalName:', fieldData.InternalName + ')');

    // Step 2: Update the field with Field Customizer
    console.log('\nStep 2: Binding Field Customizer to field...');
    
    const updateUrl = `${siteUrl}/_api/web/lists/getByTitle('${escapeApostrophe(listTitle)}')/fields/getByInternalNameOrTitle('${escapeApostrophe(fieldInternalName)}')`;
    
    const payload = {
      ClientSideComponentId: componentId,
      ClientSideComponentProperties: JSON.stringify(componentProperties)
    };

    const updateResponse = await fetch(updateUrl, {
      method: 'POST',
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE',
        'X-RequestDigest': digest
      },
      body: JSON.stringify(payload)
    });

    if (!updateResponse.ok) {
      const errorText = await updateResponse.text();
      throw new Error(`Failed to update field: ${updateResponse.status} - ${errorText}`);
    }

    console.log('\n✅ Field Customizer successfully bound!');
    console.log(`   - Field: ${fieldData.Title} (${fieldInternalName})`);
    console.log(`   - Component ID: ${componentId}`);
    console.log(`   - Image Library: ${libraryTitle}`);
    console.log(`   - Max Items: ${componentProperties.maxItems}`);
    console.log('\n📝 IMPORTANT - Next steps:');
    console.log('   1. Make sure PhotoPicker column is VISIBLE in your list view:');
    console.log('      → Go to List Settings → Views → Edit current view');
    console.log('      → Check the PhotoPicker column to show it');
    console.log('   2. Go to LIST VIEW page (AllItems.aspx), NOT the form page');
    console.log('   3. Refresh the list view page (Ctrl+F5)');
    console.log('   4. The PhotoPicker column should show a dropdown with images');
    console.log('   5. You can select images directly from the list view');
    console.log('\n⚠️  REMEMBER:');
    console.log('   - Field Customizers work in LIST VIEWS (the grid), not in forms');
    console.log('   - If you don\'t see it, check that the column is visible in the view');
    console.log('   - Run check-field-customizer.js to verify it\'s bound correctly');
    
  } catch (error) {
    console.error('❌ Error:', error.message);
    console.error('\nTroubleshooting:');
    console.error('  1. Make sure ImagePickerField extension is deployed to App Catalog');
    console.error('  2. Ensure you have permissions to modify the list');
    console.error('  3. Verify the list "' + listTitle + '" exists');
    console.error('  4. Verify the field "' + fieldInternalName + '" exists on the list');
    console.error('  5. Verify the library "' + libraryTitle + '" exists');
    console.error('  6. Check browser console for detailed error messages');
  }
})();

