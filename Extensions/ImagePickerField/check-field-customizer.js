// DIAGNOSTIC: Check if Field Customizer is bound to the field
// Run this in browser console on the list VIEW page (not form page)

(async () => {
  const siteUrl = _spPageContextInfo.webAbsoluteUrl.replace(/\/$/, '');
  const listTitle = "Offers";
  const fieldInternalName = "PhotoPicker";

  const escapeApostrophe = (value) => value.replace(/'/g, "''");
  
  const digest = document.querySelector('input[name="__REQUESTDIGEST"]')?.value || _spPageContextInfo.formDigestValue;

  try {
    console.log('🔍 Checking Field Customizer binding...\n');
    
    // Get the field with all its properties
    const fieldUrl = `${siteUrl}/_api/web/lists/getByTitle('${escapeApostrophe(listTitle)}')/fields/getByInternalNameOrTitle('${escapeApostrophe(fieldInternalName)}')?$select=Title,InternalName,ClientSideComponentId,ClientSideComponentProperties,Hidden,ReadOnlyField`;
    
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
    
    console.log('📋 Field Information:');
    console.log('====================');
    console.log(`Title: ${fieldData.Title}`);
    console.log(`Internal Name: ${fieldData.InternalName}`);
    console.log(`Hidden: ${fieldData.Hidden}`);
    console.log(`Read Only: ${fieldData.ReadOnlyField}`);
    console.log(`ClientSideComponentId: ${fieldData.ClientSideComponentId || '(not set)'}`);
    console.log(`ClientSideComponentProperties: ${fieldData.ClientSideComponentProperties || '(not set)'}`);
    console.log('');
    
    const expectedComponentId = 'e77abe45-c7a5-4af3-a6d0-660ef5e99769';
    
    if (fieldData.ClientSideComponentId === expectedComponentId) {
      console.log('✅ Field Customizer IS bound to the field!');
      console.log('');
      console.log('🔍 Troubleshooting why it might not be showing:');
      console.log('');
      
      if (fieldData.Hidden) {
        console.log('⚠️  ISSUE: Field is HIDDEN');
        console.log('   → Field Customizers only show in visible columns');
        console.log('   → Go to List Settings → Edit the view → Show the PhotoPicker column');
      }
      
      if (fieldData.ReadOnlyField) {
        console.log('⚠️  Field is Read-Only (this is OK for Field Customizers)');
      }
      
      console.log('');
      console.log('📝 Checklist:');
      console.log('   1. Are you on the LIST VIEW page? (not the form page)');
      console.log('   2. Is the PhotoPicker column visible in the current view?');
      console.log('   3. Have you refreshed the page? (Ctrl+F5)');
      console.log('   4. Is the Field Customizer solution deployed to App Catalog?');
      console.log('   5. Try clearing browser cache (Ctrl+Shift+Delete)');
      console.log('');
      console.log('💡 To see it:');
      console.log('   - Go to your list view (AllItems.aspx)');
      console.log('   - Make sure PhotoPicker column is visible');
      console.log('   - The column should show a dropdown instead of plain text');
      
    } else {
      console.log('❌ Field Customizer is NOT bound!');
      console.log(`   Expected: ${expectedComponentId}`);
      console.log(`   Found: ${fieldData.ClientSideComponentId || '(none)'}`);
      console.log('');
      console.log('📝 Run the bind-field-customizer.js script to bind it.');
    }
    
  } catch (error) {
    console.error('❌ Error:', error.message);
  }
})();

