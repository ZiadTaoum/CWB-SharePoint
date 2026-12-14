// Remove Field Customizer from a SharePoint list field
// Run this in the browser console on the list page

(async () => {
  const siteUrl = _spPageContextInfo.webAbsoluteUrl.replace(/\/$/, '');
  const listTitle = "Offers";
  const fieldInternalName = "PhotoPicker";

  const escapeApostrophe = (value) => value.replace(/'/g, "''");
  
  const digest = document.querySelector('input[name="__REQUESTDIGEST"]')?.value || _spPageContextInfo.formDigestValue;

  try {
    console.log('🚨 Removing Field Customizer from field...\n');

    const fieldUrl = `${siteUrl}/_api/web/lists/getByTitle('${escapeApostrophe(listTitle)}')/fields/getByInternalNameOrTitle('${escapeApostrophe(fieldInternalName)}')`;
    
    // Remove Field Customizer by setting properties to empty
    const payload = {
      ClientSideComponentId: "",
      ClientSideComponentProperties: ""
    };

    const updateResponse = await fetch(fieldUrl, {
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
      throw new Error(`Failed to remove Field Customizer: ${updateResponse.status} - ${errorText}`);
    }

    console.log('✅ Field Customizer removed successfully!');
    console.log(`   - Field: ${fieldInternalName}`);
    console.log('\n📝 Next steps:');
    console.log('   1. Refresh the list view page (Ctrl+F5)');
    console.log('   2. The field will now show as plain text (default behavior)');
    
  } catch (error) {
    console.error('❌ Error:', error.message);
  }
})();

