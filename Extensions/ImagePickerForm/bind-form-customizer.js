// Script to bind ImagePickerForm Form Customizer to a SharePoint list
// Form Customizers are associated with Content Types, not lists directly
// Run this in the browser console on the list page

(async () => {
  const siteUrl = _spPageContextInfo.webAbsoluteUrl.replace(/\/$/, '');
  const listTitle = "DemoList";  // Display name of your list
  const libraryTitle = "Image Library";  // Your image library name
  const imageFieldInternalName = "PhotoPicker";  // Field to store the image URL

  const escapeApostrophe = (value) => value.replace(/'/g, "''");
  
  // Get form digest
  const digest = document.querySelector('input[name="__REQUESTDIGEST"]')?.value || _spPageContextInfo.formDigestValue;

  // Correct component ID from manifest
  const componentId = '22ac1e38-0418-4c36-a900-0321db47d699';
  
  // Properties matching the manifest structure
  const componentProperties = {
    libraryTitle: libraryTitle,
    imageFieldInternalName: imageFieldInternalName
  };

  try {
    // Step 1: Get the list to find its content types
    console.log('Step 1: Getting list information...');
    const listResponse = await fetch(
      `${siteUrl}/_api/web/lists/getByTitle('${escapeApostrophe(listTitle)}')?$select=Id,ItemCount`,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'X-RequestDigest': digest
        }
      }
    );

    if (!listResponse.ok) {
      throw new Error(`Failed to get list: ${listResponse.status}`);
    }

    const listData = await listResponse.json();
    const listId = listData.Id;
    console.log('✅ List found:', listTitle, '(ID:', listId + ')');

    // Step 2: Get content types for this list
    console.log('Step 2: Getting content types...');
    const ctResponse = await fetch(
      `${siteUrl}/_api/web/lists(guid'${listId}')/ContentTypes?$select=Id,Name,StringId,Sealed,ReadOnly`,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'X-RequestDigest': digest
        }
      }
    );

    if (!ctResponse.ok) {
      throw new Error(`Failed to get content types: ${ctResponse.status}`);
    }

    const ctData = await ctResponse.json();
    const contentTypes = ctData.value;
    
    if (!contentTypes || contentTypes.length === 0) {
      throw new Error('No content types found for this list');
    }

    // Filter out sealed/read-only content types (like Folder)
    const updatableContentTypes = contentTypes.filter(ct => !ct.Sealed && !ct.ReadOnly);
    
    console.log(`✅ Found ${contentTypes.length} content type(s):`);
    contentTypes.forEach(ct => {
      const status = ct.Sealed || ct.ReadOnly ? ' (sealed/read-only - skipped)' : '';
      console.log(`   - ${ct.Name} (${ct.StringId})${status}`);
    });

    if (updatableContentTypes.length === 0) {
      throw new Error('No updatable content types found. All content types are sealed or read-only.');
    }

    // Step 3: Update each updatable content type
    for (const contentType of updatableContentTypes) {
      console.log(`\nStep 3: Updating content type "${contentType.Name}"...`);
      
      const ctUpdateUrl = `${siteUrl}/_api/web/lists(guid'${listId}')/ContentTypes('${contentType.StringId}')`;
      
      const payload = {
        NewFormClientSideComponentId: componentId,
        EditFormClientSideComponentId: componentId,
        DisplayFormClientSideComponentId: componentId,
        NewFormClientSideComponentProperties: JSON.stringify(componentProperties),
        EditFormClientSideComponentProperties: JSON.stringify(componentProperties),
        DisplayFormClientSideComponentProperties: JSON.stringify(componentProperties)
      };

      const updateResponse = await fetch(ctUpdateUrl, {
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
        console.warn(`⚠️  Failed to update "${contentType.Name}": ${errorText}`);
      } else {
        console.log(`✅ Successfully updated "${contentType.Name}"`);
      }
    }

    console.log('\n✅ Form Customizer binding complete!');
    console.log(`   - Component ID: ${componentId}`);
    console.log(`   - Image Library: ${libraryTitle}`);
    console.log(`   - Image Field: ${imageFieldInternalName}`);
    console.log('\n📝 Next steps:');
    console.log('   1. Refresh the page');
    console.log('   2. Try creating a new item or editing an existing one');
    console.log('   3. You should see the custom ImagePickerForm instead of the default form');
    
  } catch (error) {
    console.error('❌ Error:', error.message);
    console.error('\nTroubleshooting:');
    console.error('  1. Make sure ImagePickerForm extension is deployed to App Catalog');
    console.error('  2. Ensure you have permissions to modify the list');
    console.error('  3. Verify the list "' + listTitle + '" exists');
    console.error('  4. Verify the library "' + libraryTitle + '" exists');
    console.error('  5. Check browser console for detailed error messages');
  }
})();

