// Remove Form Customizer from list content types (keeps content types intact)
// Run this in the browser console while on the target list.
// Optional: set targetContentTypeId to clear only one content type.

(async () => {
  const siteUrl = _spPageContextInfo.webAbsoluteUrl.replace(/\/$/, '');
  const ZERO_GUID = '00000000-0000-0000-0000-000000000000';
  const listIdFromPage = (_spPageContextInfo.pageListId || _spPageContextInfo.listId || '').replace(/[{}]/g, '');
  const listTitleFromPage = _spPageContextInfo.listTitle;

  // Keep as null to auto-detect list from current page context.
  // Example to force a specific list: const listTitle = 'Offers';
  const listTitle = null;

  // Optional: clear only a specific content type id (full id from URL).
  // Example: const targetContentTypeId = '0x0100C0D9A4937AC84D4A88F26E55F67E1309';
  const targetContentTypeId = null;

  const digestResponse = await fetch(`${siteUrl}/_api/contextinfo`, {
    method: 'POST',
    headers: { 'Accept': 'application/json;odata=nometadata' }
  });
  const digestData = await digestResponse.json();
  const digest = digestData.FormDigestValue;

  const escapeApostrophe = (value) => value.replace(/'/g, "''");

  const isClearedComponentId = (id) => !id || id === ZERO_GUID;

  const hasBinding = (obj) => !(
    isClearedComponentId(obj.NewFormClientSideComponentId) &&
    isClearedComponentId(obj.EditFormClientSideComponentId) &&
    isClearedComponentId(obj.DisplayFormClientSideComponentId)
  );

  const verifyBinding = async (url) => {
    const response = await fetch(url, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'X-RequestDigest': digest
      }
    });

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Verify failed: ${errorText}`);
    }

    return response.json();
  };

  const tryMergeUpdate = async (url, payload, contentType = 'application/json;odata=nometadata') => {
    const response = await fetch(url, {
      method: 'POST',
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': contentType,
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE',
        'X-RequestDigest': digest
      },
      body: JSON.stringify(payload)
    });

    if (!response.ok) {
      const errorText = await response.text();
      return { ok: false, errorText };
    }

    return { ok: true };
  };

  const clearBindingWithFallbacks = async ({ entityUrl, verifyUrl, entityTypeName, displayName }) => {
    const nullPayload = {
      NewFormClientSideComponentId: null,
      EditFormClientSideComponentId: null,
      DisplayFormClientSideComponentId: null,
      NewFormClientSideComponentProperties: null,
      EditFormClientSideComponentProperties: null,
      DisplayFormClientSideComponentProperties: null
    };

    const zeroGuidPayload = {
      NewFormClientSideComponentId: ZERO_GUID,
      EditFormClientSideComponentId: ZERO_GUID,
      DisplayFormClientSideComponentId: ZERO_GUID,
      NewFormClientSideComponentProperties: '',
      EditFormClientSideComponentProperties: '',
      DisplayFormClientSideComponentProperties: ''
    };

    const verbosePayload = {
      __metadata: { type: entityTypeName },
      ...zeroGuidPayload
    };

    const attempts = [
      {
        label: 'null payload',
        run: () => tryMergeUpdate(entityUrl, nullPayload)
      },
      {
        label: 'zero-guid payload',
        run: () => tryMergeUpdate(entityUrl, zeroGuidPayload)
      },
      {
        label: 'verbose metadata payload',
        run: () => tryMergeUpdate(entityUrl, verbosePayload, 'application/json;odata=verbose')
      }
    ];

    for (const attempt of attempts) {
      const update = await attempt.run();
      if (!update.ok) {
        console.warn(`Update attempt failed (${displayName}, ${attempt.label}): ${update.errorText}`);
        continue;
      }

      try {
        const verify = await verifyBinding(verifyUrl);
        if (!hasBinding(verify)) {
          return { cleared: true, verify, strategy: attempt.label };
        }
      } catch (err) {
        console.warn(`Verification failed (${displayName}, ${attempt.label}):`, err);
      }
    }

    // Last resort: invoke Update(true) and verify again.
    await fetch(`${entityUrl}/Update(true)`, {
      method: 'POST',
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'X-RequestDigest': digest
      },
      body: '{}'
    });

    const finalVerify = await verifyBinding(verifyUrl);
    return {
      cleared: !hasBinding(finalVerify),
      verify: finalVerify,
      strategy: 'Update(true) fallback'
    };
  };

  try {
    console.log('Removing Form Customizer bindings (content types are preserved)...\n');

    const listLookupUrl = listIdFromPage
      ? `${siteUrl}/_api/web/lists(guid'${listIdFromPage}')?$select=Id,Title`
      : `${siteUrl}/_api/web/lists/getByTitle('${escapeApostrophe(listTitle || listTitleFromPage)}')?$select=Id,Title`;

    const listResponse = await fetch(listLookupUrl, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'X-RequestDigest': digest
      }
    });

    if (!listResponse.ok) {
      const errorText = await listResponse.text();
      throw new Error(`Failed to resolve list. ${errorText}`);
    }

    const listData = await listResponse.json();
    const listId = listData.Id;
    const listTitleResolved = listData.Title;
    console.log(`Target list: ${listTitleResolved} (${listId})`);

    const ctResponse = await fetch(
      `${siteUrl}/_api/web/lists(guid'${listId}')/ContentTypes?$select=Id,Name,StringId,Sealed,ReadOnly,Hidden,NewFormClientSideComponentId,EditFormClientSideComponentId,DisplayFormClientSideComponentId`,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'X-RequestDigest': digest
        }
      }
    );

    if (!ctResponse.ok) {
      const errorText = await ctResponse.text();
      throw new Error(`Failed to read content types. ${errorText}`);
    }

    const ctData = await ctResponse.json();

    const contentTypesToFix = ctData.value.filter(ct => {
      if (targetContentTypeId && ct.StringId !== targetContentTypeId) {
        return false;
      }

      if (ct.Sealed || ct.ReadOnly) {
        return false;
      }

      // Only update content types that still have at least one binding.
      return hasBinding(ct);
    });

    if (!contentTypesToFix.length) {
      console.log('No editable content types with Form Customizer bindings were found.');
      if (targetContentTypeId) {
        console.log(`Tip: target content type id (${targetContentTypeId}) was not found or is sealed/read-only.`);
      }
      return;
    }

    console.log(`Removing Form Customizer from ${contentTypesToFix.length} content type(s):\n`);
    contentTypesToFix.forEach(ct => console.log(`  - ${ct.Name} (${ct.StringId})`));
    console.log('');

    for (const contentType of contentTypesToFix) {
      console.log(`Removing Form Customizer from "${contentType.Name}"...`);

      const ctUpdateUrl = `${siteUrl}/_api/web/lists(guid'${listId}')/ContentTypes('${contentType.StringId}')`;
      const ctVerifyUrl = `${siteUrl}/_api/web/lists(guid'${listId}')/ContentTypes('${contentType.StringId}')?$select=Name,StringId,NewFormClientSideComponentId,EditFormClientSideComponentId,DisplayFormClientSideComponentId`;
      const result = await clearBindingWithFallbacks({
        entityUrl: ctUpdateUrl,
        verifyUrl: ctVerifyUrl,
        entityTypeName: 'SP.ContentType',
        displayName: contentType.Name
      });

      if (result.cleared) {
        console.log(`Removed Form Customizer from "${result.verify.Name}" (${result.verify.StringId}) using: ${result.strategy}\n`);
      } else {
        console.warn(`Binding still present on "${result.verify.Name}" (${result.verify.StringId}).`);
        console.warn('Values:', {
          NewFormClientSideComponentId: result.verify.NewFormClientSideComponentId,
          EditFormClientSideComponentId: result.verify.EditFormClientSideComponentId,
          DisplayFormClientSideComponentId: result.verify.DisplayFormClientSideComponentId
        });
        console.log('');
      }
    }

    console.log('Done.');
    console.log(`Note: ${ZERO_GUID} is treated as cleared.`);
    console.log('Next: open list settings > advanced settings and confirm content types are enabled.');
    console.log('Then hard refresh and test New/Edit again.');

  } catch (error) {
    console.error('❌ Error:', error);
  }
})();

