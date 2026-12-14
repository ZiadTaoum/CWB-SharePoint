# FlowTrigger Extension - Configuration Scripts

This file contains both **Browser Console** and **PowerShell/PnP** scripts to configure the FlowTrigger extension.

---

## 🖥️ Browser Console Script (Recommended for List-by-List)

Use this method to configure the extension one list at a time through the browser console.

### Quick Steps

1. Navigate to the list you want to configure
2. Open Browser Console (Press **F12** → **Console** tab)
3. Copy and paste the script below
4. Press **Enter** to run
5. Refresh the page to see the commands

### Complete Script

```javascript
// ============================================
// FlowTrigger Extension - List Configuration
// Run this script on each list you want to configure
// ============================================
(async function configureFlowTriggerForCurrentList() {
  try {
    // Get current list context
    const webUrl = _spPageContextInfo.webAbsoluteUrl;
    let listId = _spPageContextInfo.pageListId;
    let listTitle = _spPageContextInfo.pageListTitle;
    const componentId = 'dccf4dce-5938-475c-8d0d-416fceef7cf4';
    
    // Debug: Log original values
    console.log('🔍 Debug Info:');
    console.log('   Original listId:', listId);
    console.log('   Original listTitle:', listTitle);
    console.log('   Web URL:', webUrl);
    
    // Clean GUID - remove curly braces and whitespace if present
    if (listId) {
      listId = String(listId).replace(/[{}]/g, '').trim();
    }
    
    if (!listId) {
      console.error('❌ Not on a list page. Please navigate to a list first.');
      console.error('   Available page context:', {
        pageListId: _spPageContextInfo.pageListId,
        hasList: !!_spPageContextInfo.pageListId
      });
      return;
    }
    
    console.log('📋 Configuring FlowTrigger...');
    console.log('   Cleaned List ID:', listId);
    
    // Get form digest
    const digestResponse = await fetch(webUrl + '/_api/contextinfo', {
      method: 'POST',
      headers: { 'Accept': 'application/json;odata=verbose' }
    });
    
    if (!digestResponse.ok) {
      throw new Error(`Failed to get form digest: ${digestResponse.status} ${digestResponse.statusText}`);
    }
    
    const digestData = await digestResponse.json();
    const digest = digestData.d.GetContextWebInformation.FormDigestValue;
    
    // If list title is not available, fetch it from the API
    if (!listTitle) {
      console.log('   Fetching list information...');
      try {
        const listInfoUrl = webUrl + `/_api/web/lists(guid'${listId}')?$select=Title`;
        console.log('   Fetching from:', listInfoUrl);
        
        const listInfoResponse = await fetch(listInfoUrl, {
          headers: { 'Accept': 'application/json;odata=verbose' }
        });
        
        if (listInfoResponse.ok) {
          const listInfo = await listInfoResponse.json();
          listTitle = listInfo.d.Title;
          console.log('   ✓ List Title fetched:', listTitle);
        } else {
          const errorText = await listInfoResponse.text();
          console.warn('   ⚠️ Could not fetch list title (Status:', listInfoResponse.status + ')');
          console.warn('   Will use list ID for configuration');
          listTitle = listId; // Fallback to ID
        }
      } catch (fetchError) {
        console.warn('   ⚠️ Error fetching list title:', fetchError.message);
        console.warn('   Will use list ID for configuration');
        listTitle = listId; // Fallback to ID
      }
    } else {
      console.log('   List Title:', listTitle);
    }
    
    // Get all custom actions for this list
    const customActionsUrl = webUrl + `/_api/web/lists(guid'${listId}')/UserCustomActions`;
    console.log('   Fetching custom actions from:', customActionsUrl);
    
    const actionsResponse = await fetch(customActionsUrl, {
      headers: { 'Accept': 'application/json;odata=verbose' }
    });
    
    if (!actionsResponse.ok) {
      const errorText = await actionsResponse.text();
      console.error('   ❌ Failed to fetch custom actions');
      console.error('   URL used:', customActionsUrl);
      console.error('   Response:', actionsResponse.status, actionsResponse.statusText);
      
      // Try to parse error
      try {
        const errorJson = JSON.parse(errorText);
        if (errorJson.error) {
          console.error('   Error details:', JSON.stringify(errorJson.error, null, 2));
        }
      } catch (e) {
        console.error('   Error text:', errorText.substring(0, 500));
      }
      
      throw new Error(`Failed to get custom actions: ${actionsResponse.status} ${actionsResponse.statusText}`);
    }
    
    const actionsData = await actionsResponse.json();
    
    // Check if response has the expected structure
    if (!actionsData.d || !actionsData.d.results) {
      console.warn('   ⚠️ Unexpected response structure, assuming no custom actions exist');
      var flowTriggerAction = null;
    } else {
      // Find existing FlowTrigger custom action
      var flowTriggerAction = actionsData.d.results.find(
        action => action.ClientSideComponentId === componentId
      );
    }
    
    // Configuration properties - customize if needed
    const properties = {
      targetListTitle: listTitle || listId,  // Target this specific list by title (fallback to ID)
      processStatusFieldName: 'ProcessStatus'  // Default internal name; change this only if your list uses a different internal field name
    };
    
    let result;
    let wasUpdated = false;
    
    if (flowTriggerAction) {
      // Update existing custom action
      console.log('✏️ Updating existing FlowTrigger action...');
      // Clean the custom action ID (remove curly braces if present)
      const actionId = String(flowTriggerAction.Id).replace(/[{}]/g, '').trim();
      const updateUrl = webUrl + `/_api/web/lists(guid'${listId}')/UserCustomActions(guid'${actionId}')`;
      console.log('   Update URL:', updateUrl);
      result = await fetch(updateUrl, {
        method: 'POST',
        headers: {
          'Accept': 'application/json;odata=verbose',
          'Content-Type': 'application/json;odata=verbose',
          'X-RequestDigest': digest,
          'X-HTTP-Method': 'MERGE',
          'IF-MATCH': '*'
        },
        body: JSON.stringify({
          __metadata: { type: 'SP.UserCustomAction' },
          ClientSideComponentProperties: JSON.stringify(properties)
        })
      });
      
      // If update fails, try delete and recreate (more reliable)
      if (!result.ok) {
        console.log('   ⚠️ Update failed, trying delete and recreate...');
        const deleteUrl = webUrl + `/_api/web/lists(guid'${listId}')/UserCustomActions(guid'${actionId}')`;
        const deleteResult = await fetch(deleteUrl, {
          method: 'POST',
          headers: {
            'Accept': 'application/json;odata=verbose',
            'X-RequestDigest': digest,
            'X-HTTP-Method': 'DELETE',
            'IF-MATCH': '*'
          }
        });
        
        if (deleteResult.ok) {
          console.log('   ✓ Deleted existing action, creating new one...');
          // Fall through to create new action
          flowTriggerAction = null;
        } else {
          console.warn('   ⚠️ Could not delete existing action, will try to create anyway...');
          flowTriggerAction = null;
        }
      } else {
        wasUpdated = true;
      }
    }
    
    if (!flowTriggerAction || !wasUpdated) {
      // Create new custom action
      console.log('➕ Adding FlowTrigger action to list...');
      result = await fetch(customActionsUrl, {
        method: 'POST',
        headers: {
          'Accept': 'application/json;odata=verbose',
          'Content-Type': 'application/json;odata=verbose',
          'X-RequestDigest': digest
        },
        body: JSON.stringify({
          __metadata: { type: 'SP.UserCustomAction' },
          Title: 'FlowTrigger',
          Location: 'ClientSideExtension.ListViewCommandSet.CommandBar',
          ClientSideComponentId: componentId,
          ClientSideComponentProperties: JSON.stringify(properties)
        })
      });
    }
    
    if (result.ok) {
      console.log('✅ FlowTrigger configured successfully!');
      console.log('   List:', listTitle || listId);
      console.log('   Field:', properties.processStatusFieldName);
      console.log('   Action:', wasUpdated ? 'Updated' : 'Created');
      console.log('');
      console.log('🔄 Please refresh the page to see the commands in the list view.');
      console.log('   Commands will appear when you select one or more items.');
    } else {
      const errorText = await result.text();
      console.error('❌ Failed to configure:', result.status, result.statusText);
      console.error('   Error details:', errorText);
      
      // Try to parse error for more details
      try {
        const errorJson = JSON.parse(errorText);
        if (errorJson.error) {
          console.error('   Error message:', errorJson.error.message?.value || errorJson.error.message);
        }
      } catch (e) {
        // Error text is not JSON, already logged above
      }
    }
    
  } catch (error) {
    console.error('❌ Error:', error.message || error);
    if (error.stack) {
      console.error('Stack:', error.stack);
    }
    console.error('');
    console.error('Troubleshooting tips:');
    console.error('1. Make sure you are on a list page (not a library)');
    console.error('2. Check that you have "Manage Lists" permission');
    console.error('3. Verify the extension is deployed to your App Catalog');
    console.error('4. Check browser console Network tab for detailed API errors');
  }
})();
``` 

### Customization

**Change Field Name:**
If your list uses a different field name (not "ProcessStatus"), modify this line:
```javascript
processStatusFieldName: 'YourFieldName'  // Use the INTERNAL field name (not display name)
```

**Important:** You must use the **internal field name**, not the display name. SharePoint encodes spaces in internal names as `_x0020_`.

**Examples:**
- `processStatusFieldName: 'ProcessStatus'` (if field is "ProcessStatus")
- `processStatusFieldName: 'Process_x0020_Status'` (if field is "Process Status" with a space)
- `processStatusFieldName: 'ApprovalState'` (if field is "ApprovalState")
- `processStatusFieldName: 'Item_x0020_Status'` (if field is "Item Status" with a space)

For the list **Share Your Thoughts**, use:
```javascript
processStatusFieldName: 'ProcessStatus'
```

**How to find the internal field name:**
1. Navigate to your list settings
2. Click on the field name
3. Look at the URL - it will show something like `Field=Process_x0020_Status`
4. Or use browser console: `_spPageContextInfo.listUrl` then check list fields via REST API

---

## 🔧 PowerShell/PnP Scripts

Use PowerShell/PnP to configure the extension for multiple lists at once or for advanced scenarios.

### Prerequisites

Install PnP PowerShell module:
```powershell
Install-Module -Name PnP.PowerShell
```

### Configure for Single List

```powershell
# Connect to your SharePoint site
Connect-PnPOnline -Url "https://yourtenant.sharepoint.com/sites/yoursite" -Interactive

# Get the list
$list = Get-PnPList -Identity "YourListName"

# Get or create custom action for this list
$customAction = Get-PnPCustomAction -List $list.Id | Where-Object { 
    $_.ClientSideComponentId -eq "dccf4dce-5938-475c-8d0d-416fceef7cf4" 
}

if ($customAction) {
    # Update existing
    Set-PnPCustomAction -Identity $customAction.Id -List $list.Id `
        -ClientSideComponentProperties '{"targetListTitle":"YourListName","processStatusFieldName":"ProcessStatus"}'
    Write-Host "✅ Updated FlowTrigger for list: $($list.Title)" -ForegroundColor Green
} else {
    # Add new custom action
    Add-PnPCustomAction -List $list.Id `
        -Title "FlowTrigger" `
        -Location "ClientSideExtension.ListViewCommandSet.CommandBar" `
        -ClientSideComponentId "dccf4dce-5938-475c-8d0d-416fceef7cf4" `
        -ClientSideComponentProperties '{"targetListTitle":"YourListName","processStatusFieldName":"ProcessStatus"}'
    Write-Host "✅ Added FlowTrigger to list: $($list.Title)" -ForegroundColor Green
}
```

### Configure for Multiple Lists

```powershell
# Connect to your SharePoint site
Connect-PnPOnline -Url "https://yourtenant.sharepoint.com/sites/yoursite" -Interactive

# List of lists to configure
$listNames = @("News", "Announcements", "Documents", "Tasks")

foreach ($listName in $listNames) {
    try {
        $list = Get-PnPList -Identity $listName -ErrorAction Stop
        
        # Get existing custom action
        $customAction = Get-PnPCustomAction -List $list.Id | Where-Object { 
            $_.ClientSideComponentId -eq "dccf4dce-5938-475c-8d0d-416fceef7cf4" 
        }
        
        $properties = @{
            targetListTitle = $listName
            processStatusFieldName = "ProcessStatus"
        } | ConvertTo-Json -Compress
        
        if ($customAction) {
            # Update existing
            Set-PnPCustomAction -Identity $customAction.Id -List $list.Id `
                -ClientSideComponentProperties $properties
            Write-Host "✅ Updated FlowTrigger for: $listName" -ForegroundColor Green
        } else {
            # Add new
            Add-PnPCustomAction -List $list.Id `
                -Title "FlowTrigger" `
                -Location "ClientSideExtension.ListViewCommandSet.CommandBar" `
                -ClientSideComponentId "dccf4dce-5938-475c-8d0d-416fceef7cf4" `
                -ClientSideComponentProperties $properties
            Write-Host "✅ Added FlowTrigger to: $listName" -ForegroundColor Green
        }
    } catch {
        Write-Host "❌ Failed to configure $listName : $($_.Exception.Message)" -ForegroundColor Red
    }
}
```

### Configure for All Lists in a Web

```powershell
# Connect to your SharePoint site
Connect-PnPOnline -Url "https://yourtenant.sharepoint.com/sites/yoursite" -Interactive

# Get all non-hidden lists
$lists = Get-PnPList | Where-Object { 
    -not $_.Hidden -and $_.BaseTemplate -ne 171  # Exclude system lists
}

foreach ($list in $lists) {
    try {
        # Get existing custom action
        $customAction = Get-PnPCustomAction -List $list.Id | Where-Object { 
            $_.ClientSideComponentId -eq "dccf4dce-5938-475c-8d0d-416fceef7cf4" 
        }
        
        $properties = @{
            targetListTitle = $list.Title
            processStatusFieldName = "ProcessStatus"
        } | ConvertTo-Json -Compress
        
        if ($customAction) {
            # Update existing
            Set-PnPCustomAction -Identity $customAction.Id -List $list.Id `
                -ClientSideComponentProperties $properties
            Write-Host "✅ Updated: $($list.Title)" -ForegroundColor Green
        } else {
            # Add new
            Add-PnPCustomAction -List $list.Id `
                -Title "FlowTrigger" `
                -Location "ClientSideExtension.ListViewCommandSet.CommandBar" `
                -ClientSideComponentId "dccf4dce-5938-475c-8d0d-416fceef7cf4" `
                -ClientSideComponentProperties $properties
            Write-Host "✅ Added to: $($list.Title)" -ForegroundColor Green
        }
    } catch {
        Write-Host "⚠️ Skipped $($list.Title): $($_.Exception.Message)" -ForegroundColor Yellow
    }
}
```

### Configure at Web Level (All Lists)

```powershell
# Connect to your SharePoint site
Connect-PnPOnline -Url "https://yourtenant.sharepoint.com/sites/yoursite" -Interactive

# Get or create web-level custom action
$customAction = Get-PnPCustomAction -Scope Web | Where-Object { 
    $_.ClientSideComponentId -eq "dccf4dce-5938-475c-8d0d-416fceef7cf4" 
}

# Configure to show on all lists (no targetListTitle specified)
$properties = @{
    processStatusFieldName = "ProcessStatus"
} | ConvertTo-Json -Compress

if ($customAction) {
    Set-PnPCustomAction -Identity $customAction.Id -Scope Web `
        -ClientSideComponentProperties $properties
    Write-Host "✅ Updated web-level FlowTrigger" -ForegroundColor Green
} else {
    Add-PnPCustomAction -Scope Web `
        -Title "FlowTrigger" `
        -Location "ClientSideExtension.ListViewCommandSet.CommandBar" `
        -ClientSideComponentId "dccf4dce-5938-475c-8d0d-416fceef7cf4" `
        -ClientSideComponentProperties $properties
    Write-Host "✅ Added web-level FlowTrigger" -ForegroundColor Green
}
```

### Customize Field Name in PowerShell

```powershell
# Example: Configure with custom field name
# IMPORTANT: Use the INTERNAL field name (spaces encoded as _x0020_)
$properties = @{
    targetListTitle = "YourListName"
    processStatusFieldName = "YourCustomFieldName"  # Use internal name (e.g., "Process_x0020_Status" if field has spaces)
} | ConvertTo-Json -Compress

Set-PnPCustomAction -Identity $customAction.Id `
    -ClientSideComponentProperties $properties
```

---

## 🎯 Configuration Properties

### Property Options

| Property | Type | Required | Description |
|----------|------|----------|-------------|
| `targetListTitle` | string | No | List title(s) to target. Comma-separated for multiple lists. If omitted, shows on all lists. |
| `targetListId` | string | No | List ID(s) (GUID) to target. Comma-separated for multiple lists. |
| `processStatusFieldName` | string | No | **Internal** field name to toggle/update (spaces encoded as `_x0020_`). Defaults to `"ProcessStatus"` if not specified. |

### Examples

**Single list by title:**
```json
{"targetListTitle":"News","processStatusFieldName":"ProcessStatus"}
```

**Multiple lists by title:**
```json
{"targetListTitle":"News,Announcements,Documents","processStatusFieldName":"ProcessStatus"}
```

**All lists (no targeting):**
```json
{"processStatusFieldName":"ProcessStatus"}
```

**Custom field name:**
```json
{"targetListTitle":"MyList","processStatusFieldName":"Status"}
```

**Field with spaces (encoded):**
```json
{"targetListTitle":"MyList","processStatusFieldName":"Process_x0020_Status"}
```

---

## 🔍 Verification

After configuration, verify it's working:

1. Navigate to the configured list
2. Select one or more items
3. Look for "Approve Items" and "Reject Items" commands in the command bar
4. Click one of the commands
5. The ProcessStatus field should toggle for all selected items
6. Page will refresh automatically

---

## ❓ Troubleshooting

### Console Script Issues

- **"Not on a list page"**: Make sure you're viewing the list, not a library or other page
- **Permission errors**: Ensure you have "Manage Lists" permission
- **Extension not found**: The extension must be deployed to your tenant App Catalog first

### PowerShell Issues

- **"Module not found"**: Install PnP.PowerShell module first
- **"List not found"**: Verify the list name is correct (case-sensitive)
- **Access denied**: Connect with an account that has Site Collection Admin rights

### General Issues

- **Commands not appearing**: Refresh the page after configuration
- **Field not updating**: Verify the field exists and you have edit permissions
- **Wrong field updated**: Check the `processStatusFieldName` property matches your actual **internal** field name (may be encoded like `Process_x0020_Status` if the field has spaces)
- **"Field not found" errors**: Make sure you're using the internal field name, not the display name. Check list settings URL or use REST API to find the exact internal name

