# FlowTrigger - List View Command Set

A SharePoint Framework (SPFx) List View Command Set extension that adds a custom command to SharePoint list views to trigger Power Automate flows for selected list items.

## Features

- Adds "Approve Items" and "Reject Items" commands to list view command bar
- Toggles/switches the **ProcessStatus** field value for selected items
- Supports targeting specific lists (optional)
- Supports targeting multiple lists via comma-separated configuration
- Handles multiple selected items
- Automatically refreshes the list view after updating items
- Smart toggle logic for common status pairs (Active/Inactive, Pending/Completed, etc.)

## Prerequisites

- Node.js >= 22.14.0 < 23.0.0
- SharePoint Framework development environment
- A Power Automate flow with a manual trigger (HTTP request)

## Installation

1. Navigate to the FlowTrigger directory:
   ```bash
   cd Extensions/FlowTrigger
   ```

2. Install dependencies:
   ```bash
   npm install
   ```

3. Build the solution:
   ```bash
   npm run build
   ```

4. Bundle and package the solution:
   ```bash
   gulp bundle --ship
   gulp package-solution --ship
   ```

5. Deploy the `.sppkg` file from `sharepoint/solution/` to your SharePoint App Catalog

## Configuration

### Configure the Extension for a List

After deploying the solution, you need to add the extension to your list:

1. Go to your SharePoint list
2. Click on the list settings (gear icon) → **List settings**
3. Scroll down to **Advanced settings**
4. Enable **Allow management of content types**
5. Go back to **List settings** → **Add from existing site content types**
6. Add the **FlowTrigger** component

Alternatively, you can use PowerShell or the SharePoint REST API to add the custom action.

### Configure Extension Properties

The extension can be configured to target specific lists and customize the field name. You can configure this using **Browser Console** (recommended for list-by-list setup) or PowerShell:

#### Configure Using Browser Console (List-by-List) - RECOMMENDED

This method allows you to configure the extension for each list individually through the browser console.

**📄 See [CONFIGURE.md](./CONFIGURE.md) for complete configuration scripts (Console + PowerShell/PnP).**

**Quick Steps:**
1. Navigate to the list you want to configure  
2. Open Browser Console (F12 → Console tab)  
3. Copy and paste the console script from `CONFIGURE.md`  
4. Refresh the page

**Repeat for Each List:**
Navigate to each list you want to configure and run the script again. Each list is configured independently.

#### Configure Using PowerShell/PnP (For Multiple Lists)

**📄 See [CONFIGURE.md](./CONFIGURE.md) for complete PowerShell/PnP scripts.**

The `CONFIGURE.md` file includes ready-to-use scripts for:
- Configuring a single list
- Configuring multiple lists at once
- Configuring all lists in a web
- Web-level configuration (all lists)
- Custom field names

Example PowerShell script:
```powershell
# Connect and configure multiple lists
Connect-PnPOnline -Url "https://yourtenant.sharepoint.com/sites/yoursite" -Interactive
$listNames = @("News", "Announcements", "Documents")

foreach ($listName in $listNames) {
    $list = Get-PnPList -Identity $listName
    $properties = @{
        targetListTitle = $listName
        processStatusFieldName = "ProcessStatus"
    } | ConvertTo-Json -Compress
    
    # Add or update custom action
    # See CONFIGURE.md for complete script
}
```

## Extension Properties

The extension supports the following properties:

- **targetListId** (optional): Specific list ID(s) (GUID) to target. Can be comma-separated for multiple lists (e.g., `"guid1,guid2,guid3"`). If not specified, the command appears on all lists.
- **targetListTitle** (optional): Specific list title(s) to target. Can be comma-separated for multiple lists (e.g., `"List1,List2,List3"`). If not specified, the command appears on all lists.
- **processStatusFieldName** (optional): The field name to toggle/update. Defaults to `"ProcessStatus"` if not specified.

## ProcessStatus Behavior

The extension sets the ProcessStatus field value based on which command is clicked:

- **"Approve Items"** command → sets ProcessStatus to **"Approved"**
- **"Reject Items"** command → sets ProcessStatus to **"Rejected"**

### How It Works

1. Select one or more items in the list
2. Click either **"Approve Items"** or **"Reject Items"** command
3. The extension will set the ProcessStatus field to the corresponding value for all selected items
4. The page will refresh automatically to show the updated values

### Examples

- Click "Approve Items" → ProcessStatus = "Approved" (for all selected items)
- Click "Reject Items" → ProcessStatus = "Rejected" (for all selected items)
- The current value doesn't matter - each command sets its specific status

## Usage

1. Navigate to your SharePoint list (must be one of the configured target lists if configured)
2. Select one or more items using the checkboxes
3. Click on the **"Approve Items"** command to set status to "Approved"
   - OR click **"Reject Items"** command to set status to "Rejected"
4. The extension will set the ProcessStatus field to the corresponding value for all selected items
5. The list view will automatically refresh to show the updated values

## Development

### Local Testing

1. Start the local workbench:
   ```bash
   gulp serve
   ```

2. Navigate to a list view page (update `serve.json` with your list URL)

### Building for Production

```bash
gulp clean
gulp bundle --ship
gulp package-solution --ship
```

## Troubleshooting

### Command Not Appearing

- Ensure the solution is deployed to the App Catalog
- Verify the custom action is added to your list
- Check browser console for errors
- Ensure you have selected at least one item

### ProcessStatus Not Updating

- Verify the `ProcessStatus` field exists in your list (or check the configured field name)
- Ensure the field is not read-only
- Check browser console for permission errors
- Verify you have edit permissions on the list items

### Command Not Appearing on Expected Lists

- Verify the `targetListTitle` or `targetListId` is correctly configured
- Check that list titles/IDs are comma-separated (no spaces around commas)
- Ensure the extension is properly deployed and activated on the site
- Check browser console for errors

### Field Name Issues

- If your list uses a different field name, configure `processStatusFieldName` property
- Verify the field exists in the list and is accessible via REST API
- Check that the field is a text/choice field that can be updated

## Support

For issues or questions, please check:
- SharePoint Framework documentation: https://docs.microsoft.com/sharepoint/dev/spfx/sharepoint-framework-overview
- Power Automate documentation: https://docs.microsoft.com/power-automate/

## License

This extension is provided as-is for use in your SharePoint environment.

