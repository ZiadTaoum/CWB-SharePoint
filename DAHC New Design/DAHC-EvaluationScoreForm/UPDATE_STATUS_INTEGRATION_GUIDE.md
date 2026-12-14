# Update Vacancy Status Button - Integration Guide

## Overview
This guide explains how to integrate the Update Vacancy Status button into JobApplicants.aspx or other pages.

## Components Created

### 1. VacancyStatusService (`services/VacancyStatusService.ts`)
A service class that handles all SharePoint API interactions for vacancy status management.

**Methods:**
- `getVacancyStatusChoices()`: Fetches all available status options from the Vacancy Status list
- `getCurrentVacancyStatus(vacancyId)`: Gets the current status of a specific vacancy
- `updateVacancyStatus(vacancyId, statusId)`: Updates the status lookup field in the Vacancies list

### 2. UpdateVacancyStatusButton (`components/UpdateVacancyStatusButton.tsx`)
A reusable React component that provides a button with a dialog for updating vacancy status.

**Props:**
- `vacancyId`: The ID of the vacancy to update
- `spHttpClient`: SPHttpClient instance from SPFx context
- `siteUrl`: The site URL
- `buttonText`: Optional custom button text (default: "Update Status")
- `onStatusUpdated`: Optional callback function called after successful update
- `disabled`: Optional flag to disable the button

## Integration Examples

### Option 1: Use in SPFx WebPart

```tsx
import * as React from 'react';
import { UpdateVacancyStatusButton } from './components/UpdateVacancyStatusButton';
import { SPHttpClient } from '@microsoft/sp-http';

interface IMyWebPartProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
}

const MyWebPart: React.FC<IMyWebPartProps> = (props) => {
  const vacancyId = 123; // Get from URL params or props

  const handleStatusUpdated = () => {
    console.log('Status updated successfully!');
    // Refresh your data here
  };

  return (
    <div>
      <h2>Job Applicants</h2>
      <UpdateVacancyStatusButton
        vacancyId={vacancyId}
        spHttpClient={props.spHttpClient}
        siteUrl={props.siteUrl}
        buttonText="Update Vacancy Status"
        onStatusUpdated={handleStatusUpdated}
      />
    </div>
  );
};
```

### Option 2: Use in HTML Page (JobApplicants.aspx)

For integration into a classic SharePoint page like JobApplicants.aspx, you'll need to:

1. **Add the SPFx webpart to the page** that contains the Update Status button
2. **Configure the webpart** to read the VacancyID from URL parameters
3. **Use custom JavaScript** to trigger the button

**Example HTML/JavaScript for JobApplicants.aspx:**

```html
<!-- Add this to JobApplicants.aspx -->
<div id="updateStatusContainer"></div>

<script>
  // Get VacancyID from URL
  function getUrlParameter(name) {
    const urlParams = new URLSearchParams(window.location.search);
    return urlParams.get(name);
  }

  // Wait for SPFx webpart to load
  window.addEventListener('load', function() {
    const vacancyId = getUrlParameter('VacancyID');
    if (vacancyId) {
      // The SPFx webpart should render the button here
      console.log('Vacancy ID:', vacancyId);
    }
  });
</script>
```

### Option 3: Standalone Service Usage

If you need to update status programmatically without the UI component:

```typescript
import { VacancyStatusService } from './services/VacancyStatusService';
import { SPHttpClient } from '@microsoft/sp-http';

async function updateStatus(
  spHttpClient: SPHttpClient,
  siteUrl: string,
  vacancyId: number,
  newStatusId: number
): Promise<void> {
  const service = new VacancyStatusService(spHttpClient, siteUrl);
  
  try {
    await service.updateVacancyStatus(vacancyId, newStatusId);
    console.log('Status updated successfully');
  } catch (error) {
    console.error('Failed to update status:', error);
  }
}
```

## SharePoint List Requirements

### Vacancies List
Must have:
- **Status** field: Lookup field to "Vacancy Status" list
  - Internal name: `Status` or `StatusId`
  - Type: Lookup
  - Target list: Vacancy Status

### Vacancy Status List
Must have:
- **Title** field: Text field containing status names
- Example values:
  - Open
  - Closed
  - On Hold
  - Filled
  - Cancelled

## URL Parameters

For JobApplicants.aspx, the page should accept:
- `VacancyID`: The ID of the vacancy to manage

Example URL:
```
https://yoursite.sharepoint.com/sites/yoursite/SitePages/JobApplicants.aspx?VacancyID=5
```

## Workflow

1. User clicks "Update Status" button
2. Dialog opens and loads:
   - All available status options from Vacancy Status list
   - Current status of the vacancy
3. User selects new status from dropdown
4. User clicks "Save"
5. Status lookup field in Vacancies list is updated
6. Success message is shown
7. Optional callback is triggered (e.g., to refresh the page)

## Error Handling

The component handles the following errors:
- Failed to load status choices
- Failed to load current status
- Failed to update status
- Invalid vacancy ID
- Network errors

All errors are displayed in a MessageBar within the dialog.

## Customization

### Custom Button Styles
You can wrap the component and apply custom styles:

```tsx
<div className="my-custom-button-container">
  <UpdateVacancyStatusButton
    vacancyId={vacancyId}
    spHttpClient={spHttpClient}
    siteUrl={siteUrl}
    buttonText="Change Status"
  />
</div>
```

### Custom Success Handling
Use the `onStatusUpdated` callback:

```tsx
<UpdateVacancyStatusButton
  vacancyId={vacancyId}
  spHttpClient={spHttpClient}
  siteUrl={siteUrl}
  onStatusUpdated={() => {
    alert('Status updated!');
    window.location.reload();
  }}
/>
```

## Testing

To test the Update Status functionality:

1. Ensure Vacancy Status list has multiple status options
2. Create a test vacancy in the Vacancies list
3. Navigate to JobApplicants.aspx with `?VacancyID=<id>`
4. Click "Update Status" button
5. Verify dropdown shows all status options
6. Select a new status and save
7. Verify the Status field in Vacancies list is updated
8. Check that the lookup displays the correct status title

## Troubleshooting

**Issue: Button doesn't appear**
- Check that VacancyID is in the URL
- Verify SPFx webpart is added to the page
- Check browser console for errors

**Issue: Status choices don't load**
- Verify "Vacancy Status" list exists
- Check list permissions
- Verify list has items with Title field populated

**Issue: Update fails**
- Check user has edit permissions on Vacancies list
- Verify Status field is a lookup to Vacancy Status list
- Check browser console for detailed error messages

## Future Enhancements

Potential improvements:
- Add status change history tracking
- Add validation rules for status transitions
- Add email notifications on status change
- Add bulk status update for multiple vacancies
- Add status change reason/comments field
