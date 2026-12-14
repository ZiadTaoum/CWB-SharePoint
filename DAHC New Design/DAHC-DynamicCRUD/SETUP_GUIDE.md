# Dynamic CRUD WebPart - Setup Guide

## How to Recreate the "Manage Cases" Interface

This guide will help you configure the Dynamic CRUD webpart to recreate the "Manage Cases" interface shown in the image.

---

## Step 1: Create SharePoint Lists

### 1.1 Create the "Cases" List (Main Items List)

Create a SharePoint list named **"Cases"** with the following columns:

| Column Name | Type | Required | Notes |
|------------|------|----------|-------|
| Title | Single line of text | Yes | Case title |
| CaseNumber | Single line of text | No | Case number (e.g., "AB-1254") |
| Decision | Choice | No | Options: "Approved", "Declined" |
| ReceivedOn | Date and Time | No | Date received |
| Status | Lookup | No | Links to CaseStatus list |
| Type | Choice | No | Options: "Note", "Complaint", "Suggestion" |
| Comments | Multiple lines of text | No | Comments field |
| History | Multiple lines of text | No | Change history |

### 1.2 Create the "CaseStatus" List (Tabs List)

Create a SharePoint list named **"CaseStatus"** with the following columns:

| Column Name | Type | Required | Notes |
|------------|------|----------|-------|
| Title | Single line of text | Yes | Status name (e.g., "In Progress", "On Hold", "Closed") |
| Order0 | Number | No | Display order (1, 2, 3...) |
| Show | Yes/No | No | Whether to show this tab (default: Yes) |

**Add these items to CaseStatus list:**
- Title: "In Progress", Order0: 1, Show: Yes
- Title: "On Hold", Order0: 2, Show: Yes
- Title: "Closed", Order0: 3, Show: Yes

### 1.3 Configure the Lookup Field

1. In the "Cases" list, edit the "Status" column
2. Set it as a Lookup field pointing to "CaseStatus" list
3. Show "Title" field from CaseStatus

---

## Step 2: Add Sample Data

Add sample cases to the "Cases" list matching the image:

| ID | Title | CaseNumber | Decision | ReceivedOn | Status | Type |
|----|-------|------------|----------|------------|-------|------|
| 141 | Title 1 | AB-1254 | Declined | 08 Aug 2025 | In Progress | Note |
| 142 | Title 2 | 14587 | Approved | 18 Dec 2025 | Closed | Complaint |
| 156 | Title 3 | 12365 | Approved | 28 Dec 2025 | In Progress | Complaint |
| 189 | Title 4 | AG-1254 | Approved | 30 Dec 2025 | In Progress | Suggestion |
| 222 | Title 5 | 98765 | Approved | 30 Dec 2025 | In Progress | Complaint |

---

## Step 3: Configure the WebPart Properties

Edit the webpart and configure the following properties in the property pane:

### Basic Settings
- **Web Part Title**: `Manage Cases`
- **Items List Name**: `Cases`
- **Site Root**: Leave empty or `/English` if needed

### Tabs Configuration
- **Tabs List Name**: `CaseStatus`
- **Tab Title Field**: `Title`
- **Lookup Field**: `Status`

### Table Configuration
- **Table Columns**: `Id,Title,CaseNumber,Decision,ReceivedOn,Status,Type`
- **Sortable Columns**: `Id,Title,CaseNumber,Decision,ReceivedOn,Status,Type` (or leave empty for all)
- **Status Field Name**: `Status`

### CRUD Operations
- **Enable Create**: `true`
- **Enable Edit**: `true`
- **Enable Delete**: `true`
- **Enable Export**: `true`

### Action Fields
- **Comment Field Name**: `Comments`
- **History Field Name**: `History`

### Display Settings
- **Enable Search**: `true`
- **Enable Pagination**: `true`

> **Note:** Items per page is now controlled by a dropdown in the UI (10, 25, 50, 100, or All). The "Items Per Page" property has been removed from the property pane to avoid conflicts.

### Form Conditions (Optional)
- **Create Form Conditions**: Leave empty or add conditions (see [Form Conditions Guide](./FORM_CONDITIONS_GUIDE.md))
- **Edit Form Conditions**: Leave empty or add conditions

**Example Edit Form Conditions:**
```
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
ReceivedOn maxDate today
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
BeReadyBy > ReceivedOn
```

---

## Step 4: Expected Result

After configuration, you should see:

1. **Header Section**
   - Title: "Manage Cases"
   - Tabs: "All", "In Progress", "On Hold", "Closed"

2. **Action Bar**
   - Search box on the right
   - "Export To Excel" button
   - "+ Add Case" button

3. **Table**
   - Columns: ID, Title, Case Number, Decision, Received On, Status, Type, Comment, History, Actions
   - Status badges with colors:
     - Yellow: "Pending with Technical"
     - Red: "Closed"
     - Blue: "Created"
   - Action icons: Comment, History, Actions menu (three dots)

4. **Pagination**
   - "Show X entries" dropdown (10, 25, 50, 100, or All)
   - Previous/Next buttons
   - Page numbers (1, 2, 3...)
   - "Showing 1 to 5 of 5 entries" text (or "Showing 0 to 0 of 0 entries" when no items)

---

## Step 5: Customization (Optional)

### Custom CSS for Status Badges

If you want to customize status badge colors, add this to **Custom CSS** in property pane:

```css
.status-badge.status-yellow {
  background-color: #FEF3C7;
  color: #92400E;
}

.status-badge.status-red {
  background-color: #FEE2E2;
  color: #991B1B;
}

.status-badge.status-blue {
  background-color: #DBEAFE;
  color: #1E40AF;
}
```

### Column Display Order

The columns will appear in the order specified in **Table Columns** property:
```
Id,Title,CaseNumber,Decision,ReceivedOn,Status,Type
```

This matches the image: ID, Title, Case Number, Decision, Received On, Status, Type

---

## Troubleshooting

### Tabs Not Showing
- Verify "CaseStatus" list exists and has items
- Check "Tabs List Name" and "Tab Title Field" properties
- Ensure "Show" field is set to "Yes" for tabs you want to display

### Items Not Loading
- Verify "Cases" list exists
- Check "Items List Name" property matches exactly
- Ensure "Status" lookup field is properly configured

### Status Badges Not Colored
- Verify "Status Field Name" property matches your column name
- Check that status values match: "Pending with Technical", "Closed", "Created"

### Search Not Working
- Set "Enable Search" to `true`
- Search will filter across all visible columns

### Form Conditions Not Working
- Verify field names match exactly (case-insensitive)
- Check condition syntax (one condition per line)
- Ensure fields exist in your form template
- See [Form Conditions Guide](./FORM_CONDITIONS_GUIDE.md) for detailed help

---

## Notes

- The "All" tab is automatically added and shows all items
- Tabs filter items based on the lookup field relationship
- Status badges automatically detect keywords: "pending", "closed", "created"
- Date formatting adapts to Arabic/English based on page URL
- Export function exports all filtered/sorted data to CSV
- **Tooltips:** Hover over item titles in the table to see the Description field in a tooltip
- **Items Per Page:** Use the dropdown above the table to change how many items are displayed per page

