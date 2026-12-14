# Custom Tabs Configuration Guide

## Overview
The DAHC-DynamicCRUD webpart now supports **two methods** for configuring tabs:

1. **Field-Based Tabs** (Original) - Tabs derived from a field in a SharePoint list
2. **Custom Tabs** (New) - Tabs defined manually via JSON configuration

Both methods work independently and use the same CSS classes for styling.

---

## Custom Tabs Configuration

### Property Pane Settings

#### 1. Custom Tabs (JSON)
Define your tabs as a JSON array. Each tab can have:
- `title` (required): English tab title
- `titleAr` (optional): Arabic tab title
- `filterField` (optional): Field to filter items by (overrides default)
- `filterValue` (required if filterField is set): Value to filter by
- `filterOperator` (optional): How to compare values (default: "eq")

#### 2. Custom Tabs: Default Filter Field
The default field name to use for filtering when not specified per tab.

---

## Example: Pending/Completed Tabs

Based on your original jQuery code, here's how to configure Pending/Completed tabs:

### JSON Configuration
```json
[
  {
    "title": "Pending",
    "titleAr": "قيد الانتظار",
    "filterField": "Status",
    "filterValue": "Pending",
    "filterOperator": "eq"
  },
  {
    "title": "Completed",
    "titleAr": "مكتمل",
    "filterField": "Status",
    "filterValue": "Completed",
    "filterOperator": "eq"
  }
]
```

### Property Pane Setup
1. In the webpart property pane, go to **Tabs Configuration**
2. Paste the JSON above into **Custom Tabs (JSON)**
3. Set **Custom Tabs: Default Filter Field** to `Status` (optional, since each tab specifies filterField)
4. The field-based tabs controls will be disabled automatically

---

## Filter Operators

The `filterOperator` supports multiple comparison types:

| Operator | Description | Example |
|----------|-------------|---------|
| `eq`, `equals` | Exact match (default) | `"Pending"` |
| `ne`, `notEquals` | Not equal | `"Closed"` |
| `contains` | Contains substring | `"Progress"` |
| `startsWith` | Starts with | `"New"` |
| `endsWith` | Ends with | `"ed"` |
| `gt`, `greaterThan` | Greater than (numbers) | `5` |
| `gte`, `greaterThanOrEqual` | Greater or equal | `10` |
| `lt`, `lessThan` | Less than | `100` |
| `lte`, `lessThanOrEqual` | Less or equal | `50` |

---

## Advanced Examples

### Example 1: Multiple Filter Criteria
```json
[
  {
    "title": "High Priority",
    "titleAr": "أولوية عالية",
    "filterField": "Priority",
    "filterValue": "High"
  },
  {
    "title": "Recent",
    "titleAr": "حديث",
    "filterField": "Status",
    "filterValue": "New"
  }
]
```

### Example 2: Numeric Filtering
```json
[
  {
    "title": "Low Score",
    "filterField": "Score",
    "filterValue": 50,
    "filterOperator": "lt"
  },
  {
    "title": "High Score",
    "filterField": "Score",
    "filterValue": 80,
    "filterOperator": "gte"
  }
]
```

### Example 3: Using Default Filter Field
```json
[
  {
    "title": "Draft",
    "filterValue": "Draft"
  },
  {
    "title": "Published",
    "filterValue": "Published"
  }
]
```
Set **Custom Tabs: Default Filter Field** to `Status` in property pane.

---

## Controlling Table Columns Per Tab

Each tab displays items filtered by its criteria. To control what columns appear in each tab:

### Option 1: Use Conditional CSS Classes
Add CSS classes to your table columns based on tab selection:

```html
<!-- In tableHeaderTemplate -->
<th class="column-pending">Pending Actions</th>
<th class="column-completed">Completion Date</th>

<!-- In tableBodyTemplate -->
<td class="column-pending">{{PendingActions}}</td>
<td class="column-completed">{{CompletionDate}}</td>
```

Then use Custom CSS to show/hide columns based on active tab:
```css
/* Hide completion date column when Pending tab is active */
.tab-pending-active .column-completed {
  display: none;
}

/* Hide pending actions column when Completed tab is active */
.tab-completed-active .column-pending {
  display: none;
}
```

### Option 2: Use Multiple Webparts
For completely different table structures per tab, use separate DynamicCRUD webparts with different configurations.

---

## Tab Count Badges

To show item counts in tabs (like "Pending (5)"), use the `{{SearchBox}}` placeholder in your header template with custom JavaScript:

```javascript
// In Custom JavaScript property
function updateTabCounts() {
  const tabs = document.querySelectorAll('.tab-item');
  tabs.forEach(tab => {
    const tabId = tab.getAttribute('data-tab-id');
    // Count logic here
  });
}
```

---

## CSS Classes

Custom tabs use the same CSS classes as field-based tabs:
- `.tab-item` - Each tab element
- `.tab-item.active` - Active/selected tab
- `.tabs-container` - Container for all tabs

---

## Switching Between Methods

### To Use Custom Tabs:
1. Add JSON to **Custom Tabs (JSON)**
2. Field-based controls will auto-disable

### To Use Field-Based Tabs:
1. Clear **Custom Tabs (JSON)** field
2. Configure **Tabs List**, **Tab Title Field**, and **Lookup Field**

### To Clear All:
Click **Clear All Tabs Configuration** button

---

## Troubleshooting

### Tabs Not Showing
- Check browser console for JSON parsing errors
- Verify JSON format is valid (use a JSON validator)
- Ensure `title` is present for each tab

### Items Not Filtering
- Verify `filterField` matches the internal field name in your list
- Check that `filterValue` matches exactly (case-sensitive for string comparisons)
- Use `contains` operator for partial matches

### Arabic Titles Not Showing
- Ensure `titleAr` is specified in tab configuration
- Check that page language detection is working (component auto-detects from URL)

---

## Migration from jQuery Code

Your original jQuery code:
```javascript
$("#ancPending").text("Pending ("+data.d.Pending.length+")");
$("#ancCompleted").text("Completed ("+data.d.Completed.length+")");
```

With custom tabs, the webpart automatically:
- Creates the tabs UI
- Filters items by Status field
- Handles tab switching
- Maintains the same CSS styling

You can add count badges by including them in your header template with the `{{TabCounts}}` placeholder or via custom JavaScript.
