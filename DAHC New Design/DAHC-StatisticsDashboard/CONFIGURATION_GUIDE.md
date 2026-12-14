# Statistics Dashboard WebPart - Configuration Guide

## Overview
The Statistics Dashboard WebPart is a flexible, configurable component that allows you to:
- Fetch data from multiple SharePoint lists
- Display interactive charts (pie charts, doughnut charts, bar charts)
- Apply custom HTML templates
- Add custom CSS styling
- Implement dynamic filters
- Auto-refresh data at specified intervals

## Configuration

### 1. Data Sources Configuration

Define your data sources in JSON format. Each data source represents a SharePoint list.

**Format:**
```json
{
  "dataSourceKey": {
    "listName": "ListName",
    "siteUrl": "/sites/yoursite",
    "fields": ["Field1", "Field2", "Field3"],
    "filter": "Status eq 'Active'",
    "orderBy": "Created desc",
    "top": 100
  }
}
```

**Example - Career Dashboard:**
```json
{
  "vacancies": {
    "listName": "Vacancies",
    "fields": ["Title", "Status", "Department", "Created"],
    "filter": "Status ne 'Closed'",
    "orderBy": "Created desc",
    "top": 100
  },
  "applications": {
    "listName": "JobApplications",
    "fields": ["Title", "Status", "ApplicantName", "VacancyLookup"],
    "orderBy": "Created desc"
  },
  "approvedApplications": {
    "listName": "JobApplications",
    "fields": ["Title", "Status"],
    "filter": "Status eq 'Approved'"
  }
}
```

**Field Descriptions:**
- `listName` (required): SharePoint list name
- `siteUrl` (optional): Relative site URL (uses current site if not specified)
- `fields` (optional): Array of fields to retrieve (retrieves all if not specified)
- `filter` (optional): OData filter query
- `orderBy` (optional): Field name with 'asc' or 'desc'
- `top` (optional): Maximum number of items to retrieve

### 2. Charts Configuration

Define charts to visualize your data.

**Format:**
```json
[
  {
    "type": "pie|doughnut|bar",
    "dataSourceKey": "dataSourceKey",
    "labelField": "FieldForLabels",
    "valueField": "FieldForValues",
    "title": "Chart Title",
    "colors": ["#0078D4", "#107C10", "#D83B01"]
  }
]
```

**Example - Career Dashboard:**
```json
[
  {
    "type": "pie",
    "dataSourceKey": "vacancies",
    "labelField": "Status",
    "title": "Vacancy Details",
    "colors": ["#0078D4", "#107C10", "#D83B01"]
  },
  {
    "type": "doughnut",
    "dataSourceKey": "applications",
    "labelField": "Status",
    "title": "Application Details",
    "colors": ["#0078D4", "#107C10", "#D83B01", "#E81123"]
  },
  {
    "type": "bar",
    "dataSourceKey": "vacancies",
    "labelField": "Department",
    "title": "Vacancies by Department"
  }
]
```

**Chart Types:**
- `pie`: Pie chart
- `doughnut`: Doughnut chart (pie with center hole)
- `bar`: Vertical bar chart/histogram

**Note:** If `valueField` is not specified, the chart will count occurrences of each label.

### 3. Filters Configuration

Add interactive filters for users to refine data.

**Format:**
```json
[
  {
    "field": "FieldName",
    "type": "dropdown|date|text",
    "label": "Filter Label",
    "options": ["Option1", "Option2"]
  }
]
```

**Example:**
```json
[
  {
    "field": "Status",
    "type": "dropdown",
    "label": "Status",
    "options": ["Open", "In Progress", "Closed"]
  },
  {
    "field": "Department",
    "type": "dropdown",
    "label": "Department",
    "options": ["IT", "HR", "Finance", "Operations"]
  },
  {
    "field": "Created",
    "type": "date",
    "label": "Created Date"
  }
]
```

### 4. Custom HTML Template

Create custom layouts using HTML with dynamic tokens.

**Token Format:**
- Data: `{{dataSourceKey.FieldName}}`
- Charts: `{{Chart:0}}`, `{{Chart:1}}`, etc. (index matches charts array)
- Statistics: Use data tokens to display counts or values

**Example - Career Dashboard Template:**
```html
<div class="dashboard-header">
  <div class="stat-cards">
    <div class="stat-card vacancies">
      <div class="icon">💼</div>
      <div class="value">{{vacancies.length}}</div>
      <div class="label">Vacancies</div>
    </div>
    <div class="stat-card applications">
      <div class="icon">📄</div>
      <div class="value">{{applications.length}}</div>
      <div class="label">Applications</div>
    </div>
    <div class="stat-card approved">
      <div class="icon">👤</div>
      <div class="value">{{approvedApplications.length}}</div>
      <div class="label">Approved Applications</div>
    </div>
  </div>
</div>

<div class="charts-section">
  <div class="chart-row">
    <div class="chart-container">
      <h3>Vacancy Status</h3>
      {{Chart:0}}
    </div>
    <div class="chart-container">
      <h3>Application Status</h3>
      {{Chart:1}}
    </div>
  </div>
</div>
```

### 5. Custom CSS

Style your dashboard with custom CSS.

**Example:**
```css
.dashboard-header {
  margin-bottom: 30px;
}

.stat-cards {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
  gap: 20px;
  margin-bottom: 30px;
}

.stat-card {
  background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
  color: white;
  padding: 30px;
  border-radius: 12px;
  text-align: center;
  box-shadow: 0 4px 15px rgba(0,0,0,0.1);
  transition: transform 0.3s ease;
}

.stat-card:hover {
  transform: translateY(-5px);
}

.stat-card.vacancies {
  background: linear-gradient(135deg, #0078D4 0%, #106EBE 100%);
}

.stat-card.applications {
  background: linear-gradient(135deg, #107C10 0%, #0B5A08 100%);
}

.stat-card.approved {
  background: linear-gradient(135deg, #D83B01 0%, #A52C00 100%);
}

.stat-card .icon {
  font-size: 48px;
  margin-bottom: 10px;
}

.stat-card .value {
  font-size: 42px;
  font-weight: bold;
  margin-bottom: 5px;
}

.stat-card .label {
  font-size: 16px;
  opacity: 0.9;
  text-transform: uppercase;
  letter-spacing: 1px;
}

.charts-section {
  background: white;
  padding: 20px;
  border-radius: 8px;
  box-shadow: 0 2px 10px rgba(0,0,0,0.05);
}

.chart-row {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(400px, 1fr));
  gap: 30px;
}

.chart-container {
  padding: 20px;
  background: #f9f9f9;
  border-radius: 8px;
}

.chart-container h3 {
  margin-top: 0;
  color: #333;
  font-size: 18px;
  font-weight: 600;
  margin-bottom: 20px;
  text-align: center;
}

@media (max-width: 768px) {
  .stat-cards {
    grid-template-columns: 1fr;
  }
  
  .chart-row {
    grid-template-columns: 1fr;
  }
}
```

## Complete Example Configuration

Here's a complete configuration for a Career/Recruitment dashboard:

### Data Sources:
```json
{
  "vacancies": {
    "listName": "Vacancies",
    "fields": ["ID", "Title", "Status", "Department", "Category", "Created"],
    "orderBy": "Created desc"
  },
  "applications": {
    "listName": "JobApplications",
    "fields": ["ID", "Title", "Status", "VacancyLookup", "Created"],
    "orderBy": "Created desc"
  }
}
```

### Charts:
```json
[
  {
    "type": "pie",
    "dataSourceKey": "vacancies",
    "labelField": "Status",
    "title": "Vacancy Details",
    "colors": ["#0078D4", "#107C10", "#D83B01"]
  },
  {
    "type": "doughnut",
    "dataSourceKey": "applications",
    "labelField": "Status",
    "title": "Application Details",
    "colors": ["#0078D4", "#107C10", "#D83B01", "#E81123"]
  }
]
```

### Filters:
```json
[
  {
    "field": "Status",
    "type": "dropdown",
    "label": "Filter by Status",
    "options": ["Open", "Cancelled", "Closed"]
  },
  {
    "field": "Department",
    "type": "dropdown",
    "label": "Department",
    "options": ["IT", "HR", "Finance", "Operations"]
  }
]
```

## Installation & Deployment

1. **Install Dependencies:**
   ```bash
   cd "DAHC New Design/DAHC-StatisticsDashboard"
   npm install
   ```

2. **Build the Solution:**
   ```bash
   gulp bundle --ship
   gulp package-solution --ship
   ```

3. **Deploy to SharePoint:**
   - Upload the `.sppkg` file from `sharepoint/solution/` to your App Catalog
   - Add the web part to your page
   - Configure using the property pane

## Tips & Best Practices

1. **Performance:** Use the `top` parameter to limit data retrieval
2. **Filters:** Use OData filters in data sources for server-side filtering
3. **Auto-refresh:** Set refresh interval (in seconds) for real-time dashboards
4. **Responsive Design:** Test your custom templates on mobile devices
5. **Color Schemes:** Use consistent color palettes across charts
6. **Error Handling:** Check browser console for configuration errors

## Troubleshooting

- **No data showing:** Check list names and field names are correct
- **Charts not rendering:** Verify chart configuration JSON is valid
- **Filters not working:** Ensure filter field names match data source fields
- **Custom template issues:** Validate HTML syntax and token format
