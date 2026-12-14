# Statistics Dashboard - Example Configurations

## Example 1: Career/Recruitment Dashboard (Based on Your Screenshot)

This configuration recreates the dashboard shown in your screenshot with vacancies, applications, and approved applications.

### Data Sources Configuration:
```json
{
  "vacancies": {
    "listName": "Vacancies",
    "fields": ["ID", "Title", "Status", "Created"],
    "orderBy": "Created desc"
  },
  "applications": {
    "listName": "Employee Job",
    "fields": ["ID", "Title", "Status", "JobID", "CategoryID", "Created"],
    "orderBy": "Created desc"
  },
  "approvedApplications": {
    "listName": "Employee Job",
    "fields": ["ID", "Title", "Status"],
    "filter": "Status eq 'Approved'"
  },
  "jobTitles": {
    "listName": "Job Titles",
    "fields": ["ID", "Title", "IsActive"],
    "filter": "IsActive eq true"
  },
  "categories": {
    "listName": "Categories",
    "fields": ["ID", "Title", "IsActive"],
    "filter": "IsActive eq true"
  }
}
```

### Charts Configuration:
```json
[
  {
    "type": "pie",
    "dataSourceKey": "vacancies",
    "labelField": "Status",
    "title": "Vacancy Details",
    "colors": ["#4472C4", "#C55A11", "#70AD47"]
  },
  {
    "type": "pie",
    "dataSourceKey": "applications",
    "labelField": "Status",
    "title": "Application Details",
    "colors": ["#70AD47", "#4472C4", "#C55A11"]
  }
]
```

**Note:** 
- First chart splits Vacancies by Status: **Open** (blue), **Cancelled** (red), **Closed** (green)
- Second chart splits Employee Job by Status: **Approved** (green), **In Progress** (blue), **Declined** (red)

### Filters Configuration:

**For Vacancies Chart (Chart 0):**
```json
[
  {
    "field": "Year",
    "type": "dropdown",
    "label": "Year",
    "options": ["2024", "2025", "2026"]
  },
  {
    "field": "Month",
    "type": "dropdown",
    "label": "Month",
    "options": ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
  }
]
```

**For Applications Chart (Chart 1) - Complete Configuration:**
```json
[
  {
    "field": "Month",
    "type": "dropdown",
    "label": "Month",
    "options": ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
  },
  {
    "field": "Year",
    "type": "dropdown",
    "label": "Year",
    "options": ["2024", "2025", "2026"]
  },
  {
    "field": "JobID",
    "type": "dropdown",
    "label": "Job",
    "dataSourceKey": "jobTitles",
    "optionTextField": "Title",
    "optionValueField": "ID"
  },
  {
    "field": "CategoryID",
    "type": "dropdown",
    "label": "Category",
    "dataSourceKey": "categories",
    "optionTextField": "Title",
    "optionValueField": "ID"
  }
]
```

**Important Notes:**
- Job and Category dropdowns use `dataSourceKey` to dynamically populate options from `jobTitles` and `categories` data sources
- Only items where `IsActive eq true` will appear (filtered in data source configuration)
- `optionTextField` specifies which field to display in dropdown (default: "Title")
- `optionValueField` specifies which field to use as the filter value (default: "ID")

### Custom HTML Template:
```html
<div class="career-dashboard">
  <div class="stats-header">
    <div class="stat-box vacancies-box">
      <div class="stat-icon">💼</div>
      <div class="stat-number">28</div>
      <div class="stat-label">Vacancies</div>
    </div>
    <div class="stat-box applications-box">
      <div class="stat-icon">📄</div>
      <div class="stat-number">50</div>
      <div class="stat-label">Applications</div>
    </div>
    <div class="stat-box approved-box">
      <div class="stat-icon">👤</div>
      <div class="stat-number">11</div>
      <div class="stat-label">Approved Applications</div>
    </div>
  </div>
  
  <div class="charts-container">
    <div class="chart-section">
      {{Chart:0}}
    </div>
    <div class="chart-section">
      {{Chart:1}}
    </div>
  </div>
</div>
```

### Custom CSS:
```css
.career-dashboard {
  font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
}

.stats-header {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 20px;
  margin-bottom: 30px;
}

.stat-box {
  background: white;
  border-radius: 8px;
  padding: 25px;
  text-align: center;
  box-shadow: 0 2px 8px rgba(0,0,0,0.1);
  border-top: 4px solid;
  transition: transform 0.2s ease;
}

.stat-box:hover {
  transform: translateY(-3px);
  box-shadow: 0 4px 12px rgba(0,0,0,0.15);
}

.vacancies-box {
  border-top-color: #4472C4;
}

.applications-box {
  border-top-color: #70AD47;
}

.approved-box {
  border-top-color: #C55A11;
}

.stat-icon {
  font-size: 40px;
  margin-bottom: 10px;
}

.stat-number {
  font-size: 48px;
  font-weight: bold;
  color: #333;
  margin-bottom: 5px;
}

.stat-label {
  font-size: 14px;
  color: #666;
  text-transform: uppercase;
  letter-spacing: 0.5px;
}

.charts-container {
  display: grid;
  grid-template-columns: repeat(2, 1fr);
  gap: 30px;
  background: white;
  padding: 30px;
  border-radius: 8px;
  box-shadow: 0 2px 8px rgba(0,0,0,0.1);
}

.chart-section {
  min-height: 300px;
}

@media (max-width: 768px) {
  .stats-header {
    grid-template-columns: 1fr;
  }
  
  .charts-container {
    grid-template-columns: 1fr;
  }
}
```

---

## Example 2: Sales Dashboard

### Data Sources:
```json
{
  "orders": {
    "listName": "Orders",
    "fields": ["ID", "Title", "Status", "Amount", "Region", "Created"],
    "filter": "Status ne 'Cancelled'",
    "orderBy": "Created desc",
    "top": 500
  },
  "customers": {
    "listName": "Customers",
    "fields": ["ID", "Title", "Type", "Region"],
    "filter": "Active eq true"
  }
}
```

### Charts:
```json
[
  {
    "type": "bar",
    "dataSourceKey": "orders",
    "labelField": "Region",
    "valueField": "Amount",
    "title": "Sales by Region"
  },
  {
    "type": "doughnut",
    "dataSourceKey": "orders",
    "labelField": "Status",
    "title": "Order Status Distribution",
    "colors": ["#0078D4", "#FFB900", "#107C10", "#D83B01"]
  }
]
```

---

## Example 3: Project Management Dashboard

### Data Sources:
```json
{
  "projects": {
    "listName": "Projects",
    "fields": ["ID", "Title", "Status", "Priority", "Owner", "DueDate"],
    "orderBy": "DueDate asc"
  },
  "tasks": {
    "listName": "Tasks",
    "fields": ["ID", "Title", "Status", "ProjectLookup", "AssignedTo"],
    "filter": "Status ne 'Completed'"
  },
  "milestones": {
    "listName": "Milestones",
    "fields": ["ID", "Title", "Status", "ProjectLookup", "Date"],
    "filter": "Status eq 'Completed'"
  }
}
```

### Charts:
```json
[
  {
    "type": "pie",
    "dataSourceKey": "projects",
    "labelField": "Status",
    "title": "Projects by Status",
    "colors": ["#0078D4", "#FFB900", "#107C10"]
  },
  {
    "type": "bar",
    "dataSourceKey": "tasks",
    "labelField": "Status",
    "title": "Active Tasks",
    "colors": ["#5C2D91"]
  },
  {
    "type": "doughnut",
    "dataSourceKey": "projects",
    "labelField": "Priority",
    "title": "Projects by Priority",
    "colors": ["#D83B01", "#FFB900", "#107C10"]
  }
]
```

### Filters:
```json
[
  {
    "field": "Status",
    "type": "dropdown",
    "label": "Project Status",
    "options": ["Planning", "In Progress", "On Hold", "Completed"]
  },
  {
    "field": "Priority",
    "type": "dropdown",
    "label": "Priority",
    "options": ["High", "Medium", "Low"]
  }
]
```

---

## Example 4: Inventory Dashboard

### Data Sources:
```json
{
  "inventory": {
    "listName": "Inventory",
    "fields": ["ID", "Title", "Category", "Quantity", "Status", "Location"],
    "orderBy": "Title asc"
  },
  "lowStock": {
    "listName": "Inventory",
    "fields": ["ID", "Title", "Quantity"],
    "filter": "Quantity lt 10"
  }
}
```

### Charts:
```json
[
  {
    "type": "bar",
    "dataSourceKey": "inventory",
    "labelField": "Category",
    "valueField": "Quantity",
    "title": "Stock by Category"
  },
  {
    "type": "pie",
    "dataSourceKey": "inventory",
    "labelField": "Location",
    "title": "Items by Location",
    "colors": ["#0078D4", "#107C10", "#FFB900", "#D83B01", "#5C2D91"]
  }
]
```

---

## Quick Start Steps

1. **Navigate to your SharePoint page**
2. **Add the Statistics Dashboard web part**
3. **Click "Edit web part"** (gear icon)
4. **Configure each section:**
   - Paste Data Sources JSON
   - Paste Charts Configuration JSON
   - (Optional) Add Filters Configuration
   - (Optional) Add Custom HTML Template
   - (Optional) Add Custom CSS
5. **Set refresh interval** if you want auto-refresh
6. **Publish the page**

## Tips for Success

- **Start Simple:** Begin with just data sources and charts, add custom templates later
- **Test Incrementally:** Add one data source at a time to verify list names and fields
- **Use Browser Console:** Check for errors if data doesn't load
- **Validate JSON:** Use a JSON validator to check your configuration syntax
- **Field Names:** Use internal field names, not display names (e.g., "JobType" not "Job Type")
