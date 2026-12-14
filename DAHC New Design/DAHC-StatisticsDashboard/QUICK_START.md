# Career Dashboard - Quick Start Configuration

## ✅ Use ONE WebPart Instance

**You only need to add the webpart ONCE to your page.** The webpart will display all three stat boxes and both charts together in a single, unified dashboard.

---

## ⚠️ IMPORTANT: Fix 404 Errors

If you're getting 404 errors like:
```
GET https://dubaihealthae.sharepoint.com/English/admin/ManageCareer/_api/web/lists/getByTitle('Vacancies')/items 404 (Not Found)
```

**This means your lists are NOT at the current site URL.** You need to specify the correct site URL in your data sources configuration.

### Option 1: Specify Site Root in WebPart Property Pane
Set the **Site Root URL** field to the site where your lists exist, for example:
- `/sites/YourSiteName`
- `/English/admin/YourSite`
- Leave empty to use current site

### Option 2: Specify siteUrl per Data Source
Add `"siteUrl"` to each data source that's in a different site:
```json
{
  "vacancies": {
    "listName": "Vacancies",
    "siteUrl": "/sites/CareerSite",
    "fields": ["ID", "Title", "Status", "Created"]
  }
}
```

---

## 📋 Configuration Steps

### 1. Data Sources Configuration (JSON)
Paste this into the **Data Sources JSON** field in the webpart property pane:

```json
{
  "vacancies": {
    "listName": "Vacancies",
    "fields": ["ID", "Title", "Status", "Created", "CategoryId", "JobTitleId"],
    "orderBy": "Created desc"
  },
  "applications": {
    "listName": "Employee Job",
    "fields": ["ID", "Title", "Status", "JobIDId", "Created"],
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
    "filter": "IsActive eq 1"
  },
  "categories": {
    "listName": "Categories",
    "fields": ["ID", "Title", "IsActive"],
    "filter": "IsActive eq 1"
  }
}
```

---

### 2. Charts Configuration (JSON) - WITH CHART-SPECIFIC FILTERS
Paste this into the **Charts Configuration JSON** field:

**IMPORTANT**: Each chart now has its own filters! Filters are defined inside each chart object.

```json
[
  {
    "type": "pie",
    "dataSourceKey": "vacancies",
    "labelField": "Status",
    "title": "Vacancy Details",
    "colors": ["#4472C4", "#C55A11", "#70AD47"],
    "filters": [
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
  },
  {
    "type": "pie",
    "dataSourceKey": "applications",
    "labelField": "Status",
    "title": "Application Details",
    "colors": ["#70AD47", "#4472C4", "#C55A11"],
    "filters": [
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
        "field": "CategoryId",
        "type": "dropdown",
        "label": "Category",
        "dataSourceKey": "categories",
        "optionTextField": "Title",
        "optionValueField": "ID"
      }
    ]
  }
]
```

**Key Changes:**
- **Chart 0 (Vacancies)**: Has 2 filters (Year, Month)
- **Chart 1 (Applications)**: Has 4 filters (Month, Year, Job, Category)
- Each chart's filters only affect that specific chart's data
- Job and Category dropdowns automatically populate from their data sources

---

### 3. Filters Configuration (JSON)
**LEAVE THIS EMPTY** - Filters are now defined inside each chart configuration above.

Delete the old **Filters Configuration JSON** or leave it empty.

---

### 4. Custom HTML Template
Paste this into the **Custom Template** field:

```html
<div class="career-dashboard">
  <div class="stats-header">
    <div class="stat-box vacancies-box">
      <div class="stat-icon">💼</div>
      <div class="stat-number">{{vacancies.length}}</div>
      <div class="stat-label">Vacancies</div>
    </div>
    <div class="stat-box applications-box">
      <div class="stat-icon">📄</div>
      <div class="stat-number">{{applications.length}}</div>
      <div class="stat-label">Applications</div>
    </div>
    <div class="stat-box approved-box">
      <div class="stat-icon">👤</div>
      <div class="stat-number">{{approvedApplications.length}}</div>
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

---

### 5. Custom CSS (Optional)
Paste this into the **Custom CSS** field for styling:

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

## 🎯 What You'll Get

**ONE webpart instance will display:**
1. **Three stat boxes** at the top:
   - Total Vacancies count
   - Total Applications count  
   - Approved Applications count

2. **Two pie charts** below:
   - Vacancy Details (by Status)
   - Application Details (by Status)

3. **Four filter dropdowns** above everything:
   - Month
   - Year
   - Job (dynamically populated)
   - Category (dynamically populated)

---

## ❓ Answer to Your Question

**No, you do NOT need to use the webpart three times.**

Use the webpart **ONCE** on your page. The single webpart instance will:
- Fetch data from all 5 data sources
- Display all 3 stat boxes
- Display both charts
- Show all filters

Everything is rendered together in one cohesive dashboard!
