StatisticsDashboard
Description
Basic Settings
Description
StatisticsDashboard
Site Root (Optional)
/English/admin/ManageCareer
e.g., /English or leave empty for current site
Auto-refresh Interval (seconds)

0
Data Sources
Data Sources Configuration (JSON)
{
  "vacancies": {
    "listName": "Vacancies",
    "fields": ["ID", "Title", "Status", "Created", "CategoryId", "JobTitleId"],
    "orderBy": "Created desc"
  },
  "applications": {
    "listName": "Employee Job",
    "fields": ["ID", "Title", "Status", "JobIDId", "Created"],
    "filter": "Status ne 'Draft' and Status ne 'Declined'",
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
JSON object defining data sources
Charts Configuration
Charts Configuration (JSON)
[
  {
  "type": "doughnut",
  "dataSourceKey": "vacancies",
  "labelField": "Status",
  "title": "Vacancy Details",
  "colors": ["#4472C4", "#C55A11", "#70AD47"],
  "legend": {
  "display": true,
  "position": "top",
  "align": "start",
  "labels": {
    "fontSize": 12,
    "padding": 10,
    "usePointStyle": true,
    "pointStyle": "circle",
    "boxWidth": 8,
    "boxHeight": 8
  }
},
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
    "type": "bar",
    "dataSourceKey": "applications",
    "labelField": "Status",
    "title": "Application Details",
    "colors": ["#32AFFC", "#01E17B", "#FF8F8A", "#002F70", "#AC9DFF"],
    "legend": {
  "display": true,
  "position": "bottom",
  "align": "center",
  "labels": {
    "fontSize": 12,
    "padding": 10,
    "usePointStyle": true,
    "pointStyle": "circle",
    "boxWidth": 8,
    "boxHeight": 8
  }
},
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
        "dataSourceKey": "vacancies",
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
JSON array defining charts
Filters Configuration
Filters Configuration (JSON)
JSON array defining filters
Custom Template & Styling
Custom HTML Template
<div class="career-dashboard">
  <div class="stats-header">
<div class="stat-box vacancies-box">
  <div class="stat-icon">
    <!-- Vacancy Icon -->
    <svg width="38" height="35" viewBox="0 0 38 35" fill="none">
      <path d="M3.6154 34.9998C2.60513 34.9998 1.75 34.6498 1.05 33.9498C0.35 33.2498 0 32.3947 0 31.3844V23.4998H14V26.9998H23.9999V23.4998H37.9999V31.3844C37.9999 32.3947 37.6499 33.2498 36.9499 33.9498C36.2499 34.6498 35.3948 34.9998 34.3845 34.9998H3.6154ZM17 23.9999V19.9999H21V23.9999H17ZM0 20.4999V10.6153C0 9.60503 0.35 8.7499 1.05 8.0499C1.75 7.3499 2.60513 6.9999 3.6154 6.9999H12V3.61535C12 2.60512 12.35 1.75 13.05 1.05C13.75 0.35 14.6051 0 15.6154 0H22.3845C23.3948 0 24.2499 0.35 24.9499 1.05C25.6499 1.75 25.9999 2.60512 25.9999 3.61535V6.9999H34.3845C35.3948 6.9999 36.2499 7.3499 36.9499 8.0499C37.6499 8.7499 37.9999 9.60503 37.9999 10.6153V20.4999H23.9999V16.9999H14V20.4999H0ZM15 6.9999H23V3.61535C23 3.46148 22.9359 3.32045 22.8077 3.19225C22.6794 3.06402 22.5384 2.9999 22.3845 2.9999H15.6154C15.4615 2.9999 15.3205 3.06402 15.1923 3.19225C15.0641 3.32045 15 3.46148 15 3.61535V6.9999Z" fill="#002F70"/>
    </svg>
  </div>
  <div class="stat-number">{{vacancies.length}}</div>
  <div class="stat-label">Vacancies</div>
</div>
    <div class="stat-box applications-box">
      <div class="stat-icon">
		<svg width="36" height="36" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg"> <path d="M4 36C2.9 36 1.958 35.6087 1.174 34.826C0.391333 34.042 0 33.1 0 32V4C0 2.9 0.391333 1.958 1.174 1.174C1.958 0.391333 2.9 0 4 0H26L36 10V32C36 33.1 35.6087 34.042 34.826 34.826C34.042 35.6087 33.1 36 32 36H4ZM8 28H28V24H8V28ZM8 20H28V16H8V20ZM24 12H32L24 4V12ZM8 12H18V8H8V12Z" fill="#002F70"/> </svg>
	  </div>
      <div class="stat-number">{{applications.length}}</div>
      <div class="stat-label">Applications</div>
    </div>
    <div class="stat-box approved-box">
      <div class="stat-icon">
		<svg width="36" height="36" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg"> <path d="M4 36C2.9 36 1.958 35.6087 1.174 34.826C0.391333 34.042 0 33.1 0 32V4C0 2.9 0.391333 1.958 1.174 1.174C1.958 0.391333 2.9 0 4 0H26L36 10V32C36 33.1 35.6087 34.042 34.826 34.826C34.042 35.6087 33.1 36 32 36H4ZM8 28H28V24H8V28ZM8 20H28V16H8V20ZM24 12H32L24 4V12ZM8 12H18V8H8V12Z" fill="#002F70"/> </svg>
	  </div>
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
Use {{DataSourceKey.FieldName}} for dynamic data, {{Chart:ChartIndex}} for charts
Custom CSS
@media (max-width:1200px) {

    .chart-section{
        width: 100% !important;
    }
    .charts-container {
        display: flex !important;
        flex-direction: column !important;
    }
    .statisticsdashboard__chart-wrapper{
        overflow-x: auto !important;
    }
}

    /* ===== TOP STATS ===== */

    .stats-header {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 20px;
        margin-bottom: 25px;
    }

    .stat-box {
        background: white;
        border-radius: 16px;
        border: 1px solid #E5EBF0;
        padding: 48px 15px 25px;
        text-align: center;
        position: relative;
        overflow: hidden;
    }

    /* colored header bars like screenshot */
    .stat-box::before {
        content: "";
        position: absolute;
        top: 0;
        left: 0;
        height: 32px;
        width: 100%;
    }
    .filtersContainer_4fd07a21{
        background: #F8F9FB !important;
        border-radius: 14px !important;
    }
    .vacancies-box::before {
        background: #FDE4B7;
    }

    .applications-box::before {
        background: #DED8FF;
    }

    .approved-box::before {
        background: #DBFFE4;
    }

    .stat-icon {
        font-size: 26px;
        color: #002F70;
        margin-bottom: 5px;
    }

    .stat-number {
        font-size: 32px;
        font-weight: 500;
        color: #002F70;
        margin-bottom: 4px;
    }

    .stat-label {
        font-size: 13px;
        color: #002F70;
        font-weight: 600;
    }

    /* ===== CHART AREA ===== */

    .charts-container {
        display: grid;
        grid-template-columns: 1fr 1fr;
        gap: 20px;
    }

    .chart-section {
        background: #ffffff;
        border-radius: 10px;
        padding: 20px;
        min-height: 340px;
        box-shadow:none;
        border: 1px solid #eef1f5;
    }

    /* ===== RESPONSIVE ===== */

    @media (max-width: 900px) {

        .stats-header {
            grid-template-columns: 1fr;
        }

        .charts-container {
            grid-template-columns: 1fr;
        }

    }

    /* Move title above everything, align left */
    .statisticsdashboard__chart-title {
        text-align: left;
        margin: 0 0 6px 0;
    }

    /* Adjust chart wrapper spacing */
    .statisticsdashboard__chart-wrapper {
        gap: 6px;
    }

    /* Make the chart a bit shorter so legend fits nicely */
    .statisticsdashboard__chart--pie canvas {
        max-height: 260px !important;
    }


    /* ----- Filters / Dropdowns (StaffIdeas-like custom-dropdown) ----- */
    .statisticsdashboard__filters {
        display: flex;
        flex-wrap: wrap;
        gap: 16px;
        align-items: flex-end;
    }

    .statisticsdashboard__filter {
        min-width: 200px;
    }

    .statisticsdashboard__filter-label {
        display: block;
        font-size: 12px;
        font-weight: 600;
        color: #1A4775;
        margin-bottom: 6px;
    }

    .statisticsdashboard__dropdown {
        width: 100%;
        position: relative;
    }

    .custom-dropdown__button.statisticsdashboard__dropdown-button {
        width: 100%;
        min-height: 32px;
        padding: 6px 12px;
        border: 1px solid #CCD6E0;
        border-radius: 10px;
        background: transparent;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 10px;
        cursor: pointer;
        color: #002F70;
    }

    .custom-dropdown__value.statisticsdashboard__dropdown-value {
        font-size: 12px;
        font-weight: 600;
        color: #002F70;
        text-align: left;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
    }

    .custom-dropdown__value--placeholder {
        color: #4E7095;
        font-weight: 600;
    }

    .custom-dropdown__arrow.statisticsdashboard__dropdown-arrow {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        color: #002F70;
        flex: 0 0 auto;
    }

    .custom-dropdown__menu.statisticsdashboard__dropdown-menu {
        position: absolute;
        left: 0;
        right: 0;
        top: calc(100% + 6px);
        background: #ffffff;
        border: 1px solid #E5EBF0;
        border-radius: 12px;
        box-shadow: 0 8px 26px rgba(0, 0, 0, 0.12);
        z-index: 1000;
        overflow: hidden;
    }

    .custom-dropdown__list.statisticsdashboard__dropdown-list {
        list-style: none;
        margin: 0;
        padding: 6px;
        max-height: 240px;
        overflow: auto;
    }

    .custom-dropdown__item.statisticsdashboard__dropdown-item {
        padding: 8px 10px;
        border-radius: 10px;
        cursor: pointer;
        font-size: 12px;
        font-weight: 600;
        color: #002F70;
    }

    .custom-dropdown__item.statisticsdashboard__dropdown-item:hover {
        background: #EAF4FF;
    }

    .custom-dropdown__item--selected.statisticsdashboard__dropdown-item {
        background: #D6EFFE;
    }

    /* ----- Chart title moved OUTSIDE Chart.js (you can reposition freely) ----- */
    .statisticsdashboard__chart-wrapper {
        display: grid;
        grid-template-rows: auto 1fr;
        gap: 10px;
    }

    .statisticsdashboard__chart-title {
        font-size: 18px;
        font-weight: 700;
        color: #002F70;
        line-height: 1.2;
    }

    /* Optional: constrain chart height so legend + chart fit nicely */
    .statisticsdashboard__chart--pie canvas,
    .statisticsdashboard__chart--bar canvas {
        max-height: 320px;
    }

    /* Title in top-left inside chart section */
    .chart-section .statisticsdashboard__chart-title {
        text-align: left;
        margin: 0 0 6px 0;
    }

    /* PIE: each dropdown takes full width (stack) */
    .statisticsdashboard__filters--pie {
        display: grid !important;
        grid-template-columns: 1fr !important;
        gap: 12px !important;
    }

    .statisticsdashboard__filters--pie .statisticsdashboard__filter {
        width: 100% !important;
        min-width: 0 !important;
    }

    .statisticsdashboard__filters--pie .statisticsdashboard__dropdown,
    .statisticsdashboard__filters--pie .custom-dropdown__button.statisticsdashboard__dropdown-button {
        width: 100% !important;
    }

    /* BAR: force 4 filters in one row */
    .statisticsdashboard__filters--bar {
        display: grid !important;
        grid-template-columns: repeat(4, minmax(0, 1fr)) !important;
        gap: 12px !important;
        align-items: end !important;
    }

    .statisticsdashboard__filters--bar .statisticsdashboard__filter {
        width: 100% !important;
        min-width: 0 !important;
    }

    /* Responsive: stack on smaller screens */
    @media (max-width: 900px) {
        .statisticsdashboard__filters--bar {
            grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
        }
    }

    @media (max-width: 520px) {
        .statisticsdashboard__filters--bar {
            grid-template-columns: 1fr !important;
        }
    }

    /* PIE: 2 dropdowns in one row */
    .statisticsdashboard__filters--pie {
        display: grid !important;
        grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
        gap: 12px !important;
        align-items: end !important;
    }

    .statisticsdashboard__filters--pie .statisticsdashboard__filter {
        min-width: 0 !important;
        width: 100% !important;
    }

    /* Responsive */
    @media (max-width: 520px) {
        .statisticsdashboard__filters--pie {
            grid-template-columns: 1fr !important;
        }
    }

    .statisticsdashboard__legend--bar {
        display: flex;
        flex-wrap: nowrap;
        gap: 16px;
        justify-content: center;
        align-items: center;
        margin-top: 10px;
        overflow-x: auto;
        white-space: nowrap;
    }

    .statisticsdashboard__legend-item--bar {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        flex: 0 0 auto;
    }

    .statisticsdashboard__legend-dot {
        width: 10px;
        height: 10px;
        border-radius: 999px;
        display: inline-block;
    }

    .statisticsdashboard__legend-text {
        font-size: 12px;
        font-weight: 400;
    }

    .statisticsdashboard__legend {
        display: flex;
        flex-wrap: nowrap;
        gap: 16px;
        justify-content: center;
        align-items: center;
        margin-top: 10px;
        overflow-x: auto;
        white-space: nowrap;
    }

    .statisticsdashboard__legend-item {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        flex: 0 0 auto;
    }

    .statisticsdashboard__legend-dot {
        width: 10px;
        height: 10px;
        border-radius: 999px;
        display: inline-block;
    }

    .statisticsdashboard__legend-text {
        font-size: 12px;
        font-weight: 400;
    }
Visibility
Show in mobile and email view

On
