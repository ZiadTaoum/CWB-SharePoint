Dynamic Listing
Dynamic Listing WebPart Settings
Section config
Custom Webpart Header?

On
Header HTML Template
<div class="section-title w-100" style="margin-top:0px !important">
  <div class="title-with-button" style="display:flex; align-items:center; justify-content:space-between; width:100%; margin-bottom:1rem!important;">
    <div class="main-title">
      <h1 class="hide-ar">Latest Modified</h1>
      <h1 class="hide-en">آخر التعديلات</h1>
      <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
        <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
      </svg>
    </div>
    <div class="view-all-section">
      <a href="https://dubaihealthae-my.sharepoint.com/favorites"
         target="_blank"
         rel="noopener noreferrer"
         class="view-all-btn d-flex align-items-center hide-ar">
        Go To Favorites
      </a>

      <a href="https://dubaihealthae-my.sharepoint.com/favorites"
         target="_blank"
         rel="noopener noreferrer"
         class="view-all-btn d-flex align-items-center hide-en">
        انتقل الى الملفات المفضلة
      </a>
    </div>
  </div>
  <div id="search-placeholder-latest-modified"></div>
</div>
Data Source
Quick Links / Separate Folders Mode?

Yes (Quick Links)
Site Root (leave empty for default 'https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth')
/english
Select Folders / Lists
Fetch Internal Items From Selected Lists?

Yes (Items From All Selected Lists)
Total Items (All Selected Lists)
5
How many latest items to show in total across all selected lists (default: 5).
When Clicking Item Link

Force Download
Folder Links (one per line: FolderName|URL)
The line order controls the displayed order of matching libraries.
Example: Corporate|/sites/english/Lists/Corporate Facility|/sites/english/Lists/Facility
Templates & Styling
Row HTML Template
<div class="multi-items-grid">
{{items}}
</div>
Item HTML Template
<div class="latest-row {{ItemType}}">
  <span class="latest-icon"></span>
  <a href="{{ItemLink}}" target="_blank" rel="noopener noreferrer">{{FileName}}</a>
  <span class="latest-meta">{{SourceListTitle}} | {{Modified_full}}</span>
</div>
Condition Item HTML Template
No Items HTML
HTML to display when no items are found
Default Text for Empty Fields
Use Lookup Fields in Template?

No
is the template use external links?

No
Custom CSS
.latest-row {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 1rem;
    border: 1px solid var(--Outline-Gray, #E5EBF0);
    background: transparent;
    border-radius: 16px;
    color: #002F70;
    transition: box-shadow 0.25s ease, background-color 0.25s ease, color 0.25s ease, border 0.25s ease;
    margin-bottom: 1rem;
    height: 50px;
    min-height: 50px;
    overflow: hidden;
}

.latest-row:hover {
    background: white;
    color: #002F70;
    border: 1px solid #002F70;
    box-shadow: 0 2px 8px #002f702e;
}

.latest-icon {
    width: 24px;
    height: 24px;
    flex-shrink: 0;
    background-image: url('data:image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="%23002F70" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path><polyline points="14 2 14 8 20 8"></polyline><line x1="16" y1="13" x2="8" y2="13"></line><line x1="16" y1="17" x2="8" y2="17"></line><polyline points="10 9 9 9 8 9"></polyline></svg>');
    background-size: contain;
    background-repeat: no-repeat;
    background-position: center;
}

.latest-row a {
    font-family: Dubai;
    font-weight: 700;
    font-style: Bold;
    font-size: 16px;
    leading-trim: NONE;
    line-height: 24px;
    letter-spacing: 0px;
    color: #002F70;
    text-decoration: none;
    flex-grow: 1;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}

.latest-row a:hover {
    text-decoration: underline;
}

.latest-meta {
    font-family: Dubai;
    font-size: 14px;
    color: #6B7280;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    max-width: 200px;
}

.container-row-custom:has(.multi-items-grid) {
    margin-top: 0 !important;
}

#search-placeholder-latest-modified > div {
    width: 100% !important;
}

#search-placeholder-latest-modified form {
    width: 100% !important;
}

#search-placeholder-latest-modified input[type="search"] {
    width: 100% !important;
    max-width: 100% !important;
}

#search-placeholder-latest-modified {
    width: 100%;
}

Custom JS
Arabic Field Aliases (JSON)
Map clean field tokens to Arabic internal names. Example: {"JobTitle":"Job_x0020_Title_x003a__x0020_Ara" }
Rich Text Settings
Enable Rich Text

No (Default - Strip HTML)
Arabic Numeral Translation
Fields to Exclude (Read-only - Use checkboxes below)
ID,CustomID,AnnouncementSystemID
Select fields below to exclude from Arabic numeral translation. ID, CustomID, and AnnouncementSystemID are checked by default.
Social Settings
Enable Likes

Enable Comments

Pagination
Enable Pagination

Items per page
Number of items to display on each page
Date Settings
Date Format

Choose Date filter Field

Allow Date Filter?

Server Date Filter
Enable Server-side Date Filter

No
Server Date Field

Manual Period (days)
Overrides SiteSettings when provided
SiteSettings Key
Defaults to NewJoinerPeriod
Sorting
Order By Field

Sort Direction

Search
Allow Search?

Yes
Search Target Div ID (Optional)
search-placeholder-latest-modified
Leave empty to show search inline, or enter a div ID (e.g., 'search-container') to render search in your custom HTML template
Search Style Variant

Default
Redirect Mode? (optional; available in all modes)

No
Redirect Page URL (shown when Redirect Mode = Yes)
Page to redirect to on search. Relative paths are resolved from the current page; root-relative paths start at the site domain. The typed term is appended as "?q=<term>". The target page can host the same webpart to read the query and pre-fill the search box.
Example: /sites/english/SitePages/SearchResults.aspx
Enable date filter with search?

No
Filters
Enable Lookup Filter?

No
Filter Conditions
Write one condition per line: Status=Active Status!=Active Created>2024-09-01 Price between 100,500 Title contains Report Title not contains Report
Filter Conditions for Items Additional
Write one condition per line: Status=Active Status!=Active Created>2024-09-01 Price between 100,500 Title contains Report Title not contains Report
Combine Conditions With

Carousel Settings
Enable Carousel

No
Visibility
Show in mobile and email view

On
