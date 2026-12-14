Dynamic Listing
Dynamic Listing WebPart Settings
Section config
Custom Webpart Header?

On
Header HTML Template
<div class="section-title  pb-4 w-100" style="margin-top: 5px !important">
    <div class="main-title">
        <h1 class="hide-ar">Events Gallery</h1>
        <h1 class="hide-en">معرض الأحداث</h1>
       
    </div>
   
</div>

<div class="view-all-section">
    <a href="../SitePages/AllEventGalleries.aspx" class="view-all-btn d-flex align-items-center hide-ar">
        View All
    </a>
    <a href="../../english/SitePages/AllEventGalleries.aspx" class="view-all-btn d-flex align-items-center hide-en">
        عرض الكل 
    </a>
</div>
Data Source
Quick Links / Separate Folders Mode?

Site Root (leave empty for default 'https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth')
/english
Items From One List?

Yes
Choose List

Event Galleries
It is Photo Library?

Yes
It is Document Library?

No
Select View

Thumbnails
Number of items to display
5
Enter how many items you want to show (e.g. 3)
Templates & Styling
Row HTML Template
<div class="row custom-container-listing">
    {{items}}
</div>
Item HTML Template
<div class="eventsgallery-listing-item col-lg-3 col-md-4 col-12">
  <div class="eventsgallery-card eventsgallery-card-details"
    style="border-radius:16px; box-shadow:0px 4px 12px 0px #99ADC226;"
  >

    <!-- IMAGE -->
    <a href="../../English/SitePages/EventGalleryDetails.aspx?CustomID={{ID}}"
      class="eventsgallery-card-details-image hide-ar"
    >
      <img src="{{CoverImage}}" alt="{{Title}}" class="d-block" />
    </a>

    <a
      href="../../English/SitePages/EventGalleryDetails.aspx?CustomID={{ID}}"
      class="eventsgallery-card-details-image hide-en"
    >
      <img src="{{CoverImage}}" alt="{{Arabic_Title}}" class="d-block" />
    </a>

    <!-- CONTENT -->
    <div
      class="mx-4 my-4 d-flex flex-column">

      <!-- TITLE -->
      <a
        href="../../English/SitePages/EventGalleryDetails.aspx?CustomID={{ID}}"
        class="eventsgallery-card-title hide-ar"
        style="text-decoration:none;"
      >
      {{Name}}
      </a>

      <a
        href="../../English/SitePages/EventGalleryDetails.aspx?CustomID={{ID}}"
        class="eventsgallery-card-title hide-en"
        style="text-decoration:none;"
      >
       {{ArabicName}}
      </a>
           <!-- DATE + SOCIAL -->
      <div class="d-flex justify-content-between align-items-center mt-1">
        <div class="eventsgallery-card-date text-primary">
          {{Created_Date}}
        </div>

      </div>

    </div>
  </div>
</div>

Condition Item HTML Template
No Items HTML
<div class="no-news-found">
  <div class="no-item-container">
    <img src="../../Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon">

    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">No News Found</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;">لم يتم العثور على أي أخبار</div>
    <div class="no-item-txt hide-ar">
      <span>Try exploring other categories above,or</span>
      <span>Check back soon, we’re always adding new experiences.</span>
    </div>
    <div class="no-item-txt hide-en">
      <span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
      <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
    </div>
  </div>
</div>
HTML to display when no items are found
Default Text for Empty Fields
Use Lookup Fields in Template?

No
is the template use external links?

No
Custom CSS
#db25a3ce-f091-4838-ad4f-682153ff1fcd {
    border: 1px solid #E5EBF0;
    padding: 15px 20px !important;
    border-radius: 16px;
}
.custom-row-items-News {
    box-shadow: none;
    border-radius: 16px;
}
.container-row-custom .col-12 {
    margin-bottom: 24px;
    padding-inline-end: 10px !important;
    padding-inline-start: 0rem !important;
    margin-top: 0 !important;
}
.news-header{
    padding: 5px 10px 20px 6px;
}
.news-header h1 {
    color: #002f70;
    font-size: 20px;
    font-weight: bold;
}
.news-listing-item .news-card.news-card-details {
    height: 380px !important;
}
.news-card-details-image {
    overflow: hidden;
    display: flex;
    align-items: center;
    justify-content: center;
    height: 200px;
    border-radius: 16px 16px 0px 0px;
}
.news-card-description {
    color: #1A4775 !important;
    font-weight: bold !important;
    font-size: 16px !important;
    line-height: 20px;
    margin-bottom: 1rem;

}    
.news-card-description p{
font-family: 'Dubai Medium', sans-serif !important;
}
.view-all-btn {
    background-color: #ffffff;
    border: 1px solid #002f70;
    font-size: 14px;
    font-weight: 400;
    color: #002f70 !important;
    padding: .5rem 1.5rem;
    display: block !important;
    text-align: center;
    text-decoration: none;
    border-radius: 25px;
    min-width: max-content;
}
.view-all-btn:hover {
  background-color: #002f70;
  color: #ffffff !important;
}
.learnmore_link{
  font-size: 16px;
  color: #32AFFC;
  font-weight: bold;
}
.eventsgallery-card {
    box-shadow: none;
    border: .8px solid #E5EBF0 !important;
    border-radius: 16px;
    margin: 0 5px;
}
.eventsgallery-card-title {
    font-size: 18px !important;
    font-weight: 700 !important;
    color: #002F70 !important;
    text-align: center;
    height: 45px;
    line-height: 24px;
    margin-bottom: 5px;
    display: -webkit-box !important;
    -webkit-line-clamp: 2;
    -webkit-box-orient: vertical;
    overflow: hidden;
    text-overflow: ellipsis;
}
.eventsgallery-card-date {
    color: #6685A3 !important;
    font-size: 16px;
    font-weight: bold;
    width: 100%;
     text-align: center;
}
.eventsgallery-listing-item{
    margin-bottom: 10px !important;
}

.eventsgallery-listing-item .eventsgallery-card.eventsgallery-card-details {
    height: 400px !important;
}

.eventsgallery-card-details-image {
    overflow: hidden;
    display: flex;
    align-items: center;
    justify-content: center;
    height: 300px;
    border-radius: 16px 16px 0px 0px;
}

.eventsgallery-card-details-image img {
    width: 100%
    height: 100%;
    border-radius: 16px 16px 0px 0px;
    transition: transform .5s ease-in-out;
}

.eventsgallery-card-title {
    font-size: 20px !important;
    font-weight: 700 !important;
    color: #002F70 !important;
    text-align: center;
    height: 25px;
    line-height: 30px;
    margin-bottom: 10px;
    display: -webkit-box !important;
    -webkit-line-clamp: 2;
    -webkit-box-orient: vertical;
    overflow: hidden;
    text-overflow: ellipsis;
}
 .r_dOmq4_rLwds {
    position: relative;
    border: 1px solid #E5EBF0;
    box-shadow: 0px 4px 12px 0px #99ADC226;
    border-radius: 16px;
    padding: 10px 20px !important;
    margin-top: 10px;
}
.news-header div {
    margin-right: 5px;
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

Picture Width (ImageWidth)

Picture Height (ImageHeight)

Order (Order0)

ID (ID)
Social Settings
Enable Likes

Enable Comments

Pagination
Enable Pagination

Items per page
Number of items to display on each page
Date Settings
Date Format

Dec 1, 2025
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

Search Target Div ID (Optional)
search-container
Leave empty to show search inline, or enter a div ID (e.g., 'search-container') to render search in your custom HTML template
Search Style Variant

Default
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
