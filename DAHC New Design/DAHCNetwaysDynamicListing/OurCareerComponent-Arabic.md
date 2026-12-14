Dynamic Listing
Dynamic Listing WebPart Settings
Section config
Custom Webpart Header?

On
Header HTML Template
<div class="section-title w-100" style="margin-top:0px !important">
    <div class="main-title">
        <h1 class="hide-en">مسيرتنا المهنية</h1>
        <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
    </div>

    <div class="events-header d-flex justify-content-between w-100 align-items-start">
        <p class="hide-en"> تحقق من أحدث الوظائف</p>
    </div>
</div>

<div class="view-all-section">

    <a href="../../../Arabic/Career/SitePages/AllJobOpenings.aspx" class="view-all-btn d-flex align-items-center hide-en">
        عرض الكل <img src="../../Assets/DubaiHealth/images/white-arrow.svg" alt="" />
    </a>
</div>

Data Source
Site Root (leave empty for default 'https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth')
/English/admin/ManageCareer/
Items From One List?

Yes
Choose List

Vacancies
It is Photo Library?

No
It is Document Library?

Select View

Number of items to display
7
Enter how many items you want to show (e.g. 3)
Templates & Styling
Row HTML Template
<div class="OurCareers">
    {{items}}
</div>
Item HTML Template
<div class="OurCareer-row d-flex justify-content-between">
    <div class="d-flex flex-column">
        <div class="title">{{JobTitle.ArabicTitle}}</div>
        <div class="desc">
            عرض في :
            <div class="value">{{StartDate_date}}</div>
        </div>
    </div>
    <div class="our-career-action">
        <span class="job-applied-pill" data-job-id="{{Id}}" style="display:none;">تم التقديم</span>
        <a class="our-career-apply-btn" href="../../../English/Career/SitePages/JobDetails.aspx?JobId={{Id}}" data-job-id="{{Id}}">
            قدم
        </a>
    </div>
</div>
Condition Item HTML Template
No Items HTML
	<div class="no-careers-found">
	  <div class="no-item-container">
		<img src="../../../Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon">

		<div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">No careers Found</div>
		<div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;">لم يتم العثور على أي وظائف</div>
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

Yes

Qualification

Sector

Evaluation

Category

Department

Grade

Nationality

Job Title

Job Attachments
is the template use external links?

No
Custom CSS
.our-career-action {
  display: flex;
  align-items: center;
  gap: 8px;
}

.job-applied-pill {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  background: #A5FFBC5C;
  color: #002F70;
  border: 1px solid #A5FFBC;
  border-radius: 30px;
  padding: 2px 22px;
  font-size: 12px;
  font-weight: 600;
  white-space: nowrap;
}
Custom JS
// -------------------------
// Applied Status Pills
// -------------------------
(function () {
  function getCareerWebUrl() {
    // Try to extract from full URL
    var match = window.location.href.match(/(https?:\/\/[^\/]+\/sites\/[^\/]+)/);
    if (match) {
      return match[1] + '/English/admin/ManageCareer';
    }
    
    // Fallback: extract site name from current path
    var siteMatch = window.location.pathname.match(/\/sites\/([^\/]+)/);
    if (siteMatch && siteMatch[1]) {
      return window.location.origin + '/sites/' + siteMatch[1] + '/English/admin/ManageCareer';
    }
    
    // Last resort
    return window.location.origin + '/English/admin/ManageCareer';
  }
  var CAREER_WEB_URL = getCareerWebUrl();
  var EMP_DETAILS_LIST = "Employee Details";
  var EMP_JOB_LIST = "Employee Job";

  var appliedJobIds = null; // null = not yet loaded, Set = loaded
  var applyPillsTimeout = null;

  function spJson(url) {
    return fetch(url, {
      headers: { Accept: "application/json;odata=nometadata" },
      credentials: "same-origin"
    }).then(function (r) { return r.json(); });
  }

  function applyPills() {
    if (!appliedJobIds) return;
    document.querySelectorAll(".job-applied-pill[data-job-id]").forEach(function (pill) {
      var id = String(pill.getAttribute("data-job-id"));
      pill.style.display = appliedJobIds.has(id) ? "" : "none";
    });
    
    // Update button text
    document.querySelectorAll(".our-career-apply-btn[data-job-id]").forEach(function (btn) {
      var id = String(btn.getAttribute("data-job-id"));
      btn.textContent = appliedJobIds.has(id) ? "عرض" : "قدم";
    });
  }

  function applyPillsDebounced() {
    clearTimeout(applyPillsTimeout);
    applyPillsTimeout = setTimeout(applyPills, 100);
  }

  async function loadAppliedJobs() {
    try {
      var userRes = await spJson(CAREER_WEB_URL + "/_api/web/currentuser");
      var email = (userRes.Email || "").trim();
      if (!email) return;

      var detailsRes = await spJson(
        CAREER_WEB_URL + "/_api/web/lists/getbytitle('" + EMP_DETAILS_LIST + "')/items" +
        "?$filter=Email eq '" + email.replace(/'/g, "''") + "'" +
        "&$select=EmployeeID"
      );
      if (!detailsRes.value || !detailsRes.value[0] || !detailsRes.value[0].EmployeeID) return;
      var empId = String(detailsRes.value[0].EmployeeID);

      var jobsRes = await spJson(
        CAREER_WEB_URL + "/_api/web/lists/getbytitle('" + EMP_JOB_LIST + "')/items" +
        "?$filter=EmployeeID eq '" + empId.replace(/'/g, "''") + "'" +
        "&$select=JobIDId,Status&$top=500"
      );

      appliedJobIds = new Set();
      (jobsRes.value || []).forEach(function (item) {
        var status = String(item.Status || "").trim().toLowerCase();
        if (status && status !== "draft") {
          appliedJobIds.add(String(item.JobIDId));
        }
      });
    } catch (e) {
      appliedJobIds = new Set();
    }
    applyPills();
  }

  // Re-apply pills whenever the DOM updates (pagination / filtering)
  var pillObserver = new MutationObserver(function () {
    applyPillsDebounced();
  });
  pillObserver.observe(document.body, { childList: true, subtree: true });

  loadAppliedJobs();
})();
Arabic Field Aliases (JSON)
Map clean field tokens to Arabic internal names. Example: {"JobTitle":"Job_x0020_Title_x003a__x0020_Ara" }
Rich Text Settings
Enable Rich Text

No (Default - Strip HTML)
Arabic Numeral Translation
Fields to Exclude (Read-only - Use checkboxes below)
ID,CustomID,AnnouncementSystemID
Select fields below to exclude from Arabic numeral translation. ID, CustomID, and AnnouncementSystemID are checked by default.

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

dd-MONTH-YYYY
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

Created
Sort Direction

Descending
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
IsActive=1
ClosingDate>Today
Status!=Closed
Status!=Cancelled
Write one condition per line: Status=Active Status!=Active Created>2024-09-01 Price between 100,500 Title contains Report Title not contains Report
Combine Conditions With

Carousel Settings
Enable Carousel

No
Visibility
Show in mobile and email view

On
