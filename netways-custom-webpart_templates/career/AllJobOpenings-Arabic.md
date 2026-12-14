DAHCNetwaysDynamicListing
Dynamic Listing WebPart Settings
Section config
Custom Webpart Header?

On
Header HTML Template
<div class="section-title w-100" style="margin-top:0px !important">
    <div class="main-title">
        <h1 class="hide-en">الوظائف الشاغرة المتاحة</h1>
        <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
    </div>
    <div class="events-header d-flex justify-content-between w-100 align-items-start">
        <p class="hide-en">تنمو معنا!</p>
    </div>
	<div id="searchbox"></div>

<div class="job-openings-range">{{ShowingInfo}}</div>

</div>


Data Source
Quick Links / Separate Folders Mode?

Site Root (leave empty for default 'https://dubaihealthae.sharepoint.com/sites/UAT-DubaiHealth')
/English/admin/ManageCareer/
Items From One List?

Yes
Choose List

It is Photo Library?

It is Document Library?

Select View

Number of items to display
Enter how many items you want to show (e.g. 3)
Templates & Styling
Row HTML Template
<div class="job-openings-list">
  {{items}}
</div>
Item HTML Template
<div class="job-opening-card">
  <div class="job-opening-card__top">
    <div class="job-opening-card__title-group">
      <div class="job-opening-card__title">
        {{JobTitle.ArabicTitle}}
      </div>
      <span class="job-applied-pill" data-job-id="{{Id}}" style="display:none;">تم التقديم</span>
    </div>

<div class="job-opening-card__badge" data-closing-date="{{ClosingDate_date}}">
  <img src="../../../Assets/DubaiHealth/images/Career-ClosingBadge-Time.svg">
  <span class="closing-badge-text"></span>
</div>
  </div>

  <div class="job-opening-card__meta">
    <div class="job-opening-card__metaItem">
      <img src="../../../Assets/DubaiHealth/images/Career-Departments.svg">
      <span class="job-opening-card__metaText">{{Department.ArabicTitle}}</span>
    </div>

    <div class="job-opening-card__metaItem">
      <img src="../../../Assets/DubaiHealth/images/Career-Location.svg">
      <span class="job-opening-card__metaText">{{ArabicLocation}}</span>
    </div>

    <div class="job-opening-card__metaItem">
      <img src="../../../Assets/DubaiHealth/images/Career-Time.svg">
      <span class="job-opening-card__metaText">{{ArabicJobType}}</span>
    </div>
  </div>

  <div class="job-opening-card__bottom">
    <div class="job-opening-card__date">
      تاريخ الإغلاق :  {{ClosingDate_date}}
    </div>

    <a class="job-opening-card__btn"
       href="../SitePages/JobDetails.aspx?JobId={{Id}}">
      عرض التفاصيل
    </a>
  </div>
</div>
Condition Item HTML Template

Maximum items for matching condition
Caps items rendered with the Item HTML Template. Leave blank or enter 0 for no extra limit.
Maximum items for non-matching condition
Caps items rendered with the Condition Item HTML Template. Leave blank or enter 0 for no extra limit.
No Items HTML

<div class="no-news-found w-100" style="height: 233px !important;">
  <div class="no-item-container">
    <img src="../../../Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon">

    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">No jobs Found</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;">لم يتم العثور على أي وظائف</div>
    
  </div>
</div>
HTML to display when no items are found
Default Text for Empty Fields
غير مذكور
Use Lookup Fields in Template?

Yes
is the template use external links?

No
Custom CSS
#searchbox {
    width: 100% !important;
    margin-top: 10px !important;
}
.news-header .section-title {
    margin-top: 0px !important;
    flex-direction: column !important;
    align-items: start !important;
}
.search-section {
    margin-bottom: 0px !important;
}
@media (max-width: 597px) {
    .custom-row-items-Vacancies {
        height: max-content !important;
    }
}

  div[data-automation-id="CanvasSection"]:has(.custom-row-items-Vacancies).CanvasSection-sm12 {
        width: 100% !important;
        margin-inline-end: 0px !important;
    }
@media (min-width : 769px) {
    .dl-mobile-filters-toggle {
        display: none !important;
    }
}

@media (max-width: 768px) {
    .dl-filters-card {
        width: 100%;
        margin-bottom: 10px;
    }

    .custom_webpart_header {
        flex-direction: column !important;
        gap: 0rem !important;
    }
    .dl-mobile-filters-host,
    .dl-mobile-filters-host .dl-mobile-filters-toggle {
        display: block;
        width: 100%;
    }

    .dl-mobile-filters-toggle {
        cursor: pointer;
        display: flex !important;
        margin: 12px 0;
        padding: 10px 14px;
        text-align: center;
        width: 100%;
        border-radius: 30px !important;
        background-color: #32AFFC !important;
        border: none !important;
        height: 48px !important;
    }

    .dl-filters-toggle__text {
        font-size: 16px;
        display: inline-block;
        font-weight: 700;
        color: #fff !important;
        font-family: 'dubai' !important;
        line-height: 20px !important;
    }

    .search-section>.search-form>.search-input {
        height: 48px !important;
    }
}

#searchbox {
    width: 100% !important;
}

.search-section {
    width: 100% !important;
}

.search-section>.search-form {
    width: 100% !important;
}

.search-section>.search-form>.search-input {
    width: 100% !important;
}

.job-openings-list {
    display: flex;
    flex-direction: column;
    gap: 16px;
}

.job-opening-card {
    background: #fff;
    border: 1px solid #E8EEF5;
    border-radius: 12px;
    padding: 16px 18px;
    box-shadow: 0 1px 0 rgba(16, 24, 40, 0.02);
    height: 182px;
}

.job-openings-range {
    font-size: 16px !important;
    font-weight: 500;
    color: #002F70;
    margin: 8px 0;
}

.job-opening-card__metaText {
    color: #6685A3 !important;
    font-size: 12px !important;
    font-weight: 400 !important;
}

.job-opening-card__date {
    font-size: 14px !important;
    font-weight: 400 !important;
    color: #002F70 !important;
}

.closing-badge-text {
    color: #3B4F63 !important;
    font-weight: 400 !important;
    font-size: 16px !important;
}

.job-opening-card__top {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
}

.job-opening-card__title {
    font-size: 20px;
    font-weight: 400;
    color: #002F70;
}

.job-opening-card__badge {
    font-size: 16px;
    font-weight: 400;
    color: #3B4F63;
    background: #F4CD1E26;
    border: 0.5px solid #F6AB27;
    padding: 2px 10px;
    border-radius: 30px;
    white-space: nowrap;
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 4px;
}

.job-opening-card__meta {
    display: flex;
    flex-wrap: wrap;
    gap:24px;
    margin-top: 10px;
    font-size: 12px;
    color: #4A5565;
}

.job-opening-card__metaItem {
    display: flex;
    align-items: end;
    gap: 6px;
}

.job-opening-card__metaText {
    font-size: 12px;
    font-weight: 400;
    line-height: 10px;
    color: #4A5565;
}

.job-opening-card__bottom {
    margin-top: 14px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    padding-top: 12px;
    border-top: 0.8px solid #F3F4F6
}

.job-opening-card__date {
    font-size: 14px;
    font-weight: 400;
    color: #4A5565;
}

.job-opening-card__btn {
    border: 1px solid #002F70;
    color: #002F70;
    background: #fff;
    border-radius: 30px;
    padding: 8px 24px;
    font-size: 12px;
    font-weight: 700;
    text-decoration: none;
}

.job-opening-card__btn:hover {
    background: #F5FAFF;
}

.job-opening-card__title-group {
    display: flex;
    flex-direction: row;
    width: 100%;
    justify-content: space-between;
    gap: 6px;
    min-width: 0;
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
    width: 110px;
    white-space: nowrap;
}
/* Put listing and filters side-by-side */


/* Layout: listing left, filters right */


.dl-filters {
    order: 2;
}

.dl-content {
    order: 1;
}

/* Filters card */
.dl-filters-card {
    background: #fff;
    border-radius: 12px;
    padding: 14px;
    box-shadow: 0px 0px 20px 0px rgba(183, 183, 183, 0.3);

}

/* Header */
.dl-filters-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding-bottom: 10px;
    margin-bottom: 8px;
    border-bottom: 1px solid #EEF2F7;
}

.dl-filters-title {
    display: flex;
    align-items: center;
    gap: 8px;
    font-weight: 700;
    font-size: 14px;
    color: #0A233C;
}

.dl-filters-title span {
    color: #002F70;
    font-size: 18px;
    font-weight: 500;
}

/* Clear all link */
.dl-filters-clear-all {
    border: 0;
    background: transparent;
    padding: 0;
    cursor: pointer;
    color: #32AFFC;
    font-size: 16px;
    font-weight: 700;
}

/* Section header (Category/Department/...) */
.dl-filter-section-toggle {
    width: 100%;
    border: 0;
    background: transparent;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 10px 0;
    cursor: pointer;
}

.dl-filter-section-toggle[aria-expanded="true"] {
    border-bottom: 1px solid #32AFFC;
    ;
}

.dl-filter-section-title {
    color: #32AFFC;
    font-weight: 500;
    font-size: 14px;
    line-height: 18px;
}

/* Chevron */
.dl-filter-section-chevron {
    width: 16px;
    height: 16px;
    display: inline-block;
    position: relative;
    transform: rotate(180deg);
}

.dl-filter-section-chevron::before {
    content: '';
    width: 7px;
    height: 7px;
    border-right: 2px solid #2F80ED;
    border-bottom: 2px solid #2F80ED;
    display: block;
    transform: rotate(-135deg);
    margin: 7px auto 0;
}

.dl-filter-section-toggle[aria-expanded="true"] .dl-filter-section-chevron::before {
    transform: rotate(45deg);
    margin-top: 2px;
}

/* Options list */
.dl-filter-section {
    border-bottom: 1px solid #EEF2F7;
}

.dl-filter-section:last-child {
    border-bottom: none;
}

.dl-filter-section-content {
    padding-bottom: 10px;
}

.dl-filter-option {
    display: flex;
    gap: 8px;
    align-items: center;
    padding: 8px 0;
    border-bottom: 1px solid #EEF2F7;
}

.dl-filter-option:last-child {
    border-bottom: none;
}

.dl-filter-checkbox {
    width: 14px;
    height: 14px;
    accent-color: #2F80ED;
}

input.dl-filter-checkbox {
    border: 2px solid #002F70 !important;
}

.dl-filter-option-text {
    font-size: 14px;
    line-height: 18px;
    color: #002F70;
    font-weight: 500;
}

@media (max-width : 768px) {
    .dl-layout {
        display: flex !important;
        flex-direction: column-reverse;
    }

    .dl-filters {
        width: 100%;
    }


    .dl-content {
        width: 100%;
    }

    #searchbox {
        width: 100% !important;
    }

    .search-section {
        width: 100% !important;
    }

    .search-form {
        width: 100% !important;
    }
}
Custom JS
(function () {
  var __DL_DEBUG__ = false;
  function log() {
    if (!__DL_DEBUG__) return;
    try {
      var args = Array.prototype.slice.call(arguments);
      args.unshift('[AllJobOpenings]');
      console.log.apply(console, args);
    } catch (e) {
    }
  }

  function isArabicPage() {
    try {
      var p = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
      return p.indexOf('/arabic') !== -1 || p.indexOf('/ar/') !== -1;
    } catch (e) {
      return false;
    }
  }

  function toArabicNumerals(input) {
    try {
      var s = (input === null || input === undefined) ? '' : String(input);
      return s.replace(/[0-9]/g, function (d) {
        return String.fromCharCode(0x0660 + parseInt(d, 10));
      });
    } catch (e) {
      return input;
    }
  }

  log('Init', { href: window.location.href, isArabic: isArabicPage() });

  // -------------------------
  // Helpers
  // -------------------------
  function debounce(fn, wait) {
    var t;
    return function () {
      clearTimeout(t);
      t = setTimeout(fn, wait);
    };
  }

  // -------------------------
  // Badges
  // -------------------------
  var msPerDay = 24 * 60 * 60 * 1000;

function getBadgeText(diffDays) {
  var ar = isArabicPage();

  if (ar) {
    if (diffDays < 0) return "مغلق";
    if (diffDays === 0) return "يغلق اليوم";
    if (diffDays === 1) return "يغلق خلال يوم";
    return "يغلق خلال " + toArabicNumerals(diffDays) + " أيام";
  }

  if (diffDays < 0) return "Closed";
  if (diffDays === 0) return "Closing today";
  if (diffDays === 1) return "Closing in 1 day";
  return "Closing in " + diffDays + " days";
}

  function updateBadges() {
    var badges = document.querySelectorAll('.job-opening-card__badge[data-closing-date]');
    log('updateBadges', { count: badges ? badges.length : 0 });

    var badgesArr = [];
    try {
      badgesArr = badges ? Array.prototype.slice.call(badges) : [];
    } catch (e) {
      badgesArr = [];
    }

    for (var i = 0; i < badgesArr.length; i++) {
      var badge = badgesArr[i];
      var raw = badge.getAttribute("data-closing-date");
      if (!raw) return;

      function toEnglishDigits(s) {
        try {
          return String(s)
            .replace(/[٠-٩]/g, function (d) {
              return "0123456789"["٠١٢٣٤٥٦٧٨٩".indexOf(d)];
            })
            .replace(/[۰-۹]/g, function (d) {
              return "0123456789"["۰۱۲۳۴۵۶۷۸۹".indexOf(d)];
            });
        } catch (e) {
          return String(s);
        }
      }

function parseClosingDate(s) {
  var input = toEnglishDigits(String(s || '').trim());
  if (!input) return null;

  function pad2(n) {
    n = String(n);
    return n.length === 1 ? ("0" + n) : n;
  }

  // Arabic → English month conversion
  var months = {
    "يناير": "January",
    "فبراير": "February",
    "مارس": "March",
    "أبريل": "April",
    "ابريل": "April",
    "مايو": "May",
    "يونيو": "June",
    "يوليو": "July",
    "أغسطس": "August",
    "اغسطس": "August",
    "سبتمبر": "September",
    "أكتوبر": "October",
    "اكتوبر": "October",
    "نوفمبر": "November",
    "ديسمبر": "December"
  };

  Object.keys(months).forEach(function (ar) {
    if (input.includes(ar)) {
      input = input.replace(ar, months[ar]);
    }
  });

  // Try native parsing
  var d1 = new Date(input);
  if (!isNaN(d1.getTime())) return d1;

  // DD-MONTH-YYYY (ex: 26-March-2026) - common output for dd-MONTH-YYYY
  // Using manual parsing because native Date parsing is inconsistent across browsers/locales.
  var mDashText = input.match(/^(\d{1,2})-([A-Za-z]+)-(\d{4})$/);
  if (mDashText) {
    var ddDash = pad2(mDashText[1]);
    var monthNameDash = (mDashText[2] || "").toLowerCase();
    var yyyyDash = mDashText[3];
    var monthMap = {
      january: "01",
      february: "02",
      march: "03",
      april: "04",
      may: "05",
      june: "06",
      july: "07",
      august: "08",
      september: "09",
      october: "10",
      november: "11",
      december: "12"
    };
    var mmDash = monthMap[monthNameDash];
    if (mmDash) {
      var dDashText = new Date(yyyyDash + "-" + mmDash + "-" + ddDash + "T00:00:00");
      if (!isNaN(dDashText.getTime())) return dDashText;
    }
  }

  // YYYY-MM-DD
  var m1 = input.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m1) {
    var dIso = new Date(m1[1] + "-" + m1[2] + "-" + m1[3] + "T00:00:00");
    if (!isNaN(dIso.getTime())) return dIso;
  }

  // DD/MM/YYYY
  var m2 = input.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m2) {
    var dd = pad2(m2[1]);
    var mm = pad2(m2[2]);
    var yyyy = m2[3];
    var dSlash = new Date(yyyy + "-" + mm + "-" + dd + "T00:00:00");
    if (!isNaN(dSlash.getTime())) return dSlash;
  }

  // DD Month YYYY (ex: 26 March 2026)
  var m3 = input.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$/);
  if (m3) {
    var dd2 = pad2(m3[1]);
    var month = m3[2];
    var yyyy2 = m3[3];
    var dText = new Date(dd2 + " " + month + " " + yyyy2);
    if (!isNaN(dText.getTime())) return dText;
  }

  return null;
}

      var closing = parseClosingDate(raw);
      if (!closing) {
        log('updateBadges: failed to parse date', { raw: raw, normalized: toEnglishDigits(raw) });
        return;
      }

      var now = new Date();
      closing.setHours(0,0,0,0);
now.setHours(0,0,0,0);
var diffMs = closing - now;
var diffDays = Math.ceil(diffMs / msPerDay);
      var label = getBadgeText(diffDays);
      if (isArabicPage()) {
        label = toArabicNumerals(label);
      }
      badge.textContent = label;
    }
  }
  try {
    window.updateBadges = updateBadges;
  } catch (e) {
  }
  try {
    globalThis.updateBadges = updateBadges;
  } catch (e) {
  }

  var updateBadgesDebounced = debounce(updateBadges, 100);

  // -------------------------
  // Search from URL ?q=
  // -------------------------
  function getQ() {
    try {
      var q = new URLSearchParams(window.location.search).get("q");
      return (q || "").trim();
    } catch (e) {
      return "";
    }
  }

  function setReactInputValue(input, value) {
    var setter = Object.getOwnPropertyDescriptor(
      window.HTMLInputElement.prototype,
      "value"
    ).set;
    setter.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
  }

  function applySearchFromUrlOnce() {
    var q = getQ();
    if (!q) {
      log('applySearchFromUrlOnce: no q param');
      return;
    }

    log('applySearchFromUrlOnce', { q: q });

    var tries = 0;
    var maxTries = 80; // ~20s
    var interval = setInterval(function () {
      tries++;

      var input =
        document.querySelector('input.search-input[type="search"]') ||
        document.querySelector('input.search-input') ||
        document.querySelector('input[type="search"]');
      if (input) {
        log('applySearchFromUrlOnce: found input', { tries: tries });
        clearInterval(interval);
        setReactInputValue(input, q);

        // after filtering updates DOM
        setTimeout(updateBadges, 250);
        setTimeout(updateBadges, 1000);
      }

      if (tries >= maxTries) clearInterval(interval);
    }, 250);
  }

  // -------------------------
  // Keep badges alive after filtering / pagination / clear search
  // -------------------------
  function bindSearchInputListener() {
    var input =
      document.querySelector('input.search-input[type="search"]') ||
      document.querySelector('input.search-input') ||
      document.querySelector('input[type="search"]');
    if (!input) return false;

    if (input.__badges_bound) return true;
    input.__badges_bound = true;

    log('bindSearchInputListener: bound');

    // Any typing/clearing can cause rerender -> reapply badges
    input.addEventListener("input", function () {
      setTimeout(updateBadges, 150);
      setTimeout(updateBadges, 600);
    });

    return true;
  }

  // Observe DOM changes (items get replaced)
  var observer = new MutationObserver(function () {
    log('MutationObserver: DOM changed');
    updateBadgesDebounced();
    bindSearchInputListener();
    observeShowingInfo();
  });

  observer.observe(document.body, { childList: true, subtree: true });

function waitForBadgesAndRun() {
  var tries = 0;
  var maxTries = 60; // ~15 seconds

  var interval = setInterval(function () {
    var badges = document.querySelectorAll('.job-opening-card__badge[data-closing-date]');
    if (badges && badges.length > 0) {
      log("Badges detected:", badges.length);
      clearInterval(interval);
      updateBadges();
    }

    tries++;
    if (tries >= maxTries) {
      clearInterval(interval);
      log("No badges found after waiting.");
    }
  }, 250);
}

// Initial runs
waitForBadgesAndRun()

  observeShowingInfo();

  bindSearchInputListener();
  applySearchFromUrlOnce();
})();

// -------------------------
// Applied Status Pills
// -------------------------
(function () {
  var EMP_DETAILS_LIST = "Employee Details";
  var EMP_JOB_LIST = "Employee Job";

  function getCareerWebUrl() {
    try {
      var m = window.location.href.match(/(https?:\/\/[^\/]+\/sites\/[^\/]+)/);
      return m ? m[1] + '/English/admin/ManageCareer' : 'https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/ManageCareer';
    } catch (e) {
      return 'https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/ManageCareer';
    }
  }

  var appliedJobIds = null;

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
  }

  async function loadAppliedJobs() {
    try {
      var careerWebUrl = getCareerWebUrl();
      var userRes = await spJson(careerWebUrl + "/_api/web/currentuser");
      var email = (userRes.Email || "").trim();
      if (!email) return;

      var detailsRes = await spJson(
        careerWebUrl + "/_api/web/lists/getbytitle('" + EMP_DETAILS_LIST + "')/items" +
        "?$filter=Email eq '" + email.replace(/'/g, "''") + "'" +
        "&$select=EmployeeID"
      );
      if (!detailsRes.value || !detailsRes.value[0] || !detailsRes.value[0].EmployeeID) return;
      var empId = String(detailsRes.value[0].EmployeeID);

      var jobsRes = await spJson(
        careerWebUrl + "/_api/web/lists/getbytitle('" + EMP_JOB_LIST + "')/items" +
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

  var pillObserver = new MutationObserver(function () {
    applyPills();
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

Sort Direction

Descending
Search
Allow Search?

Yes
Search Target Div ID (Optional)
searchbox
Leave empty to show search inline, or enter a div ID (e.g., 'search-container') to render search in your custom HTML template
Search Style Variant

Default
Search Placeholder (Optional)
Search For...
Override the search box placeholder text. Leave empty to use the default ('Search For...' / 'ابحث عن...').
Redirect Mode?

No
Enable date filter with search?

No
Filters
Enable Lookup Filter?

Yes
Use Filters Sidebar Layout?

On
Select Lookup Source Lists (Same Order)
Select Lookup Fields to Filter
Checkboxes template Dropdown?

Yes
Filter Conditions
IsActive=1
ClosingDate>Today
Status!=Closed
Status!=Cancelled
Write one condition per line: Status=Active Status!=Active Created>2024-09-01 Price between 100,500 Title contains Report Title not contains Report UserID = {{CurrentUserId.userName}} (or {{CurrentUserId}})
Filter Conditions for Items Additional

Write one condition per line: Status=Active Status!=Active Created>2024-09-01 Price between 100,500 Title contains Report Title not contains Report UserID = {{CurrentUserId.userName}} (or {{CurrentUserId}})
Combine Conditions With

Carousel Settings
Enable Carousel

No
Visibility
Show in mobile and email view

On
