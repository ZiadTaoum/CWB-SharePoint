GenericItemsDetails
GenericItemsDetails • Simplified Universal Details WebPart
Mode
Enable Error Page Mode (Error.aspx)

Off
Data Source
Site Root
/English/admin/managecareer
Site root path (e.g., '/English' or '' for current site). Current site: https://dubaihealthae.sharepoint.com/sites/UAT-DubaiHealth
List Name

Vacancies
Auto-Selected Fields
27 fields: Title, ArabicTitle, StartDate, ClosingDate, PostedBy, Applicants, History, Qualification, Sector, Evaluation, Category, Department, Grade, Nationality, JobPurpose, Experience, JobTitle, JobAttachments, Location, IsActive, Status, JobType, IsArabic, ArabicLocation, ArabicJobType, ContentType, Attachments
Primary ID Parameter

JobId
Fetch Folder Files Mode

Enable Image Download

Off
Date & Formatting
Date Format

DD MMM YYYY (25 Dec 2024)
Default Text for Empty Fields (English)
Not Listed
Text to display when a field is empty or null in English (e.g., 'N/A', or leave empty to hide). This applies to all fields except date/time which return empty strings.
Default Text for Empty Fields (Arabic)
لا يوجد بيانات
Text to display when a field is empty or null in Arabic (e.g., 'لا يوجد بيانات', or leave empty to hide). This applies to all fields except date/time which return empty strings.
Templates & Styling
Details Template (HTML)
<div class="job-details-layout">
  <div class="job-details-left">
    <div class="job-details-head">
      <h2 class="job-title">{{JobTitle.Title}}</h2>
      <div class="job-subtitle">{{Category.Title}}</div>

      <div class="job-meta">
        <div class="job-meta-item">
          <span class="job-meta-label">Start Date:</span>
          <span class="job-meta-value">{{StartDate|date:dd MMM yyyy}}</span>
        </div>
        <div class="job-meta-item">
          <span class="job-meta-label">Closing date:</span>
          <span class="job-meta-value">{{ClosingDate|date:dd MMM yyyy}}</span>
        </div>
        <div class="job-meta-item">
          <span class="job-meta-label">Applications:</span>
          <span class="job-meta-value">{{ApplicantsCount}}</span>
        </div>
      </div>
    </div>

    <div class="job-details-body">
      <div class="job-attachment-title">Job Purpose</div>
      <div class="job-purpose">
        {{JobPurpose}}
      </div>

      <div class="job-attachment-block">
        <div class="job-attachment-title">Job Description Attachment</div>

        <div class="job-attachment-list">
          {{#each Attachments}}
            <div class="existing-attachment-item cv-current cv-selected" id="cvCurrentWrap-existing-{{id}}" data-attachment-id="{{id}}" data-attachment-name="{{name}}" style="display: block;">
              <div class="d-flex">
                <div class="cv-selected-left d-flex gap-3 align-items-center">
                  <div class="cv-icon" aria-hidden="true">
                    <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                      <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                    </svg>
                  </div>
                  <div class="d-flex flex-column gap-2">
                    <div class="cv-filename job-attachment-name">{{name}}</div>
                    <div class="cv-filesize job-attachment-size">{{sizeFormatted}}</div>
                  </div>
                </div>
                <div class="justify-content-end align-items-center d-flex gap-2">
                  <a class="cv-tile job-attachment-link" href="{{downloadUrl}}" rel="noopener" target="_blank" download="{{name}}" data-interception="off" aria-label="Download {{name}}">
                    <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"></path>
                    </svg>
                  </a>

                  <button
                    type="button"
                    class="cv-selected-clear job-attachment-delete"
                    data-attachment-delete="1"
                    data-attachment-id="{{id}}"
                    data-file-url="{{serverRelativeUrl}}"
                    aria-label="Remove attachment">
                    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" stroke-width="1.5"></path>
                      <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                    </svg>
                  </button>
                </div>
              </div>
            </div>
          {{/each}}

          <div class="job-attachment-empty">No Attachments Available for this job</div>
        </div>
      </div>
    </div>
  </div>

  <div class="job-details-right">
    <div class="job-summary-card">
      <div class="job-summary-header">
        Job Summary
      </div>

      <div class="job-summary-body">
        <div class="job-summary-row">
          <div class="job-summary-label">Closing Date</div>
          <div class="job-summary-value">{{ClosingDate|date:dd MMM yyyy}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Location</div>
          <div class="job-summary-value">{{Location}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Category</div>
          <div class="job-summary-value">{{Category.Title}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Department</div>
          <div class="job-summary-value">{{Department.Title}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Qualification</div>
          <div class="job-summary-value">{{Qualification.Title}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Nationality</div>
          <div class="job-summary-value">{{Nationality.Title}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Grade</div>
          <div class="job-summary-value">{{Grade.Title}}</div>
        </div>

        <div class="job-summary-row">
          <div class="job-summary-label">Experience</div>
          <div class="job-summary-value">{{Experience}}</div>
        </div>
      </div>
    </div>
  </div>
</div>
Date/Time Formatting: {{Date|date}}, {{Date|time}}, {{Date|date:dd MMMM yyyy}}, {{Date|time:h:mm tt}}, {{Date|datetime}}. Use {{FieldName}} for fields, {{#if Field}}...{{/if}} for conditions. Add {{socialComponent}} for likes/comments
No Item Found HTML
HTML to display when item is not found
Custom CSS
.job-details-layout{
  display:flex;
  gap:24px;
  align-items:flex-start;
}

.job-details-left{
  flex:1 1 auto;
  min-width:0;
}

.job-details-right{
  flex:0 0 360px;
  max-width:360px;
}

@media (max-width: 1024px){
  .job-details-layout{
    flex-direction:column;
  }
  .job-details-right{
    flex:1 1 auto;
    max-width:100%;
    width: 100%;
  }
  .job-details-left{
    width: 100%;
  }
}

.job-details-head{
  margin-bottom:18px;
}

.job-title{
  font-size:28px;
  font-weight:700;
  color:#0B3A73;
  margin:0 0 6px 0;
}

.job-subtitle{
  font-size:14px;
  font-weight:600;
  color:#7A8DA6;
  margin-bottom:12px;
}

.job-meta{
  display:flex;
  gap:18px;
  flex-wrap:wrap;
}

.job-meta-item{
  display:flex;
  gap:6px;
  align-items:baseline;
}

.job-meta-label{
  font-size:13px;
  font-weight:500;
  color:#7A8DA6;
}

.job-meta-value{
  font-size:13px;
  font-weight:600;
  color:#0B3A73;
}

.job-purpose{
  background:#fff;
  border-radius:0 0 12px 12px;
  border:1px solid #E6EEF6;
  padding:18px 20px;
  line-height:1.7;
  color:#1A4775;
}

.job-attachment-block{
  margin-top:16px;
  background:#fff;
  border-radius:12px;
  border:1px solid #E6EEF6;
  overflow:hidden;
}

.job-attachment-title{
  background:#ECF2F5;
  padding:14px 20px;
  font-weight:700;
  color:#0B3A73;
  border-radius: 12px 12px 0 0;
}

.job-attachment-list{
  padding:12px;
  display:flex;
  flex-direction:column;
  gap:10px;
}

.job-attachment-name{
  font-size:14px;
  font-weight:500;
  color:#0B3A73;
  min-width:0;
  overflow:hidden;
  text-overflow:ellipsis;
  white-space:nowrap;
}

.job-attachment-size{
  font-size:13px;
  font-weight:500;
  color:#7A8DA6;
  flex:0 0 auto;
}

.job-attachment-list .existing-attachment-item{
  border:1px solid #E6EEF6;
  border-radius:16px;
  background:#fff;
  padding:14px 16px;
}

.job-attachment-list .existing-attachment-item > .d-flex{
  display:flex;
  justify-content:space-between;
  align-items:center;
  gap:12px;
}

.job-attachment-list .cv-selected-left{
  flex:1 1 auto;
  min-width:0;
}

.job-attachment-list .cv-icon{
  width:48px;
  height:48px;
  display:flex;
  align-items:center;
  justify-content:center;
  flex:0 0 auto;
}

.job-attachment-list .cv-filesize{
  font-size:12px;
  line-height:16px;
  color:#7A8DA6;
}

.job-attachment-list .cv-tile,
.job-attachment-link{
  height:34px;
  width:34px;
  min-height:34px;
  min-width:34px;
  border-radius:999px;
  border:1px solid #D5E2F0;
  background:#fff;
  display:inline-flex;
  align-items:center;
  justify-content:center;
  text-decoration:none;
  transition:background-color .15s ease, border-color .15s ease;
}

.job-attachment-list .cv-tile:hover,
.job-attachment-link:hover{
  background:#F7FAFD;
  border-color:#B7CDE7;
}

.job-attachment-list .cv-selected-clear,
.job-attachment-delete{
  height:34px;
  width:34px;
  min-height:34px;
  min-width:34px;
  border-radius:999px;
  border:1px solid #D5E2F0;
  background:#fff;
  display:inline-flex;
  align-items:center;
  justify-content:center;
  cursor:pointer;
  padding:0;
  transition:background-color .15s ease, border-color .15s ease;
}

.job-attachment-list .cv-selected-clear:hover,
.job-attachment-delete:hover{
  background:#F7FAFD;
  border-color:#B7CDE7;
}

@media (max-width: 640px){
  .job-attachment-list .existing-attachment-item > .d-flex{
    flex-direction:column;
    align-items:flex-start;
  }
}

.job-summary-card{
  background:#fff;
  border-radius:12px;
  overflow:hidden;
  border:1px solid #E6EEF6;
}

.job-summary-header{
  background:#ECF2F5;
  padding:18px 20px;
  font-weight:700;
  color:#0B3A73;
}

.job-summary-body{
  padding:16px 20px 18px 20px;
}

.job-summary-row{
  display:flex;
  align-items:flex-start;
  justify-content:space-between;
  gap:14px;
  padding:10px 0;
  border-bottom:1px solid #E6EEF6;
}

.job-summary-row:last-child{
  border-bottom:none;
}

.job-summary-label{
  font-size:12px;
  font-weight:500;
  color:#7A8DA6;
  margin-bottom:4px;
  flex:0 0 42%;
}

.job-summary-value{
  font-size:14px;
  font-weight:500;
  color:#0B3A73;
  line-height:1.3;
  text-align:right;
  flex:1 1 auto;
  min-width:0;
  overflow-wrap:anywhere;
}

.job-attachment-empty{
  padding:14px 16px;
  font-size:13px;
  color:#7A8DA6;
  font-style:italic;
}

/* Hide empty message when attachment items are present */
.job-attachment-item ~ .job-attachment-empty{
  display:none;
}

/* Hide empty message when attachment items are present */
.job-attachment-list .existing-attachment-item ~ .job-attachment-empty,
.job-attachment-list .job-attachment-item ~ .job-attachment-empty{
  display:none;
}
Additional CSS styles for this web part
Custom JavaScript
(function () {

  function isAuthoringMode() {
    try {
      if (window._spPageContextInfo && window._spPageContextInfo.isInEditMode === true) return true;
    } catch (e) {}

    try {
      var params = new URLSearchParams(window.location.search || "");
      var mode = String(
        params.get("Mode") || params.get("mode") || params.get("DisplayMode") || params.get("displayMode") || ""
      ).toLowerCase();
      if (mode === "edit" || mode === "design") return true;
    } catch (e) {}

    try {
      var inDesign = document.querySelector("input[name='MSOLayout_InDesignMode']");
      if (inDesign && String(inDesign.value) === "1") return true;
    } catch (e) {}

    try {
      var cls = (document.body && document.body.className) || "";
      if (/\bis-inEditMode\b|\bCanvasEditing\b|\bsp-page-edit\b|\bms-EditMode\b/i.test(cls)) return true;
      if (/\bpage-editmode-true\b/i.test(cls)) return true;
    } catch (e) {}

    return false;
  }

  if (isAuthoringMode()) return;

  if (window.__gidJobDetailsAttachmentInit) return;
  window.__gidJobDetailsAttachmentInit = true;

  function toAbsoluteUrl(serverRelativeUrl) {
    var rel = String(serverRelativeUrl || "").trim();
    if (!rel) return "";
    if (/^https?:\/\//i.test(rel)) return rel;
    if (rel.charAt(0) !== "/") rel = "/" + rel;
    return String(window.location.origin || "").replace(/\/$/, "") + rel;
  }

  function formatBytes(size) {
    var num = Number(size);
    if (!Number.isFinite(num) || num < 0) return "";
    if (num < 1024) return num + " B";
    var units = ["KB", "MB", "GB", "TB"];
    var value = num / 1024;
    var unitIndex = 0;
    while (value >= 1024 && unitIndex < units.length - 1) {
      value /= 1024;
      unitIndex++;
    }
    return (value >= 10 ? Math.round(value) : value.toFixed(1)) + " " + units[unitIndex];
  }

  function escapeHtml(text) {
    return String(text || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/\"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function attachmentRowHtml(file) {
    var id = Number(file.id) || 0;
    var name = escapeHtml(file.name || "Attachment");
    var serverRelativeUrl = escapeHtml(file.serverRelativeUrl || "");
    var downloadUrl = escapeHtml(file.downloadUrl || toAbsoluteUrl(file.serverRelativeUrl));
    var sizeFormatted = escapeHtml(file.sizeFormatted || formatBytes(file.size));

    return ''
      + '<div class="existing-attachment-item cv-current cv-selected" id="cvCurrentWrap-existing-' + id + '" data-attachment-id="' + id + '" data-attachment-name="' + name + '" style="display: block;">'
      + '  <div class="d-flex">'
      + '    <div class="cv-selected-left d-flex gap-3 align-items-center">'
      + '      <div class="cv-icon" aria-hidden="true">'
      + '        <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">'
      + '          <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>'
      + '          <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>'
      + '        </svg>'
      + '      </div>'
      + '      <div class="d-flex flex-column gap-2">'
      + '        <div class="cv-filename job-attachment-name">' + name + '</div>'
      + '        <div class="cv-filesize job-attachment-size">' + sizeFormatted + '</div>'
      + '      </div>'
      + '    </div>'
      + '    <div class="justify-content-end align-items-center d-flex gap-2">'
      + '      <a class="cv-tile job-attachment-link" href="' + downloadUrl + '" rel="noopener" target="_blank" download="' + name + '" data-interception="off" aria-label="Download ' + name + '">'
      + '        <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">'
      + '          <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"></path>'
      + '        </svg>'
      + '      </a>'
      + '      <button type="button" class="cv-selected-clear job-attachment-delete" data-attachment-delete="1" data-attachment-id="' + id + '" data-file-url="' + serverRelativeUrl + '" aria-label="Remove attachment">'
      + '        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">'
      + '          <path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" stroke-width="1.5"></path>'
      + '          <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>'
      + '        </svg>'
      + '      </button>'
      + '    </div>'
      + '  </div>'
      + '</div>';
  }

  // Styled confirmation dialog matching the EvaluationScoreForm popup design.
  function showConfirmDialog(fileName) {
    return new Promise(function (resolve) {
      var overlay = document.createElement("div");
      overlay.style.cssText = "position:fixed;inset:0;background:rgba(0,0,0,0.4);z-index:10000;display:flex;justify-content:center;align-items:center;padding:16px;";

      var dialog = document.createElement("div");
      dialog.style.cssText = "width:480px;max-width:95vw;background:#fff;border-radius:20px;overflow:hidden;box-shadow:0 8px 32px rgba(0,0,0,0.18);";

      // Close row
      var closeRow = document.createElement("div");
      closeRow.style.cssText = "display:flex;justify-content:flex-end;padding:12px 12px 0 12px;";
      var closeBtn = document.createElement("button");
      closeBtn.type = "button";
      closeBtn.innerHTML = "&times;";
      closeBtn.style.cssText = "background:rgba(229,235,240,1);border-radius:999px;height:28px;width:28px;border:none;cursor:pointer;color:rgba(0,47,112,1);font-size:18px;line-height:28px;display:flex;align-items:center;justify-content:center;";
      closeBtn.setAttribute("aria-label", "Close");
      closeBtn.addEventListener("click", function () { document.body.removeChild(overlay); resolve(false); });
      closeRow.appendChild(closeBtn);

      // Body
      var body = document.createElement("div");
      body.style.cssText = "text-align:center;padding:12px 28px 28px 28px;";

      // Trash / warning icon (matches evalscoreform circle style but red)
      var iconWrap = document.createElement("div");
      iconWrap.innerHTML = '<svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">'
        + '<g opacity="0.15"><rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#E53935" stroke-width="2"/></g>'
        + '<g opacity="0.08"><rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#E53935" stroke-width="2"/></g>'
        + '<line x1="31" y1="34" x2="55" y2="34" stroke="#E53935" stroke-width="2" stroke-linecap="round"/>'
        + '<path d="M37 34v-3a1 1 0 011-1h10a1 1 0 011 1v3" stroke="#E53935" stroke-width="2" stroke-linecap="round"/>'
        + '<path d="M34 34l1.5 22h15L52 34" stroke="#E53935" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>'
        + '<line x1="43" y1="39" x2="43" y2="51" stroke="#E53935" stroke-width="2" stroke-linecap="round"/>'
        + '<line x1="38.5" y1="39" x2="39.5" y2="51" stroke="#E53935" stroke-width="2" stroke-linecap="round"/>'
        + '<line x1="47.5" y1="39" x2="46.5" y2="51" stroke="#E53935" stroke-width="2" stroke-linecap="round"/>'
        + '</svg>';

      var title = document.createElement("div");
      title.style.cssText = "margin-top:8px;font-size:20px;font-weight:700;color:#002F70;";
      title.textContent = "Remove Attachment?";

      var msg = document.createElement("p");
      msg.style.cssText = "margin:6px 0 0 0;font-size:14px;color:#1A4775;font-weight:400;line-height:1.6;";
      msg.innerHTML = 'Remove <strong>' + fileName.replace(/</g, '&lt;').replace(/>/g, '&gt;') + '</strong> from this job?<br><span style="font-size:12px;color:#7A8DA6;"></span>';

      var actions = document.createElement("div");
      actions.style.cssText = "margin-top:20px;display:flex;gap:10px;justify-content:center;flex-wrap:wrap;";

      var cancelBtn = document.createElement("button");
      cancelBtn.type = "button";
      cancelBtn.textContent = "Cancel";
      cancelBtn.style.cssText = "height:36px;padding:0 22px;border-radius:999px;border:1px solid #002F70;background:#fff;cursor:pointer;color:#002F70;font-size:13px;font-weight:600;";
      cancelBtn.addEventListener("click", function () { document.body.removeChild(overlay); resolve(false); });

      var removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.textContent = "Remove";
      removeBtn.style.cssText = "height:36px;padding:0 22px;border-radius:999px;border:1px solid #C62828;background:#C62828;cursor:pointer;color:#fff;font-size:13px;font-weight:600;";
      removeBtn.addEventListener("click", function () { document.body.removeChild(overlay); resolve(true); });

      actions.appendChild(cancelBtn);
      actions.appendChild(removeBtn);
      body.appendChild(iconWrap);
      body.appendChild(title);
      body.appendChild(msg);
      body.appendChild(actions);
      dialog.appendChild(closeRow);
      dialog.appendChild(body);
      overlay.appendChild(dialog);
      document.body.appendChild(overlay);
    });
  }

  // Resolve the ManageCareer web absolute URL so REST calls target the correct subsite.
  function getManageCareerWebUrl() {
    try {
      if (_spPageContextInfo && _spPageContextInfo.webAbsoluteUrl)
        return String(_spPageContextInfo.webAbsoluteUrl).replace(/\/$/, "");
    } catch (e) {}
    try {
      var ctx = window._spPageContextInfo;
      if (ctx && ctx.webAbsoluteUrl) return String(ctx.webAbsoluteUrl).replace(/\/$/, "");
    } catch (e) {}
    return String(window.location.origin).replace(/\/$/, "");
  }

  // Fetch a fresh request digest from the ManageCareer web.
  async function getDigest(webUrl) {
    var digestEl = document.getElementById("__REQUESTDIGEST");
    var digest = (digestEl && digestEl.value) ||
      (typeof context !== "undefined" && context && context.pageContext &&
        context.pageContext.legacyPageContext &&
        context.pageContext.legacyPageContext.formDigestValue) || null;
    if (digest) return digest;
    var res = await fetch(webUrl + "/_api/contextinfo", {
      method: "POST",
      headers: { "Accept": "application/json;odata=nometadata" }
    });
    if (!res.ok) throw new Error("contextinfo failed: " + res.status);
    var json = await res.json();
    return json.FormDigestValue || null;
  }

  // Retrieve field internal name mappings for a list.
  async function getFieldMap(webUrl, listTitle, digest) {
    try {
      var url = webUrl + "/_api/web/lists/getbytitle('" +
        listTitle.replace(/'/g, "''") + "')/fields?$select=InternalName,Title&$top=500";
      var res = await fetch(url, {
        headers: { "Accept": "application/json;odata=nometadata", "X-RequestDigest": digest }
      });
      if (!res.ok) return {};
      var json = await res.json();
      var map = {};
      (json.value || []).forEach(function (f) { map[f.Title] = f.InternalName; map[f.InternalName] = f.InternalName; });
      return map;
    } catch (e) { return {}; }
  }

  function delay(ms) {
    return new Promise(function (resolve) { setTimeout(resolve, ms); });
  }

  async function fetchJsonWithRetry(url, options, retries) {
    var maxRetries = Number.isFinite(retries) ? retries : 3;
    var attempt = 0;
    var backoff = 500;

    while (attempt <= maxRetries) {
      try {
        var res = await fetch(url, options || {});
        if (res.ok) return await res.json();

        var transient = [408, 429, 500, 502, 503, 504].indexOf(res.status) !== -1;
        if (!transient || attempt === maxRetries) {
          throw new Error("HTTP " + res.status + " for " + url);
        }
      } catch (err) {
        if (attempt === maxRetries) throw err;
      }

      await delay(backoff);
      backoff = Math.min(backoff * 2, 3000);
      attempt++;
    }

    throw new Error("Retry failed for " + url);
  }

  async function hydrateAttachmentListFromLookup() {
    if (window.__gidAttachmentsHydrated || window.__gidHydrateInFlight) return;
    window.__gidHydrateInFlight = true;

    try {
      var listEl = document.querySelector(".job-attachment-list");
      if (!listEl) {
        console.log("[GID] hydrate: attachment list container not found yet (waiting for render)");
        return;
      }

      var hasRows = !!listEl.querySelector(".existing-attachment-item, .job-attachment-item");
      if (hasRows) {
        window.__gidAttachmentsHydrated = true;
        console.log("[GID] hydrate: rows already present, skipping fetch");
        return;
      }

      var urlParams = new URLSearchParams(window.location.search || "");
      var jobId = parseInt(
        urlParams.get("JobId") || urlParams.get("JobID") || urlParams.get("jobId") || "0", 10
      );
      if (!jobId) {
        console.log("[GID] hydrate: jobId not found in URL");
        return;
      }

      var webUrl = getManageCareerWebUrl();
      var digest = await getDigest(webUrl);
      if (!digest) {
        console.warn("[GID] hydrate: request digest not available");
        return;
      }

      var vacancyUrl = webUrl + "/_api/web/lists/getbytitle('Vacancies')/items(" + jobId + ")?$select=JobAttachmentsId,JobAttachments/Id&$expand=JobAttachments";
      var vacancyData = await fetchJsonWithRetry(vacancyUrl, {
        headers: { "Accept": "application/json;odata=nometadata", "X-RequestDigest": digest }
      }, 4);
      var rawIds = vacancyData.JobAttachmentsId;
      if (rawIds && typeof rawIds === "object" && Array.isArray(rawIds.results)) {
        rawIds = rawIds.results;
      }

      // Some payloads only return expanded lookup object(s): JobAttachments/Id.
      if (!rawIds && vacancyData.JobAttachments) {
        if (Array.isArray(vacancyData.JobAttachments)) {
          rawIds = vacancyData.JobAttachments
            .map(function (v) { return v && v.Id; })
            .filter(function (v) { return v != null; });
        } else if (typeof vacancyData.JobAttachments === "object") {
          rawIds = vacancyData.JobAttachments.Id;
        }
      }

      var ids = [];
      if (Array.isArray(rawIds)) {
        ids = rawIds.map(function (id) { return Number(id); }).filter(function (idVal) { return Number.isFinite(idVal) && idVal > 0; });
      } else if (rawIds) {
        var one = Number(rawIds);
        if (Number.isFinite(one) && one > 0) ids = [one];
      }
      if (!ids.length) {
        console.log("[GID] hydrate: no JobAttachments lookup ids found");
        return;
      }

      var files = [];
      for (var i = 0; i < ids.length; i++) {
        var fileId = ids[i];
        try {
          var fileUrl = webUrl + "/_api/web/lists/getbytitle('Job Description Attachments')/items(" + fileId + ")/File?$select=ServerRelativeUrl,Name,Length,ListItemAllFields/Id&$expand=ListItemAllFields";
          var fileData = await fetchJsonWithRetry(fileUrl, {
            headers: { "Accept": "application/json;odata=nometadata", "X-RequestDigest": digest }
          }, 4);
          files.push({
            id: (fileData.ListItemAllFields && fileData.ListItemAllFields.Id) || fileId,
            name: fileData.Name || ("Attachment " + fileId),
            serverRelativeUrl: fileData.ServerRelativeUrl || "",
            downloadUrl: toAbsoluteUrl(fileData.ServerRelativeUrl || ""),
            size: Number(fileData.Length) || 0,
            sizeFormatted: formatBytes(fileData.Length)
          });
        } catch (e) {}
      }

      if (!files.length) {
        console.log("[GID] hydrate: lookup ids found but no files resolved");
        return;
      }

      var emptyEl = listEl.querySelector(".job-attachment-empty");
      files.forEach(function (file) {
        if (emptyEl) {
          emptyEl.insertAdjacentHTML("beforebegin", attachmentRowHtml(file));
        } else {
          listEl.insertAdjacentHTML("beforeend", attachmentRowHtml(file));
        }
      });

      if (emptyEl) emptyEl.style.display = "none";
      window.__gidAttachmentsHydrated = true;

      if (window.__gidHydrateObserver) {
        try { window.__gidHydrateObserver.disconnect(); } catch (e) {}
        window.__gidHydrateObserver = null;
      }
    } catch (e) {
      console.warn("[GID] Failed to hydrate JobAttachments list:", e);
    } finally {
      window.__gidHydrateInFlight = false;
    }
  }

  function observeAttachmentContainerAndHydrate() {
    try {
      if (window.__gidHydrateObserverAttached) return;
      window.__gidHydrateObserverAttached = true;

      var observer = new MutationObserver(function () {
        var listEl = document.querySelector(".job-attachment-list");
        if (!listEl) return;
        hydrateAttachmentListFromLookup();
      });

      window.__gidHydrateObserver = observer;

      observer.observe(document.body, { childList: true, subtree: true });

      // Safety timeout to avoid keeping observer forever.
      setTimeout(function () {
        if (window.__gidAttachmentsHydrated) return;
        try { observer.disconnect(); } catch (e) {}
      }, 30000);
    } catch (e) {
      console.warn("[GID] Could not attach hydration observer:", e);
    }
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", function () {
      observeAttachmentContainerAndHydrate();
      hydrateAttachmentListFromLookup();
    });
  } else {
    observeAttachmentContainerAndHydrate();
    hydrateAttachmentListFromLookup();
  }

  if (!window.__gidDeleteHandlerAttached) {
    window.__gidDeleteHandlerAttached = true;
    document.addEventListener("click", async function (ev) {

    var btn = ev.target.closest('[data-attachment-delete="1"]');
    if (!btn) return;

    ev.preventDefault();
    ev.stopPropagation();

    var serverRelative = btn.getAttribute("data-file-url");
    var attachmentId   = btn.getAttribute("data-attachment-id");
    if (!serverRelative) return;

    // Resolve file name from DOM or URL
    var row = btn.closest(".existing-attachment-item, .job-attachment-item");
    var fileName = "";
    if (row) {
      var nameEl = row.querySelector(".cv-filename, .job-attachment-name");
      if (nameEl) fileName = String(nameEl.textContent || "").trim();
    }
    if (!fileName) {
      var parts = serverRelative.split("/");
      fileName = parts[parts.length - 1] || "Attachment";
    }

    var confirmed = await showConfirmDialog(fileName);
    if (!confirmed) return;

    try {
      btn.disabled = true;

      var webUrl = getManageCareerWebUrl();
      var digest = await getDigest(webUrl);
      if (!digest) throw new Error("Request digest missing");

      // Get JobId from URL
      var urlParams = new URLSearchParams(window.location.search);
      var jobId = parseInt(
        urlParams.get("JobId") || urlParams.get("JobID") || urlParams.get("jobId") || "0", 10
      );
      if (!jobId) throw new Error("Job ID not found in URL");

      // ── Step 1: Fetch current JobAttachments IDs from Vacancies ──
      var vacancyUrl = webUrl +
        "/_api/web/lists/getbytitle('Vacancies')/items(" + jobId +
        ")?$select=JobAttachmentsId";
      var vacancyRes = await fetch(vacancyUrl, {
        headers: { "Accept": "application/json;odata=nometadata", "X-RequestDigest": digest }
      });
      if (!vacancyRes.ok) throw new Error("Could not fetch Vacancies item: " + vacancyRes.status);
      var vacancyData = await vacancyRes.json();

      var currentIds = [];
      var rawIds = vacancyData.JobAttachmentsId;
      // Handle both flat array (odata=nometadata) and results wrapper (odata=verbose)
      if (rawIds && typeof rawIds === 'object' && Array.isArray(rawIds.results)) {
        rawIds = rawIds.results;
      }
      if (Array.isArray(rawIds)) {
        currentIds = rawIds.map(function (id) { return Number(id); }).filter(function (idVal) { return Number.isFinite(idVal) && idVal > 0; });
      } else if (rawIds) {
        var singleId = Number(rawIds);
        if (Number.isFinite(singleId) && singleId > 0) currentIds = [singleId];
      }
      console.log("[GID] Current JobAttachmentsId:", currentIds);

      var removeId = attachmentId ? Number(attachmentId) : null;
      var newIds   = (removeId && Number.isFinite(removeId))
        ? currentIds.filter(function (id) { return id !== removeId; })
        : currentIds;
      console.log("[GID] Unlinking attachment", { removeId: removeId, before: currentIds, after: newIds });

      // ── Step 2: Unlink the attachment ──
      // Resolve the true internal field name for "JobAttachments" from the Vacancies list.
      var vacFieldMap = await getFieldMap(webUrl, "Vacancies", digest);
      var attachFieldName = vacFieldMap["JobAttachments"] || vacFieldMap["Job Attachments"] || "JobAttachments";
      console.log("[GID] Attachment field internal name:", attachFieldName);

      var unlinked = false;

      // Attempt 1: validateUpdateListItem with standard lookup "id;#" format.
      // Empty string clears the field; "44;#" sets a single lookup; "44;#;45;#" sets multiple.
      try {
        var valUrl = webUrl + "/_api/web/lists/getbytitle('Vacancies')/items(" + jobId + ")/validateUpdateListItem";
        var fieldVal = newIds.map(function (id) { return id + ";#"; }).join(";");
        console.log("[GID] validateUpdateListItem payload:", { FieldName: attachFieldName, FieldValue: fieldVal });
        var valRes = await fetch(valUrl, {
          method: "POST",
          headers: {
            "Accept": "application/json;odata=nometadata",
            "Content-Type": "application/json;odata=nometadata",
            "X-RequestDigest": digest
          },
          body: JSON.stringify({
            "formValues": [{ "FieldName": attachFieldName, "FieldValue": fieldVal }],
            "bNewDocumentUpdate": false
          })
        });
        if (valRes.ok) {
          var valResult = await valRes.json();
          var valErrors = (valResult.value || []).filter(function (r) { return r.HasException; });
          if (valErrors.length === 0) {
            unlinked = true;
            console.log("[GID] Unlinked via validateUpdateListItem.");
          } else {
            console.warn("[GID] validateUpdateListItem field error:", JSON.stringify(valErrors[0]));
          }
        } else {
          var valErrText = ""; try { valErrText = await valRes.text(); } catch (e) {}
          console.warn("[GID] validateUpdateListItem HTTP", valRes.status, valErrText);
        }
      } catch (e) { console.warn("[GID] validateUpdateListItem exception:", e); }

      // Attempt 2: MERGE — treats the field as a single-value lookup (null to clear, id to set).
      // This handles cases where the field is not truly multi-value.
      if (!unlinked) {
        console.log("[GID] Falling back to MERGE (single-value lookup)...");
        var mergeIdValue = newIds.length > 0 ? newIds[0] : null;
        var mergeBody = {}; mergeBody[attachFieldName + "Id"] = mergeIdValue;
        var mergeRes = await fetch(
          webUrl + "/_api/web/lists/getbytitle('Vacancies')/items(" + jobId + ")",
          {
            method: "POST",
            headers: {
              "Accept": "application/json;odata=nometadata",
              "Content-Type": "application/json;odata=nometadata",
              "IF-MATCH": "*",
              "X-HTTP-Method": "MERGE",
              "X-RequestDigest": digest
            },
            body: JSON.stringify(mergeBody)
          }
        );
        if (mergeRes.ok || mergeRes.status === 204) {
          unlinked = true;
          console.log("[GID] Unlinked via MERGE.");
        } else {
          var mergeErrText = ""; try { mergeErrText = await mergeRes.text(); } catch (e) {}
          throw new Error("Could not unlink attachment (" + mergeRes.status + "): " + mergeErrText);
        }
      }

      console.log("[GID] Attachment unlinked successfully — file preserved in document library.");

      // ── Step 3: Write audit log entry to Jobs Logs ──
      try {
        var userName = "Unknown";
        var userEmail = "";
        try {
          var _user = (typeof context !== "undefined" && context && context.pageContext && context.pageContext.user) || null;
          if (_user) {
            userName = _user.displayName || _user.email || _user.loginName || "Unknown";
            userEmail = _user.email || "";
          }
        } catch (e) {}

        var fieldMap = await getFieldMap(webUrl, "Jobs Logs", digest);

        // Resolve internal field names (title key => internal name fallback)
        function fn(title, fallback) {
          return fieldMap[title] || fieldMap[fallback || title] || fallback || title;
        }

        var titleField       = fn("Title");
        var jobIdField       = fieldMap["JobID"] || fieldMap["Job ID"] || "JobID";
        var changedField     = fn("ChangedField", "ChangedField");
        var changedValueFld  = fn("ChangedValue", "ChangedValue");
        var logsField        = fn("Logs", "Logs");
        var updatedByField   = fn("UpdatedBy", "UpdatedBy");
        var emailField       = fn("Email", "Email");
        var statusField      = fn("Status", "Status");

        var logsData = JSON.stringify({
          changedField: "JobAttachments",
          eventType: "AttachmentRemoved",
          updatedBy: userName,
          userEmail: userEmail,
          fileName: fileName,
          fileUrl: String(window.location.origin) + serverRelative,
          serverRelativeUrl: serverRelative,
          attachmentId: removeId,
          oldAttachmentIds: currentIds,
          newAttachmentIds: newIds,
          timestamp: new Date().toISOString(),
          listName: "Vacancies",
          note: "File kept in document library; only the lookup reference was removed."
        });

        var logRecord = {};
        logRecord[titleField]      = "Job " + jobId + " - Document Removed";
        logRecord[jobIdField]      = String(jobId);
        logRecord[changedField]    = "Document Removed";
        logRecord[changedValueFld] = fileName;
        logRecord[logsField]       = logsData;
        logRecord[updatedByField]  = String(userName);
        if (userEmail) { logRecord[emailField] = String(userEmail); }
        logRecord[statusField]     = "DocumentRemoved";

        var logUrl = webUrl + "/_api/web/lists/getbytitle('Jobs Logs')/items";
        var logRes = await fetch(logUrl, {
          method: "POST",
          headers: {
            "Accept": "application/json;odata=nometadata",
            "Content-Type": "application/json;odata=nometadata",
            "X-RequestDigest": digest
          },
          body: JSON.stringify(logRecord)
        });
        if (!logRes.ok) {
          console.warn("[GID] Jobs Logs entry failed:", logRes.status, await logRes.text());
        } else {
          console.log("[GID] Jobs Logs entry created for Job " + jobId + " - Document Removed: " + fileName);
        }
      } catch (logErr) {
        // Logging failure must not block the UI update
        console.warn("[GID] Could not write to Jobs Logs:", logErr);
      }

      // ── Step 4: Remove DOM row (file is kept in the library for log history) ──
      if (row) row.remove();

    } catch (err) {
      alert(err.message || err);
      btn.disabled = false;
    }

    }, true);
  }

})();
Custom JS code (has access to context, item, isArabic variables)
Social Features
Enable Likes

Enable Comments

Filter/Sorting Features
Enable Order By Field

No
Order By Field

Order Direction

Descending (Z → A)
Visibility
Show in mobile and email view

On
