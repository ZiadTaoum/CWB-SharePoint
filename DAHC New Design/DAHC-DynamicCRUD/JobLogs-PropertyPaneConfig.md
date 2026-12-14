DAHCNetwaysDynamicListing
Dynamic Listing WebPart Settings
Section config
Custom Webpart Header?

On
Header HTML Template
<div class="section-title w-100" style="margin-top:0px !important">
    <div class="main-title">
        <h1 class="hide-ar">Job History</h1>
        <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
    </div>
    <div class="events-header case-logs-header d-flex justify-content-between w-100 align-items-start">
        <p class="hide-ar">Check all what you need to know!</p>

    </div>
</div>
Data Source
Site Root (leave empty for default 'https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth')
/English/admin/ManageCareer
Items From One List?

Yes
Choose List

Jobs Logs
It is Photo Library?

No
It is Document Library?

No
Select View

Number of items to display
Enter how many items you want to show (e.g. 3)
Templates & Styling
Row HTML Template
<div class="case-history-container">
  <div class="case-history-timeline">{{items}}</div>
</div>
Item HTML Template
<div class="case-history-item" data-status="{{Status}}">
  <div class="history-timeline-marker">
    <div class="history-icon-circle" data-status="{{Status}}">
      <!-- Comment Icon (shown for Comments status) -->
      <svg class="history-icon history-icon-comment" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z" stroke="currentColor" stroke-width="2"
          stroke-linecap="round" stroke-linejoin="round" />
      </svg>
      <!-- Document Icon (shown for DocumentUploaded status) -->
      <svg class="history-icon history-icon-document" width="20" height="20" viewBox="0 0 20 20" fill="none"
        xmlns="http://www.w3.org/2000/svg">
        <path d="M11.0283 16.8767L17.5 10.25" stroke="white" stroke-width="1.66667" stroke-linecap="round"
          stroke-linejoin="round" />
        <path
          d="M13.3333 5.00059L6.3216 12.1556C6.00915 12.4681 5.83362 12.892 5.83362 13.3339C5.83362 13.7759 6.00915 14.1997 6.3216 14.5123C6.63415 14.8247 7.05799 15.0002 7.49994 15.0002C7.94188 15.0002 8.36572 14.8247 8.67827 14.5123L15.6899 7.35726C16.3148 6.73216 16.6659 5.88447 16.6659 5.00059C16.6659 4.11671 16.3148 3.26902 15.6899 2.64392C15.0648 2.01902 14.2171 1.66797 13.3333 1.66797C12.4494 1.66797 11.6017 2.01902 10.9766 2.64392L3.9641 9.79809C3.02634 10.7359 2.49951 12.0077 2.49951 13.3339C2.49951 14.6601 3.02634 15.932 3.9641 16.8698C4.90186 17.8075 6.17374 18.3343 7.49994 18.3343C8.82613 18.3343 10.098 17.8075 11.0358 16.8698"
          stroke="white" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round" />
      </svg>

      <!-- Check Icon (shown for Created, Edited, Deleted statuses) -->
      <svg class="history-icon history-icon-check" width="20" height="20" viewBox="0 0 20 20" fill="none"
        xmlns="http://www.w3.org/2000/svg">
        <g clip-path="url(#clip0_2602_30915)">
          <path
            d="M9.99984 18.3346C14.6022 18.3346 18.3332 14.6037 18.3332 10.0013C18.3332 5.39893 14.6022 1.66797 9.99984 1.66797C5.39746 1.66797 1.6665 5.39893 1.6665 10.0013C1.6665 14.6037 5.39746 18.3346 9.99984 18.3346Z"
            stroke="white" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M7.5 9.9987L9.16667 11.6654L12.5 8.33203" stroke="white" stroke-width="1.66667"
            stroke-linecap="round" stroke-linejoin="round" />
        </g>
        <defs>
          <clipPath id="clip0_2602_30915">
            <rect width="20" height="20" fill="white" />
          </clipPath>
        </defs>
      </svg>

    </div>
    <div class="history-timeline-line"></div>
  </div>
  <div class="history-content">
    <div class="history-title">{{ChangedField}}</div>
    <div class="history-value" data-changed-field="{{ChangedField}}">

      <!-- Document Attachments (populated by webpart like GenericItemsDetails) -->
      {{#if Attachments}}
      <div class="history-documents-list">
        {{#each Attachments}}
        <div class="history-document-item">
          <div class="history-document-icon-wrapper">
            <svg width="25" height="30" viewBox="0 0 25 30" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path
                d="M16.3335 1.45703V3.58203C16.3335 5.5852 16.3335 6.58678 16.9568 7.2087C17.5773 7.83203 18.5789 7.83203 20.5835 7.83203H22.7085"
                stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
              <path
                d="M6.41667 13.5H17.75M6.41667 17.75H17.75M6.41667 22H12.3242M0.75 20.5833V9.25C0.75 5.24367 0.75 3.23908 1.99525 1.99525C3.23908 0.75 5.24367 0.75 9.25 0.75H15.1603C15.7383 0.75 16.0287 0.75 16.2894 0.857667C16.5487 0.965333 16.7541 1.16933 17.1635 1.58017L22.5865 7.00317C22.9973 7.414 23.2013 7.618 23.309 7.87867C23.4167 8.13792 23.4167 8.42833 23.4167 9.00633V20.5833C23.4167 24.5897 23.4167 26.5943 22.1714 27.8381C20.9276 29.0833 18.923 29.0833 14.9167 29.0833H9.25C5.24367 29.0833 3.23908 29.0833 1.99525 27.8381C0.75 26.5943 0.75 24.5897 0.75 20.5833Z"
                stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
            </svg>
          </div>
          <div class="document-name-size">
            <span class="history-document-name">{{name}}</span>
            {{#if sizeFormatted}}
            <span class="history-document-size">{{sizeFormatted}}</span>
            {{/if}}
          </div>
          <a href="{{url}}" target="_blank" class="history-document-download" title="Download {{name}}"
            download="{{name}}" aria-label="Download {{name}}">
            <span class="history-document-download-text">Download</span>
            <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path
                d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z"
                fill="white" />
            </svg>
          </a>
        </div>
        {{/each}}
      </div>
      {{/if}}

      <!-- ChangedValue text (only once, after attachments) -->
      <div class="history-value-text">{{ChangedValue}}</div>
    </div>
    <div class="history-meta">
      <span class="history-user">
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M7.99984 8.66667C9.84079 8.66667 11.3332 7.17428 11.3332 5.33333C11.3332 3.49238 9.84079 2 7.99984 2C6.15889 2 4.6665 3.49238 4.6665 5.33333C4.6665 7.17428 6.15889 8.66667 7.99984 8.66667Z"
            stroke="#8099B2" stroke-width="1.33333" stroke-linecap="round" stroke-linejoin="round" />
          <path
            d="M13.3332 14.0013C13.3332 12.5868 12.7713 11.2303 11.7711 10.2301C10.7709 9.22987 9.41433 8.66797 7.99984 8.66797C6.58535 8.66797 5.2288 9.22987 4.2286 10.2301C3.22841 11.2303 2.6665 12.5868 2.6665 14.0013"
            stroke="#8099B2" stroke-width="1.33333" stroke-linecap="round" stroke-linejoin="round" />
        </svg>
        {{UpdatedBy}}
      </span>
      <span class="history-separator">
        <svg width="4" height="4" viewBox="0 0 4 4" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M0 2C0 0.895431 0.895431 0 2 0C3.10457 0 4 0.895431 4 2C4 3.10457 3.10457 4 2 4C0.895431 4 0 3.10457 0 2Z"
            fill="#8099B2" />
        </svg>
      </span>
      <span class="history-date">
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
          <g clip-path="url(#clip0_2602_31076)">
            <path
              d="M8.00016 14.6654C11.6821 14.6654 14.6668 11.6806 14.6668 7.9987C14.6668 4.3168 11.6821 1.33203 8.00016 1.33203C4.31826 1.33203 1.3335 4.3168 1.3335 7.9987C1.3335 11.6806 4.31826 14.6654 8.00016 14.6654Z"
              stroke="#8099B2" stroke-width="1.33333" stroke-linecap="round" stroke-linejoin="round" />
            <path d="M8 4V8L10.6667 9.33333" stroke="#8099B2" stroke-width="1.33333" stroke-linecap="round"
              stroke-linejoin="round" />
          </g>
          <defs>
            <clipPath id="clip0_2602_31076">
              <rect width="16" height="16" fill="white" />
            </clipPath>
          </defs>
        </svg>
        {{Created_full}}
      </span>
    </div>
  </div>
</div>
Condition Item HTML Template
No Items HTML
HTML to display when no items are found
Default Text for Empty Fields
Use Lookup Fields in Template?

Yes

JobAttachments
is the template use external links?

No
Custom CSS
.case-history-container{
padding: 20px 0 !important;
}
@media (max-width: 390px) {
    .history-content .history-value {
        padding-inline-start: 0px !important;
    }
}

.history-subchange {
    display: flex !important;
    gap: 10px;
}
.history-subchange-field{
    white-space: nowrap;
}
.history-richtext-content.history-richtext-content-grouped{
    margin-top: 0 !important;
}
.history-richtext-content.history-richtext-content-grouped > div > p {
    line-height: 20px !important;
    margin-top: 0 !important;
} 
.history-subchange-value {
    font-weight: 500;
}

.history-subchanges {
    background: none !important;
    border: none !important;
    line-height: 20px !important;
}

.case-header-info div {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
}

.history-header-info {
    color: #6685A3;
    font-size: 16px;
    font-weight: 400;
    line-height: 24px;
}

.history-data {
    color: #002F70;
    font-size: 16px;
    font-weight: 500;
    line-height: 24px;
}

.case-history-container {
    margin: 0 auto;
    padding: 20px;
}

.case-history-item.case-history-animate[data-status="Comments"] .history-value>span>div>p,
.case-history-item.case-history-animate[data-status="Edited"] .history-value>span>div {
    color: #4D7094;
    font-size: 16px;
    font-weight: 400;
    line-height: 24px;
}

.case-history-item.case-history-animate[data-status="Created"] .history-value>span>div,
.status-badge[data-status="created"] {
    padding: 12px 12px;
    width: max-content;
    border: 0.5px solid var(--Secondary-Blue, rgba(50, 175, 252, 1));
    background: rgba(50, 175, 252, 0.35);
    border-radius: 42px;
    color: rgba(59, 79, 99, 1);
    font-weight: 400;
    font-size: 16px;
    line-height: 14px;
}

.case-history-item.case-history-animate[data-status="Closed"] .history-value>span>div {
    padding: 12px 12px;
    width: max-content;
    background: rgba(255, 233, 232, 1);
    border-radius: 42px;
    border: 1px solid rgba(255, 165, 161, 1);
    color: rgba(59, 79, 99, 1);
    font-weight: 400;
    font-size: 16px;
    line-height: 14px;
}

.status-badge {
    display: inline-block;
    padding: 4px 12px;
    transition: all 0.2s ease;
    color: #3B4F63;
    font-size: 16px;
    line-height: 20px;
    font-weight: 400;
    border-radius: 42px;
}

.status-badge[data-status="in-progress"],
.status-badge[data-status="pending-with-technical"],
.status-badge[data-status="pending-with-business"] {
    background: rgba(244, 205, 30, 0.15);
    border: 1px solid rgba(246, 171, 39, 1);
}

.status-badge[data-status="closed"] {
    background: rgba(255, 233, 232, 1);
    border: 1px solid rgba(255, 165, 161, 1);
}

.status-badge[data-status="open"] {
    background: rgba(50, 175, 252, 0.35);
    border: 1px solid rgba(50, 175, 252, 1);
}

/* Header Styling - Only applies to elements with BOTH classes */
.events-header.case-logs-header {
    display: flex;
    flex-direction: column;
}

/* Case Header Info Styling */
.case-header-info {
    font-size: 14px;
}

.case-header-info>div {
    white-space: nowrap;
}

/* Status Badge Styling */


/* Responsive: stack case header info on mobile */
@media (max-width: 597px) {
    .history-document-name {
        width: 140px !important;
        word-break: unset !important;
        overflow-wrap: unset !important;
        overflow: hidden !important;
    }

    .history-document-download span {
        display: none !important;
    }

    .history-document-download svg {
        color: rgb(0 47 112) !important;
    }

    .case-header-info {
        flex-direction: column;
        gap: 1px !important;
        align-items: flex-start !important;
        margin-bottom: 10px;
    }

    .history-document-download {
        background: transparent !important;
    }

    .history-user,
    .history-date {
        font-size: 13px !important;
    }

    .history-title {
        font-size: 14px;
    }

    .case-history-item.case-history-animate[data-status="Comments"] .history-value>span>div>p,
    .case-history-item.case-history-animate[data-status="Edited"] .history-value>span>div {
        font-size: 15px;
    }

    .case-history-item.case-history-animate[data-status="Created"] .history-value>span>div {
        width: auto;
        font-size: 14px;
        line-height: 21px;
        text-align: center;
    }
}

@media (max-width: 768px) {
    .case-header-info {
        flex-direction: column;
        gap: 1px !important;
        align-items: flex-start !important;
    }

}

/* Timeline Container */
.case-history-timeline {
    position: relative;
    padding-left: 60px;
    /* Space for timeline and icons */
}

/* History Item */
.case-history-item {
    position: relative;
    display: flex;
    margin-bottom: 24px;
    background: white;
    border-radius: 14px;
    border: 0.8px solid #E5EBF0;
    padding: 20px;
    padding-left: 0;
}

/* Timeline Marker (Circle + Line) */
.history-timeline-marker {
    position: absolute;
    left: -60px;
    top: 0;
    bottom: 0;
    width: 40px;
    display: flex;
    flex-direction: column;
    align-items: center;
}

/* Timeline Vertical Line */
.history-timeline-line {
    position: absolute;
    left: 50%;
    top: 50px;
    /* Start below the circle with gap */
    bottom: 0px;
    /* Extend to next card */
    width: 2px;
    background: #CCD6E0;
    transform: translateX(-50%);
    z-index: 0;
}

/* Hide line on last item */
.case-history-item:last-child .history-timeline-line {
    display: none;
}

/* Adjust line end to not touch next circle */
.case-history-item:not(:last-child) .history-timeline-line {
    bottom: 0px;
    /* Stop before next circle with gap */
}

/* Icon Circle */
.history-icon-circle {
    position: relative;
    width: 40px;
    height: 40px;
    border-radius: 50%;
    background: #3B82F6;
    display: flex;
    align-items: center;
    justify-content: center;
    z-index: 1;
    flex-shrink: 0;
    box-shadow: 0px 4px 6px -1px rgba(0, 0, 0, 0.2);

}

/* Status-based circle colors */
.history-icon-circle[data-status="Created"] {
    background: #002F70;
    /* Blue */
}

.history-icon-circle[data-status="Edited"] {
    background: #002F70;
    /* Green */
}

.history-icon-circle[data-status="Deleted"] {
    background: #EF4444;
    /* Red */
}

.history-icon-circle[data-status="Comments"] {
    background: #8B5CF6;
    /* Purple */
}

.history-icon-circle[data-status="DocumentUploaded"] {
    background: #FABC4C;
    /* Amber/Orange */
}

/* Icon SVG - Base styles */
.history-icon {
    width: 20px;
    height: 20px;
    color: white;
    stroke: white;
    fill: none;
    position: absolute;
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
}

.history-icon path,
.history-icon polyline {
    stroke: white;
    stroke-width: 2;
    stroke-linecap: round;
    stroke-linejoin: round;
}

/* Show comment icon only for Comments status */
.history-icon-circle[data-status="Comments"] .history-icon-comment {
    display: block;
}

.history-icon-circle[data-status="Comments"] .history-icon-check,
.history-icon-circle[data-status="Comments"] .history-icon-document {
    display: none;
}

/* Show document icon only for DocumentUploaded status */
.history-icon-circle[data-status="DocumentUploaded"] .history-icon-document {
    display: block;
}

.history-icon-circle[data-status="DocumentUploaded"] .history-icon-check,
.history-icon-circle[data-status="DocumentUploaded"] .history-icon-comment {
    display: none;
}

/* Show checkmark icon for Created, Edited, Deleted */
.history-icon-circle[data-status="Created"] .history-icon-comment,
.history-icon-circle[data-status="Edited"] .history-icon-comment,
.history-icon-circle[data-status="Deleted"] .history-icon-comment,
.history-icon-circle[data-status="Created"] .history-icon-document,
.history-icon-circle[data-status="Edited"] .history-icon-document,
.history-icon-circle[data-status="Deleted"] .history-icon-document {
    display: none;
}

.history-icon-circle[data-status="Created"] .history-icon-check,
.history-icon-circle[data-status="Edited"] .history-icon-check,
.history-icon-circle[data-status="Deleted"] .history-icon-check {
    display: block;
}



/* History Content */
.history-content {
    flex: 1;
    padding-left: 20px;
    width: 100%;
}

/* History Title */
.history-title {
    font-size: 18px;
    font-weight: 600;
    color: #002F70;
    line-height: 27px;
    margin-bottom: 8px;
}

/* History Value */
.history-value {
    font-size: 16px;
    color: #4B5563;
    margin-bottom: 12px;
    padding: 6px 0px;
    border-radius: 6px;
    min-height: 20px;
    line-height: 1.5;
}

/* Photo Image Styling */
.history-photo-image {
    max-width: 100%;
    max-height: 400px;
    height: auto;
    border-radius: 6px;
    box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1);
    display: block;
    margin: 0 auto;
    cursor: pointer;
    transition: transform 0.2s;
}

.history-photo-image:hover {
    transform: scale(1.02);
}

/* Default: show text, hide image if it fails to load */
.history-value-text {
    display: block;
}

/* Hide text value when documents are shown */
.history-value-text.hidden-when-documents-shown {
    display: none;
}

/* History Meta (User and Date) */
.history-meta {
    display: flex;
    align-items: center;
    gap: 8px;
}

.history-user {
    color: #8099B2;
    display: flex;
    align-items: center;
    gap: 8px;
    font-weight: 400;
    font-size: 16px;
    line-height: 24px;
}

.history-separator {
    color: #9CA3AF;
}

.history-date {
    color: #8099B2;
    display: flex;
    align-items: center;
    gap: 8px;
    font-weight: 400;
    font-size: 16px;
    line-height: 24px;
}

/* Document Attachments Styling - Fully CSS Controllable */
.history-documents-list {
    display: flex;
    flex-direction: column;
    gap: 8px;
}

/* Hide documents list by default, show when populated */
.history-documents-list:empty {
    display: none;
}

/* Hide ChangedValue text when documents are shown */
.history-documents-list:not(:empty)~.history-value-text {
    display: none;
}

.history-document-item {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 10px 16px;
    border-radius: 10px;
    border: 1px solid #E5EBF0;
    transition: background-color 0.2s, border-color 0.2s, box-shadow 0.2s;
    position: relative
}

.history-document-item:hover {
    background: #F3F4F6;
    border-color: #D1D5DB;
    box-shadow: 0 1px 3px rgba(0, 0, 0, 0.1);
}

/* Document Icon Container */
.history-document-icon-wrapper {
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    width: 20px;
    height: 20px;
}

.history-document-icon {
    width: 100%;
    height: 100%;
    color: #F59E0B;
    stroke: currentColor;
    fill: none;
}

.history-document-icon path,
.history-document-icon polyline {
    stroke: currentColor;
    stroke-width: 2;
    stroke-linecap: round;
    stroke-linejoin: round;
}

/* Document Name */
.history-document-name {
    flex: 1;
    color: #002F70;
    font-weight: 500;
    font-size: 16px;
    line-height: 24px;
    word-break: break-word;
    overflow-wrap: break-word;
}

/* Document Size */
.history-document-size {
    color: #8099B2;
    font-size: 16px;
    font-weight: 400;
    white-space: nowrap;
    flex-shrink: 0;
    line-height: 24px;
}

/* Download Button */
.history-document-download {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 8px;
    padding: 12px 24px;
    margin: 0;
    background: #002F70;
    height: 44px;
    border: none;
    border-radius: 35px;
    color: #FFFFFF;
    font-size: 14px;
    font-weight: 700;
    cursor: pointer;
    text-decoration: none;
    transition: background-color 0.2s, transform 0.1s, box-shadow 0.2s;
    flex-shrink: 0;
    outline: none;
}

.document-name-size {
    width: 100%;
    display: flex;
    flex-direction: column;
    justify-content: start;

}

.history-document-download span {
    font-weight: 700;
}

.history-document-download:hover {
    background: #003A8A;
    box-shadow: 0 4px 8px rgba(0, 47, 112, 0.3);
    transform: translateY(-1px);
}

.history-document-download:active {
    transform: translateY(0);
    box-shadow: 0 1px 2px rgba(0, 47, 112, 0.2);
}

.history-document-download:focus {
    outline: 2px solid #3B82F6;
    outline-offset: 2px;
}

.history-document-download-text {
    color: #FFFFFF;
    white-space: nowrap;
}

.history-document-download svg {
    width: 16px;
    height: 16px;
    display: block;
    flex-shrink: 0;
}

.history-document-download svg path {
    fill: currentColor;
}

/* Empty State */
.history-documents-list:empty::before {
    content: "No documents available";
    color: #9CA3AF;
    font-size: 14px;
    font-style: italic;
    padding: 8px 0;
}

.history-value-text div {
    color: #4D7094 !important;
    max-width: 100%;

}

/* Responsive adjustments for document cards */
@media (max-width: 768px) {
    .history-document-item {
        padding: 8px 10px;
        gap: 8px;
    }

    .history-document-name {
        font-size: 13px;
    }

    .history-document-size {
        font-size: 11px;
    }

    .history-document-download {
        padding: 6px 12px;
        font-size: 13px;
        gap: 6px;
    }

    .history-document-download svg {
        width: 14px;
        height: 14px;
    }

    .case-history-container {
        padding: 12px;
    }

    .case-history-timeline {
        padding-left: 0px;
    }

    .history-timeline-marker {
        left: 20px;
        width: 35px;
        top: 20px;
    }

    .history-timeline-line {
        display: none;
    }

    .case-history-container {
        padding: 20px 0px !important;
    }

    .case-history-item.case-history-animate.fade-up-animate {
        min-height: 167px;
    }

    .case-history-item {
        padding: 20px !important;
    }

    .history-icon-circle {
        width: 40px;
        height: 40px;
    }

    .history-icon {
        width: 20px;
        height: 20px;
    }

    .case-history-item {
        padding: 16px;
        padding-left: 0;
    }

    .history-title {
        font-size: 18px;
        margin: 6px 0px !important;
        padding-inline-start: 45px;
    }

    .history-value {
        font-size: 14px;
        padding-inline-start: 45px !important;
        color: #4D7094;
    }

    .history-meta {
        font-size: 12px;
        flex-direction: row;
        align-items: center;
        gap: 12px;
        border-top: 1px solid #E5EBF0;
        padding-top: 15px;
        flex-wrap: wrap;
    }

    .history-separator {
        display: none;
    }

    .history-content {
        padding-left: 4px;
    }
}
Custom JS
(function() {
  'use strict';
  
  // Function to get Case ID from URL
  function getCaseIDFromUrl() {
    try {
      const urlParams = new URLSearchParams(window.location.search);
      let caseId = urlParams.get('CustomID') || urlParams.get('CaseID');
      
      if (!caseId) {
        // Also check hash
        const hash = window.location.hash.replace(/^#/, '');
        if (hash) {
          const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
          caseId = hashParams.get('CustomID') || hashParams.get('CaseID');
        }
      }
      
      if (caseId) {
        const id = parseInt(caseId, 10);
        if (!isNaN(id) && id > 0) {
          return id;
        }
      }
    } catch (e) {
      console.warn('[CaseHistory] Error parsing Case ID from URL:', e);
    }
    return null;
  }
  
  // Function to update header with case details
  function updateCaseHeader(caseData) {
    const caseNumberEl = document.getElementById('case-number-placeholder');
    const caseTypeEl = document.getElementById('case-type-placeholder');
    const caseStatusEl = document.getElementById('case-status-placeholder');
    
    if (caseNumberEl) {
      caseNumberEl.textContent = caseData.CaseNumber || caseData.Id || 'N/A';
    }
    
    if (caseTypeEl) {
      caseTypeEl.textContent = caseData.Types || caseData.Type || 'N/A';
    }
    
    if (caseStatusEl) {
      const status = caseData.Status || 'N/A';
      caseStatusEl.textContent = status;
      
      // Update badge color based on status
      if (status.toLowerCase() === 'closed') {
        caseStatusEl.style.backgroundColor = '#fee2e2';
        caseStatusEl.style.color = '#991b1b';
      } else if (status.toLowerCase() === 'open' || status.toLowerCase() === 'in progress') {
        caseStatusEl.style.backgroundColor = '#dbeafe';
        caseStatusEl.style.color = '#1e40af';
      } else {
        caseStatusEl.style.backgroundColor = '#f3f4f6';
        caseStatusEl.style.color = '#374151';
      }
    }
  }
  
  // Function to fetch case details
  function loadCaseDetails(caseId) {
    // ⚠️ IMPORTANT: Replace "Cases" with your actual Case list name
    const caseListName = "Cases";
    
    // Get the current site URL
    const siteUrl = window._spPageContextInfo ? 
      window._spPageContextInfo.webAbsoluteUrl : 
      window.location.origin + window.location.pathname.split('/').slice(0, -2).join('/');
    
    // Build the REST API URL
    const apiUrl = `${siteUrl}/_api/web/lists/getByTitle('${caseListName}')/items(${caseId})?$select=Id,CaseNumber,Types,Status`;
    
    console.log('[CaseHistory] Fetching case details from:', apiUrl);
    
    fetch(apiUrl, {
      method: 'GET',
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json'
      },
      credentials: 'include'
    })
    .then(response => {
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      return response.json();
    })
    .then(data => {
      console.log('[CaseHistory] Case details loaded:', data);
      updateCaseHeader(data);
    })
    .catch(error => {
      console.error('[CaseHistory] Failed to load case details:', error);
      
      // Show error message in placeholders
      const caseNumberEl = document.getElementById('case-number-placeholder');
      const caseTypeEl = document.getElementById('case-type-placeholder');
      const caseStatusEl = document.getElementById('case-status-placeholder');
      
      if (caseNumberEl) caseNumberEl.textContent = 'N/A';
      if (caseTypeEl) caseTypeEl.textContent = 'N/A';
      if (caseStatusEl) caseStatusEl.textContent = 'N/A';
    });
  }
  
  // Function to transform spaces to hyphens in data-changed-field attributes
  function transformDataAttributes() {
    document.querySelectorAll('.history-value[data-changed-field]').forEach(function(el) {
      const originalValue = el.getAttribute('data-changed-field');
      if (originalValue && originalValue.includes(' ')) {
        // Transform spaces to hyphens and convert to lowercase
        const transformedValue = originalValue.replace(/\s+/g, '-').toLowerCase();
        el.setAttribute('data-changed-field', transformedValue);
        console.log('[CaseHistory] Transformed data-changed-field:', originalValue, '->', transformedValue);
      }
    });
  }

  function isRichTextFieldName(fieldLabel) {
    const value = String(fieldLabel || '').toLowerCase().replace(/\s+/g, '');
    const candidates = [
      'jobpurpose', 'description', 'body', 'arabicbody', 'arabicjobpurpose',
      'content', 'details', 'notesbody', 'notes', 'purpose'
    ];
    return candidates.some(function(k) {
      return value === k || value.endsWith(k) || value.includes(k);
    });
  }

  function renderRichTextValues() {
    document.querySelectorAll('.history-value[data-changed-field]').forEach(function(container) {
      const changedField = container.getAttribute('data-changed-field') || '';
      if (!isRichTextFieldName(changedField)) return;

      const valueText = container.querySelector('.history-value-text');
      if (!valueText) return;

      // If already rendered once, skip.
      if (container.querySelector('.history-richtext-content')) return;

      // The webpart renders {{ChangedValue}} as innerHTML, so the HTML tags are already
      // real DOM elements inside the span. We must read innerHTML (not textContent) to
      // get the raw HTML string back for sanitization and re-injection into a styled div.
      const raw = valueText.innerHTML || '';
      if (!raw || !raw.trim()) return;

      // Keep formatting tags/styles; strip only high-risk executable content.
      const safeHtml = raw
        .replace(/<script[\s\S]*?<\/script>/gi, '')
        .replace(/<iframe[\s\S]*?<\/iframe>/gi, '')
        .replace(/on\w+\s*=\s*"[^"]*"/gi, '')
        .replace(/on\w+\s*=\s*'[^']*'/gi, '')
        .replace(/javascript\s*:/gi, '');

      const rich = document.createElement('div');
      rich.className = 'history-richtext-content';
      rich.innerHTML = safeHtml;

      // Ensure bullets and spacing are visible even if page-level CSS resets list styles.
      rich.querySelectorAll('ul').forEach(function(ul) {
        ul.style.listStyleType = 'disc';
        ul.style.paddingInlineStart = '1.25rem';
        ul.style.margin = '0.4rem 0';
      });
      rich.querySelectorAll('ol').forEach(function(ol) {
        ol.style.listStyleType = 'decimal';
        ol.style.paddingInlineStart = '1.25rem';
        ol.style.margin = '0.4rem 0';
      });
      rich.querySelectorAll('li').forEach(function(li) {
        li.style.marginBottom = '0.2rem';
        li.style.display = 'list-item';
      });
      rich.querySelectorAll('p').forEach(function(p) {
        p.style.margin = '0.3rem 0';
      });
      // Force bold/italic — SharePoint global CSS can reset these to normal.
      rich.querySelectorAll('strong, b').forEach(function(el) {
        el.style.fontWeight = 'bold';

      });
      rich.querySelectorAll('em, i').forEach(function(el) {
        el.style.fontStyle = 'italic';
      });
      // Preserve explicit colors from editor content even if page CSS uses !important overrides.
      rich.querySelectorAll('[style*="color"], font[color]').forEach(function(el) {
        try {
          var explicitColor = '';
          if (el.tagName && el.tagName.toLowerCase() === 'font') {
            explicitColor = el.getAttribute('color') || '';
          }
          if (!explicitColor) {
            explicitColor = el.style.color || '';
          }
          if (explicitColor) {
            el.style.setProperty('color', explicitColor, 'important');
          }
        } catch (e) {
          // Ignore malformed styles and continue rendering.
        }
      });
      // Preserve inline color/font-size styles on spans (CKEditor stores these).
      // Nothing to do — they survive innerHTML as-is; just ensure the parent
      // does not have a color override that would hide them.
      rich.style.color = 'inherit';

      valueText.style.display = 'none';
      container.appendChild(rich);
    });
  }

  // Note: Document attachments are now handled by the webpart (DahcNetwaysDynamicListing)
  // The webpart automatically normalizes attachments from lookup fields and makes them
  // available as {{Attachments}} array in the template. No JavaScript needed!
  
  // Function to fetch document details from document library (REMOVED - handled by webpart)
  async function fetchDocumentDetails_OLD(documentLibraryName, documentIds) {
    if (!documentLibraryName || !documentIds || documentIds.length === 0) return [];
    
    try {
      const siteUrl = window._spPageContextInfo ? 
        window._spPageContextInfo.webAbsoluteUrl : 
        window.location.origin + window.location.pathname.split('/').slice(0, -2).join('/');
      
      // Build filter for multiple IDs
      const filterConditions = documentIds.map(id => `Id eq ${id}`).join(' or ');
      const apiUrl = `${siteUrl}/_api/web/lists/getByTitle('${documentLibraryName}')/items?$filter=${encodeURIComponent(filterConditions)}&$select=Id,File/Name,File/ServerRelativeUrl,File/Length&$expand=File`;
      
      const response = await fetch(apiUrl, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json'
        },
        credentials: 'include'
      });
      
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      
      const data = await response.json();
      
      return (data.value || []).map(function(item) {
        const file = item.File || {};
        // Construct absolute URL for download
        let fileUrl = '#';
        if (file.ServerRelativeUrl) {
          // ServerRelativeUrl is relative to site collection root
          // Get the site collection URL
          const siteCollectionUrl = window._spPageContextInfo ? 
            window._spPageContextInfo.siteAbsoluteUrl : 
            window.location.origin;
          fileUrl = siteCollectionUrl + (file.ServerRelativeUrl.startsWith('/') ? '' : '/') + file.ServerRelativeUrl;
        }
        
        return {
          id: item.Id,
          name: file.Name || 'Document',
          url: fileUrl,
          size: file.Length || 0,
          sizeFormatted: formatFileSize(file.Length || 0)
        };
      });
    } catch (error) {
      console.error('[CaseHistory] Error fetching document details:', error);
      return [];
    }
  }

  // Function to render document attachments from lookup field data (REMOVED - handled by webpart)
  async function renderDocumentAttachments_OLD() {
    // ⚠️ IMPORTANT: Replace "Case Attachments" with your actual document library name
    const documentLibraryName = "Case Attachments";
    
    // Find all history items with DocumentUploaded status
    const documentItems = Array.from(document.querySelectorAll('.case-history-item[data-status="DocumentUploaded"]'));
    
    if (documentItems.length === 0) return;
    
    // Collect all document IDs from lookup fields
    const documentIdMap = new Map(); // itemId -> [documentIds]
    
    documentItems.forEach(function(item) {
      const documentsContainer = item.querySelector('.history-documents-list');
      if (!documentsContainer) return;
      
      const itemId = documentsContainer.getAttribute('data-item-id');
      if (!itemId) return;
      
      // Read CaseAttachments from JSON script tag (preserved before normalization)
      const attachmentsScript = item.querySelector('.attachments-data[data-item-id="' + itemId + '"]');
      let documentIds = [];
      
      if (attachmentsScript) {
        const jsonText = attachmentsScript.textContent || attachmentsScript.innerHTML || '';
        // Check if it's still the placeholder (not replaced) or actual JSON
        if (jsonText && jsonText.trim() !== '' && jsonText !== '{{CaseAttachmentsJSON}}') {
          try {
            const parsed = JSON.parse(jsonText);
            if (Array.isArray(parsed)) {
              // If it's an array of lookup objects with Id property (from expanded lookup field)
              if (parsed.length > 0 && parsed[0] && typeof parsed[0] === 'object' && (parsed[0].Id || parsed[0].ID)) {
                documentIds = parsed.map(att => att.Id || att.ID || att.id).filter(id => id);
              } 
              // If it's already an array of IDs
              else if (parsed.length > 0 && typeof parsed[0] === 'number') {
                documentIds = parsed;
              }
            }
          } catch (e) {
            console.warn('[CaseHistory] Error parsing CaseAttachmentsJSON:', e, jsonText.substring(0, 100));
          }
        }
      }
      
      if (documentIds.length > 0) {
        documentIdMap.set(itemId, documentIds);
      }
    });
    
    // Fetch document details for all items
    const allDocumentIds = Array.from(documentIdMap.values()).flat();
    const uniqueDocumentIds = Array.from(new Set(allDocumentIds));
    
    if (uniqueDocumentIds.length === 0) {
      console.log('[CaseHistory] No document IDs found in lookup fields');
      return;
    }
    
    console.log('[CaseHistory] Fetching details for', uniqueDocumentIds.length, 'documents');
    const documentDetails = await fetchDocumentDetails(documentLibraryName, uniqueDocumentIds);
    const detailsMap = new Map(documentDetails.map(d => [d.id, d]));
    
    // Render documents for each item
    documentItems.forEach(function(item) {
      const documentsContainer = item.querySelector('.history-documents-list');
      if (!documentsContainer) return;
      
      const itemId = documentsContainer.getAttribute('data-item-id');
      if (!itemId) return;
      
      const documentIds = documentIdMap.get(itemId);
      if (!documentIds || documentIds.length === 0) return;
      
      const attachments = documentIds.map(id => detailsMap.get(id)).filter(Boolean);
      
      if (attachments.length > 0) {
        // Add class to show container (CSS controls visibility)
        documentsContainer.classList.add('has-documents');
        
        // Build HTML with semantic structure - all styling via CSS classes
        documentsContainer.innerHTML = attachments.map(function(att) {
          // Construct download URL - ensure it's absolute
          let downloadUrl = att.url;
          if (downloadUrl && !downloadUrl.startsWith('http')) {
            // If relative URL, make it absolute
            const siteCollectionUrl = window._spPageContextInfo ? 
              window._spPageContextInfo.siteAbsoluteUrl : 
              window.location.origin;
            downloadUrl = siteCollectionUrl + (downloadUrl.startsWith('/') ? '' : '/') + downloadUrl;
          }
          
          // Escape HTML in file name for security
          const escapedName = att.name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#039;');
          
          return `
            <div class="history-document-item">
              <div class="history-document-icon-wrapper">
                <svg class="history-document-icon" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
                  <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
                  <polyline points="14 2 14 8 20 8" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
                </svg>
              </div>
              <span class="history-document-name">${escapedName}</span>
              ${att.sizeFormatted ? '<span class="history-document-size">' + att.sizeFormatted + '</span>' : ''}
              <a href="${downloadUrl}" target="_blank" class="history-document-download" title="Download ${escapedName}" download="${escapedName}" aria-label="Download ${escapedName}">
                <span class="history-document-download-text">Download</span>
                <svg viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
                  <path d="M8 11L3 6H6V1H10V6H13L8 11Z" fill="currentColor"/>
                </svg>
              </a>
            </div>
          `;
        }).join('');
        
        // Hide the text value if documents are shown (use CSS class instead of inline style)
        const valueText = item.querySelector('.history-value-text');
        if (valueText) {
          valueText.classList.add('hidden-when-documents-shown');
        }
      } else {
        // Remove class if no documents
        documentsContainer.classList.remove('has-documents');
      }
    });
  }
  
  // Wait for page to load and then fetch case details
  function init() {
    const caseId = getCaseIDFromUrl();
    
    if (caseId) {
      console.log('[CaseHistory] Case ID detected:', caseId);
      
      // Wait a bit for the header to be rendered
      if (document.getElementById('case-number-placeholder')) {
        loadCaseDetails(caseId);
      } else {
        // If header not ready, wait and retry
        setTimeout(function() {
          if (document.getElementById('case-number-placeholder')) {
            loadCaseDetails(caseId);
          } else {
            console.warn('[CaseHistory] Header placeholder not found, retrying...');
            setTimeout(function() {
              loadCaseDetails(caseId);
            }, 500);
          }
        }, 300);
      }
    } else {
      console.log('[CaseHistory] No Case ID found in URL');
      // Hide the case info section if no Case ID
      const caseInfoDiv = document.querySelector('.case-header-info');
      if (caseInfoDiv) {
        caseInfoDiv.style.display = 'none';
      }
    }
    
    // Transform data attributes after items are rendered
    transformDataAttributes();
    renderRichTextValues();
    
    // Note: Document attachments are now handled by the webpart (DahcNetwaysDynamicListing)
    // The webpart automatically normalizes attachments from lookup fields and makes them
    // available as {{Attachments}} array in the template. No JavaScript needed!
  }
  
  // Run when DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    // DOM already loaded
    init();
  }
  
  // Also try after a short delay to ensure web part is rendered
  setTimeout(init, 1000);
  
  // Transform data attributes multiple times to catch dynamically loaded items
  setTimeout(transformDataAttributes, 1500);
  setTimeout(transformDataAttributes, 2500);
  setTimeout(renderRichTextValues, 1500);
  setTimeout(renderRichTextValues, 2500);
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

Modified
Sort Direction

Descending
Search
Allow Search?

Yes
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
Combine Conditions With

Carousel Settings
Enable Carousel

No
Visibility
Show in mobile and email view

On
