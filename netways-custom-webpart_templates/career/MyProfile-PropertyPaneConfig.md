DynamicCRUD
Description
Basic Settings
Form Only Mode (Hide Table)

Table
Use Custom Header

On
Header Template (HTML)
<div class="dashboard-container p-5">
    <div class="d-flex flex-column gap-4">
        <nav class="side-nav my-prof-details">
            <div class="myprof-tabs-header">
                <div class="nav-group static">
                    <div class="nav-header nav-item active" data-target="profile-section">
                        My Profile
                    </div>
                </div>

                <div class="nav-group">
                    <div class="nav-header nav-toggle">
                        My Jobs
                        <span class="arrow"></span>
                    </div>
                </div>
            </div>

            <div class="myprof-tabs-subtabs nav-list">
                <div class="nav-item" data-target="job-section" data-filter="Saved">Saved</div>
                <div class="nav-item" data-target="job-section" data-filter="In Progress">In Progress</div>
                <div class="nav-item" data-target="job-section" data-filter="Applied">Applied</div>
            </div>
        </nav>

        <div id="status-job-section" class="bg-white p-4">
            <div class="status-title">Status</div>
            <div class="status-pill-list">
                <div class="status-pill status-closed">
                    <span>Closed</span>
                    <img src="../../../Assets/DubaiHealth/images/information.png" class="img-info" alt=""
                        srcset="">
                    <span class="info">The vacancy has reached its deadline and is no longer accepting application</span>
                </div>
                <div class="status-pill status-opened">
                    <span>Opened</span>
                    <img src="../../../Assets/DubaiHealth/images/information.png" class="img-info" alt=""
                        srcset="">
                    <span class="info">The vacancy is currently accepting applications.</span>
                </div>
                <div class="status-pill status-canceled">
                    <span>Canceled</span>
                    <img src="../../../Assets/DubaiHealth/images/information.png" class="img-info" alt=""
                        srcset="">
                    <span class="info">The vacancy has been permanently withdrawn and will not be filled.</span>
                </div>
                <div class="status-pill status-deactivated">
                    <span>Deactivated</span>
                    <img src="../../../Assets/DubaiHealth/images/information.png" class="img-info" alt=""
                        srcset="">
                    <span class="info">The vacancy is temporarily paused and may reopen in the future.</span>
                </div>
            </div>
        </div>
    </div>

    <main class="main-content">

        <section id="profile-section" class="content-pane active">
            <details class="employee-card mb-4" open>
                <summary class="employee-summary">
                    <span>Employee Details</span>

                </summary>

                <div class="employee-content">
                    <div class="employee-avatar">
                        <img id="empPhoto" src="" alt="Employee Photo" style="display:none;">
                        <div class="emp-photo-loader" id="empPhotoLoader">
                            <div class="emp-photo-spinner"></div>
                        </div>
                        <div class="emp-photo-placeholder" id="empPhotoPlaceholder" style="display:none;">
                            <svg width="60" height="60" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                                <path d="M12 12C14.21 12 16 10.21 16 8C16 5.79 14.21 4 12 4C9.79 4 8 5.79 8 8C8 10.21 9.79 12 12 12Z" fill="#002F70"/>
                                <path d="M12 14C8.67 14 2 15.67 2 19V21H22V19C22 15.67 15.33 14 12 14Z" fill="#002F70"/>
                            </svg>
                        </div>
                    </div>

                    <div class="employee-info">
                        <div class="info-row">
                            <div class="label">Name</div>
                            <div class="value" id="empName"></div>
                        </div>

                        <div class="info-row">
                            <div class="label">Email</div>
                            <div class="value" id="empEmail"></div>
                        </div>

                        <div class="info-row">
                            <div class="label">Employee ID</div>
                            <div class="value" id="empId"></div>
                        </div>
                    </div>
                </div>
            </details>
            <details class="cv-card" open>
                <summary class="cv-summary">
                    <span>Resume / CV Upload</span>

                </summary>

                <div class="cv-content">
                    <div class="col-12" id="job-file-upload-cv">
                        <label class="job-form-label">
                            Update Your CV <span class="required">*</span>
                        </label>

                        <label class="job-file-upload">
                            <input id="cvFileInput" class="cv-input" type="file" accept=".pdf,.doc,.docx,application/pdf,application/msword,application/vnd.openxmlformats-officedocument.wordprocessingml.document" hidden />
                            <div class="job-upload-icon">
                                <svg width="48" height="48" viewBox="0 0 48 48" fill="none"
                                    xmlns="http://www.w3.org/2000/svg">
                                    <path
                                        d="M0 24C0 10.7452 10.7452 0 24 0C37.2548 0 48 10.7452 48 24C48 37.2548 37.2548 48 24 48C10.7452 48 0 37.2548 0 24Z"
                                        fill="#003366" fill-opacity="0.1" />
                                    <path d="M24 15V27" stroke="#003366" stroke-width="2" stroke-linecap="round"
                                        stroke-linejoin="round" />
                                    <path d="M29 20L24 15L19 20" stroke="#003366" stroke-width="2"
                                        stroke-linecap="round" stroke-linejoin="round" />
                                    <path
                                        d="M33 27V31C33 31.5304 32.7893 32.0391 32.4142 32.4142C32.0391 32.7893 31.5304 33 31 33H17C16.4696 33 15.9609 32.7893 15.5858 32.4142C15.2107 32.0391 15 31.5304 15 31V27"
                                        stroke="#003366" stroke-width="2" stroke-linecap="round"
                                        stroke-linejoin="round" />
                                </svg>
                            </div>

                            <div class="job-file-title">
                                Drag and drop your file here, or <span>click to browse</span>
                            </div>

                            <div class="job-file-hint">
                                Allowed Files: PDF and Word only, Maximum file size: 5MB
                            </div>
                        </label>
                    </div>

                    <div id="cvSelectedWrap" class="cv-current cv-selected" style="display:none;">
                        <div class="cv-selected-left">
                            <div class="cv-icon" style="border:none  !important;">
                                <svg width="23" height="29" viewBox="0 0 23 29" fill="none"
                                    xmlns="http://www.w3.org/2000/svg">
                                    <path
                                        d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165"
                                        stroke="#002F70" stroke-width="1.5" stroke-linecap="round"
                                        stroke-linejoin="round" />
                                    <path
                                        d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z"
                                        stroke="#002F70" stroke-width="1.5" stroke-linecap="round"
                                        stroke-linejoin="round" />
                                </svg>

                            </div>
                            <div class="file-container d-flex flex-column gap-2 ">
                                <div id="cvSelectedName" class="cv-filename"></div>
                                <div id="cvSelectedSize" class="cv-filesize"></div>
                            </div>

                        </div>
                        <div class="justify-content-end align-items-center d-flex gap-2 ">
                            <a id="cvSelectedLink" class="cv-tile" href="#" rel="noopener"><svg width="19" height="19"
                                    viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                                    <path
                                        d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z"
                                        fill="#002F70" />
                                </svg>

                            </a>
                            <button id="cvSelectedClearBtn" style="border:none  !important;" type="button"
                                class="cv-selected-clear" aria-label="Clear selected file"><svg width="24" height="24"
                                    viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                                    <path
                                        d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z"
                                        stroke="#002F70" stroke-width="1.5" />
                                    <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5"
                                        stroke-linecap="round" stroke-linejoin="round" />
                                </svg>
                            </button>
                        </div>

                    </div>

                    <div id="cvCurrentWrap" class="cv-current cv-selected" style="display:none;">
                        <div class="d-flex">
                            <div class="cv-selected-left d-flex gap-3  align-items-center">
                                <div class="cv-icon" style="border:none  !important;">
                                    <svg width="23" height="29" viewBox="0 0 23 29" fill="none"
                                        xmlns="http://www.w3.org/2000/svg">
                                        <path
                                            d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165"
                                            stroke="#002F70" stroke-width="1.5" stroke-linecap="round"
                                            stroke-linejoin="round" />
                                        <path
                                            d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z"
                                            stroke="#002F70" stroke-width="1.5" stroke-linecap="round"
                                            stroke-linejoin="round" />
                                    </svg>

                                </div>

                                <div class="file-container d-flex flex-column gap-2">
                                    <div id="cvSelectedName" class="cv-filename"></div>
                                    <div id="cvSelectedSize" class="cv-filesize"></div>
                                </div>


                            </div>
                            <div class="justify-content-end align-items-center d-flex gap-2 ">
                                <a id="cvCurrentLink" class="cv-tile" href="#" rel="noopener">

                                    <svg width="19" height="19" viewBox="0 0 19 19" fill="none"
                                        xmlns="http://www.w3.org/2000/svg">
                                        <path
                                            d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z"
                                            fill="#002F70" />
                                    </svg>

                                </a>
                                <button id="cvCurrentClearBtn" style="border:none  !important;" type="button"
                                    class="cv-selected-clear" aria-label="Clear selected file"><svg width="24"
                                        height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                                        <path
                                            d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z"
                                            stroke="#002F70" stroke-width="1.5" />
                                        <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5"
                                            stroke-linecap="round" stroke-linejoin="round" />
                                    </svg>
                                </button>
                            </div>

                        </div>

                    </div>
                    <div class="cv-actions">
                        <button id="cvSaveBtn" type="button" class="cv-save">SAVE</button>
                    </div>

                    <div id="cvStatus" class="cv-status mb-4" style="display:none;">
                        <svg id="cvStatusSpinner" class="cv-status-spinner" style="display:none;" width="20" height="20" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">
                            <circle cx="10" cy="10" r="8" stroke="currentColor" stroke-width="2" fill="none" stroke-dasharray="12 20" />
                        </svg>
                        <span id="cvStatusIcon" class="cv-status-icon"></span>
                        <span id="cvStatusText" class="cv-status-text"></span>
                    </div>

                    <style>
                        .cv-status {
                            display: flex;
                            align-items: center;
                            gap: 10px;
                            padding: 12px 16px;
                            margin-top: 12px;
                            border-radius: 6px;
                            font-size: 14px;
                            font-weight: 500;
                            animation: fadeIn 0.3s ease-in;
                        }
                        @keyframes fadeIn {
                            from { opacity: 0; transform: translateY(-5px); }
                            to { opacity: 1; transform: translateY(0); }
                        }
                        .cv-status.loading {
                            background-color: #dbeafe;
                            color: #1e40af;
                            border: 1px solid #93c5fd;
                        }
                        .cv-status.success {
                            background-color: #dcfce7;
                            color: #166534;
                            border: 1px solid #86efac;
                        }
                        .cv-status.error {
                            background-color: #fee2e2;
                            color: #991b1b;
                            border: 1px solid #fca5a5;
                        }
                        .cv-status-spinner {
                            flex-shrink: 0;
                            animation: spin 1s linear infinite;
                            color: currentColor;
                        }
                        @keyframes spin {
                            from { transform: rotate(0deg); }
                            to { transform: rotate(360deg); }
                        }
                        @media (prefers-reduced-motion: reduce) {
                            .cv-status-spinner {
                                animation: none;
                                opacity: 0.6;
                            }
                        }
                        .cv-status-icon {
                            flex-shrink: 0;
                            font-size: 18px;
                            line-height: 1;
                        }
                        .cv-status-text {
                            flex: 1;
                        }
                    </style>
            </details>
        </section>

        <section id="job-section" class="content-pane">
            <h2 id="job-title-display">Saved Jobs</h2>
            <div id="jobListContainer" class="job-grid">
            </div>
        </section>

    </main>
</div>

<div id="Popup-job-apply" class="" style="display: none;">
  <div class="p-5 popup-scroll-inner">
    <div class="dialog-container">
      <div class="d-flex w-100 justify-content-end px-3 pt-3">
        <button type="button" class="btn-close">×</button>
      </div>

      <div class="dialog-content">
        <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
          <g opacity="0.3">
            <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC"
              stroke-width="2" />
          </g>
          <g opacity="0.1">
            <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" stroke-width="2" />
          </g>
          <path
            d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z"
            stroke="#32AFFC" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
        </svg>

        <div id="dialogTitle" class="my-2 success-title">successfully Sent</div>
        <p id="dialogMessage" class="success-subtitle"></p>

        <button type="button" class="btn-done">Done</button>
      </div>
    </div>
  </div>

</div>
Custom HTML template for header (only used if Custom Header is enabled)
Header Dynamic List (Optional)

-- None --
Header URL Parameter (Optional)
JobID
Query string parameter name for item id (default: JobID). Example: JobID
Header Token Prefix (Optional)
Vacancy
Token prefix used in headerTemplate (default: Vacancy). Example: Vacancy or Header
Items List

Events
Site Root
Site root path (e.g., "/English" or leave empty for current site)
Filter: Items Lookup Field

-- None --
Filter: Lookup List

-- Select List --
Filter: Lookup List Email Field

-- Select Field --
Filter: Lookup List Active Field (Optional)

-- None --
Assigned Items (Derived)
Show only items assigned to me (derive from assignments list)

Disabled
Tabs Configuration
Custom Tabs (JSON)

Define custom tabs without relying on list fields. Format: [{"title":"Pending","titleAr":"قيد الانتظار","filterField":"Status","filterValue":"Pending","filterOperator":"eq"}]. Leave empty to use field-based tabs below.
Custom Tabs: Default Filter Field
Default field to filter items by (can be overridden per tab in JSON). Example: Status
Tabs List (Field-Based)

Same as Items List
Tab Title Field (from Items List)

Title (Title)
Lookup Field (Field-Based)

Table Configuration
Table Header Template
<th>{{Title}}</th><th>{{Status}}</th><th>Actions</th>
HTML template for table header. Use {{FieldName}} for field placeholders. Add data-sortable="FieldName" to make columns sortable.
Table Body Template
<td>{{Title}}</td><td><span class="status-badge">{{Status}}</span></td><td><button class="element-edit" data-item-id="{{Id}}">Edit</button></td>
HTML template for each table row. Use {{FieldName}} for field placeholders. Use {{Id}} for item ID in action buttons.
Mobile / Tablet Card Template

HTML template used for tablet and mobile card layout. Leave empty to keep table view.
No Items HTML

HTML to display when no items are found
Sorting
Order By Field

Created (Created)
Sort Direction

Descending
Modal Configuration
Create Form Template
<div class="mb-3"><label>Title</label><input type="text" name="Title" class="form-control" required /></div>
HTML template for the create form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field's internal name (not display name). Check list settings to find internal names. Dynamic placeholders: {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "open-create-modal" to any button to trigger this modal.
Edit Form Template
<div class="mb-3"><label>Title</label><input type="text" name="Title" class="form-control" required /></div>
HTML template for the edit form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field's internal name (not display name). Field values will be automatically populated from the item being edited. Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "element-modal-edit" with data-item-id="{{Id}}" to buttons to trigger this modal.
Create Form Conditions

Define field conditions for the create form. One condition per line. Examples: - "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value) - "BeReadyBy > ReceivedDate" (date field must be greater than another date field) - "FieldName required when OtherField=Value" (make field required conditionally) - "ClosedOn show when Status=Closed" (show field when condition is met) - "ReceivedOn maxDate today" (limit date field to today and earlier) Format: FieldName [action] [condition]
Edit Form Conditions

Define field conditions for the edit form. One condition per line. Examples: - "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value) - "BeReadyBy > ReceivedDate" (date field must be greater than another date field) - "FieldName required when OtherField=Value" (make field required conditionally) - "ClosedOn show when Status=Closed" (show field when condition is met) - "ReceivedOn maxDate today" (limit date field to today and earlier) Format: FieldName [action] [condition]
Related Lists Configuration
Comment List

Comment Form Template

HTML template for the comment form modal. IMPORTANT: Use name="FieldInternalName" where FieldInternalName is the SharePoint field's internal name (not display name). Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Example: <textarea name="Comment0"></textarea><input type="hidden" name="CommentBy" value="{{Editor.email}}" /><input type="hidden" name="CommentDate" value="{{Date.now}}" />. Add class "open-comment-modal" or "element-comment" to buttons to trigger this modal.
Comment Form Conditions

Define conditions for the comment form. One condition per line. Example: "CommentTime maxDate today"
Display Settings
Enable Search

Disabled
Enable Pagination

Disabled
Rich Text Configuration
Enable Rich Text

No (Default - Strip HTML)
Document Library Configuration
Document Library Name (e.g., "Case Attachments" or "Job Description Attachments")

-- None --
Attachments Field Name
Attachments
Field name used in form templates for file uploads (default: "Attachments")
Attachments Lookup Field (e.g., "CaseAttachments" or "JobAttachments")

-- Select Lookup Field --
Advanced
Custom CSS
div#cvStatus:has(.dynamic-crud-file-errors) {
    padding: 0;
}

.job-file-upload:has(input#cvFileInput[disabled]) {
    cursor: no-drop !important;
}

@media (min-width : 768.998px) and (max-width : 1199px) {
    .popup-scroll-inner {
        width: 50% !important;
    }
}

@media(max-width : 768px) {
    .popup-scroll-inner {
        width: 80% !important;
    }
}

.cv-selected #cvSelectedName {
    font-size: 16px;
    font-weight: 500;
    color: #0f3c64;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}

.cv-filesize {
    color: #8099B2;
    font-family: Dubai;
    font-weight: 400;
    font-style: Regular;
    font-size: 16px;
    leading-trim: NONE;
    line-height: 24px;
    letter-spacing: 0px;
}

@media (max-width:767.998px) {
    .job-right .status-pill {
        width: max-content !important;
        padding: 5px 20px;
        justify-content: center !important;
    }
}

@media (min-width: 768px) and (max-width:1199px) {
    .dynamicCrud_5110220f {
        padding: 0 !important;
    }

    .dashboard-container {
        padding: 0 !important;
    }

    .dashboard-container div:has(.side-nav) {
        width: 30% !important;
    }

    .side-nav.my-prof-details {
        width: 100% !important;
    }

    .main-content {
        width: 70%;
        padding-inline-end: 0 !important;
    }

    .employee-info {
        display: grid;
        grid-template-columns: repeat(1, minmax(200px, 1fr)) !important;
        gap: 8px 40px !important;
    }

    .employee-avatar img {
        width: 90px !important;
        height: 90px !important;
    }
}


.job-file-upload {
    display: block;
    border: 2px dashed #C6D4E2;
    border-radius: 14px;
    padding: 28px 16px;
    background: transparent;
    text-align: center;
    cursor: pointer;
    transition: border-color 0.2s ease;
}

.job-file-upload:hover {
    border-color: #1E88E5;
}

.job-file-hint {
    font-size: 12px;
    color: #6c757d;
    margin-top: 4px;
    font-weight: 400;
}

.job-file-title {
    font-size: 14px;
    font-weight: 400;
    color: #002F70;
}

.job-file-title span {
    color: #002F70;
    font-weight: 400;
}

.job-upload-icon {
    width: 44px;
    height: 44px;
    margin: 0 auto 10px;
    border-radius: 50%;
    background: #EEF5FF;
    color: #1E88E5;
    font-size: 20px;
    font-weight: 600;
    display: flex;
    align-items: center;
    justify-content: center;
}

.job-form-label {
    display: block;
    color: #002F70;
    font-size: 14px;
    font-weight: 500;
    margin-bottom: 2px;
}

.employee-summary span {
    font-weight: 500 !important;
}

.employee-summary::after,
.cv-summary::after {
    content: '';
    width: 7px;
    height: 7px;
    position: absolute;
    top: 0;
    right: 0;
    border-right: 2px solid #0f3c64;
    border-bottom: 2px solid #0f3c64;
    transform: rotate(45deg);
    margin: 7px auto 0;
}

.employee-card[open] .employee-summary::after,
.cv-card[open] .cv-summary::after {
    transform: rotate(-135deg);
}

.info {
    visibility: hidden;
    opacity: 0;
    transition: opacity 0.3s ease, transform 0.3s ease;
    background-color: #fff;
    padding: 8px 12px;
    border-radius: 6px;
    font-size: 13px;
    color: #002F70;
    position: absolute;
    width: 244px;
    left: 50%;
    top: -4rem;
    border: 1px solid #d9e2ec;
    pointer-events: none;
    transform: translateX(-50%);
    z-index: 10;
}

.img-info:hover+.info {
    visibility: visible;
    opacity: 1;
}

.status-job {
    position: relative;
    padding: 8px 0;
}

.img-info {
    cursor: pointer;
    width: 20px;
    height: 20px;
}

.statuscount {
    display: flex;
    justify-content: center;
    align-items: center;
    background-color: #CCD6E0;
    color: #002F70;
    font-size: 14px;
    font-weight: 500;
    padding: 4px 8px;
    border-radius: 50%;
    width: 30px;
    height: 30px;
    text-align: center;
}

.dashboard-container {
    display: flex;
    min-height: 100vh;
    padding: 0 !important;
}

.my-prof-details .side-nav {
    width: 260px;
    height: fit-content;
    background: white;
    border-right: 1px solid #e6e6e6;
    padding: 20px 0;
}

.side-nav.my-prof-details {
    border: 1px solid #e6e6e6;
    border-radius: 12px;
    padding: 32px;
    background: #fff;
    width: 300px;
    font-family: "Segoe UI", sans-serif;
}

.my-prof-details .nav-group {
    margin-bottom: 25px;
}

.my-prof-details .nav-header {
    padding: 0;
    padding-bottom: 10px;
    font-size: 14px;
    font-weight: 500;
    color: #002F70;
    letter-spacing: 1px;
    margin-bottom: 0px;
    border-bottom: 1px solid #E5EBF0;
}

.my-prof-details .nav-item {
    padding: 10px 15px;
    padding-inline-start: 9px !important;
    margin-inline-start: 14px;
    cursor: pointer;
    display: flex;
    align-items: center;
    gap: 12px;
    color: #002F70;
    font-weight: 500;
    transition: all 0.2s;
    border-bottom: 1px solid #E5EBF0;
}

.my-prof-details .nav-item:hover {
    background: #f0f4f8;
}

.my-prof-details .nav-item.active {
    color: #32AFFC;
    font-weight: 700;
}

.main-content {
    flex: 1;
    padding-inline-start: 40px;
}

.content-pane {
    display: none;
}

.content-pane.active {
    display: block;
}

.employee-card {
    border: 1px solid #e6e6e6;
    border-radius: 12px;
    padding: 16px;
    background: #fff;
    width: 100%;
    font-family: "Segoe UI", sans-serif;
}

.employee-card summary {
    list-style: none;
    cursor: pointer;
    position: relative;
}

.employee-card summary::-webkit-details-marker {
    display: none;
}

.employee-summary {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 18px;
    font-weight: 500;
    color: #002F70;
}

.chevron {
    transition: transform 0.3s ease;
}

.employee-card[open] .chevron {
    transform: rotate(180deg);
}

.employee-content {
    display: flex;
    gap: 24px;
    margin-top: 20px;
    align-items: center;
}

.employee-avatar img {
    width: 120px;
    height: 120px;
    border-radius: 50%;
    object-fit: cover;
}

/* Employee Photo Loader & Placeholder */
.employee-avatar {
    position: relative;
    width: 120px;
    height: 120px;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
}

.emp-photo-loader {
    position: absolute;
    width: 120px;
    height: 120px;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #f8f9fa;
    border-radius: 50%;
}

.emp-photo-spinner {
    width: 30px;
    height: 30px;
    border: 3px solid #e9ecef;
    border-top: 3px solid #002F70;
    border-radius: 50%;
    animation: empPhotoSpin 1s linear infinite;
}

@keyframes empPhotoSpin {
    0% {
        transform: rotate(0deg);
    }

    100% {
        transform: rotate(360deg);
    }
}

.emp-photo-placeholder {
    width: 120px;
    height: 120px;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #e9ecef;
    border-radius: 50%;
}

.emp-photo-placeholder svg {
    opacity: 0.6;
}

.employee-info {
    display: grid;
    grid-template-columns: repeat(2, minmax(200px, 1fr));
    gap: 16px 40px;
}

.info-row {
    display: flex;
    flex-direction: column;
}

.info-row .label {
    font-size: 14px;
    color: #8a8a8a;
}

.info-row .value {
    font-size: 16px;
    font-weight: 500;
    color: #0f3c64;
}

.cv-card {
    border: 1px solid #e6e6e6;
    border-radius: 12px;
    padding: 16px;
    background: #fff;
    max-width: 100%;
    font-family: "Segoe UI", sans-serif;
}

.cv-card summary {
    list-style: none;
    cursor: pointer;
    position: relative;
}

.cv-card summary::-webkit-details-marker {
    display: none;
}

.cv-summary {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 18px;
    font-weight: 500;
    color: #002F70;
}

summary.cv-summary span {
    font-weight: 500 !important;

}

.cv-chevron {
    transition: transform 0.25s ease;
}

.cv-card[open] .cv-chevron {
    transform: rotate(180deg);
}

.cv-content {
    margin-top: 14px;
}

.cv-subtitle {
    color: #4d77a3;
    margin-bottom: 10px;
    font-size: 14px;
}

.cv-upload-row {
    border: 1px solid #d9d9d9;
    border-radius: 6px;
    padding: 10px;
    background: #fff;
}

.cv-help {
    margin-top: 6px;
    color: #6b7280;
    font-size: 12px;
}

.cv-current {
    margin-top: 12px;
}


.cv-selected {
    margin-top: 12px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    padding: 10px 12px;
    border: 1px solid #E5EBF0;
    border-radius: 12px;
    background: #fff;
}

.cv-selected-left {
    display: flex;
    align-items: center;
    gap: 12px;
    min-width: 0;
    flex: 1;
}

.cv-selected #cvSelectedName {
    font-size: 14px;
    font-weight: 500;
    color: #0f3c64;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    max-width: max-content !important;
}

.cv-selected .cv-icon {
    width: 44px;
    height: 44px;
}

.cv-selected-clear {
    width: 32px;
    height: 32px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    border-radius: 999px;
    border: 1px solid #CCD6E0;
    background: #fff;
    color: #0f3c64;
    font-size: 18px;
    line-height: 1;
    cursor: pointer;
    padding: 0;
    flex: 0 0 auto;
}

.cv-selected-clear:hover {
    background: #f5f7fb;
}

.cv-tile {
    display: inline-flex;
    align-items: center;
    gap: 10px;
    text-decoration: none;
    color: inherit;
}

.cv-icon {
    width: 52px;
    height: 52px;
    border: 2px solid #a22;
    border-radius: 6px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-weight: 700;
    color: #a22;
    background: #fff;
}

.cv-filename {
    font-size: 12px;
    color: #111827;
}

.cv-actions {
    margin-top: 16px;
    display: flex;
    justify-content: flex-end;
}

.cv-save {
    color: #FFFFFF;
    background: #002F70;
    border-radius: 999px;
    padding: 10px 18px;
    font-size: 14px;
    cursor: pointer;
    font-weight: 700;
    border: none !important;
    opacity: 1;
}

.cv-save.is-disabled,
.cv-save:disabled {
    background: #4D7094;
    opacity: 0.5;
    cursor: not-allowed;
}

.cv-save.is-enabled:not(:disabled) {
    background: #002F70;
    opacity: 1;
    cursor: pointer;
}

.cv-status {
    margin-top: 10px;
    font-size: 12px;
    color: #374151;
}

.myprof-tabs-subtabs.nav-list {
    display: none;
    padding-left: 0;
}

.side-nav.my-prof-details.jobs-open .myprof-tabs-subtabs.nav-list {
    display: block;
}

.nav-toggle {
    cursor: pointer;
    display: flex;
    justify-content: space-between;
    align-items: center;
}

.arrow {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 20px;
    height: 20px;
}

.arrow::before {
    content: '';
    width: 7px;
    height: 7px;
    border-right: 2px solid #0f3c64;
    border-bottom: 2px solid #0f3c64;
    transform: rotate(45deg);
}

.nav-group.open .arrow::before {
    transform: rotate(-135deg);
}

.job-card {
    padding: 12px 16px;
}

.job-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
    width: 100%;
}

.job-left {
    display: flex;
    gap: 12px;
    align-items: center;
}

.job-main {
    display: flex;
    flex-direction: column;
    gap: 4px;
}

.job-title {
    font-size: 18px;
    font-weight: 400;
    color: #002F70;
}

.job-sub {
    color: #4D7094;
    font-size: 13px;
    font-weight: 400;
}

.nav-group.open .nav-header.nav-toggle {
    border-bottom: 2px solid #32AFFC !important;
    color: #32AFFC !important;
}

.nav-group.open .arrow::before {
    border-right: 2px solid #32AFFC;
    border-bottom: 2px solid #32AFFC;
}

/* --------------- */
.status-label {
    font-size: 16px;
    color: #002F70;
    font-weight: 400;
    display: flex;
    align-items: center;
}

#status-job-section {
    position: relative;
    display: none;
    border: 1px solid #e6e6e6;
    border-radius: 12px;
    background: #fff;
    width: 300px;
    font-family: "Segoe UI", sans-serif;
}

.status-title {
    font-size: 14px;
    font-weight: 700;
    color: #0f3c64;
    margin-bottom: 12px;
}

.status-pill-list {
    display: flex;
    flex-direction: column;
    gap: 10px;
}

.status-pill {
    position: relative;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 5px 12px;
    border-radius: 999px;
    border: 1px solid #e6e6e6;
    font-size: 12px;
    color: #0f3c64;
    background: #fff;
}

.status-pill span {
    color: #002F70;
    font-weight: 400;
    font-size: 16px;
}

.status-pill .img-info {
    width: 16px;
    height: 16px;
}

.status-closed {
    background: #FFA5A126;
    border-color: #FFA5A1;
}

.status-opened {
    background: #A5FFBC26;
    border-color: #A5FFBC;
}

.status-canceled {
    background: #F6AB2726;
    border-color: #F6AB27;
}

.status-deactivated {
    background: #8CA3BA26;
    border-color: #8CA3BA;
}

.no-jobs {
    font-size: 16px !important;
    color: #002F70 !important;
    font-weight: 500;
}

.job-right {
    display: flex;
    gap: 10px;
    align-items: center;
}

.job-right .status-pill {
    min-width: 130px;
    justify-content: center !important;
}

.job-status-pill {
    border-radius: 999px;
    padding: 6px 12px;
    font-size: 11px;
    border: 1px solid #e6e6e6;
    background: #f5f7fb;
    color: #0f3c64;
    min-width: 88px;
    text-align: center;
}

.job-chevron {
    display: flex;
    align-items: center;
    justify-content: center;
    color: #002F70;
    font-size: 36px;
    line-height: 1;
}

.applied-jobs-status {
    display: flex;
    flex-direction: column;
    align-items: start;
    gap: 8px;
}

.applied-jobs-status .status-pill {
    background: none !important;
    border: none !important;
    padding: 0 !important;
    font-size: 16px !important;
    font-weight: 400 !important;
}

.applied-jobs-status .job-sub {
    font-size: 13px !important;
    line-height: 20px;
    color: #4D7094 !important;
    font-weight: 400 !important;
}

#job-title-display {
    color: #002F70;
    font-size: 20px;
    font-weight: 700;
    margin-bottom: 16px;
}

.nav-group .nav-header.nav-item {
    margin: 0 !important;
    padding: 0;
    padding-inline-start: 0 !important;
    padding-bottom: 10px;
}

.nav-group .nav-header.nav-item:hover {
    background: none !important;
}

.nav-group .nav-header.nav-item.active {
    border-bottom: 2px solid #32AFFC !important;
}

.table-wrapper {
    display: none;
}

@media (max-width: 768px) {
    .dashboard-container {
        flex-direction: column;
        min-height: auto;
        padding: 0 !important;
    }

    #job-title-display {
        margin-bottom: 10px;
        margin-top: 16px;
    }

    .employee-card {
        border-radius: 12px !important;
        margin-top: 10px !important;
    }

    .dashboard-container.p-5 {
        padding: 12px 0 !important;
    }

    .dashboard-container .d-flex.flex-column.gap-4 {
        gap: 12px !important;
    }

    .side-nav.my-prof-details {
        border-bottom: none !important;
        width: 100% !important;
        padding: 0 !important;
        border-radius: 14px 14px 0 0 !important;
        /* overflow: hidden; */
        box-shadow: none;
        border: 1px solid #E5EBF0;
        display: flex;
        flex-wrap: wrap;
        align-items: stretch;
        height: 80px;
        justify-content: end;
        background: #2F5E87;
        position: relative;
    }

    .myprof-tabs-header {
        width: 100%;
        display: flex;
        align-items: stretch;
    }

    .my-prof-details .nav-group {
        margin-bottom: 0 !important;
    }

    .my-prof-details {
        display: flex;
        flex-direction: column;
        background: transparent;
    }

    .my-prof-details .nav-group.static,
    .my-prof-details .nav-group {
        background: transparent;
        flex: 1 1 50%;
        display: flex;
        border-radius: 14px 14px 0 0;
    }

    .my-prof-details .nav-header {
        border-bottom: none !important;
        margin-bottom: 0 !important;
        letter-spacing: 0 !important;
        font-size: 14px !important;
        font-weight: 600 !important;
        color: #EAF3FF !important;
        padding: 14px 16px !important;
        width: 100%;
        text-align: center;
        border-radius: 0;
    }

    .my-prof-details .nav-group.static .nav-header {
        border-top-right-radius: 0;
    }

    .my-prof-details .nav-group .nav-header {
        border-top-left-radius: 0;
        align-items: center;
        justify-content: center;
    }

    .my-prof-details .arrow {
        display: none;
    }

    .myprof-tabs-header .nav-header.nav-item.active,
    .my-prof-details .nav-group.open .nav-header.nav-toggle {
        background: #FFFFFF !important;
        color: #002F70 !important;
        border-bottom: none !important;
        border-radius: 14px 14px 0 0;
    }

    .side-nav.my-prof-details .myprof-tabs-subtabs.nav-list {
        display: none !important;
    }

    .side-nav.my-prof-details.jobs-open .myprof-tabs-subtabs.nav-list {
        display: flex !important;
        gap: 10px;
        padding: 0;
        background: #FFFFFF;
        width: 100%;
        flex: 0 0 100%;
        border-top: none;
        position: absolute;
        bottom: -45px;
    }

    .myprof-tabs-subtabs.nav-list .nav-item {
        border-bottom: none !important;
        margin: 0 !important;
        padding: 8px 14px !important;
        border-radius: 999px;
        background: #E9EDF2;
        color: #2F5E87 !important;
        font-size: 12px !important;
        font-weight: 600 !important;
        justify-content: center;
        flex: 1;
        white-space: nowrap;
    }

    .myprof-tabs-subtabs.nav-list .nav-item.active {
        background: #002F70 !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }

    #status-job-section {
        width: 100% !important;
        border-radius: 14px;
        padding: 16px !important;
        margin-top: 45px;
    }

    .main-content {
        padding: 0 !important;
    }

    .employee-content {
        flex-direction: column;
        align-items: flex-start;
    }

    .employee-info {
        grid-template-columns: 1fr;
        gap: 12px;
        width: 100%;
    }
}

.director-popup {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(0, 0, 0, 0.6);
    z-index: 9999;
    justify-content: center;
    align-items: center;
}

.director-popup-content {
    background: #fff;
    max-width: 600px;
    width: 90%;
    border-radius: 12px;
    padding: 24px;
    position: relative;
}

.director-popup-close {
    position: absolute;
    top: 12px;
    right: 16px;
    font-size: 28px;
    cursor: pointer;
}

.popup-scroll-inner {
    position: absolute;
    top: 50%;
    left: 50%;
    background: white;
    transform: translate(-50%, -50%);
    border-radius: 30px;
    width: 33%;

}

.btn-close {
    background: rgba(229, 235, 240, 1) !important;
    border-radius: 100% !important;
    height: 26px !important;
    width: 26px !important;
    color: rgba(0, 47, 112, 1) !important;
    font-size: 33px !important;
    font-weight: 300 !important;
    display: flex;
    opacity: unset !important;
    justify-content: center;
    align-items: center;
}

.Popup-celebration {
    border: none;
    padding: 0;
    width: 648px;
    height: 316px;
    max-width: 90vw;
    max-height: 90vh;
    border-radius: 20px;
    overflow: hidden;
}

.Popup-celebration::backdrop {
    background: rgba(0, 0, 0, 0.4);
}

.dialog-container {
    display: flex;
    flex-direction: column;
    height: 100%;
}

.btn-close-custom {
    background: none;
    border: none;
    font-size: 1.5rem;
    font-weight: bold;
    cursor: pointer;
    opacity: 0.5;
    margin-top: 10px;
}

.dialog-content {
    text-align: center;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    flex-grow: 1;
    padding: 0 20px 20px 20px;
}

.success-title {
    font-size: 26px;
    font-weight: 700;
    color: #002F70;
}

.success-subtitle {
    font-size: 16px;
    color: #1A4775;
    font-weight: 400;
    margin: 0;
}

.btn-done {
    width: 100px;
    height: 36px;
    margin-top: 20px;
    color: #002F70;
    font-size: 14px;
    border: 1px solid #002F70;
    background-color: white;
    border-radius: 25px;
    cursor: pointer;
}
Custom CSS styles (optional)
Custom JavaScript
(function () { try { window.__jobDash = window.__jobDash || {}; window.__jobDash.loadedAt = new Date().toISOString(); window.__jobDash.location = String(window.location && window.location.href ? window.location.href : ""); } catch (e) { console.error(e); }

console.log("Employee card customScript loaded", (window.__jobDash && window.__jobDash.loadedAt) ? window.__jobDash.loadedAt : "");

const MAX_MB = 5;

const LIST_NAME = "Employee Details";
const LOOKUP_INTERNAL_NAME = "Resume";



const { origin, pathname } = window.location;

// Extract "/sites/Dev-DubaiHealth" or "/sites/UAT-DubaiHealth"
const siteMatch = pathname.match(/^\/sites\/[^/]+/i);
if (!siteMatch) {
    throw new Error("Cannot determine SharePoint site path");
}

const SITE_BASE = origin + siteMatch[0];
const SITE_BASE_REL = siteMatch[0]; // for server-relative URLs

const ASSETS_BASE = SITE_BASE_REL + "/Assets/DubaiHealth";

// Keep English as-is (same as your current logic)
const BASE_URL = SITE_BASE + "/English/admin/ManageCareer";
const JOB_DETAILS_BASE_URL = SITE_BASE + "/English/Career";
const LIB_SERVER_RELATIVE_URL = SITE_BASE_REL + "/English/admin/ManageCareer/MyResume";

function sanitizeFilePart(s) {
    return String(s || "")
        .replace(/[~"#%&*:<>?\/\\{|}]+/g, " ")
        .replace(/\s+/g, " ")
        .trim()
        .replace(/\s/g, "_");
}

function toAbsoluteUrl(serverRelativeUrl) {
    const origin = window.location.origin;
    const rel = String(serverRelativeUrl || '').trim();
    if (!rel) return '';
    if (/^https?:\/\//i.test(rel)) return rel;
    return origin.replace(/\/$/, '') + (rel.startsWith('/') ? rel : '/' + rel);
}

function toDownloadUrl(serverRelativeUrl) {
    const absolute = toAbsoluteUrl(serverRelativeUrl);
    if (!absolute) return '';
    return absolute + (absolute.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
}

let allJobs = [];
let savedInterested = [];
let savedVacancyIds = [];
let vacanciesStatusInternalName = "Status";
let vacanciesTitleInternalName = "Title";
let vacanciesTitleIsLookup = false;
let vacanciesClosingDateInternalName = "";
let loggedVacancyFvtKeys = false;
let defaultStatusBoxHtml = "";
initDashboard();

function jobDetailsHref(jobId) {
    const id = String(jobId || "").trim();
    return JOB_DETAILS_BASE_URL + "/SitePages/JobDetails.aspx?JobID=" + encodeURIComponent(id);
}

async function initDashboard() {
    try {
        const status = document.getElementById('status-job-section');
        defaultStatusBoxHtml = status ? (status.innerHTML || "") : "";
    } catch (e) {
        console.error(e);
    }

    try {
        autoFillEmployeeDetails();
    } catch (e) {
        console.error(e);
    }

    document.querySelectorAll('.nav-toggle').forEach(header => {
        header.addEventListener('click', function () {
            const group = this.parentElement;
            const willOpen = !group.classList.contains('open');
            group.classList.toggle('open');

            try {
                const nav = this.closest('.side-nav.my-prof-details');
                if (nav) {
                    if (willOpen) {
                        nav.classList.add('jobs-open');
                        const savedItem = nav.querySelector(".nav-item[data-target='job-section'][data-filter='Saved']");
                        if (savedItem) savedItem.click();
                    } else {
                        nav.classList.remove('jobs-open');
                        const profileItem = nav.querySelector(".nav-item[data-target='profile-section']");
                        if (profileItem) profileItem.click();
                    }
                }
            } catch (e) {
                console.error(e);
            }
        });
    });

    const navItems = document.querySelectorAll('.my-prof-details .nav-item');

    navItems.forEach(item => {
        item.addEventListener('click', async function () {

            // ACTIVE CLASS FIX
            navItems.forEach(i => i.classList.remove('active'));
            this.classList.add('active');

            const targetId = this.getAttribute('data-target');

            document.querySelectorAll('.content-pane').forEach(p =>
                p.classList.remove('active')
            );

            document.getElementById(targetId).classList.add('active');

            try {
                if (targetId !== 'job-section') {
                    document.querySelectorAll('.my-prof-details .nav-group.open').forEach(g => g.classList.remove('open'));
                    const nav = document.querySelector('.side-nav.my-prof-details');
                    if (nav) nav.classList.remove('jobs-open');
                } else {
                    const myJobsGroup = this.closest('.nav-group');
                    if (myJobsGroup && !myJobsGroup.classList.contains('open')) {
                        myJobsGroup.classList.add('open');
                    }
                    const nav = document.querySelector('.side-nav.my-prof-details');
                    if (nav) nav.classList.add('jobs-open');
                }
            } catch (e) {
                console.error(e);
            }

            if (targetId === 'job-section') {

                const filter = this.getAttribute('data-filter');
                const status = document.getElementById('status-job-section');
                status.style.display = 'block';

                if (filter === 'Applied') {
                    status.innerHTML = `<div class="d-flex flex-column">
<div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">1</span> <div class="status-label mx-3">Recieved</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The application has been submitted but has not yet been reviewed.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">2</span> <div class="status-label mx-3">Under Process with HR</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The application is currently under process with HR.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">3</span> <div class="status-label mx-3">Under Evaluation</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The application is currently being reviewed by Evaluator.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">4</span> <div class="status-label mx-3">Shortlisted for Interview</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The applicant progressed to the interview stage.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">5</span> <div class="status-label mx-3">Selected</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The applicant successfully passed the interview stage.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">6</span> <div class="status-label mx-3">Approved</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The applicant accepted the offer for the new role.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">7</span> <div class="status-label mx-3">Declined</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The applicant declined the offer.</span> </div> <div class="status-job d-flex justify-content-between align-items-center"> <div class="d-flex ga-4"> <span class="statuscount">8</span> <div class="status-label mx-3">Try Again</div> </div> <img src="${ASSETS_BASE}/images/information.png" class="img-info"> <span class="info">The applicant was not considered for this role but is encouraged to apply for other opportunities.</span> </div> </div>`; } else { status.innerHTML = defaultStatusBoxHtml; }
                document.getElementById('job-title-display').innerText = `${filter} Jobs`;

                await loadJobs(filter);

            } else {
                const status = document.getElementById('status-job-section');
                if (status) status.style.display = 'none';
            }

        });
    });
}
let __popupOriginalParent = null;
let __popupOriginalNextSibling = null;
window.showSuccessDialog = function (title, message, isArabic) {
    const popup = document.getElementById("Popup-job-apply");
    if (!popup) return;
    const hasTitle = String(title || "").trim() !== "";
    const hasMessage = message !== null && message !== undefined && String(message || "").trim() !== "";
    if (!hasTitle && !hasMessage) {
        popup.style.display = "none";
        return;
    }

    if (!__popupOriginalParent) {
        __popupOriginalParent = popup.parentNode;
        __popupOriginalNextSibling = popup.nextSibling;
    }

    if (popup.parentNode !== document.body) {
        document.body.appendChild(popup);
    }

    if (!popup.__myProfileCloseButtonsBound) {
        popup.querySelectorAll(".btn-close, .btn-done").forEach(function (button) {
            button.addEventListener("click", function (e) {
                e.preventDefault();
                e.stopPropagation();
                window.closeSuccessDialog && window.closeSuccessDialog();
            });
        });
        popup.__myProfileCloseButtonsBound = true;
    }

    const titleEl = popup.querySelector("#dialogTitle");
    const msgEl = popup.querySelector("#dialogMessage");

    if (titleEl) titleEl.textContent = String(title || '').trim() || (isArabic ? 'تم' : 'Done');
    if (msgEl) {
        msgEl.textContent = String(message || '').trim();
        msgEl.style.whiteSpace = "pre-line";
    }

    popup.style.display = "flex";
    popup.style.position = "fixed";
    popup.style.inset = "0";
    popup.style.background = "rgba(0, 0, 0, 0.4)";
    popup.style.zIndex = "10000";
    popup.style.justifyContent = "center";
    popup.style.alignItems = "center";

    const inner = popup.querySelector('.popup-scroll-inner');
    if (inner) {
        inner.style.position = 'relative';
        inner.style.top = 'auto';
        inner.style.left = 'auto';
        inner.style.transform = 'none';
    }
};

window.closeSuccessDialog = function () {
    const popup = document.getElementById("Popup-job-apply");
    if (!popup) return;
    popup.style.display = "none";

    try {
        if (__popupOriginalParent) {
            if (__popupOriginalNextSibling) {
                __popupOriginalParent.insertBefore(popup, __popupOriginalNextSibling);
            } else {
                __popupOriginalParent.appendChild(popup);
            }
        }
    } catch (e) { }
};

if (!window.__myProfilePopupCloseBound) {
    document.addEventListener("click", function (e) {
        const eventTarget = e.target && e.target.nodeType === 1
            ? e.target
            : (e.target && e.target.parentElement ? e.target.parentElement : null);
        const target = eventTarget && eventTarget.closest
            ? eventTarget.closest("#Popup-job-apply .btn-close, #Popup-job-apply .btn-done")
            : null;
        if (!target) return;

        e.preventDefault();
        e.stopPropagation();
        window.closeSuccessDialog && window.closeSuccessDialog();
    }, true);
    window.__myProfilePopupCloseBound = true;
}

async function autoFillEmployeeDetails() {
    try {
        const user = await getCurrentUser();
        const userName = user.Title || "";
        const userEmail = user.Email || user.email || "";
        const userId = user.UserId.NameId != null ? String(user.UserId.NameId) : "";

        let attempts = 0;
        const interval = setInterval(() => {
            const nameEl = document.getElementById('empName');
            const emailEl = document.getElementById('empEmail');
            const idEl = document.getElementById('empId');
            const photoEl = document.getElementById('empPhoto');

            if (nameEl && emailEl && idEl && photoEl) {
                nameEl.textContent = userName;
                emailEl.textContent = userEmail;
                idEl.textContent = userId;

                if (userEmail) {
                    const photoUrl = window.location.origin.replace(/\/$/, "") +
                        "/_layouts/15/userphoto.aspx?size=L&accountname=" + encodeURIComponent(userEmail);

                    // Show loader, hide placeholder
                    const loader = document.getElementById('empPhotoLoader');
                    const placeholder = document.getElementById('empPhotoPlaceholder');
                    if (loader) loader.style.display = 'flex';
                    if (placeholder) placeholder.style.display = 'none';
                    photoEl.style.display = 'none';

                    photoEl.onload = function () {
                        photoEl.style.display = 'block';
                        if (loader) loader.style.display = 'none';
                        if (placeholder) placeholder.style.display = 'none';
                    };

                    photoEl.onerror = function () {
                        photoEl.style.display = 'none';
                        if (loader) loader.style.display = 'none';
                        if (placeholder) placeholder.style.display = 'flex';
                    };

                    photoEl.src = photoUrl;
                } else {
                    // No email, show placeholder
                    const loader = document.getElementById('empPhotoLoader');
                    const placeholder = document.getElementById('empPhotoPlaceholder');
                    if (loader) loader.style.display = 'none';
                    if (placeholder) placeholder.style.display = 'flex';
                    photoEl.style.display = 'none';
                }

                clearInterval(interval);
            }

            attempts++;
            if (attempts > 10) {
                clearInterval(interval);
            }
        }, 500);

        // Upsert Employee Details list record with current user info on page load
        if (userId) {
            try {
                const digest = await spDigest();
                const safeId = userId.replace(/'/g, "''");
                const existing = await spJson(
                    webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items" +
                    "?$select=Id&$filter=EmployeeID eq '" + safeId + "'&$top=1",
                    { method: "GET" }
                );
                const itemData = {
                    Title: userName,
                    EmployeeName: userName,
                    EmployeeID: userId,
                    Email: userEmail
                };
                if (existing && existing.value && existing.value.length > 0) {
                    const itemId = existing.value[0].Id;
                    await spJson(
                        webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" + itemId + ")",
                        {
                            method: "POST",
                            headers: {
                                "Content-Type": "application/json;odata=nometadata",
                                "X-RequestDigest": digest,
                                "X-HTTP-Method": "MERGE",
                                "IF-MATCH": "*"
                            },
                            body: JSON.stringify(itemData)
                        }
                    );
                } else {
                    await spJson(
                        webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items",
                        {
                            method: "POST",
                            headers: {
                                "Content-Type": "application/json;odata=nometadata",
                                "X-RequestDigest": digest
                            },
                            body: JSON.stringify(itemData)
                        }
                    );
                }
            } catch (e) {
                console.error('[EmployeeDetails] upsert failed', e);
            }
        }
    } catch (e) {
        console.error(e);
    }
}

let currentLoadRequestId = 0;

async function loadJobs(filterType) {
    const requestId = ++currentLoadRequestId;
    const container = document.getElementById('jobListContainer');
    container.innerHTML = "<p>Loading jobs...</p>";

    try {
        console.log("[Jobs] loadJobs", { filterType, requestId, cached: allJobs.length });
        const user = await getCurrentUser();
        if (filterType === "Saved") {

            if (requestId !== currentLoadRequestId) return;

            const employeeIdText = String(user && user.UserId.NameId != null ? user.UserId.NameId : "");

            const interestedRes = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Interested Jobs')/items" +
                "?$select=Id,JobID,EmployeeID" +
                "&$filter=EmployeeID eq '" + employeeIdText.replace(/'/g, "''") + "'",
                { method: "GET" }
            );
            if (requestId !== currentLoadRequestId) return;

            savedInterested = interestedRes.value || [];
            savedVacancyIds = Array.from(new Set(savedInterested.map(x => String(x.JobID || "").trim()).filter(Boolean)));

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.savedInterested = savedInterested;
                window.__jobDash.savedVacancyIds = savedVacancyIds;
            } catch (e) {
                console.error(e);
            }

            await ensureVacanciesForVacancyIds(savedVacancyIds);
            if (requestId !== currentLoadRequestId) return;

            renderFilteredJobs(filterType);
            return;
        }

        if (allJobs.length === 0) {
            if (requestId !== currentLoadRequestId) return;
            const employeeIdText = String(user && user.UserId.NameId != null ? user.UserId.NameId : "");


            const res = await fetch(
                `${BASE_URL}/_api/web/lists/getbytitle('Employee Job')/items` +
                `?$select=Id,Title,Status,AppliedDate,IsFavorite,Modified,JobID/Id,JobID/Title,JobIDId` +
                `&$expand=JobID` +
                "&$filter=EmployeeID eq '" + employeeIdText.replace(/'/g, "''") + "'",
                {
                    headers: { "Accept": "application/json;odata=nometadata" }
                }
            );
            const data = await res.json();
            if (requestId !== currentLoadRequestId) return;

            allJobs = data.value || [];
            console.log("[Jobs] fetched Employee Job", { count: allJobs.length });
        }

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.allJobs = allJobs;
            window.__jobDash.jobIdsRaw = allJobs.map(j => j.JobID);
            window.__jobDash.jobIDs = allJobs.map(j => {
                const fromId = (typeof j.JobIDId === "number" || typeof j.JobIDId === "string") ? j.JobIDId : null;
                const fromObj = j.JobID && (typeof j.JobID.Id === "number" || typeof j.JobID.Id === "string") ? j.JobID.Id : null;
                const vId = fromId != null ? fromId : fromObj;
                return vId != null ? String(vId).trim() : "";
            }).filter(Boolean);
        } catch (e) {
            console.error(e);
        }

        await ensureVacanciesForJobs(allJobs);
        if (requestId !== currentLoadRequestId) return;

        renderFilteredJobs(filterType);
    } catch (e) {
        if (requestId !== currentLoadRequestId) return;
        console.error("[Jobs] loadJobs error", e);
        container.innerHTML = "Error loading jobs.";
    }
}

let vacanciesByJobId = {};

function getFieldText(v) {
    if (v == null) return "";
    if (typeof v === "string" || typeof v === "number") return String(v);
    if (Array.isArray(v)) return v.map(getFieldText).filter(Boolean).join(", ");
    if (v && typeof v === "object" && Array.isArray(v.results)) return v.results.map(getFieldText).filter(Boolean).join(", ");
    return String(v);
}

function getVacancyStatusText(v) {
    if (!v) return "";

    // Check if the job is deactivated
    if (v.IsActive === false || v.IsActive === "false" || v.IsActive === 0) {
        return "Deactivated";
    }

    const direct =
        getFieldText(v[vacanciesStatusInternalName]) ||
        getFieldText(v.Status);

    if (direct) return direct;

    const fvt = v.FieldValuesAsText;
    if (fvt && typeof fvt === "object") {
        const byKnown =
            getFieldText(fvt[vacanciesStatusInternalName]) ||
            getFieldText(fvt.Status);

        if (byKnown) return byKnown;

        const key = Object.keys(fvt).find(k => k && String(k).toLowerCase().includes("status") && getFieldText(fvt[k]));
        if (key) return getFieldText(fvt[key]);
    }

    if (!loggedVacancyFvtKeys && v && v.FieldValuesAsText) {
        loggedVacancyFvtKeys = true;
        try {
            console.log("[Vacancies] FieldValuesAsText keys", Object.keys(v.FieldValuesAsText));
            console.log("[Vacancies] FieldValuesAsText sample", v.FieldValuesAsText);
        } catch (e) {
            console.error(e);
        }
    }

    return "";
}

async function ensureVacancyFieldValuesAsText(v) {
    try {
        if (!v || !v.Id) return;
        if (v.FieldValuesAsText && typeof v.FieldValuesAsText === "object") return;

        const fvt = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/items(" + v.Id + ")/FieldValuesAsText",
            { method: "GET" }
        );

        if (fvt && typeof fvt === "object") v.FieldValuesAsText = fvt;

        if (!loggedVacancyFvtKeys && v && v.FieldValuesAsText) {
            loggedVacancyFvtKeys = true;
            try {
                console.log("[Vacancies] FieldValuesAsText keys", Object.keys(v.FieldValuesAsText));
                console.log("[Vacancies] FieldValuesAsText sample", v.FieldValuesAsText);
            } catch (e) {
                console.error(e);
            }
        }
    } catch (e) {
        console.error(e);
    }
}

async function ensureVacanciesStatusInternalName() {
    if (vacanciesStatusInternalName && vacanciesStatusInternalName !== "Status") return vacanciesStatusInternalName;

    try {
        const fields = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/fields?$select=Title,InternalName",
            { method: "GET" }
        );

        const match = (fields.value || []).find(f => String(f.Title || "").toLowerCase().indexOf("status") !== -1);
        if (match && match.InternalName) vacanciesStatusInternalName = match.InternalName;
    } catch (e) {
        console.error(e);
    }

    return vacanciesStatusInternalName;
}

async function ensureVacanciesTitleInternalName() {
    if (vacanciesTitleInternalName && vacanciesTitleInternalName !== "Title") return vacanciesTitleInternalName;

    try {
        const fields = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/fields?$select=Title,InternalName",
            { method: "GET" }
        );

        const preferredTitles = [
            "jobid: title",
            "job id: title",
            "jobid title",
            "job id title"
        ];

        const lower = (fields.value || []).map(f => ({
            Title: f.Title,
            InternalName: f.InternalName,
            t: String(f.Title || "").toLowerCase().trim()
        }));

        let match = lower.find(f => preferredTitles.includes(f.t));

        if (!match) {
            match = lower.find(f => f.t.includes("job") && f.t.includes("title") && f.InternalName);
        }

        if (match && match.InternalName) vacanciesTitleInternalName = match.InternalName;

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesTitleInternalName = vacanciesTitleInternalName;
        } catch (e) {
            console.error(e);
        }
    } catch (e) {
        console.error(e);
    }

    return vacanciesTitleInternalName;
}

async function ensureVacanciesClosingDateInternalName() {
    if (vacanciesClosingDateInternalName) return vacanciesClosingDateInternalName;

    try {
        const fields = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/fields?$select=Title,InternalName,TypeAsString",
            { method: "GET" }
        );

        const candidates = (fields.value || [])
            .map(f => ({
                Title: f.Title,
                InternalName: f.InternalName,
                TypeAsString: f.TypeAsString,
                t: String(f.Title || "").toLowerCase().trim()
            }))
            .filter(f => String(f.TypeAsString || "").toLowerCase().indexOf("datetime") !== -1);

        const match = candidates.find(f => f.t.includes("closing")) ||
            candidates.find(f => f.t.includes("close") && f.t.includes("date")) ||
            candidates.find(f => f.t.includes("end") && f.t.includes("date"));

        vacanciesClosingDateInternalName = match && match.InternalName ? match.InternalName : "";

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesClosingDateInternalName = vacanciesClosingDateInternalName;
        } catch (e) {
            console.error(e);
        }
    } catch (e) {
        console.error(e);
    }

    return vacanciesClosingDateInternalName;
}

async function getVacanciesFieldType(internalName) {
    try {
        const f = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/fields/getbyinternalnameortitle('" +
            encodeURIComponent(internalName) +
            "')?$select=InternalName,TypeAsString",
            { method: "GET" }
        );
        return f && f.TypeAsString ? String(f.TypeAsString) : "";
    } catch (e) {
        console.error(e);
        return "";
    }
}

async function debugVacanciesSample() {
    try {
        const sample = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/items" +
            "?$select=Id,Title&$top=5",
            { method: "GET" }
        );

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesSample = sample;
        } catch (e) {
            console.error(e);
        }

        console.log("[Vacancies] sample (top 5)", sample);
    } catch (e) {
        console.error("[Vacancies] sample fetch error", e);
        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesSampleError = String(e && e.message ? e.message : e);
        } catch (err) {
            console.error(err);
        }
    }
}

async function ensureVacanciesForJobs(jobs) {
    const vacancyIds = Array.from(
        new Set(
            (jobs || [])
                .map(j => {
                    const fromId = (typeof j.JobIDId === "number" || typeof j.JobIDId === "string") ? j.JobIDId : null;
                    const fromObj = j.JobID && (typeof j.JobID.Id === "number" || typeof j.JobID.Id === "string") ? j.JobID.Id : null;
                    const vId = fromId != null ? fromId : fromObj;
                    return vId != null ? String(vId).trim() : "";
                })
                .filter(x => /^\d+$/.test(x))
        )
    );

    await ensureVacanciesForVacancyIds(vacancyIds);
}

async function ensureVacanciesForVacancyIds(vacancyIds) {
    const ids = (vacancyIds || []).map(x => String(x).trim()).filter(Boolean).filter(x => /^\d+$/.test(x));

    try {
        window.__jobDash = window.__jobDash || {};
        window.__jobDash.vacancyIds = ids;
    } catch (e) {
        console.error(e);
    }

    const missing = ids.filter(id => !vacanciesByJobId[id]);
    if (!missing.length) return;

    const statusInternal = await ensureVacanciesStatusInternalName();
    const titleInternal = await ensureVacanciesTitleInternalName();
    const closingInternal = await ensureVacanciesClosingDateInternalName();

    const titleType = await getVacanciesFieldType(titleInternal);
    const titleIsLookup =
        String(titleType).toLowerCase().indexOf("lookup") !== -1 ||
        (!titleType && String(titleInternal).toLowerCase() === "jobtitle");
    vacanciesTitleIsLookup = titleIsLookup;

    try {
        window.__jobDash = window.__jobDash || {};
        window.__jobDash.vacanciesTitleType = titleType;
        window.__jobDash.vacanciesTitleIsLookup = titleIsLookup;
    } catch (e) {
        console.error(e);
    }

    try {
        window.__jobDash = window.__jobDash || {};
        window.__jobDash.vacanciesStatusInternalName = statusInternal;
        window.__jobDash.vacanciesTitleInternalName = titleInternal;
        window.__jobDash.vacanciesClosingDateInternalName = closingInternal;
    } catch (e) {
        console.error(e);
    }

    const parts = missing.map(id => "Id eq " + Number(id));
    const filter = parts.join(' or ');

    try {
        console.log("[Vacancies] fetching", { missing: missing.length, statusInternal });

        const selectParts = ["Id", statusInternal, "IsActive"];
        const expandParts = [];

        if (closingInternal) {
            selectParts.push(closingInternal);
        }

        if (vacanciesTitleIsLookup) {
            selectParts.push(titleInternal + "/Id");
            selectParts.push(titleInternal + "/Title");
            expandParts.push(titleInternal);
        } else {
            selectParts.push(titleInternal);
        }

        const res = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('Vacancies')/items" +
            "?$select=" + selectParts.join(",") +
            (expandParts.length ? "&$expand=" + expandParts.join(",") : "") +
            (filter ? "&$filter=" + encodeURIComponent(filter) : ""),
            { method: 'GET' }
        );

        console.log("[Vacancies] fetched", (res.value || []).length);

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.lastVacanciesResponse = res;
        } catch (e) {
            console.error(e);
        }

        if (!res.value || !res.value.length) {
            await debugVacanciesSample();
        }

        for (const v of (res.value || [])) {
            const id = String(v.Id || '').trim();
            if (!id) continue;

            if (!getVacancyStatusText(v)) {
                await ensureVacancyFieldValuesAsText(v);
            }

            vacanciesByJobId[id] = v;
        }

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesByJobId = vacanciesByJobId;
            const firstKey = Object.keys(vacanciesByJobId || {})[0];
            window.__jobDash.sampleVacancy = firstKey ? vacanciesByJobId[firstKey] : null;
        } catch (e) {
            console.error(e);
        }
    } catch (e) {
        console.error("[Vacancies] ensureVacanciesForJobs error", e);

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.lastVacanciesError = String(e && e.message ? e.message : e);
        } catch (err) {
            console.error(err);
        }
    }
}

function fmtDate(d) {
    try {
        const dt = d instanceof Date ? d : new Date(d);
        if (isNaN(dt.getTime())) return "";
        const day = String(dt.getDate()).padStart(2, '0');
        const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
        const month = months[dt.getMonth()];
        const year = dt.getFullYear();
        return `${day} ${month} ${year}`;
    } catch {
        return "";
    }
}

function fmtSharePointDateOnly(d) {
    return fmtDate(d);
}

function fmtSharePointDateOnly(d) {
    try {
        const raw = String(d || '').trim();
        if (!raw) return "";

        const dt = d instanceof Date ? d : new Date(raw);
        if (isNaN(dt.getTime())) return "";

        return new Intl.DateTimeFormat('en-GB', {
            day: '2-digit',
            month: 'short',
            year: 'numeric',
            timeZone: 'Asia/Dubai'
        }).format(dt);
    } catch {
        return "";
    }
}

function getStatusClass(statusText) {
    const status = String(statusText || "").toLowerCase().trim();
    if (status.includes("closed") || status.includes("close")) return "status-closed";
    if (status.includes("opened") || status.includes("open")) return "status-opened";
    if (status.includes("canceled") || status.includes("cancel")) return "status-canceled";
    if (status.includes("deactivated") || status.includes("deactivate")) return "status-deactivated";
    return "status-opened";
}

async function renderFilteredJobs(filter) {
    var currentUserDetails = await getCurrentUser();
    const container = document.getElementById('jobListContainer');

    if (filter === "Saved") {
        const ids = savedVacancyIds || [];
        if (!ids.length) {
            container.innerHTML = `<p class="no-jobs">No ${filter} jobs found.</p>`;
            return;
        }

        container.innerHTML = "";

        ids.forEach(vacancyId => {
            const v = vacanciesByJobId[String(vacancyId || "").trim()] || {};

            const rawTitleVal = v[vacanciesTitleInternalName];
            const displayTitle = (
                vacanciesTitleIsLookup
                    ? ((rawTitleVal && (rawTitleVal.Title || rawTitleVal.title)) ? (rawTitleVal.Title || rawTitleVal.title) : "")
                    : (rawTitleVal != null ? String(rawTitleVal) : "")
            ) || v.Title || 'Untitled Job';

            const closingVal = vacanciesClosingDateInternalName ? v[vacanciesClosingDateInternalName] : "";
            const closingDate = fmtSharePointDateOnly(closingVal);
            const vStatus = getVacancyStatusText(v);

            const interested = (savedInterested || []).find(x => String(x.JobID || "").trim() === String(vacancyId || "").trim());
            const interestedId = interested ? interested.Id : "";

            const statusClass = getStatusClass(vStatus);
            const jobDetailsUrl = jobDetailsHref(String(vacancyId || '').trim());
            container.innerHTML += `
  <div class="employee-card mb-3 job-card" style="cursor:pointer;"
       data-id="${interestedId}"
       data-interestedid="${interestedId}"
       data-jobid="${String(vacancyId || '').trim()}">

    <div class="employee-content" style="margin-top:0;">
      <div class="job-row">
        <div class="job-left">
          <input type="checkbox" class="job-checkbox" onclick="event.stopPropagation();">
          <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
            <div class="job-main">
              <div class="job-title">${displayTitle}</div>
              <div class="job-sub">Closing Date: ${closingDate}</div>
            </div>
          </a>
        </div>

        <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
          <div class="job-right">
            <div class="status-pill ${statusClass}">${vStatus}</div>
            <div class="job-chevron">›</div>
          </div>
        </a>
      </div>
    </div>
  </div>
`;
        });

        container.innerHTML += `
<div style="margin-top:20px; text-align:right;">
  <button id="bulkActionBtn"
          class="cv-save"
          data-action="Delete"
          data-filter="${filter}">
    Delete
  </button>
</div>

`; return; }

    if (filter === "In Progress") {
        const draftJobs = (allJobs || []).filter(j => String(j.Status || "").trim() === "Draft");
        if (!draftJobs.length) {
            container.innerHTML = `<p class="no-jobs">No ${filter} jobs found.</p>`;
            return;
        }

        container.innerHTML = "";

        draftJobs.forEach(job => {
            const vacancyId = (
                (typeof job.JobIDId === "number" || typeof job.JobIDId === "string") ? String(job.JobIDId).trim() :
                    (job.JobID && (typeof job.JobID.Id === "number" || typeof job.JobID.Id === "string")) ? String(job.JobID.Id).trim() :
                        ""
            );

            const v = vacancyId ? (vacanciesByJobId[vacancyId] || {}) : {};

            const rawTitleVal = v[vacanciesTitleInternalName];
            const displayTitle = (
                vacanciesTitleIsLookup
                    ? ((rawTitleVal && (rawTitleVal.Title || rawTitleVal.title)) ? (rawTitleVal.Title || rawTitleVal.title) : "")
                    : (rawTitleVal != null ? String(rawTitleVal) : "")
            ) || v.Title || job.Title || 'Untitled Job';

            const closingVal = vacanciesClosingDateInternalName ? v[vacanciesClosingDateInternalName] : "";
            const closingDate = fmtSharePointDateOnly(closingVal);
            const vStatus = getVacancyStatusText(v);

            const statusClass = getStatusClass(vStatus);
            const jobDetailsUrl = jobDetailsHref(vacancyId);
            container.innerHTML += `
  <div class="employee-card mb-3 job-card" style="cursor:pointer;"
       data-id="${job.Id}"
       data-jobid="${vacancyId}">

    <div class="employee-content" style="margin-top:0;">
      <div class="job-row">
        <div class="job-left">
          <input type="checkbox" class="job-checkbox" onclick="event.stopPropagation();">
          <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
            <div class="job-main">
              <div class="job-title">${displayTitle}</div>
              <div class="job-sub">Closing Date: ${closingDate}</div>
            </div>
          </a>
        </div>

        <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
          <div class="job-right">
            <div class="status-pill ${statusClass}">${vStatus}</div>
            <div class="job-chevron">›</div>
          </div>
        </a>
      </div>
    </div>
  </div>
`;
        });

        container.innerHTML += `
<div style="margin-top:20px; text-align:right;">
  <button id="bulkActionBtn"
          class="cv-save"
          data-action="Delete"
          data-filter="${filter}">
    Delete
  </button>
</div>

`; return; }

    const filtered = allJobs.filter(job => {
        if (filter === 'Saved') return job.Status === "Draft";
        if (filter === 'Applied') return String(job.Status || "").trim() !== "Draft";
        if (filter === 'In Progress') return false;
        return false;
    });

    if (!filtered.length) {
        container.innerHTML = `<p class="no-jobs">No ${filter} jobs found.</p>`;
        return;
    }

    container.innerHTML = "";



    filtered.forEach(job => {

        const vacancyId = (
            (typeof job.JobIDId === "number" || typeof job.JobIDId === "string") ? String(job.JobIDId).trim() :
                (job.JobID && (typeof job.JobID.Id === "number" || typeof job.JobID.Id === "string")) ? String(job.JobID.Id).trim() :
                    ""
        );

        const v = vacancyId ? (vacanciesByJobId[vacancyId] || {}) : {};
        const rawTitleVal = v[vacanciesTitleInternalName];
        const displayTitle = (
            vacanciesTitleIsLookup
                ? ((rawTitleVal && (rawTitleVal.Title || rawTitleVal.title)) ? (rawTitleVal.Title || rawTitleVal.title) : "")
                : (rawTitleVal != null ? String(rawTitleVal) : "")
        ) || v.Title || job.Title || 'Untitled Job';
        const closingVal = vacanciesClosingDateInternalName ? v[vacanciesClosingDateInternalName] : "";
        const closingDate = fmtSharePointDateOnly(closingVal);
        const vStatus = (filter === "Applied") ? String(job.Status || "") : getVacancyStatusText(v);
        const appliedDate = (filter === "Applied") ? fmtDate(job.AppliedDate) : "";

        const statusClass = getStatusClass(vStatus);
        const jobDetailsUrl = jobDetailsHref(vacancyId);
        container.innerHTML += `
  <div class="employee-card mb-3 job-card" style="cursor:pointer;"
       data-id="${job.Id}"
       data-jobid="${vacancyId}">

    <div class="employee-content" style="margin-top:0;">
      <div class="job-row">
        <div class="job-left">
          <input type="checkbox" class="job-checkbox" onclick="event.stopPropagation();">
          <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
            <div class="job-main">
              <div class="job-title">${displayTitle}</div>
              <div class="job-sub">Closing Date: ${closingDate}</div>
            </div>
          </a>
        </div>

        <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
          <div class="job-right">
            <div class="applied-jobs-status">
            <div class="status-pill ${statusClass}">${vStatus}</div>
             ${appliedDate ? `<div class="job-sub" style="font-size:10px;color:#6b7280;">Applied: ${appliedDate}</div></div>` : ''}
            <div class="job-chevron">›</div>
          </div>
        </a>
      </div>
    </div>
  </div>
`;
    });

    const actionText = filter === "Applied" ? "Withdraw" : "Delete";

    container.innerHTML += `
<div style="margin-top:20px; text-align:right;">
  <button id="bulkActionBtn"
          class="cv-save"
          data-action="${actionText}"
          data-filter="${filter}">
    ${actionText}
  </button>
</div>

`; }

function webUrl() {
    if (typeof BASE_URL !== "undefined" && BASE_URL) return BASE_URL;
    var ctx = window._spPageContextInfo;
    return (ctx && ctx.webAbsoluteUrl) ? ctx.webAbsoluteUrl : "";
}

// async function getJson(url) {
//     const res = await fetch(url, {
//         headers: { Accept: "application/json;odata=nometadata" },
//         credentials: "same-origin"
//     });
//     const text = await res.text();
//     if (!res.ok) throw new Error("HTTP " + res.status + " for " + url + " :: " + text);
//     return text ? JSON.parse(text) : {};
// }

async function spJson(url, options) {
    const res = await fetch(url, {
        credentials: "same-origin",
        ...options,
        headers: {
            Accept: "application/json;odata=nometadata",
            ...(options && options.headers ? options.headers : {})
        }
    });
    const text = await res.text();
    if (!res.ok) throw new Error(res.status + " :: " + text);
    return text ? JSON.parse(text) : {};
}

async function spDigest() {
    const data = await spJson(webUrl() + "/_api/contextinfo", {
        method: "POST",
        headers: { "Content-Type": "application/json;odata=nometadata" }
    });
    return data.FormDigestValue;
}

async function getCurrentUser() {
    return await spJson(webUrl() + "/_api/web/currentuser", { method: "GET" });
}

document.addEventListener("click", async function (e) {

    if (e.target.id === "bulkActionBtn") {

        const btn = e.target;
        const filter = btn.dataset.filter;

        const selected = document.querySelectorAll(".job-checkbox:checked");

        if (!selected.length) {
            showSuccessDialog("Warning", "Select at least one item.", false);
            return;
        }

        btn.disabled = true;

        try {

            const digest = await spDigest();

            for (let cb of selected) {

                const card = cb.closest(".job-card");
                const itemId = card.dataset.id;

                if (filter === "Saved") {
                    const interestedId = card.dataset.interestedid || itemId;
                    if (interestedId) {
                        try {
                            const delInterested = await fetch(
                                webUrl() +
                                "/_api/web/lists/getbytitle('Interested Jobs')/items(" + interestedId + ")",
                                {
                                    method: "POST",
                                    credentials: "same-origin",
                                    headers: {
                                        "X-RequestDigest": digest,
                                        "IF-MATCH": "*",
                                        "X-HTTP-Method": "DELETE"
                                    }
                                }
                            );
                            if (!delInterested.ok && delInterested.status !== 404) {
                                const t = await delInterested.text();
                                throw new Error(delInterested.status + " :: " + t);
                            }
                        } catch (err) {
                            console.error(err);
                        }
                    }

                    savedInterested = (savedInterested || []).filter(x => String(x.Id) !== String(interestedId));
                    savedVacancyIds = Array.from(new Set((savedInterested || []).map(x => String(x.JobID || "").trim()).filter(Boolean)));
                    continue;
                }

                try {
                    const delRes = await fetch(
                        webUrl() +
                        "/_api/web/lists/getbytitle('Employee Job')/items(" + itemId + ")",
                        {
                            method: "POST",
                            credentials: "same-origin",
                            headers: {
                                "X-RequestDigest": digest,
                                "IF-MATCH": "*",
                                "X-HTTP-Method": "DELETE"
                            }
                        }
                    );
                    if (!delRes.ok && delRes.status !== 404) {
                        const t = await delRes.text();
                        throw new Error(delRes.status + " :: " + t);
                    }
                } catch (err) {
                    console.error(err);
                }

                allJobs = allJobs.filter(j => String(j.Id) !== String(itemId));
            }

            showSuccessDialog(
                "Done",
                filter === "Applied"
                    ? "Selected applications withdrawn."
                    : "Selected jobs deleted.",
                false
            );

            renderFilteredJobs(filter);

        } catch (err) {
            console.error(err);
            showSuccessDialog("Error", "Error occurred during action.", false);
        }

        btn.disabled = false;
    }
});

async function getListEntityType(listTitle) {
    const info = await spJson(
        webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')?$select=ListItemEntityTypeFullName",
        { method: "GET" }
    );
    return info.ListItemEntityTypeFullName;
}

function setStatus(msg, type) {
    const el = document.getElementById("cvStatus");
    const spinner = document.getElementById("cvStatusSpinner");
    const icon = document.getElementById("cvStatusIcon");
    const text = document.getElementById("cvStatusText");

    if (!el) return;

    el.classList.remove("loading", "success", "error");

    if (!msg || type === null) {
        el.style.display = "none";
        if (text) text.textContent = "";
        if (spinner) spinner.style.display = "none";
        if (icon) icon.textContent = "";
        return;
    }

    el.style.display = "flex";
    if (text) text.textContent = msg;

    if (type === "loading") {
        el.classList.add("loading");
        if (spinner) spinner.style.display = "inline-block";
        if (icon) icon.textContent = "";
        return;
    }

    if (type === "success") {
        el.classList.add("success");
        if (spinner) spinner.style.display = "none";
        if (icon) icon.textContent = "✓";
        return;
    }

    if (type === "error") {
        el.classList.add("error");
        if (spinner) spinner.style.display = "none";
        if (icon) icon.textContent = "×";
        return;
    }

    if (spinner) spinner.style.display = "none";
    if (icon) icon.textContent = "";
}

function setDisabledSave(disabled) {
    const btn = document.getElementById("cvSaveBtn");
    if (!btn) return;

    btn.disabled = !!disabled;
    btn.classList.toggle("is-disabled", !!disabled);
    btn.classList.toggle("is-enabled", !disabled);
}

function formatFileSize(bytes) {
    if (bytes == null || isNaN(bytes)) return "";
    const kb = 1024;
    const mb = kb * 1024;
    if (bytes >= mb) return (bytes / mb).toFixed(1) + " MB";
    if (bytes >= kb) return (bytes / kb).toFixed(1) + " KB";
    return bytes + " bytes";
}

async function showCurrent(serverRelativeUrl, fileName, fileSize) {
    console.log("Showing current file:", { serverRelativeUrl, fileName, fileSize });
    const wrap = document.getElementById("cvCurrentWrap");
    const link = document.getElementById("cvCurrentLink");
    if (!wrap || !link) return;
    const name = wrap.querySelector('.cv-filename');
    const size = wrap.querySelector('.cv-filesize');
    if (!name || !size) return;

    // Apply requested styling to the selected/current name container if present
    // (selector exists in template as #cvSelectedName)
    const selectedName = document.getElementById('cvSelectedName');
    if (selectedName) {
        // selectedName.style.textDecoration = 'line-through';
        selectedName.style.fontSize = '14px';
        selectedName.style.fontWeight = '500';
        selectedName.style.color = '#0f3c64';
        selectedName.style.overflow = 'hidden';
        selectedName.style.textOverflow = 'ellipsis';
        selectedName.style.whiteSpace = 'nowrap';
        selectedName.style.maxWidth = 'max-content';
    }


    const downloadUrl = toDownloadUrl(serverRelativeUrl);
    link.href = downloadUrl || '#';
    link.target = '_blank';
    link.rel = 'noopener';
    if (fileName) {
        link.setAttribute('download', String(fileName));
    } else {
        link.removeAttribute('download');
    }
    name.textContent = fileName || "";
    size.textContent = fileSize ? formatFileSize(fileSize) : "";
    wrap.style.display = "block";
    wrap.style.opacity = "1";
    name.style.textDecoration = "";
    const clearBtn = document.getElementById("cvCurrentClearBtn");
    if (clearBtn) clearBtn.disabled = false;
}

function hideCurrent() {
    console.log("Hiding current file");
    const wrap = document.getElementById("cvCurrentWrap");
    const link = document.getElementById("cvCurrentLink");
    if (wrap) wrap.style.display = "none";
    if (link) {
        link.href = '#';
        link.removeAttribute('download');
    }
    if (wrap) {
        const name = wrap.querySelector('.cv-filename');
        const size = wrap.querySelector('.cv-filesize');
        if (name) name.textContent = "";
        if (size) size.textContent = "";
    }
}

async function getLibraryRootFolderServerRelativeUrl() {
    return LIB_SERVER_RELATIVE_URL;
}

async function getOrCreateEmployeeDetailsItemId(userId, digest, userName, userEmail) {
    const userIdText = String(userId);
    const displayName = userName || "";
    const email = userEmail || "";

    // Find by EmployeeID text field
    const items = await spJson(
        webUrl() +
        "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items" +
        "?$select=Id,EmployeeID" +
        "&$filter=EmployeeID eq '" + userIdText.replace(/'/g, "''") + "'" +
        "&$top=1",
        { method: "GET" }
    );

    const existing = items && items.value && items.value[0] ? items.value[0] : null;
    if (existing) {
        // Update user fields on the existing record to keep them in sync
        await spJson(
            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" + existing.Id + ")",
            {
                method: "POST",
                headers: {
                    "Content-Type": "application/json;odata=nometadata",
                    "X-RequestDigest": digest,
                    "X-HTTP-Method": "MERGE",
                    "IF-MATCH": "*"
                },
                body: JSON.stringify({
                    Title: displayName,
                    EmployeeName: displayName,
                    Email: email
                })
            }
        );
        return existing.Id;
    }

    // Create if not found with all user fields
    const entityType = await getListEntityType(LIST_NAME);

    const created = await spJson(
        webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items",
        {
            method: "POST",
            headers: {
                "Content-Type": "application/json;odata=nometadata",
                "X-RequestDigest": digest
            },
            body: JSON.stringify({
                Title: displayName,
                EmployeeName: displayName,
                EmployeeID: userIdText,
                Email: email
            })
        }
    );

    return created.Id;
}

async function getFieldInfo(listTitle, fieldTitleOrInternalName) {
    // Try by internal name first
    try {
        const f = await spJson(
            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')/fields/getbyinternalnameortitle('" +
            encodeURIComponent(fieldTitleOrInternalName) +
            "')?$select=Title,InternalName,TypeAsString,AllowMultipleValues",
            { method: "GET" }
        );
        return f;
    } catch {
        // fallback: search by Title
    }

    const fields = await spJson(
        webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')/fields?$select=Title,InternalName,TypeAsString,AllowMultipleValues",
        { method: "GET" }
    );

    const match = (fields.value || []).find(x => String(x.Title).toLowerCase() === String(fieldTitleOrInternalName).toLowerCase());
    if (!match) throw new Error("Field not found: " + fieldTitleOrInternalName);
    return match;
}


async function updateResumeLookup(employeeItemId, libraryItemId, digest) {
    // Detect field config (internal name + single/multi lookup)
    const field = await getFieldInfo(LIST_NAME, LOOKUP_INTERNAL_NAME);

    if (String(field.TypeAsString).toLowerCase().indexOf("lookup") === -1) {
        throw new Error(`Field '${field.Title}' is not a Lookup field (TypeAsString=${field.TypeAsString}).`);
    }

    const internal = field.InternalName; // this is the TRUE internal name
    const updateFieldName = internal + "Id";

    const body = {};
    if (field.AllowMultipleValues) {
        body[updateFieldName] = { results: libraryItemId ? [Number(libraryItemId)] : [] };
    } else {
        body[updateFieldName] = libraryItemId ? Number(libraryItemId) : null;
    }

    const url =
        webUrl() +
        "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" +
        employeeItemId +
        ")";

    const res = await fetch(url, {
        method: "POST",
        credentials: "same-origin",
        headers: {
            Accept: "application/json;odata=nometadata",
            "Content-Type": "application/json;odata=nometadata",
            "X-RequestDigest": digest,
            "IF-MATCH": "*",
            "X-HTTP-Method": "MERGE"
        },
        body: JSON.stringify(body)
    });

    if (!res.ok) {
        const text = await res.text();
        throw new Error(res.status + " :: " + text);
    }

    // Verify (read back)
    const verify = await spJson(
        webUrl() +
        "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" +
        employeeItemId +
        ")?$select=Id," + encodeURIComponent(internal) + "/Id&$expand=" + encodeURIComponent(internal),
        { method: "GET" }
    );

    console.log("[CV] Resume lookup updated", {
        employeeItemId,
        libraryItemId,
        fieldInternalName: internal,
        allowMultiple: field.AllowMultipleValues,
        verify
    });
}

async function uploadOverwrite(file, folderServerRelUrl, fileName, digest) {
    const url =
        webUrl() +
        "/_api/web/GetFolderByServerRelativeUrl('" +
        encodeURIComponent(folderServerRelUrl).replace(/%2F/g, "/") +
        "')/Files/add(url='" +
        encodeURIComponent(fileName).replace(/'/g, "''") +
        "',overwrite=true)";

    const res = await fetch(url, {
        method: "POST",
        credentials: "same-origin",
        headers: {
            Accept: "application/json;odata=nometadata",
            "X-RequestDigest": digest
        },
        body: file
    });

    const text = await res.text();
    if (!res.ok) throw new Error(res.status + " :: " + text);
    return text ? JSON.parse(text) : {};
}

async function getFileInfoByUrl(serverRelUrl) {
    return await spJson(
        webUrl() +
        "/_api/web/GetFileByServerRelativeUrl('" +
        encodeURIComponent(serverRelUrl).replace(/%2F/g, "/") +
        "')?$select=ServerRelativeUrl,Name,Length,TimeLastModified,ListItemAllFields/Id&$expand=ListItemAllFields",
        { method: "GET" }
    );
}

async function loadCurrentForUser(user) {
    try {
        const employeeIdText = String(user.UserId.NameId || "");
        const detailsUrl =
            webUrl() +
            "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items" +
            "?$top=1&$filter=EmployeeID eq '" + employeeIdText.replace(/'/g, "''") + "'" +
            "&$select=ResumeId";

        const detailsRes = await spJson(detailsUrl);
        let foundFile = null;
        if (detailsRes.value && detailsRes.value.length > 0 && detailsRes.value[0].ResumeId) {
            const resumeId = detailsRes.value[0].ResumeId;
            try {
                const fileInfo = await spJson(
                    webUrl() +
                    "/_api/web/lists/getbytitle('My Resume')/items(" + resumeId + ")/File?$select=ServerRelativeUrl,Name,Length,TimeLastModified"
                );
                if (fileInfo && fileInfo.ServerRelativeUrl) {
                    foundFile = {
                        info: fileInfo,
                        fileName: fileInfo.Name || "",
                        time: fileInfo.TimeLastModified ? new Date(fileInfo.TimeLastModified).getTime() : 0
                    };
                }
            } catch (innerErr) {
                console.warn("Failed to load resume via Employee Details ResumeId:", innerErr);
            }
        }
        else {
            try {
                foundFile = await resolveInitialResumeId(user);
                //console.log('Resolved initial resume ID:', foundFile);
            } catch (innerErr) {
                console.warn("Failed to resolve initial resume ID:", innerErr);
            }
        }

        //console.log("Found file:", foundFile);

        // const folderUrl = await getLibraryRootFolderServerRelativeUrl();
        // const safeName = sanitizeFilePart(user.Title || "User");
        // const baseFileName = safeName + "_" + user.UserId.NameId;

        // // Try different file naming patterns in order of preference
        // const extensions = ['.pdf', '.docx', '.doc'];
        // const candidateNames = extensions.flatMap(ext => [baseFileName + "_cv" + ext, baseFileName + ext]);

        // for (const fileName of candidateNames) {
        //     try {
        //         const serverRel = folderUrl.replace(/\/$/, "") + "/" + fileName;
        //         const info = await getFileInfoByUrl(serverRel);
        //         if (info && info.ServerRelativeUrl) {
        //             const fileTime = info.TimeLastModified ? new Date(info.TimeLastModified).getTime() : 0;
        //             if (!foundFile || fileTime > (foundFile.time || 0)) {
        //                 foundFile = { info, fileName, time: fileTime };
        //             }
        //         }
        //     } catch (e) {
        //         // Continue to next file name
        //     }
        // }


        if (foundFile) {
            //console.log("Found file to show 2");
            //console.log("Showing file:", foundFile.info?.ServerRelativeUrl || foundFile.ServerRelativeUrl, foundFile.info?.Name || foundFile.Name || foundFile.fileName, foundFile.info?.Length || foundFile.Length);
            await showCurrent(foundFile.info?.ServerRelativeUrl || foundFile.ServerRelativeUrl, foundFile.info?.Name || foundFile.Name || foundFile.fileName, foundFile.info?.Length || foundFile.Length);
        } else {
            //console.log("No file found for user for hiding");
            hideCurrent();
        }
    } catch (e) {
        // If not found, hide current
        hideCurrent();
    }
}

async function resolveInitialResumeId(user) {
    // const safeEmail = escapeODataString(user.Email);
    // const detailsUrl = webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items?$top=1&$orderby=Id desc&$filter=Email eq '${safeEmail}'&$select=Id,ResumeId`;
    // const detailsRes = await spJson(detailsUrl);

    // if (!detailsRes.value || detailsRes.value.length === 0) {
    //     throw new Error("No Resume record found.");
    // }

    // let resumeId = detailsRes.value[0].ResumeId;
    // if (resumeId) return resumeId;

    // Fallback: query the folder directly. This avoids relying on list title or Author/Editor metadata.
    const folderUrl = webUrl() + `/_api/web/GetFolderByServerRelativeUrl('${LIB_SERVER_RELATIVE_URL}')/Files?$top=10&$orderby=TimeLastModified desc&$select=Name,ServerRelativeUrl,ListItemAllFields/Id,Length,TimeLastModified&$expand=ListItemAllFields`;
    const folderRes = await spJson(folderUrl);
    if (folderRes && Array.isArray(folderRes.value) && folderRes.value.length > 0) {
        const files = folderRes.value;
        const uid = String(user.UserId.NameId);
        const uidMatches = files.filter(f => f && f.Name && String(f.Name).indexOf(uid) > -1);
        //console.log('UID Matches:', uidMatches);
        const nonManualForUser = uidMatches.find(f => f && f.Name && !isGeneratedManualCvName(f.Name, uid));
        //console.log('Non-manual for user:', nonManualForUser);
        const anyNonManual = files.find(f => f && f.Name && isGeneratedManualCvName(f.Name, uid));
        //console.log('Any non-manual:', anyNonManual);
        //|| files[0]
        const match = nonManualForUser || uidMatches[0] || anyNonManual;
        //console.log('Match:', match);
        if (match)
            return match;
        // const id = match && match.ListItemAllFields && match.ListItemAllFields.Id;
        // if (id) return id;
    }
    else {
        //throw new Error("Initial CV not found.");
        return null;

    }

}


function isGeneratedManualCvName(fileName, userId) {
    const name = String(fileName || '');
    const uid = String(userId || '').trim();
    if (!name || !uid) return false;
    // Matches the names we generate for manual upload:
    //  - ${sanitizeFilePart(user.Title)}_${user.UserId.NameId}_CV_###.ext
    //  - ${user.UserId.NameId}_CV_${Date.now()}.ext
    const re = new RegExp(`(^|_)${uid}_CV_`, 'i');
    return re.test(name);
}

async function init() {
    let tries = 0;
    while (tries < 60 && !document.getElementById("cvSaveBtn")) {
        await new Promise(r => setTimeout(r, 200));
        tries++;
    }

    const input = document.getElementById("cvFileInput");
    const saveBtn = document.getElementById("cvSaveBtn");
    const cvStatus = document.getElementById("cvStatus");
    const jobFileUploadContainer = document.querySelector('.job-file-upload');

    // 1. Move cvStatus out of .cv-actions — insert it after the .cv-actions container
    if (cvStatus && saveBtn && saveBtn.parentNode) {
        const cvActions = saveBtn.closest('.cv-actions') || saveBtn.parentNode;
        if (cvActions && cvActions.parentNode) {
            cvActions.parentNode.insertBefore(cvStatus, cvActions.nextSibling);
        } else {
            saveBtn.parentNode.appendChild(cvStatus);
        }
    }

    // 2. Warning container before upload area
    let cvWarning = document.getElementById("cvStatusWarning");
    if (!cvWarning) {
        cvWarning = document.createElement("div");
        cvWarning.id = "cvStatusWarning";
    }
    if (cvWarning && jobFileUploadContainer && jobFileUploadContainer.parentNode) {
        jobFileUploadContainer.parentNode.insertBefore(cvWarning, jobFileUploadContainer);
    }

    const selectedWrap = document.getElementById("cvSelectedWrap");
    const selectedNameEl = document.getElementById("cvSelectedName");
    const selectedSizeEl = document.getElementById("cvSelectedSize");
    const selectedLink = document.getElementById("cvSelectedLink");
    const selectedClearBtn = document.getElementById("cvSelectedClearBtn");
    const currentClearBtn = document.getElementById("cvCurrentClearBtn");
    if (!saveBtn) return;
    if (!input) {
        setDisabledSave(true);
        return;
    }

    let selectedFile = null;
    let selectedFileUrl = null;
    let currentCvHiddenPermanently = false;
    let isSaving = false;

    function setUploadZoneDisabled(disabled) {
        const label = document.querySelector('#job-file-upload-cv .job-file-upload');
        if (label) {
            label.style.pointerEvents = disabled ? 'none' : '';
            label.style.opacity = disabled ? '0.5' : '';
            label.style.cursor = disabled ? 'not-allowed' : '';
        }
        if (input) input.disabled = !!disabled;
    }

    function isAllowedResumeFile(file) {
        if (!file) return false;
        const name = String(file.name || "").toLowerCase();
        const type = String(file.type || "").toLowerCase();
        return (
            name.endsWith(".pdf") ||
            name.endsWith(".doc") ||
            name.endsWith(".docx") ||
            type === "application/pdf" ||
            type === "application/msword" ||
            type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        );
    }

    function rejectInvalidResumeFile(fileOrName) {
        selectedFile = null;
        cleanupSelectedUrl();
        try {
            input.value = "";
        } catch (e) {
            // ignore
        }

        const fileName = typeof fileOrName === 'string' ? fileOrName : (fileOrName && fileOrName.name ? fileOrName.name : "file");

        showSelected(null);
        const container = document.getElementById('cvStatusWarning');
        if (container) {
            container.style.display = 'block';
            container.innerHTML = `
<div class="dynamic-crud-file-errors" style="margin-bottom: 8px; padding: 8px 12px; background: rgb(255, 243, 205); border: 1px solid rgb(255, 234, 167); border-radius: 6px;"> <div style="color: rgb(133, 100, 4); font-size: 12px; margin-bottom: 2px;">⚠ "${fileName}": file type not allowed</div> </div>`; } setDisabledSave(true); }
    function clearCvWarning() {
        const container = document.getElementById('cvStatusWarning');
        if (!container) return;
        container.innerHTML = '';
        container.style.display = 'none';
    }

    function showCvWarning(message) {
        const container = document.getElementById('cvStatusWarning');
        if (!container) return;
        container.style.display = 'block';
        container.innerHTML = `
<div class="dynamic-crud-file-errors" style="margin-bottom: 8px; padding: 8px 12px; background: rgb(255, 243, 205); border: 1px solid rgb(255, 234, 167); border-radius: 6px;"> <div style="color: rgb(133, 100, 4); font-size: 12px; margin-bottom: 2px;">⚠ ${message}</div> </div>`; }
    function rejectTooLargeResumeFile(file) {
        selectedFile = null;
        cleanupSelectedUrl();
        try {
            input.value = "";
        } catch (e) {
            // ignore
        }

        const fileName = file && file.name ? file.name : 'file';
        showSelected(null);
        showCvWarning(`"${fileName}" is too large. Maximum allowed size is ${MAX_MB} MB.`);
        setDisabledSave(true);
    }

    function cleanupSelectedUrl() {
        if (selectedFileUrl) {
            URL.revokeObjectURL(selectedFileUrl);
            selectedFileUrl = null;
        }
    }

    function showSelected(file) {
        if (!selectedWrap || !selectedNameEl || !selectedSizeEl || !selectedLink) return;
        const cvCurrentWrapEl = document.getElementById("cvCurrentWrap");

        if (file) {
            selectedNameEl.textContent = file.name || "";
            selectedSizeEl.textContent = formatFileSize(file.size);
            cleanupSelectedUrl();
            selectedFileUrl = URL.createObjectURL(file);
            selectedLink.href = selectedFileUrl;
            selectedLink.setAttribute('download', file.name || 'resume.pdf');
            selectedLink.target = '_blank';
            selectedLink.rel = 'noopener';
            selectedWrap.style.display = 'flex';
            selectedWrap.style.opacity = '1';
            selectedNameEl.style.textDecoration = 'none';
            selectedNameEl.style.color = '';
            selectedNameEl.style.fontWeight = '';
            if (selectedClearBtn) selectedClearBtn.removeAttribute('disabled');
            if (cvCurrentWrapEl) cvCurrentWrapEl.style.opacity = '0.5';
            setDisabledSave(false);
        } else {
            selectedNameEl.style.textDecoration = 'line-through';
            selectedNameEl.style.color = '#0f3c64';
            selectedNameEl.style.fontWeight = '500';
            selectedNameEl.style.fontSize = '14px';
            selectedLink.removeAttribute('download');
            selectedWrap.style.display = 'flex';
            selectedWrap.style.opacity = '0.5';
            if (selectedClearBtn) selectedClearBtn.setAttribute('disabled', 'disabled');
            if (cvCurrentWrapEl && !currentCvHiddenPermanently) {
                const nameEl = cvCurrentWrapEl.querySelector('.cv-filename');
                if (nameEl && nameEl.textContent) {
                    cvCurrentWrapEl.style.opacity = '1';
                    nameEl.style.textDecoration = '';
                }
            }
            setDisabledSave(true);
        }
    }

    function clearSelected() {
        if (selectedNameEl) {
            selectedNameEl.style.textDecoration = "line-through";
            selectedNameEl.style.color = "#0f3c64";
            selectedNameEl.style.fontSize = "14px";
            selectedNameEl.style.fontWeight = "500";
        }
        if (selectedWrap) {
            selectedWrap.style.opacity = "0.5";
        }
        if (selectedLink) {
            selectedLink.removeAttribute('download');
        }
        selectedFile = null;
        cleanupSelectedUrl();
        try {
            input.value = "";
        } catch (e) {
            // ignore
        }
        // If the old CV is also removed, keep Save enabled so the "CV is empty" error can show
        setDisabledSave(!currentCvHiddenPermanently);
        const currentWrapEl = document.getElementById("cvCurrentWrap");
        if (currentWrapEl && !currentCvHiddenPermanently) {
            const nameEl = currentWrapEl.querySelector('.cv-filename');
            if (nameEl && nameEl.textContent) {
                currentWrapEl.style.opacity = '1';
                nameEl.style.textDecoration = '';
            }
        }
        setStatus("", null);
    }


    try {
        const dropZone = document.querySelector('#job-file-upload-cv .job-file-upload') || document.getElementById('job-file-upload-cv');

        document.addEventListener('dragover', function (e) {
            e.preventDefault();
        });

        document.addEventListener('drop', function (e) {
            e.preventDefault();
        });

        if (dropZone) {
            dropZone.addEventListener('dragover', function (e) {
                e.preventDefault();
                e.stopPropagation();
            });

            dropZone.addEventListener('drop', function (e) {
                e.preventDefault();
                e.stopPropagation();
                clearCvWarning();

                const files = e.dataTransfer && e.dataTransfer.files;
                if (files && files.length) {
                    if (!isAllowedResumeFile(files[0])) {
                        rejectInvalidResumeFile(files[0]);
                        return;
                    }
                    const maxBytes = MAX_MB * 1024 * 1024;
                    if (files[0].size > maxBytes) {
                        rejectTooLargeResumeFile(files[0]);
                        return;
                    }
                    selectedFile = files[0];
                    showSelected(selectedFile);
                    setStatus('', null);
                }
            });
        }

        input.addEventListener('change', function () {
            clearCvWarning();

            const f = input.files && input.files[0];
            if (f && !isAllowedResumeFile(f)) {
                rejectInvalidResumeFile(f);
                return;
            }
            const maxBytes = MAX_MB * 1024 * 1024;
            if (f && f.size > maxBytes) {
                rejectTooLargeResumeFile(f);
                return;
            }
            selectedFile = f || null;
            showSelected(selectedFile);
        });

        if (selectedClearBtn) {
            selectedClearBtn.addEventListener('click', function (e) {
                e.preventDefault();
                e.stopPropagation();
                clearCvWarning();
                clearSelected();
            });
        }

        if (currentClearBtn) {
            currentClearBtn.addEventListener('click', function (e) {
                e.preventDefault();
                e.stopPropagation();
                clearCvWarning();
                currentCvHiddenPermanently = true;
                const currentWrap = document.getElementById("cvCurrentWrap");
                if (currentWrap) {
                    currentWrap.style.display = 'block';
                    currentWrap.style.opacity = '0.5';
                    const nameEl = currentWrap.querySelector('.cv-filename');
                    if (nameEl) nameEl.style.textDecoration = 'line-through';
                }
                currentClearBtn.disabled = true;
                setDisabledSave(false);
                setStatus("", null);
            });
        }
    } catch (e) {
        console.error(e);
    }

    setDisabledSave(true);
    setStatus("Loading current CV...", "loading");
    const user = await getCurrentUser();
    await loadCurrentForUser(user);
    setStatus("", null);

    saveBtn.addEventListener("click", async function () {
        if (isSaving) {
            return;
        }

        // Validate first: a CV must stay active (new upload, or the current one not removed)
        const file = selectedFile || (input.files && input.files[0]);
        clearCvWarning();
        if (!file) {
            showCvWarning("CV is empty. Please upload a CV before saving.");
            return;
        }

        try {
            isSaving = true;

            const isValidDocument =
                ((file.type && (file.type.toLowerCase() === "application/pdf" || file.type.toLowerCase() === "application/msword" || file.type.toLowerCase() === "application/vnd.openxmlformats-officedocument.wordprocessingml.document")) ||
                    (file.name && (file.name.toLowerCase().endsWith(".pdf") || file.name.toLowerCase().endsWith(".doc") || file.name.toLowerCase().endsWith(".docx"))));

            if (!isValidDocument) {
                rejectInvalidResumeFile(file);
                return;
            }

            const maxBytes = MAX_MB * 1024 * 1024;
            if (file.size > maxBytes) {
                rejectTooLargeResumeFile(file);
                return;
            }

            setDisabledSave(true);
            setUploadZoneDisabled(true);
            setStatus("Saving...", "loading");

            const digest = await spDigest();
            const me = await getCurrentUser();

            const safeName = sanitizeFilePart(me.Title || "User");
            const requestedExt = file ? String(file.name || "").split('.').pop().toLowerCase() : "pdf";
            const ext = ['pdf', 'doc', 'docx'].includes(requestedExt) ? requestedExt : 'pdf';
            const fileName = safeName + "_" + me.UserId.NameId + "_cv." + ext;

            let serverRel = "";
            let libraryItemId = null;

            if (file) {
                window.__myProfileLastUploadedCv = {
                    fileName: fileName,
                    serverRel: ""
                };

                const folderUrl = await getLibraryRootFolderServerRelativeUrl();
                const uploaded = await uploadOverwrite(file, folderUrl, fileName, digest);

                libraryItemId = uploaded && uploaded.ListItemAllFields && uploaded.ListItemAllFields.Id;
                serverRel = uploaded && uploaded.ServerRelativeUrl;

                // update last uploaded tracking with server relative url (used for immediate UI refresh)
                try {
                    if (window.__myProfileLastUploadedCv) {
                        window.__myProfileLastUploadedCv.serverRel = serverRel || "";
                    }
                } catch (e) { }

                if (!libraryItemId || !serverRel) {
                    const info = await getFileInfoByUrl(folderUrl.replace(/\/$/, "") + "/" + fileName);
                    libraryItemId = info.ListItemAllFields.Id;
                    serverRel = info.ServerRelativeUrl;
                }
            }

            const employeeItemId = await getOrCreateEmployeeDetailsItemId(me.UserId.NameId, digest, me.Title, me.Email);
            await updateResumeLookup(employeeItemId, libraryItemId, digest);

            currentCvHiddenPermanently = false;
            // Show the newly uploaded file as the current CV
            // uploadOverwrite returns ServerRelativeUrl but not file size, so size may stay blank.
            if (file && serverRel && fileName) {
                showCurrent(serverRel, fileName, file.size);
                // also expose latest uploaded CV file name for the disabled state UI
                try {
                    if (window.__myProfileLastUploadedCv) {
                        window.__myProfileLastUploadedCv.fileName = fileName;
                        window.__myProfileLastUploadedCv.serverRel = serverRel;
                    }
                } catch (e) { }
            } else {
                hideCurrent();
                currentCvHiddenPermanently = false;
                await loadCurrentForUser(me);
            }
            setStatus("", null);
            showSuccessDialog("Done", "Saved successfully.", false);


            // Reset form after successful save
            selectedFile = null;
            cleanupSelectedUrl();
            try { input.value = ""; } catch (e) { }
            if (selectedWrap) selectedWrap.style.display = 'none';
            if (selectedClearBtn) selectedClearBtn.removeAttribute('disabled');
        } catch (err) {
            console.error(err);
            setStatus("", null);
            showSuccessDialog("Error", "Save failed. Please try again.", false);
        } finally {
            isSaving = false;
            setUploadZoneDisabled(false);
            setDisabledSave(true);
        }


    });

}

init().catch(function (e) {


    console.error(e);
    showSuccessDialog("Error", "Init failed: " + (e && e.message ? e.message : e), false);
});

})();
Custom JavaScript code to run after component renders. Use for custom email sending, external integrations, etc. Functions defined here are available globally.
is Announcement Form?

No
is Announcement Archive?

No
Allow Refresh Form Button?

No
Before Submission Event

No
Announcement Test Email?

No
Delete Permission Group
Optional: SharePoint group name. Site Owners can ALWAYS delete. If specified, members of this group can also delete. Leave empty to allow only Owners to delete.
Filter Settings
Enable Date Filter

Off
Enable Time Picker in Calendar

Off
Date Field Internal Name
Created
Internal name of the field to filter (e.g., Created, Modified)
Visibility
Show in mobile and email view

On
