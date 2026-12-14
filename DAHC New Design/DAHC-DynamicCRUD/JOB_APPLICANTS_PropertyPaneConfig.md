DynamicCRUD
Description
Basic Settings
Form Only Mode (Hide Table)

Table
Use Custom Header

On
Header Template (HTML)
<div class="d-flex justify-content-between  manage-cases-header">
  <div class="section-title " style="margin-top:0px !important ">
    <div class="main-title">
        <h1 class="hide-ar">Job Applicants</h1>
        <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
    </div>
    <div class="events-header joiner-header d-flex w-100 align-items-start flex-column">
        <p class="hide-ar mb-0">Check all what you need to know!</p>
    </div>
</div>

  <div class="manage-cases-controls">
    {{SearchBox}}

  </div>
</div>
<button type="button" data-assign-role="HiringManager" disabled>Assign to Hiring Manager</button>
<button type="button" data-assign-role="Evaluator" disabled>Assign to Evaluator</button>
<button type="button" data-assign-role="Approver" disabled>Assign to Approver</button>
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

Site Root
/English/admin/ManageCareer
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

Lookup Field (Field-Based)

Table Configuration
Table Header Template
<th style="width:40px;">
  <input type="checkbox" data-applicants-select-all />
</th>

<th data-sortable="Title">Name</th>
<th data-sortable="EmployeeID">Employee ID</th>
<th data-sortable="AppliedDate">Applied Date</th>
<th data-sortable="Status">Status</th>
<th>Resume</th>
<th>Additional Files</th>
<th>Hiring Manager</th>
<th>Evaluator</th>
<th>Approver</th>

<th>Actions</th>
HTML template for table header. Use {{FieldName}} for field placeholders. Add data-sortable="FieldName" to make columns sortable.
Table Body Template
<td>
  <input type="checkbox" data-applicant-row-select data-item-id="{{Id}}" />
</td>

<td style="text-align: start;">{{Title}}</td>
<td>{{EmployeeID}}</td>
<td>{{AppliedDate}}</td>
<td data-status={{Status}}>{{Status}}</td>

<td>
  <div class="history-documents-list">
    {{#each ResumeAttachments}}
    <a href="{{url}}" class="history-document-download">Download</a>
    {{/each}}
  </div>
</td>

<td>
  <div class="history-documents-list">
    {{#each OtherAttachments}}
    <a href="{{url}}" class="history-document-download">Download</a>
    {{/each}}
  </div>
</td>

<td><a href="#" data-status-details-role="HiringManager" data-item-id="{{Id}}">
    {{HiringManagerStatus}}
  </a></td>
<td><a href="#" data-status-details-role="Evaluator" data-item-id="{{Id}}">{{EvaluatorStatus}}</a></td>
<td><a href="#" data-status-details-role="Approver" data-item-id="{{Id}}">{{ApproverStatus}}</a></td>

<td>
  <div class="dynamic-crud-actions-wrapper">
    <button type="button" class="dynamic-crud-actions-trigger" data-item-id="{{Id}}" aria-haspopup="menu"
      aria-expanded="false">
      <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions"
        style="width:40px; height:40px" />
    </button>

    <div class="dynamic-crud-actions-menu" role="menu">
      <button class="dynamic-crud-actions-item" type="button" data-applicant-update-status data-item-id="{{Id}}"
        role="menuitem">
        Update Status
      </button>
      <button class="dynamic-crud-actions-item" type="button" data-applicant-history data-item-id="{{Id}}"
        role="menuitem">
        History
      </button>
    </div>
  </div>
</td>
HTML template for each table row. Use {{FieldName}} for field placeholders. Use {{Id}} for item ID in action buttons.
Mobile / Tablet Card Template
<div class="case-card">
  <!-- TOP -->
  <div class="case-card-top">
  <input type="checkbox" data-applicant-row-select data-item-id="{{Id}}" />   
    <span class="case-status" data-status={{Status}}>
 {{Status}}
    </span>
    <div class="case-card-actions">
      <!-- Actions dropdown - separate wrapper -->
      <div class="dynamic-crud-actions-wrapper">
        <button type="button" class="dynamic-crud-actions-trigger" data-item-id="{{Id}}" aria-haspopup="menu"
          aria-expanded="false">
          <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions"
            style="width:40px ; height:40px" />
        </button>

        <div class="dynamic-crud-actions-menu" role="menuitem">
          <button class="dynamic-crud-actions-item" type="button" data-applicant-update-status data-item-id="{{Id}}" role="menuitem">
          Update Status
          </button>
          <button class="dynamic-crud-actions-item" type="button" data-applicant-history data-item-id="{{Id}}"
            role="menuitem">
            History
          </button>
        </div>
      </div>
    </div>
  </div>
  <!-- BODY -->
  <div class="case-card-body">
    <div class="case-card-row">
      <span class="case-card-label">Id : </span>
      <span class="case-card-value">{{Id}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Name : </span>
      <span class="case-card-value">{{Title}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Employee ID : </span>
      <span class="case-card-value">{{EmployeeID}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Applied Date : </span>
      <span class="case-card-value">{{AppliedDate}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Resume : </span>
      <span class="case-card-value">
        {{#each ResumeAttachments}}
        <a href="{{url}}" class="history-document-download">Download</a>
        {{/each}}
      </span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Additional Files : </span>
      <span class="case-card-value">
        {{#each OtherAttachments}}
        <a href="{{url}}" class="history-document-download">Download</a>
        {{/each}}
      </span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label"> Hiring Manager : </span>
      <span class="case-card-value">
        <a href="#" data-status-details-role="HiringManager" data-item-id="{{Id}}">
          {{HiringManagerStatus}}
        </a>
      </span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Evaluator : </span>
      <span class="case-card-value">
        <a href="#" data-status-details-role="Evaluator" data-item-id="{{Id}}">{{EvaluatorStatus}}</a>
      </span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Approver : </span>
      <span class="case-card-value">
        <a href="#" data-status-details-role="Approver" data-item-id="{{Id}}">{{ApproverStatus}}</a>
      </span>
    </div>

  </div>
</div>
HTML template used for tablet and mobile card layout. Leave empty to keep table view.
No Items HTML

HTML to display when no items are found
Sorting
Order By Field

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

Enabled
Enable Pagination

Enabled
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
td [data-status-details-role="Evaluator"],
td [data-status-details-role="HiringManager"],
td [data-status-details-role="Approver"],
.dahc-table-download-link {
    text-decoration: underline !important;
    color: #32AFFC !important;
}

td [data-status-details-role="Evaluator"]:hover,
td [data-status-details-role="HiringManager"]:hover,
td [data-status-details-role="Approver"]:hover,
.dahc-table-download-link:hover {
    color: #002F70 !important;
}

.dynamiccrud-modal__title {
    font-weight: 700;
    color: #002f70;
    font-size: 18px;
}

.btn-secondary {
    width: 130px !important;
    border-radius: 36px !important;
    background: transparent;
    font-size: 16px;
    font-weight: 500;
}

.btn-primary {
    background: #32AFFC;
    color: #FFFFFF !important;
}

.dynamiccrud-modal__content .dynamiccrud-modal__actions button {
    padding: 6px 12px;
    border-radius: 36px;
    border: 1px solid;
    color: #002f70;
    width: 130px;
}

.dynamiccrud-modal__content.dynamiccrud-average-score-details-modal__content .dynamiccrud-modal__actions button {
    padding: 6px 12px;
    border-radius: 36px;
    border: none !important;
    width: 65px !important;
    min-width: 65px !important;
    font-size: 12px !important;
    height: 29px !important;
    outline: none !important;
    line-height: 18px;
    font-weight: 400 !important;
}

.dynamiccrud-modal__content table {
    font-size: 14px !important;
    color: #002f70;
    font-weight: 300;
}

@media (min-width : 0px) and (max-width: 1024px) {
    .table-wrapper {
        border: none !important;
    }


    .case-card {
        border: 1px solid #ECF2F5;
        border-radius: 16px;
        height: max-content;
        display: flex;
        flex-direction: column;
        justify-content: center;
        padding: 20px;
        gap: 16px;
    }

    .case-card-top {
        display: flex;
        align-items: center;
        justify-content: space-between;
    }

    .case-status {
        width: max-content;
        min-width: 100px;
        padding: 0;
        font-size: 16px;
        font-weight: 500;
        color: #335C85;
    }

    .case-card-actions {
        display: flex;
        gap: 8px;
        align-items: center;
    }

    .case-card-actions a,
    .case-card-actions img {
        width: 34px;
        height: 34px;
    }

    .case-card-label {
        color: #335C85;
        font-size: 16px;
        line-height: 20px;
        font-weight: 300;
    }

    .case-card-value {
        color: #335C85;
        font-size: 16px;
        line-height: 20px;
        font-weight: 600;
    }

    .dahc-applicants-count__badge {
        font-size: 16px;
        font-weight: 600;
        border: 1px solid;
        padding: 3px 6px;
        border-radius: 8px;
    }

    .element-comment,
    .dynamic-crud-actions-trigger,
    .case-btn-history {
        padding: 0 !important;
    }
}

@media (max-width : 350px) {
    .case-status {
        min-width: 100px;
    }
}

.dahc-items-per-page-select {
    min-height: 42px !important;
}

button[data-assign-role="Evaluator"] {
    padding: 8px;
    border-radius: 15px;
    color: #002f70;
    font-weight: 400;
    border: 1px solid #002f70;
    margin-bottom: 10px;
    cursor: pointer;
    margin-inline-end: 8px;
}

button[data-assign-role="HiringManager"] {
    padding: 8px;
    border-radius: 15px;
    color: #002f70;
    font-weight: 400;
    border: 1px solid #002f70;
    margin-bottom: 10px;
    cursor: pointer;
    margin-inline-end: 8px;
}

button[data-assign-role="Approver"] {
    padding: 8px;
    border-radius: 15px;
    color: #002f70;
    font-weight: 400;
    border: 1px solid #002f70;
    margin-bottom: 10px;
    cursor: pointer;
}

.dynamiccrud-modal__field label {
    font-size: 14px !important;
    font-weight: 400;
    line-height: 18px;
    color: rgba(0, 47, 112, 1);
}

.dynamiccrud-modal__field select {
    color: rgba(0, 47, 112, 1);
    font-weight: 400;
    font-size: 14px;
}

/* Wrapper */
.manage-cases-header {
    width: 100%;
}

.dahc-rows-per-page-wrapper {
    position: relative;
    align-items: center;
    display: flex;
    gap: 8px;
}

@media(min-width:768px) {
    .dahc-rows-per-page-bottom {
        display: none !important;
    }
}

thead tr th {
    color: #002F70 !important;
    font-weight: 500;
    font-size: 16px;
}

th div.d-flex {
    justify-content: center;
}

td a {
    color: rgba(51, 92, 133, 1);
    font-weight: 400;
    font-size: 14px;
    text-align: center
}

.dynamiccrud-modal__header button {
    background: rgba(229, 235, 240, 1) !important;
    border-radius: 100% !important;
    height: 36px !important;
    width: 36px !important;
    color: rgba(0, 47, 112, 1) !important;
    font-size: 33px !important;
    font-weight: 300;
    opacity: unset !important;
    cursor: pointer;
    padding: 0;
    display: flex;
    border: none;
    align-items: center;
    justify-content: center;
}

.dynamiccrud-modal__header h3 {
    color: rgba(0, 47, 112, 1) !important;
    font-size: 24px !important;
    line-height: 24px !important;
    font-weight: 700 !important;
    font-size: 24px !important;
}

@media(max-width:767px) {
    .btn.btn-primary.manage-cases-add.open-create-modal {
        width: 100% !important;
        height: 38px !important;
    }

    .dahc-rows-per-page-top {
        display: none !important;
    }

    .dahc-rows-per-page-bottom {
        border-top: 1px solid #E5EBF0;
        padding-top: 16px;
    }

    .dahc-rows-per-page-wrapper {
        width: 214px;
    }

    .manage-cases-controls {
        display: flex;
        gap: 1.5rem;
        flex-direction: column;
        width: 100%;
    }

    .manage-cases-export,
    .open-create-modal {
        width: 100% !important;
        padding: 0px 10px !important;
        font-size: 12px !important;
        height: 38px !important;
        white-space: nowrap;
    }

    .btn.btn-primary {
        height: 44px !important;
        width: 45% !important;
    }

    .modal-footer .btn.btn-secondary {
        height: 44px !important;
        width: 45% !important;
    }

    .modal-footer {
        gap: 0 !important;
        justify-content: space-between;
    }
}

.dahc-cards {
    padding: 0 !important;
    margin-bottom: 16px;
}

/* Remove native arrow */
.dahc-rows-per-page-select {
    appearance: none;
    -webkit-appearance: none;
    -moz-appearance: none;
    padding-right: 30px !important;
    padding: 5px 12px;
    cursor: pointer;
    width: 84px !important;
    height: 30px !important;
    border-radius: 12px !important;
}

.dahc-items-per-page-label {
    font-size: 20px;
    font-weight: 400;
    line-height: 100%;
    color: #002F70;
}

/* Custom arrow */
.dahc-rows-per-page-wrapper::after {
    content: url(../../../../Assets/DubaiHealth/images/form-arrow.svg);
    position: absolute;
    right: 10px;
    top: 0;
    pointer-events: none;
    transition: transform 0.25s ease;
    height: 100%;
    display: flex;
    align-items: center;
}

/* Rotate arrow when select is open */
.dahc-rows-per-page-select:focus+*,
.dahc-rows-per-page-wrapper:focus-within::after,
.select-item:focus+*,
.select-item:focus-within::after {
    transform: rotate(180deg);
}

.custom-dropdown__button {
    height: 42px !important;
}

.select-item {
    position: relative;
    flex-direction: column;
    align-items: start;
    display: flex;
}

/* -------------------------- */
/* ------------------------- */
.dynamicCrud_5110220f {
    padding: 0 !important;
}

.modal-footer {
    border: none !important;
    padding-top: 0 !important;
}

.modal-body {
    padding-bottom: 0 !important;
}

tbody>tr:nth-of-type(odd)>* {
    --bs-table-color-type: var(--bs-table-striped-color);
    --bs-table-bg-type: #F9FAFB !important;
}

.case-status-Closed {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: rgba(255, 233, 232, 1);
    border-radius: 42px;
    border: 1px solid rgba(255, 165, 161, 1);
    padding: 4px;
    font-weight: 400;
    font-size: 16px;
    line-height: 20px;
    color: rgba(59, 79, 99, 1);
}

.case-status-In-Progress {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #BDB1FF3D;
    border-radius: 42px;
    border: 1px solid #BDB1FF;
    padding: 4px;
    font-weight: 400;
    font-size: 16px;
    line-height: 20px;
    color: rgba(59, 79, 99, 1);
}

.case-status-Pending-With-Technical,
.case-status-Pending-With-Business {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: rgba(244, 205, 30, 0.15);
    border-radius: 42px;
    border: 1px solid rgba(246, 171, 39, 1);
    padding: 4px;
    font-weight: 400;
    font-size: 16px;
    line-height: 20px;
    color: rgba(59, 79, 99, 1)
}

.case-status-Created {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: rgba(50, 175, 252, 0.35);
    border-radius: 42px;
    border: 1px solid rgba(50, 175, 252, 1);
    padding: 4px;
    font-weight: 400;
    font-size: 16px;
    line-height: 20px;
    color: rgba(59, 79, 99, 1)
}

.case-col-title div,
.case-col-case-number div,
.case-col-id div,
.case-col-decision div,
.case-col-received div,
.case-col-status div,
.case-col-type div {
    justify-content: center;
}

.case-col-comment,
.case-col-history,
.case-col-actions {
    color: #002F70 !important;
    font-weight: 500;
    font-size: 16px;
    vertical-align: middle;
    align-items: center;
}

.table>:not(caption)>*>* {
    vertical-align: middle !important;
    text-align: center;
}

.manage-cases-header {
    width: 100%;
}

.search-section .search-input {
    padding: 8px 40px 8px 12px;
    border: 1px solid #8099B2 !important;
    border-radius: 14px !important;
    font-size: 14px;
    height: 48px;
    width: 300px;
    padding-inline-start: 4rem !important;
}

.table {
    margin-bottom: 0 !important;
}

tbody tr:last-child {
    border-bottom: none !important;
    border-radius: 0 0 8px 8px;
}

/* ------------------------ */
.manage-cases-header .main-title h1 {
    color: #4E7095;
    font-weight: 400;
    font-size: 18px;
}

.manage-cases-header .events-header.joiner-header p {
    color: #002F70;
    font-weight: 700;
    font-size: 20px;
}

.manage-cases-controls {
    display: flex;
    gap: 1.5rem;
}

/* Export Button */
.manage-cases-export {
    border: 1px solid #002F70 !important;
    border-radius: 30px;
    padding: 8px 32px;
    color: #002F70 !important;
    font-weight: 700 !important;
    font-size: 20px !important;
    background: transparent !important;
    height: 48px;
}

.manage-cases-export:hover {
    background: #f0f0f0 !important;
}

/* Add Button */
.manage-cases-add {
    background: rgba(50, 175, 252, 1) !important;
    border-radius: 30px;
    padding: 8px 32px !important;
    color: white !important;
    font-weight: 700 !important;
    font-size: 20px !important;
    border: none !important;
    height: 48px;
    vertical-align: middle;
    text-align: center;
}

.manage-cases-add:hover {
    background: rgba(173, 223, 254, 1) !important;
}

/* Table Wrapper */
.table-wrapper {
    border: 1px solid #E5EBF0;
    border-radius: 8px;
}

/* Table Entries Info */
.table-entries-info {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 1rem;
    color: #002F70;
}

.table-entries-info span {
    color: #002F70;
    font-weight: 500;
    font-size: 22px;
    padding: 1rem;
}

/* Table Headers */
.table thead th>div>span {
    color: #002F70;
    font-weight: 500;
    font-size: 16px;
}

/* Table Body */
.table tbody td,
.case-title-link {
    color: rgba(51, 92, 133, 1);
    font-weight: 400;
    font-size: 14px;
    text-align: center;
    vertical-align: middle;
    height: 72px;
    border-bottom: none !important;
    border-radius: 8px;
}

.modal-header {
    border: none !important;
}

/*------------------ form styles --------------- */
input {
    height: 42px;
    border-radius: 12px;
    padding: 8px 16px;
    border: 0.5px solid rgba(128, 153, 178, 1);
    vertical-align: middle;
}

.form-control {
    font-size: 14px;
    color: rgba(0, 47, 112, 1);
    height: 42px;
    border-radius: 12px;
    vertical-align: middle;
}

.form-label {
    font-size: 14px !important;
    font-weight: 400;
    line-height: 18px;
    color: rgba(0, 47, 112, 1);
}

.date-input-wrapper input[type="date"] {
    padding-right: 40px;
    font-size: 14px;
    color: rgba(0, 47, 112, 1);
}

.modal-title {
    color: rgba(0, 47, 112, 1);
    font-size: 24px !important;
    line-height: 24px !important;
    font-weight: 700 !important;
}

@media (min-width:1025px) {
    .modal-dialog-centered {
        max-width: 984px !important;
    }
}

.btn-close {
    background: rgba(229, 235, 240, 1) !important;
    border-radius: 100% !important;
    height: 36px !important;
    width: 36px !important;
    color: rgba(0, 47, 112, 1) !important;
    font-size: 33px !important;
    font-weight: 300 !important;
    opacity: unset !important;
}

.tox-statusbar__text-container.tox-statusbar__text-container--flex-start {
    display: none;
}

.modal-footer {
    gap: 1rem;
}

.btn.btn-primary {
    height: 48px;
    min-width: 120px;
    color: #ffffff;
    background: rgba(50, 175, 252, 1) !important;
    padding: 12px 32px;
    border-radius: 30px;
    font-size: 18px;
    font-weight: 700;
    line-height: 20px;
    border: none !important;
    vertical-align: middle;
    text-align: center;
    outline: 1px solid rgba(50, 175, 252, 1);
}

.btn.btn-primary:hover {
    outline: 1px solid rgba(173, 223, 254, 1);
    background: rgba(173, 223, 254, 1) !important;
}

.btn.btn-primary span,
.btn.btn-secondary span {
    font-weight: 700;
}

.modal-footer .btn.btn-secondary {
    height: 48px;
    width: 120px;
    color: rgba(0, 47, 112, 1);
    outline: 1px solid !important;
    border-color: rgba(0, 47, 112, 1) !important;
    background: #FFFFFF !important;
    padding: 12px 32px;
    border-radius: 30px;
    font-size: 18px;
    font-weight: 700;
    line-height: 20px;
    border: none !important;
    vertical-align: middle;
    text-align: center;
}

.btn.btn-secondary:hover {
    background: rgba(0, 47, 112, 1) !important;
    color: #FFFFFF !important
}

.form-control:disabled {
    background-color: rgba(229, 235, 240, 1);
    opacity: 1;
}

/* upload botton */
.upload-section {
    display: flex;
    flex-direction: column;
}

.upload-content {
    display: block;
    border: 2px dashed rgba(0, 47, 112, 1);
    border-radius: 8px;
    padding: 4px 24px;
    text-align: center;
    cursor: pointer;
    background: #fff;
    transition: 0.3s ease;
    border-radius: 8px;
}

.upload-content:hover,
.upload-box.dragover {
    background: #f4f7ff;
}

.upload-icon {
    font-size: 28px;
    margin-bottom: 10px;
}

.upload-text {
    color: rgba(0, 47, 112, 1);
    font-size: 16px;
    line-height: 24px;
    font-weight: 400;
    margin-bottom: 6px;
}

.upload-text strong {
    color: rgba(0, 47, 112, 1);
    font-size: 16px;
    line-height: 24px;
    font-weight: 400;
    text-decoration: underline;
}

.upload-hint {
    font-size: 14px;
    color: rgba(128, 153, 178, 1);
    font-weight: 400;
}

.file-list {
    margin-top: 10px;
    font-size: 14px;
}

.existing-attachments-container {
    color: rgba(0, 47, 112, 1);
}

.existing-attachment-item {
    border-radius: 12px !important;
}

.existing-attachment-item a,
.existing-attachment-item span {
    color: rgba(0, 47, 112, 1) !important;
    font-weight: 400;
}

.existing-attachment-item button {
    border-radius: 12px !important;
}

@media (max-width: 991px) {

    thead {
        display: none;
    }

    tbody tr {
        display: flex;
        flex-wrap: wrap;
        gap: 8px 16px;
        padding: 14px;
        border: 1px solid #E6EDF5;
        border-radius: 14px;
        margin-bottom: 14px;
        background: #fff;
        font-size: 14px;
        color: rgba(0, 47, 112, 1) !important;
        font-weight: 400;
    }

    tbody td {
        border: none;
        padding: 0;
        display: flex;
        align-items: center;
    }

    /* STATUS STYLES */
    .status-Sent {
        background: #E9F6EF;
        color: #1F9254;
        padding: 4px 10px;
        border-radius: 20px;
        font-size: 12px;
        white-space: nowrap;
    }

    .status-Not-Sent {
        background: #FDECEC;
        color: #D1293D;
        padding: 4px 10px;
        border-radius: 20px;
        font-size: 12px;
        white-space: nowrap;
    }
}

@media (min-width : 768px) and (max-width: 1024px) {

    .manage-cases-export,
    .open-create-modal {
        padding: 8px 10px !important;
        font-size: 12px !important;
        height: 38px !important;
        width: max-content !important;
        white-space: nowrap;
        min-width: 100px !important;
    }

    .case-card-body {
        display: grid !important;
        grid-template-columns: repeat(1, 1fr) !important;
        column-gap: 24px;
    }
}

@media (min-width:460px) and (max-width:767.998px) {
    .case-card-body {
        display: grid !important;
        grid-template-columns: repeat(2, 1fr) !important;
        column-gap: 12px;
    }
}

@media (max-width:459.998px) {
    .case-card-body {
        display: grid !important;
        grid-template-columns: repeat(1, 1fr) !important;
        column-gap: 24px;
    }
}

@media (max-width: 992px) {

    .manage-cases-header {
        flex-direction: column;
        justify-content: start !important;
        align-items: start !important;
    }

    .search-section .search-input {
        height: 38px !important;
        min-width: 250px !important;
    }

    .manage-cases-controls {
        margin-bottom: 12px;
    }

}
Custom CSS styles (optional)
Custom JavaScript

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
