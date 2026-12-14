DynamicCRUD
Description
Basic Settings
Form Only Mode (Hide Table)

Table
Use Custom Header

On
Header Template (HTML)

<div class="d-flex justify-content-between align-items-start manage-cases-header">
  <div class="section-title " style="margin-top:0px !important ">
    <div class="main-title">
        <h1 class="hide-ar">Manage Vacancies</h1>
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

    <button class="btn btn-primary manage-cases-add open-create-modal">
      <span class="manage-cases-icon-plus">+</span> Add Vacancy
    </button>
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

Vacancies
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

Status (Status)
Lookup Field (Field-Based)

Table Configuration
Table Header Template
<th data-sortable="Id" class="case-col-id">ID</th>
<th data-sortable="JobTitle" class="case-col-title">Job Title</th>
<th data-sortable="Category" class="case-col-type">Category</th>
<th data-sortable="StartDate" class="case-col-received">Start Date</th>
<th data-sortable="ClosingDate" class="case-col-received">Closing Date</th>
<th data-sortable="Created" class="case-col-received">Created On</th>
<th data-sortable="PostedBy" class="case-col-received">Posted By</th>
<th data-sortable="Status" class="case-col-status">Status</th>
<th class="case-col-comment">Applicants</th>
<th class="case-col-history">History</th>
<th data-sortable="IsActive" class="case-col-status">Visible</th>
<th class="case-col-actions">Actions</th>
HTML template for table header. Use {{FieldName}} for field placeholders. Add data-sortable="FieldName" to make columns sortable.
Table Body Template
<tr class="case-row">
  <td data-label="ID">{{Id}}</td>

<td data-label="Job Title">
  <a href="../Sitepages/JobDetails.aspx?JobID={{Id}}" 
     class="case-job-title-link">
    {{JobTitle}}
  </a>
</td>

  <td data-label="Category">{{Category}}</td>

  <td data-label="Start Date">{{StartDate_date}}</td>
  <td data-label="Closing Date">{{ClosingDate_date}}</td>

  <td data-label="Created On">{{Created_date}}</td>
  <td data-label="Posted By">{{PostedBy}}</td>

  <td data-label="Status">
    <span class="case-status-badge case-status-{{Status}}">
      {{Status}}
    </span>
  </td>

<td data-label="Applicants">
  <a class="btn btn-sm case-btn-comment dahc-applicants-count"
     href="../Sitepages/JobApplicants.aspx?JobID={{Id}}"
     target="_self">
    <span class="dahc-applicants-count__badge">{{Applicants}}</span>
  </a>
</td>

  <td data-label="History">
    <a href="../Sitepages/JobLogs.aspx?JobID={{Id}}" class="btn btn-sm case-btn-history">
            <img src="../../../../Assets/DubaiHealth/images/Cases-History.svg" alt="History" style="width:40px ; height:40px"/>
    </a>
    </a>
  </td>

<td data-label="{{IsActive_text}}"><span>{{IsActive_text}}</span></td>

  <td data-label="Actions">
    <div class="dynamic-crud-actions-wrapper">
      <button
        type="button"
        class="dynamic-crud-actions-trigger"
        data-item-id="{{Id}}"
        aria-haspopup="menu"
        aria-expanded="false"
      >
              <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions" style="width:40px ; height:40px" />
      </button>

      <div class="dynamic-crud-actions-menu" role="menu">
        <button class="dynamic-crud-actions-item element-modal-edit" data-item-id="{{Id}}" role="menuitem">
          Edit
        </button>
        <button class="dynamic-crud-actions-item is-danger element-delete" data-item-id="{{Id}}" role="menuitem">
          Delete
        </button>
      </div>
    </div>
  </td>
</tr>
HTML template for each table row. Use {{FieldName}} for field placeholders. Use {{Id}} for item ID in action buttons.
Mobile / Tablet Card Template
<div class="case-card">
  <!-- TOP -->
  <div class="case-card-top">
    <span class="case-status case-status-{{Status}}">
      {{Status}}
    </span>
    <div class="case-card-actions">
      <!-- History button - standalone -->
      <a href="../Sitepages/JobLogs.aspx?JobID={{Id}}" class="btn btn-sm case-btn-history">
        <img src="../../../../Assets/DubaiHealth/images/Cases-History.svg" alt="History"
          style="width:40px ; height:40px" />
      </a>


      <!-- Actions dropdown - separate wrapper -->
      <div class="dynamic-crud-actions-wrapper">
        <button type="button" class="dynamic-crud-actions-trigger" data-item-id="{{Id}}" aria-haspopup="menu"
          aria-expanded="false">
          <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions"
            style="width:40px ; height:40px" />
        </button>

        <div class="dynamic-crud-actions-menu" role="menu">
          <button class="dynamic-crud-actions-item element-modal-edit" data-item-id="{{Id}}" role="menuitem">
            Edit
          </button>
          <button class="dynamic-crud-actions-item is-danger element-delete" data-item-id="{{Id}}" role="menuitem">
            Delete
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
        <span class="case-card-label"> Job Title : </span>
        <!-- Add clickable link like in table -->
        <span class="case-card-value">
          <a href="../Sitepages/JobDetails.aspx?JobID={{Id}}" class="case-title-link">
            {{JobTitle}}
          </a>
        </span>
      </div>

      <div class="case-card-row">
        <span class="case-card-label">Category : </span>
        <span class="case-card-value">{{Category}}</span>
      </div>

      <div class="case-card-row">
        <span class="case-card-label">StartDate date : </span>
        <span class="case-card-value">{{StartDate_date}}</span>
      </div>

      <div class="case-card-row">
        <span class="case-card-label">Created date : </span>
        <span class="case-card-value">{{Created_date}}</span>
      </div>

      <div class="case-card-row">
        <span class="case-card-label">Posted By : </span>
        <span class="case-card-value">{{PostedBy}}</span>
      </div>

      <div class="case-card-row">
        <span class="case-card-label">Applicants : </span>
        <!-- Add clickable link like in table -->
        <span class="case-card-value">
          <a href="../Sitepages/JobApplicants.aspx?JobID={{Id}}" class="case-title-link">
            {{Applicants}}
          </a>
        </span>
      </div>

      <div class="case-card-row isActive">
        <span class="case-card-label">Is Active : </span>
        <span class="case-card-value {{IsActive_text}}">{{IsActive_text}}</span>
      </div>
    </div>
  </div>
HTML template used for tablet and mobile card layout. Leave empty to keep table view.
No Items HTML
<div class="no-items-found">
  <div class="no-item-container offer-not-found">
    <img src="../../../../Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon">

    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">No Vacancies Found</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;">لم يتم العثور على أي عروض</div>

  </div>
</div>
HTML to display when no items are found
Sorting
Order By Field

Created (Created)
Sort Direction

Descending
Modal Configuration
Create Form Template
<form id="dynamic-crud-modal-form" data-enable-arabic-toggle="true">

  <div class="mb-3">
    <label class="form-label">Job Title</label>
    <select name="JobTitle" class="form-control" required data-placeholder-ar="اختر المسمى الوظيفي...">
      <option value="">Select Job Title...</option>
    </select>
  </div>

  <div class="row">


    <div class="mb-3 col-md-6">
      <label class="form-label">Qualification</label>
      <select name="Qualification" class="form-control" required data-placeholder-ar="اختر المؤهل..." data-lookup-arabic-field="ArabicTitle">
        <option value="">Select Qualification...</option>
      </select>
    </div>

    <div class="mb-3 col-md-6">
      <label class="form-label">Category</label>
      <select name="Category" class="form-control" required data-placeholder-ar="اختر الفئة...">
        <option value="">Select Category...</option>
      </select>
    </div>
  </div>
  <div class="mb-3 form-check">
    <input type="checkbox" class="form-check-input" name="IsActive" id="IsActive" />
    <label class="form-check-label" for="IsActive">Is Active</label>
  </div>
  <div class="row">
    <div class="mb-3 col-md-4">
      <label class="form-label">Sector</label>
      <select name="Sector" class="form-control" data-placeholder-ar="اختر القطاع..." data-lookup-arabic-field="ArabicTitle">
        <option value="">Select Sector...</option>
      </select>
    </div>

    <div class="mb-3 col-md-4">
      <label class="form-label">Department</label> 
      <select name="Department" class="form-control" data-placeholder-ar="اختر الإدارة...">
        <option value="">Select Department...</option>
      </select>
    </div>

    <div class="mb-3 col-md-4">
      <label class="form-label">Grade</label>
      <select name="Grade" class="form-control" data-placeholder-ar="اختر الدرجة..." data-lookup-arabic-field="ArabicTitle">
        <option value="">Select Grade...</option>
      </select>
    </div>
  </div>
  <div class="row">
    <div class="col-md-6 mb-3">
      <label class="form-label">Start Date</label>
      <input type="date" name="StartDate" class="form-control" required />
    </div>

    <div class="col-md-6 mb-3">
      <label class="form-label">Closing Date</label>
      <input type="date" name="ClosingDate" class="form-control" required />
    </div>
  </div>

  <div class="mb-3">
    <label class="form-label">Experience</label>
    <input type="text" name="Experience" class="form-control" />
  </div>
<div class="row">
  <div class="mb-3 col-md-6">
    <label class="form-label">Evaluation</label>
    <select name="Evaluation" class="form-control render-radio" required >
      <option value="">Select Evaluation...</option>
    </select>
  </div>


  <div class="mb-3 col-md-6">
    <label class="form-label">Nationality</label>
    <select name="Nationality" class="form-control render-radio" data-lookup-arabic-field="ArabicTitle" required>
      <option value="">Select Nationality...</option>
    </select>
  </div>
</div>
  <div class="mb-3">
    <label class="form-label">Status</label>
    <select name="Status" class="form-control" required>
      <option value="">Select Status...</option>
    </select>
  </div>

  <div class="mb-3">
    <label class="form-label">Job Purpose</label>
    <textarea name="JobPurpose" class="form-control" rows="6"></textarea>
  </div>

  <div class="mb-3">
    <div class="mb-3 upload-section">
      <label class="form-label">Job Description Attachment</label>

      <label class="upload-box" id="uploadBox" for="Attachments">
        <input type="file" id="Attachments" name="Attachments" accept=".jpg,.jpeg,.png,.pdf" data-max-size-mb="5"
          multiple hidden />

        <div class="upload-content">
          <div class="upload-icon"><img
              src="https://dubaihealthae.sharepoint.com/sites/UA-DubaiHealth/Assets/DubaiHealth/images/FileUploadIcon.svg"
              alt=""></div>
          <p class="upload-text">
            <strong>Upload a file</strong> or drag and drop
          </p>
          <p class="upload-hint">
            JPG, JPEG, PNG, PDF are allowed<br>
            Max size 5 MB
          </p>

        </div>
      </label>

      <div id="fileList" class="file-list"></div>
    </div>
  </div>

</form>T
HTML template for the create form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field's internal name (not display name). Check list settings to find internal names. Dynamic placeholders: {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "open-create-modal" to any button to trigger this modal.
Edit Form Template
<form id="dynamic-crud-modal-form" data-enable-arabic-toggle="true">

  <div class="mb-3">
    <label class="form-label">Job Title</label>
    <select name="JobTitle" class="form-control" required data-placeholder-ar="اختر المسمى الوظيفي...">
      <option value="">Select Job Title...</option>
    </select>
  </div>

  <div class="row">
    <div class="mb-3 col-md-6">
      <label class="form-label">Qualification</label>
      <select name="Qualification" class="form-control" required data-placeholder-ar="اختر المؤهل..." data-lookup-arabic-field="ArabicTitle">
        <option value="">Select Qualification...</option>
      </select>
    </div>

    <div class="mb-3 col-md-6">
      <label class="form-label">Category</label>
      <select name="Category" class="form-control" required data-placeholder-ar="اختر الفئة...">
        <option value="">Select Category...</option>
      </select>
    </div>
  </div>

  <div class="mb-3 form-check">
    <input type="checkbox" class="form-check-input" name="IsActive" id="IsActive" />
    <label class="form-check-label" for="IsActive">Is Active</label>
  </div>

  <div class="row">
    <div class="mb-3 col-md-4">
      <label class="form-label">Sector</label>
      <select name="Sector" class="form-control" data-placeholder-ar="اختر القطاع..." data-lookup-arabic-field="ArabicTitle">
        <option value="">Select Sector...</option>
      </select>
    </div>

    <div class="mb-3 col-md-4">
      <label class="form-label">Department</label>
      <select name="Department" class="form-control" data-placeholder-ar="اختر الإدارة...">
        <option value="">Select Department...</option>
      </select>
    </div>

    <div class="mb-3 col-md-4">
      <label class="form-label">Grade</label>
      <select name="Grade" class="form-control" data-placeholder-ar="اختر الدرجة..." data-lookup-arabic-field="ArabicTitle">
        <option value="">Select Grade...</option>
      </select>
    </div>
  </div>

  <div class="row">
    <div class="col-md-6 mb-3">
      <label class="form-label">Start Date</label>
      <input type="date" name="StartDate" class="form-control" required />
    </div>

    <div class="col-md-6 mb-3">
      <label class="form-label">Closing Date</label>
      <input type="date" name="ClosingDate" class="form-control" required />
    </div>
  </div>

  <div class="mb-3">
    <label class="form-label">Experience</label>
    <input type="text" name="Experience" class="form-control" />
  </div>

  <div class="row">
    <div class="mb-3 col-md-6">
      <label class="form-label">Evaluation</label>
      <select name="Evaluation" class="form-control render-radio" required data-binding-readonly="true">
        <option value="">Select Evaluation...</option>
      </select>
    </div>

    <div class="mb-3 col-md-6">
      <label class="form-label">Nationality</label>
      <select name="Nationality" class="form-control render-radio" data-lookup-arabic-field="ArabicTitle" required>
        <option value="">Select Nationality...</option>
      </select>
    </div>
  </div>

  <div class="mb-3">
    <label class="form-label">Status</label>
    <select name="Status" class="form-control" required>
      <option value="">Select Status...</option>
    </select>
  </div>

  <div class="mb-3">
    <label class="form-label">Job Purpose</label>
    <textarea name="JobPurpose" class="form-control" rows="6"></textarea>
  </div>

  <div class="mb-3">
    <div class="mb-3 upload-section">
      <label class="form-label">Job Description Attachment</label>
      <label class="upload-box" id="uploadBox" for="Attachments">
        <input type="file" id="Attachments" name="Attachments" accept=".jpg,.jpeg,.png,.pdf" data-max-size-mb="5" multiple hidden />
        <div class="upload-content">
          <div class="upload-icon"><img src="https://dubaihealthae.sharepoint.com/sites/UAT-DubaiHealth/Assets/DubaiHealth/images/FileUploadIcon.svg" alt=""></div>
          <p class="upload-text"><strong>Upload a file</strong> or drag and drop</p>
          <p class="upload-hint">JPG, JPEG, PNG, PDF are allowed<br>Max size 5 MB</p>
        </div>
      </label>
      <div id="fileList" class="file-list"></div>
    </div>
  </div>

</form>
HTML template for the edit form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field's internal name (not display name). Field values will be automatically populated from the item being edited. Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "element-modal-edit" with data-item-id="{{Id}}" to buttons to trigger this modal.
Create Form Conditions
ClosingDate > StartDate
Evaluation required
Nationality required
Define field conditions for the create form. One condition per line. Examples: - "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value) - "BeReadyBy > ReceivedDate" (date field must be greater than another date field) - "FieldName required when OtherField=Value" (make field required conditionally) - "ClosedOn show when Status=Closed" (show field when condition is met) - "ReceivedOn maxDate today" (limit date field to today and earlier) Format: FieldName [action] [condition]
Edit Form Conditions
ClosingDate > StartDate
Evaluation required
Nationality required
Evaluation disabled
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

Yes (Preserve HTML formatting + CKEditor)

Job Purpose (JobPurpose)
Document Library Configuration
Document Library Name (e.g., "Case Attachments" or "Job Description Attachments")

Job Description Attachments
Attachments Field Name
Attachments
Field name used in form templates for file uploads (default: "Attachments")
Attachments Lookup Field (e.g., "CaseAttachments" or "JobAttachments")

Job Attachments (JobAttachments)
Advanced
Custom CSS
td[data-label="Visible"] span {
    border: 1px solid #002f70;
    color: #002f70;
    font-weight: 500;
    padding: 3px 6px;
    border-radius: 11px;
    font-size: 12px;
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    letter-spacing: 1px;
}

td[data-label="Hidden"] span {
    border: 1px solid #cacdd0;
    color: #cacdd0;
    font-weight: 500;
    padding: 3px 6px;
    border-radius: 11px;
    font-size: 12px;
    width: 100%;
    display: flex;
    align-items: center;
    letter-spacing: 1px;
    justify-content: center;
}

.case-card-row.isActive {
    display: flex;
    align-items: center;
    gap: 10px;
    height: max-content;
}

.case-card-row.isActive .case-card-value.Visible {
    border: 1px solid #002f70;
    color: #002f70;
    font-weight: 500;
    padding: 3px 6px;
    border-radius: 11px;
    font-size: 12px;
    display: flex;
    align-items: center;
    justify-content: center;
    letter-spacing: 1px;
    height: 21px;
}

.case-card-row.isActive .case-card-value.Hidden {
    border: 1px solid #a6a7a8;
    color: #a6a7a8;
    font-weight: 500;
    padding: 3px 6px;
    border-radius: 11px;
    font-size: 12px;
    display: flex;
    align-items: center;
    letter-spacing: 1px;
    justify-content: center;
    height: 21px;
}

td[data-label="Applicants"] .dahc-applicants-count-btn,
td[data-label="Job Title"] .case-job-title-link {
    text-decoration: underline !important;
    color: #32AFFC !important;
}

td[data-label="Applicants"] .dahc-applicants-count-btn:hover,
td[data-label="Job Title"] .case-job-title-link:hover {
    color: #002F70 !important;
}

@media (min-width : 767px) and (max-width : 1198.998px) {
    .manage-cases-header {
        height: 125px !important;
        position: relative;
    }

    .search-section {
        position: absolute !important;
        width: 100%;
        bottom: 15px;
        left: 0;
    }

    .search-form input.search-input {
        min-width: 100% !important;
    }

    .manage-cases-export,
    .open-create-modal {
        padding: 8px 10px !important;
        font-size: 16px !important;
        white-space: nowrap;
    }
}

td[data-label="Job Title"],
td[data-label="Applicants"],
td[data-label="Category"],
td[data-label="Posted By"] {
    width: 135px;
}

td[data-label="Start Date"],
td[data-label="Closing Date"],
td[data-label="Created On"] {
    width: 145px;
}

.case-status-Closed {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #FFA5A126;
    border-radius: 42px;
    border: 1px solid #FFA5A1;
    padding: 4px;
    font-weight: 400;
    font-size: 13px !important;
    line-height: 17px !important;
    color: #002F70 !important;
}

.case-status-Open {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #A5FFBC26;
    border-radius: 42px;
    border: 1px solid #A5FFBC;
    padding: 4px;
    font-weight: 400;
    font-size: 13px;
    line-height: 17px;
    color: #002F70 !important;
}

.case-status-Cancelled {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #F6AB2726;
    border-radius: 42px;
    border: 1px solid #F6AB27;
    padding: 4px;
    font-weight: 400;
    font-size: 13px !important;
    line-height: 17px !important;
    color: #002F70 !important;
}

.case-status-Deactivate {
    width: 100%;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #8CA3BA26;
    border-radius: 42px;
    border: 1px solid #8CA3BA;
    padding: 4px;
    font-weight: 400;
    font-size: 13px !important;
    line-height: 17px !important;
    color: #002F70 !important;
}

@media (min-width : 0px) and (max-width: 1024px) {
    .case-title-link {
        color: #2196F3 !important;
        font-weight: 500 !important;
        text-decoration: underline !important;
    }

    .table-wrapper {
        border: none !important;
    }

    .case-card-body {
        display: grid !important;
        grid-template-columns: repeat(2, 1fr) !important;
        column-gap: 24px;
    }

    .case-card {
        border: 1px solid #ECF2F5;
        border-radius: 16px;
        height: max-content;
        display: flex;
        flex-direction: column;
        justify-content: center;
        padding: 20px;
        gap: 24px;
    }

    .case-card-top {
        display: flex;
        align-items: center;
        justify-content: space-between;
    }

    .case-status {
        width: max-content;
        min-width: 155px;
        padding: 4px 8px;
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
        font-size: 14px;
        line-height: 20px;
        font-weight: 300;
    }

    .case-card-value {
        color: #335C85;
        font-size: 14px;
        line-height: 20px;
        font-weight: 500;
    }

    .case-status {
        font-size: 12px !important;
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

@media(max-width:767px) {
    .manage-cases-header {
        flex-direction: column !important;
    }

    .btn.btn-primary.manage-cases-add.open-create-modal {
        width: 100% !important;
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
        font-size: 16px !important;
        white-space: nowrap;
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



.dahc-items-per-page-select {
    min-height: 42px !important;
}

.dahc-radio-group {
    display: flex;
    align-items: center;
    gap: 10px;
}

.form-check-input {
    padding: 8px !important;
    width: 1em;
    height: 1em;
}

.form-check-label {
    margin-bottom: -5px;
}

.form-check {
    display: flex;
    min-height: 1.5rem;
    padding-left: 1.5em;
    margin-bottom: .125rem;
    align-items: center;
    gap: 4px;
}

.dahc-applicants-count__badge {
    color: rgba(51, 92, 133, 1);
    font-weight: 400;
    font-size: 12px;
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
    padding: 8px 16px;
    color: #002F70 !important;
    font-weight: 700 !important;
    font-size: 18px !important;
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
    padding: 8px 16px !important;
    color: white !important;
    font-weight: 700 !important;
    font-size: 18px !important;
    line-height: 16px !important;
    border: none !important;
    height: 48px;
    width: 168px !important;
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
        display: grid;
        grid-template-columns: 1fr 1fr;
        grid-template-areas:
            "status actions"
            "left   right"
            "left   right";
        gap: 8px 16px;
        padding: 14px;
        border: 1px solid #E6EDF5;
        border-radius: 14px;
        margin-bottom: 14px;
        background: #fff;
    }

    tbody td {
        border: none;
        padding: 0;
    }

    /* STATUS */
    td:nth-child(7) {
        grid-area: status;
        justify-self: start;
    }

    /* ACTION ICONS */
    td:nth-child(8) {
        grid-area: actions;
        justify-self: end;
    }

    td:nth-child(8) img {
        width: 34px !important;
        height: 34px !important;
    }

    /* LEFT COLUMN */
    td:nth-child(1),
    td:nth-child(3),
    td:nth-child(2) {
        grid-area: left;
        display: block;
    }

    td:nth-child(1) {
        font-size: 12px;
        color: #7A8CA5;
        margin-bottom: 4px;
    }

    td:nth-child(3) {
        font-size: 15px;
        font-weight: 600;
        color: #0B1F44;
        margin-bottom: 4px;
    }

    td:nth-child(2) {
        font-size: 13px;
        color: #5F6F86;
    }

    /* RIGHT COLUMN */
    td:nth-child(4),
    td:nth-child(5),
    td:nth-child(6) {
        grid-area: right;
        display: block;
        font-size: 13px;
        color: #5F6F86;
        margin-bottom: 6px;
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

/* Card styles */
@media (min-width : 768px) and (max-width: 1024px) {

    .dahc-cards {
        display: grid !important;
        grid-template-columns: repeat(2, 1fr) !important;
    }

}

@media (max-width: 992px) {
    .manage-cases-controls {
        margin-bottom: 12px;
    }

}

@media (min-width : 0px) and (max-width: 1024px) {
    .table-wrapper {
        border: none !important;
    }

    .case-card-body {
        display: grid !important;
        grid-template-columns: repeat(2, 1fr) !important;
        column-gap: 24px;
    }

    .case-card {
        border: 1px solid #ECF2F5;
        border-radius: 16px;
        height: max-content;
        display: flex;
        flex-direction: column;
        justify-content: center;
        padding: 20px;
        gap: 24px;
    }

    .case-card-top {
        display: flex;
        align-items: center;
        justify-content: space-between;
    }

    .case-status {
        width: max-content;
        min-width: 155px;
        padding: 4px 8px;
    }

    .case-card-actions {
        display: flex;
        gap: 8px;
        align-items: center;
    }

    .case-card-actions a,
    .case-card-actions img {
        width: 100%;
        height: 100%;
    }

    .case-card-label {
        color: #335C85;
        font-size: 14px;
        line-height: 20px;
        font-weight: 300;
    }

    .case-card-value {
        color: #335C85;
        font-size: 14px;
        line-height: 20px;
        font-weight: 400;
    }

    .case-status {
        font-size: 12px !important;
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

.ql-toolbar.ql-snow {
    border-bottom: 1px solid #002f70;
    box-sizing: border-box;
    font-family: Helvetica Neue, Helvetica, Arial, sans-serif;
    padding: 8px;

}

/* For Webkit browsers */
.dynamiccrud-modal__body::-webkit-scrollbar,
#richtext-mount-JobPurpose::-webkit-scrollbar,
div#richtext-mount-ArabicBody::-webkit-scrollbar {
    width: 5px;
    /* width of the vertical scrollbar */
    height: 10px;
    /* height of the horizontal scrollbar */
}

#richtext-mount-JobPurpose::-webkit-scrollbar-track,
div#richtext-mount-ArabicBody::-webkit-scrollbar-track,
.dynamiccrud-modal__body::-webkit-scrollbar-track {
    background: #fff;
    /* color of the track */
    border-radius: 5px;
    margin: 4rem;

}

#richtext-mount-JobPurpose::-webkit-scrollbar-thumb,
div#richtext-mount-ArabicBody::-webkit-scrollbar-thumb,
.dynamiccrud-modal__body::-webkit-scrollbar-thumb {
    background: #002f70;
    /* color of the scroll thumb */
    border-radius: 7px;
    /* makes the thumb rounded */
}

#richtext-mount-JobPurpose::-webkit-scrollbar-thumb:hover,
div#richtext-mount-ArabicBody::-webkit-scrollbar-thumb:hover .dynamiccrud-modal__body::-webkit-scrollbar-thumb:hover {
    background: #555;
    /* color on hover */
}

/* For Firefox */
.element-container {
    scrollbar-width: thin;
    /* auto | thin | none */
    scrollbar-color: #888 #f1f1f1;
    /* thumb and track color */
    overflow-y: auto;
    /* ensures the element is scrollable */
}

#richtext-mount-JobPurpose,
div#richtext-mount-ArabicBody {
    border: 1px solid #002f70;
    border-radius: 26px;
    overflow: hidden;
    min-height: 350px;
    max-height: 400px;
    overflow-y: scroll;

}


.ql-toolbar.ql-snow {
    border-bottom: 1px solid #002f70;
    box-sizing: border-box;
    font-family: Helvetica Neue, Helvetica, Arial, sans-serif;
    padding: 8px;
}

span.ql-formats * {
    color: #002F70 !important;
    stroke: #002F70 !important;
}

.ql-container.ql-snow {
    border-top: 1px solid #002f70;
    border: none;
    overflow-y: auto;
}

.required-asterisk {
    color: #D1293D;
    font-weight: 700;
    margin-inline-start: 2px;
}

.field-readonly,
.field-readonly:disabled {
    background-color: rgba(229, 235, 240, 1) !important;
    color: rgba(51, 92, 133, 1) !important;
    cursor: not-allowed !important;
    pointer-events: none;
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
