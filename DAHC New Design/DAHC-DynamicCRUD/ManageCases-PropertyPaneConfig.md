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
        <h1 class="hide-ar">Manage Cases</h1>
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
    <button class="btn manage-cases-export element-export">
      Export To Excel
    </button>
    <button class="btn btn-primary manage-cases-add open-create-modal">
      <svg width="12" height="12" viewBox="0 0 12 12" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M5 6.66667H0.833336C0.597225 6.66667 0.399447 6.58667 0.240003 6.42667C0.0805585 6.26667 0.000558429 6.06889 2.87356e-06 5.83334C-0.000552682 5.59778 0.0794474 5.4 0.240003 5.24C0.400559 5.08 0.598336 5 0.833336 5H5V0.833336C5 0.597225 5.08 0.399447 5.24 0.240003C5.4 0.0805585 5.59778 0.000558429 5.83334 2.87356e-06C6.06889 -0.000552682 6.26695 0.0794474 6.4275 0.240003C6.58806 0.400559 6.66778 0.598336 6.66667 0.833336V5H10.8333C11.0694 5 11.2675 5.08 11.4275 5.24C11.5875 5.4 11.6672 5.59778 11.6667 5.83334C11.6661 6.06889 11.5861 6.26695 11.4267 6.4275C11.2672 6.58806 11.0694 6.66778 10.8333 6.66667H6.66667V10.8333C6.66667 11.0694 6.58667 11.2675 6.42667 11.4275C6.26667 11.5875 6.06889 11.6672 5.83334 11.6667C5.59778 11.6661 5.4 11.5861 5.24 11.4267C5.08 11.2672 5 11.0694 5 10.8333V6.66667Z" fill="white"></path>
            </svg>
 Add Case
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

Cases
Site Root
/English/admin/Cases/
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
<th data-sortable="Title" class="case-col-title">Title</th>
<th data-sortable="CaseNumber" class="case-col-case-number">Case Number</th>
<th data-sortable="Decision" class="case-col-decision">Decision</th>
<th data-sortable="ReceivedOn" class="case-col-received">Received On</th>
<th data-sortable="Status" class="case-col-status">Status</th>
<th data-sortable="Types" class="case-col-type">Type</th>
<th class="case-col-comment">Comment</th>
<th class="case-col-history">History</th>
<th class="case-col-actions">Actions</th>
HTML template for table header. Use {{FieldName}} for field placeholders. Add data-sortable="FieldName" to make columns sortable.
Table Body Template
<tr class="case-row">
  <td data-label="ID">{{Id}}</td>

  <td data-label="Title">
    <a href="../Sitepages/CaseDetails.aspx?CaseID={{Id}}" class="case-title-link">
      {{Title}}
    </a>
  </td>

  <td title = "{{CaseNumber}}" data-label="Case Number" >{{CaseNumber}}</td>
  <td data-label="Decision">{{Decision}}</td>
  <td data-label="Received">{{ReceivedOn}}</td>

  <td data-label="Status">
    <span class="case-status-badge case-status-{{Status}}">
      {{Status}}
    </span>
  </td>

  <td data-label="Type">{{Types}}</td>

  <td data-label="Comment">
    <button class="btn btn-sm case-btn-comment element-comment" data-item-id="{{Id}}">
      <img src="../../../../Assets/DubaiHealth/images/Cases-Comment.svg" alt="Comment" />
    </button>
  </td>

  <td data-label="History">
    <a href="../Sitepages/Logs.aspx?CaseID={{Id}}" class="btn btn-sm case-btn-history">
      <img src="../../../../Assets/DubaiHealth/images/Cases-History.svg" alt="History" />
    </a>
  </td>

  <td data-label="Actions">
    <div class="dynamic-crud-actions-wrapper">
    <button
      type="button"
      class="dynamic-crud-actions-trigger"
      data-item-id="{{Id}}"
      aria-haspopup="menu"
      aria-expanded="false"
    >
      <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions" />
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
    <a href="../Sitepages/Logs.aspx?CaseID={{Id}}" class="btn btn-sm case-btn-history">
      <img src="../../../../Assets/DubaiHealth/images/Cases-History.svg" alt="History" />
    </a>
    
<!-- Comment button - standalone -->
<button class="btn btn-sm case-btn-comment element-comment" data-item-id="{{Id}}">
  <img src="../../../../Assets/DubaiHealth/images/Cases-Comment.svg" alt="Comment" />
</button>

<!-- Actions dropdown - separate wrapper -->
<div class="dynamic-crud-actions-wrapper">
  <button
    type="button"
    class="dynamic-crud-actions-trigger"
    data-item-id="{{Id}}"
    aria-haspopup="menu"
    aria-expanded="false"
  >
    <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions" />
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
      <span class="case-card-label">ID : </span>
      <span class="case-card-value">{{Id}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Type : </span>
      <span class="case-card-value">{{Types}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Title : </span>
      <!-- Add clickable link like in table -->
      <span class="case-card-value">
        <a href="../Sitepages/CaseDetails.aspx?CaseID={{Id}}" class="case-title-link">
          {{Title}}
        </a>
      </span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Decision : </span>
      <span class="case-card-value">{{Decision}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Case Number : </span>
      <span class="case-card-value">{{CaseNumber}}</span>
    </div>
    <div class="case-card-row">
      <span class="case-card-label">Received : </span>
      <span class="case-card-value">{{ReceivedOn}}</span>
    </div>
  </div>
</div>
HTML template used for tablet and mobile card layout. Leave empty to keep table view.
No Items HTML
<div class="no-items-found">
  <div class="no-item-container offer-not-found">
    <img src="../../../../Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon">

<div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">No Cases Found</div>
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
<div class="row">
  <div class="col-md-6 mb-3">
    <label for="Title" class="form-label">Title </label>
    <input type="text" name="Title" id="Title" class="form-control" placeholder="Enter case title" />
  </div>
  <div class="col-md-6 mb-3">
    <label for="CaseNumber" class="form-label">04 Case Number </label>
    <input type="text" name="CaseNumber" id="CaseNumber" class="form-control" placeholder="Enter case number" />
  </div>
</div>

<div class="mb-3">
  <label for="Description" class="form-label">Description</label>
  <textarea name="Description" id="Description" class="form-control" rows="3" placeholder="Enter description..."></textarea>
</div>

<div class="row">
  <div class="col-md-6 mb-3">
    <label for="PatientName" class="form-label">Patient Name</label>
    <input 
  type="text" 
  name="PatientName" 
  id="PatientName" 
  data-letters-only="true"
  class="form-control" 
  placeholder="Enter patient name"
  pattern="[A-Za-z\u0600-\u06FF\s]+"
  title="Only letters and spaces are allowed"
/>
  </div>
  <div class="col-md-6 mb-3">
    <label for="PatientContactNumber" class="form-label">Patient Contact Number</label>
    <input type="text" name="PatientContactNumber" id="PatientContactNumber" class="form-control" pattern="[0-9]*" inputmode="numeric" placeholder="e.g. 0501234567" />
  </div>
</div>
<div class="row">
  <div class="col-md-6 mb-3">
    <label for="PatientEmail" class="form-label">Patient Email</label>
    <input type="email" name="PatientEmail" id="PatientEmail" class="form-control" placeholder="e.g. patient@example.com" />
  </div>
  <div class="col-md-6 mb-3">
    <label for="ReceivedOn" class="form-label">Received On</label>
    <input type="date" name="ReceivedOn" id="ReceivedOn" class="form-control" required />
  </div>
  </div>
  <div class="row status-row">
  <div class="col-md-6 mb-3 select-item">
    <label for="Status" class="form-label">Status</label>
    <select name="Status" id="Status" class="form-control" value="Created">

</select>
  </div>

  <div class="col-md-6 mb-3" id="closedOnWrapper">
    <label for="ClosedOn" class="form-label">
      Closed On 
    </label>
    <input type="date" name="ClosedOn" id="ClosedOn" class="form-control" />
  </div>
</div>


  <div class="mb-3 select-item">
    <label for="Types" class="form-label">Type</label>
    <select name="Types" id="Types" class="form-control">
      <option value="">-- Select Type --</option>
    </select>
  </div>

<div class="mb-3">
  <label for="BusinessFeedback" class="form-label">Business Feedback</label>
  <textarea name="BusinessFeedback" id="BusinessFeedback" class="form-control" rows="3" placeholder="Enter business feedback..."></textarea>
</div>

<div class="mb-3">
  <label for="TechnicalFeedback" class="form-label">Technical Feedback</label>
  <textarea name="TechnicalFeedback" id="TechnicalFeedback" class="form-control" rows="3" placeholder="Enter technical feedback..."></textarea>
</div>

<div class="mb-3">
  <label for="FinalDecision" class="form-label">Final Decision</label>
  <input type="text" name="FinalDecision" id="FinalDecision" class="form-control" placeholder="Enter final decision" />
</div>

<div class="row">
  <div class="col-md-6 mb-3 select-item">
    <label for="Decision" class="form-label">Decision</label>
    <select name="Decision" id="Decision" class="form-control">
      <option value="">-- Select Decision --</option>
    </select>
  </div>
  <div class="col-md-6 mb-3 select-item">
    <label for="ImplementationStatus" class="form-label">Implementation Status</label>
    <select name="ImplementationStatus" id="ImplementationStatus" class="form-control">
      <option value="">-- Select Status --</option>
    </select>
  </div>
</div>

<div class="mb-3">
  <label for="PatientReply" class="form-label">Patient Reply</label>
  <textarea name="PatientReply" id="PatientReply" class="form-control" rows="3" placeholder="Enter patient reply..."></textarea>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="BeReadyBy" class="form-label">Be Ready By</label>
    <input type="date" name="BeReadyBy" id="BeReadyBy" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="IvantiTicketID" class="form-label">Ivanti Ticket Reference ID</label>
    <input type="text" name="IvantiTicketID" id="IvantiTicketID" class="form-control" placeholder="Enter Ivanti ticket reference ID" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PortalDueDate" class="form-label">Portal Due Date</label>
    <input type="date" name="PortalDueDate" id="PortalDueDate" class="form-control" />
  </div>
</div>


<div class="mb-3 upload-section">
  <label class="form-label">Case Attachments</label>

  <label class="upload-box" id="uploadBox" for="Attachments">
    <input
      type="file"
      id="Attachments"
      name="Attachments"
      accept=".jpg,.jpeg,.png,.pdf,.doc,.docx,.xls,.xlsx,.mp4"
      multiple
      hidden
    />

<div class="upload-content">
  <div class="upload-icon"><img src="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/Assets/DubaiHealth/images/FileUploadIcon.svg" alt=""></div>
  <p class="upload-text">
    <strong>Upload a file</strong> or drag and drop
  </p>
  <p class="upload-hint">
    JPG, JPEG, PNG, PDF, DOC, DOCX, XLS, XLSX, MP4 are allowed<br>
    Max size 5 MB
  </p>
</div>
  </label>

  <div id="fileList" class="file-list"></div>
</div>
HTML template for the create form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field's internal name (not display name). Check list settings to find internal names. Dynamic placeholders: {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "open-create-modal" to any button to trigger this modal.
Edit Form Template
<div class="row">
  <div class="col-md-6 mb-3">
    <label for="Title" class="form-label">Title </label>
    <input type="text" name="Title" id="Title" class="form-control" placeholder="Enter case title" />
  </div>
  <div class="col-md-6 mb-3">
    <label for="CaseNumber" class="form-label">04 Case Number </label>
    <input type="text" name="CaseNumber" id="CaseNumber" class="form-control" placeholder="Enter case number" />
  </div>
</div>

<div class="mb-3">
  <label for="Description" class="form-label">Description</label>
  <textarea name="Description" id="Description" class="form-control" rows="3" placeholder="Enter description..."></textarea>
</div>

<div class="row">
  <div class="col-md-6 mb-3">
    <label for="PatientName" class="form-label">Patient Name</label>
    <input 
  type="text" 
  name="PatientName" 
  id="PatientName" 
  data-letters-only="true"
  class="form-control" 
  placeholder="Enter patient name"
  pattern="[A-Za-z\u0600-\u06FF\s]+"
  title="Only letters and spaces are allowed"
/>
  </div>
  <div class="col-md-6 mb-3">
    <label for="PatientContactNumber" class="form-label">Patient Contact Number</label>
    <input type="text" name="PatientContactNumber" id="PatientContactNumber" class="form-control" pattern="[0-9]*" inputmode="numeric" placeholder="e.g. 0501234567" />
  </div>
</div>
<div class="row">
  <div class="col-md-6 mb-3">
    <label for="PatientEmail" class="form-label">Patient Email</label>
    <input type="email" name="PatientEmail" id="PatientEmail" class="form-control" placeholder="e.g. patient@example.com" />
  </div>
  <div class="col-md-6 mb-3">
    <label for="ReceivedOn" class="form-label">Received On</label>
    <input type="date" name="ReceivedOn" id="ReceivedOn" class="form-control" required />
  </div>
  </div>
  <div class="row status-row">
  <div class="col-md-6 mb-3">
    <label for="Status" class="form-label">Status</label>
    <select name="Status" id="Status" class="form-control">
      <option value="">-- Select Status --</option>
    </select>
  </div>

  <div class="col-md-6 mb-3" id="closedOnWrapper">
    <label for="ClosedOn" class="form-label">
      Closed On 
    </label>
    <input type="date" name="ClosedOn" id="ClosedOn" class="form-control" />
  </div>
</div>


  <div class="mb-3">
    <label for="Types" class="form-label">Type</label>
    <select name="Types" id="Types" class="form-control">
      <option value="">-- Select Type --</option>
    </select>
  </div>

<div class="mb-3">
  <label for="BusinessFeedback" class="form-label">Business Feedback</label>
  <textarea name="BusinessFeedback" id="BusinessFeedback" class="form-control" rows="3" placeholder="Enter business feedback..."></textarea>
</div>

<div class="mb-3">
  <label for="TechnicalFeedback" class="form-label">Technical Feedback</label>
  <textarea name="TechnicalFeedback" id="TechnicalFeedback" class="form-control" rows="3" placeholder="Enter technical feedback..."></textarea>
</div>

<div class="mb-3">
  <label for="FinalDecision" class="form-label">Final Decision</label>
  <input type="text" name="FinalDecision" id="FinalDecision" class="form-control" placeholder="Enter final decision" />
</div>

<div class="row">
  <div class="col-md-6 mb-3">
    <label for="Decision" class="form-label">Decision</label>
    <select name="Decision" id="Decision" class="form-control">
      <option value="">-- Select Decision --</option>
    </select>
  </div>
  <div class="col-md-6 mb-3">
    <label for="ImplementationStatus" class="form-label">Implementation Status</label>
    <select name="ImplementationStatus" id="ImplementationStatus" class="form-control">
      <option value="">-- Select Status --</option>
    </select>
  </div>
</div>

<div class="mb-3">
  <label for="PatientReply" class="form-label">Patient Reply</label>
  <textarea name="PatientReply" id="PatientReply" class="form-control" rows="3" placeholder="Enter patient reply..."></textarea>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="BeReadyBy" class="form-label">Be Ready By</label>
    <input type="date" name="BeReadyBy" id="BeReadyBy" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="IvantiTicketID" class="form-label">Ivanti Ticket Reference ID</label>
    <input type="text" name="IvantiTicketID" id="IvantiTicketID" class="form-control" placeholder="Enter Ivanti ticket reference ID" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PortalDueDate" class="form-label">Portal Due Date</label>
    <input type="date" name="PortalDueDate" id="PortalDueDate" class="form-control" />
  </div>
</div>


<div class="mb-3 upload-section">
  <label class="form-label">Case Attachments</label>

  <label class="upload-box" id="uploadBox" for="Attachments">
    <input
      type="file"
      id="Attachments"
      name="Attachments"
      accept=".jpg,.jpeg,.png,.pdf,.doc,.docx,.xls,.xlsx,.mp4"
      multiple
      hidden
    />

<div class="upload-content">
  <div class="upload-icon"><img src="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/Assets/DubaiHealth/images/FileUploadIcon.svg" alt=""></div>
  <p class="upload-text">
    <strong>Upload a file</strong> or drag and drop
  </p>
  <p class="upload-hint">
    JPG, JPEG, PNG, PDF, DOC, DOCX, XLS, XLSX, MP4 are allowed<br>
    Max size 5 MB
  </p>
</div>
  </label>

  <div id="fileList" class="file-list"></div>
</div>
HTML template for the edit form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field's internal name (not display name). Field values will be automatically populated from the item being edited. Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "element-modal-edit" with data-item-id="{{Id}}" to buttons to trigger this modal.
Create Form Conditions
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
ReceivedOn maxDate today
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
BeReadyBy > ReceivedOn


Define field conditions for the create form. One condition per line. Examples: - "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value) - "BeReadyBy > ReceivedDate" (date field must be greater than another date field) - "FieldName required when OtherField=Value" (make field required conditionally) - "ClosedOn show when Status=Closed" (show field when condition is met) - "ReceivedOn maxDate today" (limit date field to today and earlier) Format: FieldName [action] [condition]
Edit Form Conditions
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
ReceivedOn maxDate today
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
BeReadyBy > ReceivedOn

Define field conditions for the edit form. One condition per line. Examples: - "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value) - "BeReadyBy > ReceivedDate" (date field must be greater than another date field) - "FieldName required when OtherField=Value" (make field required conditionally) - "ClosedOn show when Status=Closed" (show field when condition is met) - "ReceivedOn maxDate today" (limit date field to today and earlier) Format: FieldName [action] [condition]
Related Lists Configuration
Comment List

Comments
Comment Form Template
<div class="mb-3">
  <label for="Comment" class="form-label">Comment <span class="text-danger">*</span></label>
  <textarea name="CommentBody" id="Comment" class="form-control" rows="4" required></textarea>
</div>

<div class="mb-3">
  <label for="CommentBy" class="form-label">Comment By <span class="text-danger">*</span></label>
  <input type="text" name="CommentBy" id="CommentBy" class="form-control" data-letters-only="true" required />
</div>

<div class="mb-3">
  <label for="CommentTime" class="form-label">Comment Time <span class="text-danger">*</span></label>
  <input type="date" name="CommentTime" id="CommentTime" class="form-control"  required />
</div>

<input type="hidden" name="CaseId" value="{{ItemId}}" />
HTML template for the comment form modal. IMPORTANT: Use name="FieldInternalName" where FieldInternalName is the SharePoint field's internal name (not display name). Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Example: <textarea name="Comment0"></textarea><input type="hidden" name="CommentBy" value="{{Editor.email}}" /><input type="hidden" name="CommentDate" value="{{Date.now}}" />. Add class "open-comment-modal" or "element-comment" to buttons to trigger this modal.
Comment Form Conditions
CommentTime maxDate today
Define conditions for the comment form. One condition per line. Example: "CommentTime maxDate today"
Display Settings
Enable Search


Enabled
Enable Pagination

Enabled
Rich Text Configuration
Enable Rich Text

Yes (Preserve HTML formatting + CKEditor)

Description (Description)

Business Feedback (BusinessFeedback)

Technical Feedback (TechnicalFeedback)

Final Decision (FinalDecision)

Patient Reply (PatientReply)
Document Library Configuration
Document Library Name (e.g., "Case Attachments" or "Job Description Attachments")

Case Attachments
Attachments Field Name
Attachments
Field name used in form templates for file uploads (default: "Attachments")
Attachments Lookup Field (e.g., "CaseAttachments" or "JobAttachments")

Case Attachments (CaseAttachments) [Multi]
Advanced
Custom CSS
.modal-content.dynamiccrud-modal__content .custom-dropdown__button,
.modal-content.dynamiccrud-modal__content .form-control {
    margin: 0 !important
}

@media (min-width : 767px) and (max-width : 1198.998px) {

    .search-form input.search-input {
        width: 190px !important;
        height: 48px !important;
    }

    .manage-cases-export,
    .open-create-modal {
        padding: 8px 10px !important;
        font-size: 16px !important;
        white-space: nowrap;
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
div#richtext-mount-Description::-webkit-scrollbar,
div#richtext-mount-ArabicBody::-webkit-scrollbar {
    width: 5px;
    /* width of the vertical scrollbar */
    height: 10px;
    /* height of the horizontal scrollbar */
}

div#richtext-mount-Description::-webkit-scrollbar-track,
div#richtext-mount-ArabicBody::-webkit-scrollbar-track,
.dynamiccrud-modal__body::-webkit-scrollbar-track {
    background: #fff;
    /* color of the track */
    border-radius: 5px;
    margin: 4rem;

}

div#richtext-mount-Description::-webkit-scrollbar-thumb,
div#richtext-mount-ArabicBody::-webkit-scrollbar-thumb,
.dynamiccrud-modal__body::-webkit-scrollbar-thumb {
    background: #002f70;
    /* color of the scroll thumb */
    border-radius: 7px;
    /* makes the thumb rounded */
}

div#richtext-mount-Description::-webkit-scrollbar-thumb:hover,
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

div#richtext-mount-Description,
div#richtext-mount-ArabicBody {
    border: 1px solid #002f70;
    border-radius: 26px;
    overflow: hidden;
    min-height: 350px;
    max-height: 400px;
    padding: 0 !important;
    padding-left: 0 !important;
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

.custom-dropdown__menu {
    top: 42px !important;
}

/* Wrapper */
.manage-cases-header {
    width: 100%;
    align-items: center !important;
    margin-bottom: 12px;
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
        align-items: start !important;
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
        font-size: 12px !important;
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
    white-space: nowrap;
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
    white-space: nowrap;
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
    color: rgba(59, 79, 99, 1);
    white-space: nowrap;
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
    color: rgba(59, 79, 99, 1);
    white-space: nowrap;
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
    width: 183px;
}

.manage-cases-export:hover {
    background: #f0f0f0 !important;
}

/* Add Button */
.manage-cases-add {
    width: 168px;
    background: rgba(50, 175, 252, 1) !important;
    border-radius: 30px;
    padding: 8px 16px !important;
    color: white !important;
    font-weight: 700 !important;
    font-size: 18px !important;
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

.table tbody td[data-label="Case Number"] {
    max-width: 240px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}

.modal-header {
    border: none !important;
}

.manage-cases-icon-plus {
    font-weight: 300 !important;
    font-size: 25px !important;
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
    font-size: 14px !important;
    color: rgba(0, 47, 112, 1) !important;
    min-height: 42px !important;
    border-radius: 12px !important;
    vertical-align: middle !important;
}

.search-form .search-input {
    padding: 8px 40px 8px 12px;
    border: 1px solid #8099B2 !important;
    border-radius: 14px !important;
    font-size: 14px;
    height: 48px;
    width: 300px;
    padding-inline-start: 4rem !important;
}

input[type="search"].form-control {
    font-size: 14px !important;
    padding: .5rem 3rem !important;
    font-weight: 400 !important;
    font-weight: 400 !important;
    border-radius: 1.2rem !important;
    color: #0A233C !important;
    max-width: 273px !important;
    height: 30px !important;
    border: 1px solid rgba(0, 47, 112, 1) !important;
    min-height: 30px !important;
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

.form-control:disabled,
.form-control[disabled] {
    background-color: rgba(229, 235, 240, 1) !important;
    opacity: 0.65 !important;
    cursor: not-allowed !important;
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

#richtext-mount-CommentBody {
    border: 1px solid #002f70;
    border-radius: 26px;
    overflow: hidden;
    min-height: 300px;
    padding: 0 !important;
    padding-left: 0 !important;
    max-height: 400px;
    overflow-y: auto;
}
Custom CSS styles (optional)
Custom JavaScript
document.addEventListener("DOMContentLoaded", function () {

  /* =====================================
     Patient Contact Number - STRICT MODE
  ====================================== */

  const contactInput = document.getElementById("PatientContactNumber");

  if (contactInput) {
// 1️⃣ Block invalid keys immediately
contactInput.addEventListener("keydown", function (e) {

  const allowedKeys = [
    "Backspace", "Delete",
    "ArrowLeft", "ArrowRight",
    "Tab", "Home", "End"
  ];

  if (allowedKeys.includes(e.key)) return;

  // Allow digits only
  if (!/^[0-9]$/.test(e.key)) {
    e.preventDefault();
  }
});

// 2️⃣ Prevent invalid paste
contactInput.addEventListener("paste", function (e) {
  const pasteData = (e.clipboardData || window.clipboardData).getData("text");

  if (!/^[0-9]+$/.test(pasteData)) {
    e.preventDefault();
  }
});

// 3️⃣ Safety net (mobile / autofill / edge cases)
contactInput.addEventListener("input", function () {
  this.value = this.value.replace(/[^0-9]/g, "");
});
  }

  /* =====================================
     File Upload Logic (Improved)
  ====================================== */

  const uploadBox = document.getElementById("uploadBox");
  const input = document.getElementById("Attachments");
  const fileList = document.getElementById("fileList");

  if (uploadBox && input && fileList) {
uploadBox.addEventListener("dragover", function (e) {
  e.preventDefault();
  uploadBox.classList.add("dragover");
});

uploadBox.addEventListener("dragleave", function () {
  uploadBox.classList.remove("dragover");
});

uploadBox.addEventListener("drop", function (e) {
  e.preventDefault();
  uploadBox.classList.remove("dragover");

  const droppedFiles = e.dataTransfer.files;
  handleFiles(droppedFiles);
});

input.addEventListener("change", function () {
  handleFiles(input.files);
});

function handleFiles(files) {
  fileList.innerHTML = "";

  const validFiles = [];

  Array.from(files).forEach(function (file) {

    if (file.size > 5 * 1024 * 1024) {
      alert(file.name + " exceeds 5MB and was removed.");
      return;
    }

    validFiles.push(file);
    fileList.innerHTML += "<div>📎 " + file.name + "</div>";
  });

  // Replace input files with only valid files
  const dataTransfer = new DataTransfer();
  validFiles.forEach(file => dataTransfer.items.add(file));
  input.files = dataTransfer.files;
}
  }

});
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
Manage Cases Owners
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