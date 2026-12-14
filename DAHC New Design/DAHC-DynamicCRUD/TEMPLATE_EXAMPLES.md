# Dynamic CRUD Template Examples

This document provides the HTML templates for the Manage Cases Dynamic CRUD web part.

---

## Required CSS Styles

Add the following CSS to the **Custom CSS** field in the web part's property pane (under "Advanced" group):

```css
/* Header Styles */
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

.manage-cases-controls{
  display: flex;
  gap: 1.5rem ;
}

/* Export Button */
.manage-cases-export {
  border: 1px solid #002F70 !important;
  border-radius: 30px;
  padding: 12px 32px !important;
  color: #002F70 !important;
  font-weight: 700 !important;
  font-size: 20px !important;
  background: transparent !important;
}

.manage-cases-export:hover {
  background: #f0f0f0 !important;
}

/* Add Button */
.manage-cases-add {
  background: #002F70 !important;
  border-radius: 30px;
  padding: 12px 32px !important;
  color: white !important;
  font-weight: 700 !important;
  font-size: 20px !important;
  border: none !important;
}

.manage-cases-add:hover {
  background: #001f4d !important;
}

/* Table Wrapper */
.table-wrapper {
  border: 1px solid #E5EBF0;
}

/* Table Entries Info */
.table-entries-info {
  color: #002F70;
  font-weight: 500;
  font-size: 22px;
  padding: 1rem;
}

/* Table Headers */
.table thead th {
  color: #002F70;
  font-weight: 500;
  font-size: 16px;
}

/* Table Body */
.table tbody td {
  color: #335C85;
  font-weight: 500;
  font-size: 15px;
}
```

---

## Header Template

```html
<div class="d-flex justify-content-between align-items-center manage-cases-header">
  <div class="section-title w-100" style="margin-top:0px !important ">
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
      <span class="manage-cases-icon-plus">+</span> Add Case
    </button>
  </div>
</div>
```

---

## Table Header Template

```html
<th data-sortable="Id" class="case-col-id">ID</th>
<th data-sortable="Title" class="case-col-title">Title</th>
<th data-sortable="CaseNumber" class="case-col-case-number">Case Number</th>
<th data-sortable="Decision" class="case-col-decision">Decision</th>
<th data-sortable="ReceivedOn" class="case-col-received">Received On</th>
<th data-sortable="Status" class="case-col-status">Status</th>
<th data-sortable="Type" class="case-col-type">Type</th>
<th class="case-col-comment">Comment</th>
<th class="case-col-history">History</th>
<th class="case-col-actions">Actions</th>
```

---

## Table Body Template

```html
<td>{{Id}}</td>
<td>
  <a href="../Sitepages/CaseDetails.aspx?CustomID={{Id}}" class="case-title-link">{{Title}}</a>
</td>
<td>{{CaseNumber}}</td>
<td>{{Decision}}</td>
<td>{{ReceivedOn}}</td>
<td>
  <span class="case-status-badge case-status-{{Status}}">{{Status}}</span>
</td>
<td>{{Types}}</td>
<td>
  <button class="btn btn-sm case-btn-comment element-comment" data-item-id="{{Id}}" title="View Comment">
    <img src="../../../../Assets/DubaiHealth/images/Cases-Comment.svg" alt="Comment" style="width: 20px; height: 20px;" />
  </button>
</td>
<td>
  <a href="../Sitepages/Logs.aspx?CustomID={{Id}}" class="btn btn-sm case-btn-history" data-item-id="{{Id}}" title="View History">
    <img src="../../../../Assets/DubaiHealth/images/Cases-History.svg" alt="History" style="width: 20px; height: 20px;" />
  </a>
</td>
<td>
  <div style="position: relative; display: inline-block;">
    <button 
      type="button"
      onclick="
        const dropdown = this.nextElementSibling;
        dropdown.style.display = dropdown.style.display === 'block' ? 'none' : 'block';
      "
      style="background: none; border: none; cursor: pointer; padding: 4px; display: flex; align-items: center; justify-content: center;"
    >
      <img src="../../../../Assets/DubaiHealth/images/Cases-Actions.svg" alt="Actions" style="width: 20px; height: 20px;" />
    </button>
    <div 
      style="display: none; position: absolute; right: 0; top: 100%; background: white; border: 1px solid #ccc; border-radius: 4px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); z-index: 1000; min-width: 120px;"
      onclick="event.stopPropagation()"
    >
      <button 
        class="element-modal-edit" 
        data-item-id="{{Id}}"
        onclick="this.closest('div').style.display='none'"
        style="display: block; width: 100%; padding: 8px 12px; background: none; border: none; text-align: left; cursor: pointer;"
      >
        Edit
      </button>
      <button 
        class="element-delete" 
        data-item-id="{{Id}}"
        onclick="this.closest('div').style.display='none'"
        style="display: block; width: 100%; padding: 8px 12px; background: none; border: none; text-align: left; cursor: pointer; color: #dc3545;"
      >
        Delete
      </button>
    </div>
  </div>
  
  <script>
    if (!window.dropdownClickHandler) {
      window.dropdownClickHandler = true;
      document.addEventListener('click', function(e) {
        if (!e.target.closest('div[style*="position: relative"]')) {
          document.querySelectorAll('div[style*="position: absolute"]').forEach(d => {
            if (d.style.display === 'block') d.style.display = 'none';
          });
        }
      });
    }
  </script>
</td>
```

---

## Form Conditions

You can add form conditions in the property pane to control field behavior dynamically. See [Form Conditions Guide](./FORM_CONDITIONS_GUIDE.md) for complete documentation.

**Example conditions:**
```
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
ReceivedOn maxDate today
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
BeReadyBy > ReceivedOn
```

---

## Create Modal Form Template

```html
<div class="row">
  <div class="col-md-6 mb-3">
    <label for="Title" class="form-label">Title </label>
    <input type="text" name="Title" id="Title" class="form-control"  />
  </div>
  <div class="col-md-6 mb-3">
    <label for="CaseNumber" class="form-label">Case Number </label>
    <input type="text" name="CaseNumber" id="CaseNumber" class="form-control"  />
  </div>
</div>

<div class="mb-3">
  <label for="Description" class="form-label">Description</label>
  <textarea name="Description" id="Description" class="form-control" rows="3"></textarea>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="PatientName" class="form-label">Patient Name</label>
    <input type="text" name="PatientName" id="PatientName" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PatientContactNumber" class="form-label">Patient Contact Number</label>
    <input type="text" name="PatientContactNumber" id="PatientContactNumber" class="form-control" pattern="[0-9]*" inputmode="numeric" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PatientEmail" class="form-label">Patient Email</label>
    <input type="email" name="PatientEmail" id="PatientEmail" class="form-control"   />
  </div>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="ReceivedOn" class="form-label">Received On</label>
    <input type="date" name="ReceivedOn" id="ReceivedOn" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="Status" class="form-label">Status</label>
<select name="Status" id="Status" class="form-control">
  <option value="">-- Select Status --</option>
  <!-- Options will be added automatically -->
</select>
  </div>
  <div class="col-md-4 mb-3">
    <label for="Types" class="form-label">Type</label>
    <select name="Types" id="Types" class="form-control">
      <option value="">-- Select Type --</option>

    </select>
  </div>
</div>

<div class="mb-3">
  <label for="BusinessFeedback" class="form-label">Business Feedback</label>
  <textarea name="BusinessFeedback" id="BusinessFeedback" class="form-control" rows="3"></textarea>
</div>

<div class="mb-3">
  <label for="TechnicalFeedback" class="form-label">Technical Feedback</label>
  <textarea name="TechnicalFeedback" id="TechnicalFeedback" class="form-control" rows="3"></textarea>
</div>

<div class="mb-3">
  <label for="FinalDecision" class="form-label">Final Decision</label>
  <input type="text" name="FinalDecision" id="FinalDecision" class="form-control" />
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
  <textarea name="PatientReply" id="PatientReply" class="form-control" rows="3"></textarea>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="BeReadyBy" class="form-label">Be Ready By</label>
    <input type="date" name="BeReadyBy" id="BeReadyBy" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="IvantiTicketID" class="form-label">Ivanti Ticket ID</label>
    <input type="text" name="IvantiTicketID" id="IvantiTicketID" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PortalDueDate" class="form-label">Portal Due Date</label>
    <input type="date" name="PortalDueDate" id="PortalDueDate" class="form-control" />
  </div>
</div>

<div class="mb-3">
  <label for="Photos" class="form-label">Photos</label>
  <input type="file" name="Photos" id="Photos" class="form-control" accept="image/*,image/jpeg,image/jpg,image/png,image/gif" />

</div>
```

---

## Edit Modal Form Template

```html
<div class="row">
  <div class="col-md-6 mb-3">
    <label for="Title" class="form-label">Title </label>
    <input type="text" name="Title" id="Title" class="form-control"  />
  </div>
  <div class="col-md-6 mb-3">
    <label for="CaseNumber" class="form-label">Case Number </label>
    <input type="text" name="CaseNumber" id="CaseNumber" class="form-control"  />
  </div>
</div>

<div class="mb-3">
  <label for="Description" class="form-label">Description</label>
  <textarea name="Description" id="Description" class="form-control" rows="3"></textarea>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="PatientName" class="form-label">Patient Name</label>
    <input type="text" name="PatientName" id="PatientName" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PatientContactNumber" class="form-label">Patient Contact Number</label>
    <input type="text" name="PatientContactNumber" id="PatientContactNumber" class="form-control" pattern="[0-9]*" inputmode="numeric" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PatientEmail" class="form-label">Patient Email</label>
    <input type="email" name="PatientEmail" id="PatientEmail" class="form-control"   />
  </div>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="ReceivedOn" class="form-label">Received On</label>
    <input type="date" name="ReceivedOn" id="ReceivedOn" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="Status" class="form-label">Status</label>
<select name="Status" id="Status" class="form-control">
  <option value="">-- Select Status --</option>
  <!-- Options will be added automatically -->
</select>
  </div>
  <div class="col-md-4 mb-3">
    <label for="Types" class="form-label">Type</label>
    <select name="Types" id="Types" class="form-control">
      <option value="">-- Select Type --</option>

    </select>
  </div>
</div>

<div class="mb-3">
  <label for="BusinessFeedback" class="form-label">Business Feedback</label>
  <textarea name="BusinessFeedback" id="BusinessFeedback" class="form-control" rows="3"></textarea>
</div>

<div class="mb-3">
  <label for="TechnicalFeedback" class="form-label">Technical Feedback</label>
  <textarea name="TechnicalFeedback" id="TechnicalFeedback" class="form-control" rows="3"></textarea>
</div>

<div class="mb-3">
  <label for="FinalDecision" class="form-label">Final Decision</label>
  <input type="text" name="FinalDecision" id="FinalDecision" class="form-control" />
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
  <textarea name="PatientReply" id="PatientReply" class="form-control" rows="3"></textarea>
</div>

<div class="row">
  <div class="col-md-4 mb-3">
    <label for="BeReadyBy" class="form-label">Be Ready By</label>
    <input type="date" name="BeReadyBy" id="BeReadyBy" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="IvantiTicketID" class="form-label">Ivanti Ticket ID</label>
    <input type="text" name="IvantiTicketID" id="IvantiTicketID" class="form-control" />
  </div>
  <div class="col-md-4 mb-3">
    <label for="PortalDueDate" class="form-label">Portal Due Date</label>
    <input type="date" name="PortalDueDate" id="PortalDueDate" class="form-control" />
  </div>
</div>

<div class="mb-3">
  <label for="Photos" class="form-label">Photos</label>
  <input type="file" name="Photos" id="Photos" class="form-control" accept="image/*,image/jpeg,image/jpg,image/png,image/gif" />

</div>
```

---

## Comment Form Template

```html
<div class="mb-3">
  <label for="Comment" class="form-label">Comment <span class="text-danger">*</span></label>
  <textarea name="CommentBody" id="Comment" class="form-control" rows="4" required></textarea>
</div>
<input type="hidden" name="CaseId" value="{{ItemId}}" />
<input type="hidden" name="CommentBy" value="{{Editor.email}}" />
<input type="hidden" name="CommentTime" value="{{Date.now}}" />
```

---

## Notes

- **Header Template**: Use `{{SearchBox}}` placeholder for search. Add `open-create-modal` class to button to trigger create modal.
- **Table Header Template**: Add `data-sortable="FieldName"` to make columns sortable.
- **Table Body Template**: 
  - Use `{{FieldName}}` for regular fields. Use `{{Id}}` in `data-item-id` for action buttons.
  - History is now a link (`<a>`) that redirects to `../Sitepages/Logs.aspx?CustomID={{Id}}`.
  - Actions column uses a three-dots (⋮) dropdown menu with "Edit" and "Delete" options.
  - Edit button uses class `element-modal-edit` to open the edit modal.
  - Delete button uses class `element-delete` to trigger delete confirmation.
- **Create Form Template**: Field names in `name` attributes must match SharePoint internal field names exactly. Update choice field options (Status, Types, Decision, ImplementationStatus) to match your SharePoint list values.
  - **Phone Number Fields**: Use `type="text"` with `pattern="[0-9]*"` and `inputmode="numeric"` for phone numbers. This prevents issues with leading zeros and invalid characters like 'e'. Example: `<input type="text" name="PatientContactNumber" pattern="[0-9]*" inputmode="numeric" />`
  - **Number Fields**: Use `type="number"` with `pattern="[0-9]*"` for numeric calculations or `step="any"` for decimals. Example: `<input type="number" name="FieldName" pattern="[0-9]*" step="1" />`
  - **Email Fields**: Use `type="email"` with `pattern` attribute for validation. Example: `<input type="email" name="FieldName" pattern="[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$" />`
  - **Image Fields**: Use `type="file"` with `accept="image/*"`. Note: SharePoint Image fields may require special handling beyond standard file uploads.
- **Edit Form Template**: Same structure as create form. Field values will be automatically populated from the item being edited. Apply the same validation attributes as in the create form.
- **Comment Form Template**: 
  - Uses dynamic placeholders: `{{ItemId}}` (automatically replaced with current item ID), `{{Editor.email}}` (current user's email), `{{Date.now}}` (current date/time in ISO format).
  - Field names: `CommentBody` for the comment text, `CaseId` for the related item ID, `CommentBy` for the commenter's email, `CommentTime` for the timestamp.

---

## How to Assign Modal Functionality to Buttons

### Comment Modal

To make a button open the **Comment Modal**, add the `element-comment` class:

```html
<button class="btn btn-sm case-btn-comment element-comment" data-item-id="{{Id}}" title="View Comment">
  Comment
</button>
```

**Important:** Always include `data-item-id="{{Id}}"` so the modal knows which item the comment belongs to.

### Edit Modal

To make a button open the **Edit Modal**, add the `element-modal-edit` class:

```html
<button class="element-modal-edit" data-item-id="{{Id}}">
  Edit
</button>
```

**Note:** The edit form will automatically populate with the current item's data. If the field is configured as rich text in the property pane, CKEditor will be automatically initialized.

### Delete Action

To make a button trigger the **Delete Confirmation Modal**, add the `element-delete` class:

```html
<button class="element-delete" data-item-id="{{Id}}">
  Delete
</button>
```

### History Link

History is now implemented as a direct link (not a modal):

```html
<a href="../Sitepages/Logs.aspx?CustomID={{Id}}" class="btn btn-sm case-btn-history" data-item-id="{{Id}}" title="View History">
  History
</a>
```

### Dynamic Placeholders in Forms

The following placeholders are supported in form templates and will be automatically replaced:

- `{{ItemId}}` - Current item ID (for related lists like comments)
- `{{Editor.email}}` - Current user's email address
- `{{Date.now}}` - Current date/time in ISO format

**Example usage in comment form:**
```html
<input type="hidden" name="CaseId" value="{{ItemId}}" />
<input type="hidden" name="CommentBy" value="{{Editor.email}}" />
<input type="hidden" name="CommentTime" value="{{Date.now}}" />
```

### Field Validation

**Phone Number Fields**: For phone numbers, use `type="text"` with numeric validation:
```html
<input type="text" name="PatientContactNumber" pattern="[0-9]*" inputmode="numeric" />
```
- `type="text"` - Preserves leading zeros and prevents 'e', '+', '-' characters
- `pattern="[0-9]*"` - Validates only numeric digits
- `inputmode="numeric"` - Shows numeric keyboard on mobile devices

**Number Fields**: For numeric calculations, use `type="number"`:
```html
<input type="number" name="FieldName" pattern="[0-9]*" step="1" />
```
- `type="number"` - Allows only numeric input
- `pattern="[0-9]*"` - Validates integer numbers (use `step="any"` for decimals)
- `step="1"` - For integers, use `step="any"` for decimal numbers

**Email Fields**: Add email validation:
```html
<input type="email" name="FieldName" pattern="[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$" />
```
- `type="email"` - Browser validates email format
- `pattern="[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$"` - Additional regex validation

**Image Fields (Photos)**: SharePoint Image fields use `type="file"`:
```html
<input type="file" name="Photos" accept="image/*,image/jpeg,image/jpg,image/png,image/gif" />
```
Note: SharePoint Image fields may require additional implementation for file upload handling.
