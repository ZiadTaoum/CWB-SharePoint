# Complete Form Template with ClosedOn Field

## Edit Form Template

Here's your complete form template with the `ClosedOn` field added:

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

<!-- ClosedOn field - will be shown/hidden based on Status condition -->
<div class="mb-3">
  <label for="ClosedOn" class="form-label">Closed On <span class="text-danger">*</span></label>
  <input type="date" name="ClosedOn" id="ClosedOn" class="form-control" />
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
  <label for="Attachments" class="form-label">
    Attachments
    <small class="text-muted">(JPG, JPEG, PNG, PDF, DOC, DOCX, XLS, XLSX, MP4 - Max 5MB per file)</small>
  </label>
  <input 
    type="file" 
    name="Attachments" 
    id="Attachments" 
    class="form-control" 
    accept=".jpg,.jpeg,.png,.pdf,.doc,.docx,.xls,.xlsx,.mp4"
    multiple
  />
  <small class="form-text text-muted">
    Multiple files allowed. Maximum file size: 5MB per file.
  </small>
</div>
```

## Edit Form Conditions

Add these conditions in the **Edit Form Conditions** field in the property pane:

```
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
ReceivedOn maxDate today
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
BeReadyBy > ReceivedOn
```

## How It Works

1. **ClosedOn field** is added to the form template (placed after the Status field for logical flow)
2. By default, the field will be **hidden** (because Status is not "Closed" initially)
3. When user selects **Status = "Closed"**, the field will:
   - **Show** (become visible)
   - Become **required** (red asterisk indicates required)
4. When Status changes to something else, the field will hide again

## Notes

- The `ClosedOn` field should be **optional** in SharePoint list settings
- The form condition will handle making it required dynamically
- The field will only appear when Status equals "Closed"
- The red asterisk (`*`) in the label indicates it's required when shown

