# Case Details Page Template

This document provides the HTML template for displaying case details using the GenericItemsDetails web part.

---

## Main Case Details Template

Use this template in the **Details Template** field of the GenericItemsDetails web part:

```html
<div class="case-details-container">
  <!-- Header Section: Title, ID, Status -->
  <div class="case-details-header">
    <div class="case-header-left">
      <h1 class="case-title">{{Title}}</h1>
      <div class="case-id">Case ID: {{CaseNumber||Id}}</div>
    </div>
    <div class="case-header-right">
      <button class="case-status-btn case-status-{{Status|text}}">{{Status}}</button>
    </div>
  </div>

  <!-- Main Content: Two Column Layout -->
  <div class="case-details-content">
    <!-- Left Column: Case Overview -->
    <div class="case-details-left">
      <!-- Case Overview Section -->
      <div class="case-section case-overview">
        <h2 class="case-section-title">Case Overview</h2>
        <div class="case-description">
          {{Description|raw}}
        </div>
        
        <!-- Case Type -->
        <div class="case-collapsible-section">
          <button class="case-collapsible-header" type="button" onclick="toggleCollapsible(this)">
            <span class="case-collapsible-title">Type</span>
            <span class="case-collapsible-icon">▼</span>
          </button>
          <div class="case-collapsible-content">
            <div class="case-collapsible-summary">{{Types}}</div>
            <div class="case-collapsible-details">{{Types|text}}</div>
          </div>
        </div>

        <!-- Business Feedback -->
        <div class="case-collapsible-section">
          <button class="case-collapsible-header" type="button" onclick="toggleCollapsible(this)">
            <span class="case-collapsible-title">Business Feedback</span>
            <span class="case-collapsible-icon">▼</span>
          </button>
          <div class="case-collapsible-content">
            <div class="case-collapsible-summary">{{BusinessFeedback|text}}</div>
            <div class="case-collapsible-details">{{BusinessFeedback|raw}}</div>
          </div>
        </div>

        <!-- Technical Feedback -->
        <div class="case-collapsible-section">
          <button class="case-collapsible-header" type="button" onclick="toggleCollapsible(this)">
            <span class="case-collapsible-title">Technical Feedback</span>
            <span class="case-collapsible-icon">▼</span>
          </button>
          <div class="case-collapsible-content">
            <div class="case-collapsible-summary">{{TechnicalFeedback|text}}</div>
            <div class="case-collapsible-details">{{TechnicalFeedback|raw}}</div>
          </div>
        </div>

        <!-- Final Decision -->
        <div class="case-collapsible-section">
          <button class="case-collapsible-header" type="button" onclick="toggleCollapsible(this)">
            <span class="case-collapsible-title">Final Decision Notes</span>
            <span class="case-collapsible-icon">▼</span>
          </button>
          <div class="case-collapsible-content">
            <div class="case-collapsible-summary">{{FinalDecision|text}}</div>
            <div class="case-collapsible-details">{{FinalDecision|raw}}</div>
          </div>
        </div>
      </div>

      <!-- Case Comments Section -->
      <div class="case-section case-comments">
        <h2 class="case-section-title">Case Comments</h2>
        <div id="case-comments-container">
          {{socialComponent}}
        </div>
      </div>
    </div>

    <!-- Right Column: Attachments, Status & Dates, Patient Info -->
    <div class="case-details-right">
      <!-- Case Attachments Section -->
      <div class="case-section case-attachments">
        <h2 class="case-section-title">Case Attachments</h2>
        <div class="case-attachments-list">
          {{#if Photos}}
            <div class="case-attachment-item">
              <img src="../../../../Assets/DubaiHealth/images/document-icon.svg" alt="File" class="case-attachment-icon" />
              <span class="case-attachment-name">File-name.pdf</span>
              <span class="case-attachment-size">2.4 MB</span>
              <div class="case-attachment-actions">
                <button class="case-attachment-download" title="Download">
                  <svg width="16" height="16" viewBox="0 0 16 16" fill="none">
                    <path d="M8 11L3 6H6V1H10V6H13L8 11Z" fill="currentColor"/>
                  </svg>
                </button>
                <button class="case-attachment-delete" title="Delete">
                  <svg width="16" height="16" viewBox="0 0 16 16" fill="none">
                    <path d="M4 4L12 12M12 4L4 12" stroke="currentColor" stroke-width="2"/>
                  </svg>
                </button>
              </div>
            </div>
          {{else}}
            <div class="case-no-attachments">No attachments available</div>
          {{/if}}
        </div>
      </div>

      <!-- Case Status & Dates Section -->
      <div class="case-section case-status-dates">
        <h2 class="case-section-title">Case Status & Dates</h2>
        <div class="case-status-dates-list">
          <div class="case-status-date-item">
            <span class="case-status-date-icon">🕐</span>
            <span class="case-status-date-label">Status:</span>
            <span class="case-status-date-value">{{Status}}</span>
          </div>
          <div class="case-status-date-item">
            <span class="case-status-date-icon">✉️</span>
            <span class="case-status-date-label">Received On:</span>
            <span class="case-status-date-value">{{ReceivedOn|date:dd-MON-YYYY}}</span>
          </div>
          <div class="case-status-date-item">
            <span class="case-status-date-icon">📅</span>
            <span class="case-status-date-label">Closed On:</span>
            <span class="case-status-date-value">{{ClosedOn|date:dd-MON-YYYY}}</span>
          </div>
          <div class="case-status-date-item">
            <span class="case-status-date-icon">📅</span>
            <span class="case-status-date-label">Be Ready By:</span>
            <span class="case-status-date-value">{{BeReadyBy|date:dd-MON-YYYY}}</span>
          </div>
          <div class="case-status-date-item">
            <span class="case-status-date-icon">📅</span>
            <span class="case-status-date-label">Portal Due Date:</span>
            <span class="case-status-date-value">{{PortalDueDate|date:dd-MON-YYYY}}</span>
          </div>
        </div>
      </div>

      <!-- Patient Information Section -->
      <div class="case-section case-patient-info">
        <h2 class="case-section-title">Patient Information</h2>
        <div class="case-patient-info-list">
          <div class="case-patient-info-item">
            <span class="case-patient-info-icon">👤</span>
            <span class="case-patient-info-label">Patient Name:</span>
            <span class="case-patient-info-value">{{PatientName}}</span>
          </div>
          <div class="case-patient-info-item">
            <span class="case-patient-info-icon">📞</span>
            <span class="case-patient-info-label">Contact Number:</span>
            <span class="case-patient-info-value">{{PatientContactNumber}}</span>
          </div>
          <div class="case-patient-info-item">
            <span class="case-patient-info-icon">📧</span>
            <span class="case-patient-info-label">Email:</span>
            <span class="case-patient-info-value">{{PatientEmail}}</span>
          </div>
        </div>
      </div>

      <!-- References Section -->
      <div class="case-section case-references">
        <h2 class="case-section-title">References</h2>
        <div class="case-references-list">
          <div class="case-reference-item">
            <span class="case-reference-label">IVANTI Ticket Reference ID:</span>
            <span class="case-reference-value">{{IvantiTicketID}}</span>
          </div>
          <div class="case-reference-item">
            <span class="case-reference-label">Case Number:</span>
            <span class="case-reference-value">{{CaseNumber||Id}}</span>
          </div>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
  function toggleCollapsible(button) {
    const section = button.closest('.case-collapsible-section');
    const content = section.querySelector('.case-collapsible-content');
    const icon = button.querySelector('.case-collapsible-icon');
    
    const isExpanded = content.style.display !== 'none';
    content.style.display = isExpanded ? 'none' : 'block';
    icon.textContent = isExpanded ? '▶' : '▼';
    button.setAttribute('aria-expanded', !isExpanded);
  }

  // Initialize all collapsible sections as collapsed
  document.addEventListener('DOMContentLoaded', function() {
    const collapsibles = document.querySelectorAll('.case-collapsible-content');
    collapsibles.forEach(content => {
      content.style.display = 'none';
    });
  });
</script>
```

---

## Custom CSS Styles

Add the following CSS to the **Custom CSS** field in the GenericItemsDetails web part property pane:

```css
/* Case Details Container */
.case-details-container {
  max-width: 1400px;
  margin: 0 auto;
  padding: 2rem;
  font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
}

/* Header Section */
.case-details-header {
  display: flex;
  justify-content: space-between;
  align-items: flex-start;
  margin-bottom: 2rem;
  padding-bottom: 1.5rem;
  border-bottom: 2px solid #E5EBF0;
}

.case-header-left {
  flex: 1;
}

.case-title {
  color: #002F70;
  font-size: 28px;
  font-weight: 700;
  margin: 0 0 0.5rem 0;
}

.case-id {
  color: #335C85;
  font-size: 16px;
  font-weight: 500;
}

.case-header-right {
  margin-left: 2rem;
}

.case-status-btn {
  padding: 8px 24px;
  border-radius: 20px;
  border: none;
  font-weight: 600;
  font-size: 14px;
  cursor: default;
}

.case-status-Open,
.case-status-open {
  background-color: #E8F5E9;
  color: #2E7D32;
}

.case-status-In Progress,
.case-status-inprogress,
.case-status-InProgress {
  background-color: #FFF3E0;
  color: #F57C00;
}

.case-status-Closed,
.case-status-closed {
  background-color: #FFEBEE;
  color: #C62828;
}

.case-status-Pending,
.case-status-pending {
  background-color: #E3F2FD;
  color: #1976D2;
}

/* Main Content Layout */
.case-details-content {
  display: grid;
  grid-template-columns: 2fr 1fr;
  gap: 2rem;
  margin-top: 2rem;
}

/* Section Styling */
.case-section {
  background: white;
  border: 1px solid #E5EBF0;
  border-radius: 8px;
  padding: 1.5rem;
  margin-bottom: 1.5rem;
}

.case-section-title {
  color: #002F70;
  font-size: 20px;
  font-weight: 700;
  margin: 0 0 1.5rem 0;
  padding-bottom: 0.75rem;
  border-bottom: 2px solid #E5EBF0;
}

/* Case Overview */
.case-description {
  color: #335C85;
  font-size: 15px;
  line-height: 1.6;
  margin-bottom: 1.5rem;
  padding: 1rem;
  background-color: #F8F9FA;
  border-radius: 4px;
}

/* Collapsible Sections */
.case-collapsible-section {
  margin-bottom: 1rem;
  border: 1px solid #E5EBF0;
  border-radius: 4px;
  overflow: hidden;
}

.case-collapsible-header {
  width: 100%;
  padding: 1rem;
  background-color: #F8F9FA;
  border: none;
  text-align: left;
  cursor: pointer;
  display: flex;
  justify-content: space-between;
  align-items: center;
  transition: background-color 0.2s;
}

.case-collapsible-header:hover {
  background-color: #E9ECEF;
}

.case-collapsible-title {
  color: #002F70;
  font-weight: 600;
  font-size: 16px;
}

.case-collapsible-icon {
  color: #335C85;
  font-size: 12px;
  transition: transform 0.2s;
}

.case-collapsible-content {
  padding: 1rem;
  background-color: white;
}

.case-collapsible-summary {
  color: #335C85;
  font-size: 14px;
  margin-bottom: 0.5rem;
  font-weight: 500;
}

.case-collapsible-details {
  color: #4E7095;
  font-size: 14px;
  line-height: 1.6;
  white-space: pre-wrap;
}

/* Attachments Section */
.case-attachments-list {
  display: flex;
  flex-direction: column;
  gap: 0.75rem;
}

.case-attachment-item {
  display: flex;
  align-items: center;
  gap: 0.75rem;
  padding: 0.75rem;
  background-color: #F8F9FA;
  border-radius: 4px;
  border: 1px solid #E5EBF0;
}

.case-attachment-icon {
  width: 24px;
  height: 24px;
}

.case-attachment-name {
  flex: 1;
  color: #335C85;
  font-size: 14px;
  font-weight: 500;
}

.case-attachment-size {
  color: #4E7095;
  font-size: 12px;
}

.case-attachment-actions {
  display: flex;
  gap: 0.5rem;
}

.case-attachment-download,
.case-attachment-delete {
  background: none;
  border: none;
  cursor: pointer;
  padding: 4px;
  color: #335C85;
  display: flex;
  align-items: center;
  justify-content: center;
}

.case-attachment-download:hover {
  color: #002F70;
}

.case-attachment-delete:hover {
  color: #C62828;
}

.case-no-attachments {
  color: #4E7095;
  font-size: 14px;
  font-style: italic;
  text-align: center;
  padding: 1rem;
}

/* Status & Dates Section */
.case-status-dates-list {
  display: flex;
  flex-direction: column;
  gap: 1rem;
}

.case-status-date-item {
  display: flex;
  align-items: center;
  gap: 0.75rem;
  padding: 0.5rem 0;
}

.case-status-date-icon {
  font-size: 18px;
  width: 24px;
  text-align: center;
}

.case-status-date-label {
  color: #4E7095;
  font-size: 14px;
  font-weight: 500;
  min-width: 120px;
}

.case-status-date-value {
  color: #335C85;
  font-size: 14px;
  font-weight: 600;
}

/* Patient Information Section */
.case-patient-info-list {
  display: flex;
  flex-direction: column;
  gap: 1rem;
}

.case-patient-info-item {
  display: flex;
  align-items: center;
  gap: 0.75rem;
  padding: 0.5rem 0;
}

.case-patient-info-icon {
  font-size: 18px;
  width: 24px;
  text-align: center;
}

.case-patient-info-label {
  color: #4E7095;
  font-size: 14px;
  font-weight: 500;
  min-width: 140px;
}

.case-patient-info-value {
  color: #335C85;
  font-size: 14px;
  font-weight: 600;
}

/* References Section */
.case-references-list {
  display: flex;
  flex-direction: column;
  gap: 0.75rem;
}

.case-reference-item {
  display: flex;
  flex-direction: column;
  gap: 0.25rem;
  padding: 0.5rem 0;
}

.case-reference-label {
  color: #4E7095;
  font-size: 13px;
  font-weight: 500;
}

.case-reference-value {
  color: #335C85;
  font-size: 14px;
  font-weight: 600;
}

/* Comments Section */
.case-comments {
  margin-top: 2rem;
}

/* Responsive Design */
@media (max-width: 1024px) {
  .case-details-content {
    grid-template-columns: 1fr;
  }
  
  .case-details-header {
    flex-direction: column;
    gap: 1rem;
  }
  
  .case-header-right {
    margin-left: 0;
    align-self: flex-start;
  }
}

@media (max-width: 768px) {
  .case-details-container {
    padding: 1rem;
  }
  
  .case-title {
    font-size: 24px;
  }
  
  .case-section {
    padding: 1rem;
  }
}
```

---

## Field Mapping Reference

Based on the template examples, here are the field names used:

### Main Case Fields
- `Title` - Case title
- `CaseNumber` or `Id` - Case ID/Number
- `Status` - Case status (Open, In Progress, Closed, Pending, Closed)
- `Description` - Case description
- `Types` - Case type
- `BusinessFeedback` - Business feedback
- `TechnicalFeedback` - Technical feedback
- `FinalDecision` - Final decision notes

### Date Fields
- `ReceivedOn` - Date received
- `ClosedOn` - Date closed
- `BeReadyBy` - Be ready by date
- `PortalDueDate` - Portal due date

### Patient Information
- `PatientName` - Patient name
- `PatientContactNumber` - Contact number
- `PatientEmail` - Email address

### Other Fields
- `Photos` - Case attachments/photos
- `IvantiTicketID` - IVANTI ticket reference

### Comments
Comments are loaded from a separate list using a custom script. The template includes JavaScript that:
1. Fetches comments from a comments list (default: "CaseComments")
2. Filters comments by CaseId matching the current case
3. Displays comments with author, date, and delete functionality

**To configure comments:**
1. Update the `data-comments-list` attribute in the template to match your comments list name
2. Ensure your comments list has these fields:
   - `CaseId` (Number) - Links to the case ID
   - `CommentBody` (Multiple lines of text) - The comment text
   - `CommentBy` (Single line of text) - Commenter's email/name
   - `CommentTime` (Date and Time) - When the comment was made
   - `UserDisplayName` (Single line of text) - Display name of commenter

**Alternative:** If you want to use the built-in social component instead, replace the comments section with:
```html
<div id="case-comments-container">
  {{socialComponent}}
</div>
```
And enable comments in the GenericItemsDetails web part property pane.

---

## Usage Instructions

1. **Copy the Main Template**: Copy the HTML template from the "Main Case Details Template" section above
2. **Paste in GenericItemsDetails**: Go to your Case Details page, edit the GenericItemsDetails web part, and paste the template in the "Details Template" field
3. **Add Custom CSS**: Copy the CSS from the "Custom CSS Styles" section and paste it in the "Custom CSS" field
4. **Configure Fields**: In the "List Select" field, include all fields you want to display:
   ```
   Id,Title,CaseNumber,Status,Description,Types,BusinessFeedback,TechnicalFeedback,FinalDecision,ReceivedOn,ClosedOn,BeReadyBy,PortalDueDate,PatientName,PatientContactNumber,PatientEmail,Photos,IvantiTicketID
   ```
5. **Configure Comments List**: In the template, find the comments container and update the `data-comments-list` attribute to match your comments list name (default is "CaseComments"). Example:
   ```html
   <div id="case-comments-container-{{Id}}" data-comments-list="YourCommentsListName" data-case-id="{{Id}}">
   ```
6. **Set List Title**: Make sure the "List Title" field matches your Cases list name

---

## Notes

- **Date Formatting**: The template uses `|date:dd-MON-YYYY` format (e.g., "28 Dec 2025"). You can change this to other formats like `|date:dd-MM-yyyy` or `|date:MMMM dd, yyyy`
- **Collapsible Sections**: All collapsible sections (Type, Business Feedback, Technical Feedback, Final Decision) start collapsed. Click the header to expand/collapse
- **Status Badge Colors**: The status button colors are based on common status values. Adjust the CSS if your status values differ
- **Status Location**: The status button is now in the right column, at the top (same line as Case Attachments and Case Overview)
- **Empty Fields**: Fields that are empty will show "N/A" (English) or "لا يوجد بيانات" (Arabic) by default
- **Comments**: Comments are loaded from a separate list. Update the `data-comments-list` attribute in the template to match your comments list name. The script automatically fetches comments filtered by CaseId.

