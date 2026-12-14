# ApproverDetails.aspx Implementation Guide

## Overview
This guide explains how to set up the ApproverDetails.aspx page to display Employee Job applications with specific columns and two action buttons: "Evaluation" (opens evaluation details modal) and "Action" (opens status update modal).

## Table Structure

### Required Columns
The table should display the following columns:
- **ID**: Employee Job item ID
- **Name**: Employee name (Title field)
- **Employee ID**: Employee identifier
- **Applied Date**: Date of application
- **Resume**: Download link for resume attachment
- **Other Attachments**: List of additional attachments
- **Average Score**: Calculated evaluation score
- **Actions**: Two buttons - "Evaluation" and "Action"

## HTML Template

### Table Header
```html
<thead>
  <tr>
    <th data-sortable="Id" class="case-col-id">ID</th>
    <th data-sortable="Title" class="case-col-title">Name</th>
    <th data-sortable="EmployeeID" class="case-col-employeeid">Employee ID</th>
    <th data-sortable="AppliedDate" class="case-col-applieddate">Applied Date</th>
    <th>Resume</th>
    <th>Other Attachments</th>
    <th>Average Score</th>
    <th>Actions</th>
  </tr>
</thead>
```

### Table Body (Handlebars Template)
```html
<tbody>
  {{#each items}}
  <tr>
    <td>{{Id}}</td>
    <td>{{Title}}</td>
    <td>{{EmployeeID}}</td>
    <td>{{AppliedDate_date}}</td>
    
    <td>
      {{#if ResumeUrl}}
      <a href="{{ResumeUrl}}" target="_blank" rel="noopener noreferrer">Download</a>
      {{else}}
      -
      {{/if}}
    </td>
    
    <td>
      {{#if OtherAttachments}}
      {{#each OtherAttachments}}
      <div>
        <a href="{{url}}" target="_blank" rel="noopener noreferrer">{{name}}</a>
      </div>
      {{/each}}
      {{else}}
      -
      {{/if}}
    </td>
    
    <td>{{AverageScore}}</td>
    
    <td>
      <div style="display: flex; gap: 8px;">
        <!-- Evaluation Button: Opens modal with evaluation details -->
        {{#if __EvaluatedJobId}}
        <button 
          type="button" 
          class="btn btn-sm btn-info approver-evaluation-btn"
          data-job-id="{{JobIDId}}"
          data-employee-id="{{EmployeeID}}"
          data-item-id="{{Id}}">
          Evaluation
        </button>
        {{/if}}
        
        <!-- Action Button: Opens status update modal -->
        <button 
          type="button" 
          class="btn btn-sm btn-primary"
          data-applicant-update-status
          data-item-id="{{Id}}"
          data-action-role="Approver"
          data-employee-id="{{EmployeeID}}">
          Action
        </button>
      </div>
    </td>
  </tr>
  {{/each}}
</tbody>
```

## DynamicCRUD WebPart Configuration

### Property Pane Settings
Configure the webpart on ApproverDetails.aspx with:
- **List**: `Employee Job`
- **Filter by JobID URL parameter**: Enabled
- **Derive Vacancies from Employee Job**: Enabled (if using on ApproverHome.aspx)
- **Assignee Field**: `Approver`

## JavaScript Event Listeners

The DynamicCRUD webpart already includes event listeners for:

### 1. Evaluation Button (`approver-evaluation-btn`)
- Opens the Average Score Details modal (same as JobApplicants.aspx)
- Displays: Employee Name, Evaluator Name, Department, Score
- Contains only a "Details" button that opens `EvaluationForm.aspx?FormID={evaluatedJobItemId}`
- No "Revoke" button for Approver role

### 2. Action Button (`data-applicant-update-status` with `data-action-role="Approver"`)
- Opens the Update Status modal
- Displays dropdown with status choices (e.g., "Selected", "Not Selected")
- Includes "Admin Comments" textarea field
- Saves status to Employee Job list
- Logs action to Application Flow list with role = "Approver"

## Required Code Changes

### Add Event Listener for Approver Evaluation Button

Add this to the `attachCrudEventListeners()` method in `DynamicCrud.tsx`:

```typescript
// Approver Evaluation Button - opens Average Score Details modal (read-only, no revoke)
const approverEvalButtons = Array.from(document.querySelectorAll('.approver-evaluation-btn[data-job-id][data-employee-id]')) as HTMLElement[];
approverEvalButtons.forEach((el) => {
  const handler = (e: Event) => {
    e.preventDefault();
    const jobIdRaw = el.getAttribute('data-job-id');
    const employeeIdRaw = el.getAttribute('data-employee-id');
    const jobId = jobIdRaw ? Number(jobIdRaw) : NaN;
    const employeeId = String(employeeIdRaw || '').trim();
    
    if (!Number.isFinite(jobId) || !employeeId) {
      console.warn('[ApproverEvalBtn] Missing jobId or employeeId');
      return;
    }
    
    // Open the Average Score Details modal (same as Evaluator click on JobApplicants.aspx)
    void this.openAverageScoreDetails(jobId, employeeId);
  };
  el.addEventListener('click', handler);
  this.crudHandlers.set(el, handler);
});
```

### Modify `openAverageScoreDetails` to Hide Revoke Button for Approver Context

Update the `openAverageScoreDetails` method to detect if called from ApproverDetails.aspx and hide the Revoke button:

```typescript
private openAverageScoreDetails = async (jobId: number, employeeId: string): Promise<void> => {
  // ... existing code ...
  
  // Detect if we're on ApproverDetails.aspx
  const currentPath = String(window.location.pathname || '').toLowerCase();
  const isApproverContext = currentPath.indexOf('approverdetails.aspx') >= 0;
  
  // ... existing fetch and enrichment logic ...
  
  // When mapping rows, set CanRevoke to false if in Approver context
  const enrichedRows: IAvgScoreDetailsRow[] = (rows || []).map((r: any) => {
    // ... existing mapping logic ...
    
    const canRevoke = isApproverContext 
      ? false  // Approvers cannot revoke evaluations
      : (isAdmin || (/* existing evaluator check logic */));
    
    return {
      // ... existing fields ...
      CanRevoke: canRevoke,
    };
  });
  
  // ... rest of method ...
};
```

## Status Choices for Approver Role

The Approver role should see specific status choices. Update the `openUpdateStatus` method's role-based filtering:

```typescript
const roleAllowedStatuses: Record<string, string[]> = {
  HiringManager: ['Shortlisted For Interview', 'Not Shortlisted'],
  Evaluator: [],   // empty = show all choices
  Approver: ['Selected', 'Not Selected'],  // Approver-specific choices
};
```

## Testing Checklist

After implementing these changes:

1. **ApproverHome.aspx**:
   - Verify "Applications" link redirects to `ApproverDetails.aspx?JobID=...`
   - Verify applicant count is correct

2. **ApproverDetails.aspx**:
   - Verify all columns display correctly (ID, Name, EmployeeID, AppliedDate, Resume, OtherAttachments, AverageScore, Actions)
   - Verify Resume download link works
   - Verify Other Attachments display and download correctly
   - Verify AverageScore shows correct format (e.g., "45/60")

3. **Evaluation Button**:
   - Only visible if evaluation exists (`__EvaluatedJobId` is present)
   - Opens modal with Employee Name, Evaluator Name, Department, Score
   - Modal shows only "Details" button (no "Revoke" button)
   - "Details" button opens `EvaluationForm.aspx?FormID={evaluatedJobItemId}` in new tab
   - Form displays in read-only mode

4. **Action Button**:
   - Always visible for all applicants
   - Opens modal with dropdown showing "Selected" and "Not Selected"
   - Includes "Admin Comments" textarea
   - Saves status to Employee Job list
   - Logs to Application Flow with role "Approver"
   - Refreshes page after save

5. **Application Flow Logging**:
   - Verify new entry created in Application Flow list
   - Verify Remarks field shows "The Approver has changed the status to {status}"
   - Verify Comments field contains admin comments
   - Verify JobID and EmployeeID are correctly linked

## Build and Deploy

After making code changes:

```bash
cd "DAHC New Design\DAHC-DynamicCRUD"
gulp clean
gulp build
gulp bundle --ship
gulp package-solution --ship
```

Upload the new `.sppkg` to the App Catalog and hard refresh ApproverDetails.aspx (Ctrl+F5).
