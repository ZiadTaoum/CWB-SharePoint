# ApproverDetails.aspx - Complete Implementation Guide

## ✅ Changes Applied

### 1. **ApproverDetails.aspx Enrichment (DynamicCrud.tsx)**
Added enrichment block at line ~4267 that:
- Detects `approverdetails.aspx` page
- Fetches `Evaluated Job` rows for each `Employee Job` row
- Joins on both `EmployeeIDId` (lookup) and `EmployeeID` (employee number)
- Computes `AverageScore` with BC field fallback when `Score` is missing
- Normalizes `FormType` (Physician/Managerial/Professional) for correct max score
- Builds `EvaluationFormUrl` pointing to `EvaluationForm.aspx?FormID={EvaluatedJobId}`
- Sets `__EvaluatedJobId` for each row

### 2. **Event Listeners Already in Place**
- **Evaluation button** (`.approver-evaluation-btn`): Opens Average Score Details modal (read-only, no Revoke)
  - Handler at line ~2240: `openAverageScoreDetailsDirectly(jobId, employeeId)`
- **Action button** (`[data-applicant-update-status]`): Opens status update modal
  - Handler at line ~2127: `openUpdateStatus(itemId, 'Approver', employeeId)`
  - Modal shows only "Selected" and "Not Selected" options (configured at line ~694)

### 3. **Status Choices for Approver**
Already configured at line ~696:
```typescript
const roleAllowedStatuses: Record<string, string[]> = {
  HiringManager: ['Shortlisted For Interview', 'Not Shortlisted'],
  Evaluator: [],
  Approver: ['Selected', 'Not Selected'],
};
```

## 📋 ApproverDetails.aspx Body Template

```html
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
    {{#if EvaluationFormUrl}}
      <button type="button" 
              class="btn btn-sm btn-info approver-evaluation-btn" 
              data-job-id="{{JobIDId}}" 
              data-employee-id="{{EmployeeID}}"
              data-item-id="{{Id}}">
        Evaluation
      </button>
    {{/if}}
    
    <button type="button" 
            class="btn btn-sm btn-primary" 
            data-applicant-update-status
            data-item-id="{{Id}}" 
            data-employee-id="{{EmployeeID}}"
            data-action-role="Approver">
      Action
    </button>
  </div>
</td>
```

## 🔧 Build & Deploy

```powershell
cd "DAHC New Design\DAHC-DynamicCRUD"
gulp clean
gulp build
gulp bundle --ship
gulp package-solution --ship
```

Upload `.sppkg` from `sharepoint/solution/` to App Catalog.

## ✅ Testing Checklist

### On ApproverDetails.aspx?JobID=X

1. **AverageScore Column**
   - [ ] Shows calculated average (e.g., `45.5/60`) when evaluations exist
   - [ ] Shows `0/60` when no evaluations exist
   - [ ] Correct max score based on FormType (Physician=50, Managerial=60, Professional=35)

2. **Evaluation Button**
   - [ ] Only appears when `EvaluationFormUrl` is populated (evaluation exists)
   - [ ] Opens modal showing evaluation details (Employee, Evaluator, Department, Score)
   - [ ] Modal is read-only (no Revoke button for Approver)
   - [ ] Details button in modal opens `EvaluationForm.aspx?FormID=X`

3. **Action Button**
   - [ ] Always visible for all rows
   - [ ] Opens modal with dropdown showing only "Selected" and "Not Selected"
   - [ ] Modal has comment text field
   - [ ] On submit:
     - [ ] Logs to Application Flow list (Status, Comment, UpdatedBy, UpdatedOn)
     - [ ] Updates Employee Job `ApproverStatus` field
     - [ ] Shows success message
     - [ ] Refreshes table

## 🔍 Console Logs to Check

```
[DynamicCRUD] ApproverDetails enrichment running
[DynamicCRUD] Fetching Evaluated Job rows with filter: JobIDId eq X
[DynamicCRUD] Evaluated Job rows fetched: { count: N, ... }
[DynamicCRUD] ApproverDetails enrichment complete
```

## 🐛 Troubleshooting

### AverageScore shows 0/60 but evaluations exist
- Check console for join key mismatch
- Verify `EmployeeID` field type on Employee Job list (text vs lookup)
- Check `EmployeeIDId` is populated on Evaluated Job rows

### Evaluation button doesn't appear
- Check `EvaluationFormUrl` in console: `console.log(items[0].EvaluationFormUrl)`
- Verify `__EvaluatedJobId` is set: `console.log(items[0].__EvaluatedJobId)`
- Ensure Evaluated Job rows exist for that job+employee

### Action button doesn't open modal
- Check `data-applicant-update-status` attribute is present
- Verify `data-action-role="Approver"` is set
- Check console for event listener attachment errors

### Modal shows wrong status options
- Verify `data-action-role="Approver"` on button
- Check `roleAllowedStatuses` config at line ~696 in DynamicCrud.tsx

## 📝 Summary

All code changes are complete:
- ✅ ApproverDetails enrichment added
- ✅ AverageScore calculation with BC fallback
- ✅ EvaluationFormUrl generation
- ✅ Event listeners already in place
- ✅ Approver status choices configured
- ✅ Template ready to use

**Next step**: Build, deploy, and test on ApproverDetails.aspx page.
