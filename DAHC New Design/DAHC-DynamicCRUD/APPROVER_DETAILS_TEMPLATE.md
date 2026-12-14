# ApproverDetails.aspx Template

## Body Template (Table Row)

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
      <a class="btn btn-sm btn-info" href="{{EvaluationFormUrl}}" target="_self">Evaluation</a>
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

## Button Behavior

### Evaluation Button
- Only shows if `EvaluationFormUrl` is populated (i.e., evaluation exists)
- Opens Average Score Details modal (read-only, no Revoke button)
- Uses existing `.approver-evaluation-btn` event listener

### Action Button
- Always visible
- Opens modal with:
  - Dropdown: "Selected" or "Not Selected"
  - Comment text field
- On submit:
  - Logs to Application Flow list
  - Updates Employee Job `ApproverStatus` field

## Event Listeners

Both buttons already have event listeners in DynamicCrud.tsx:
- `.approver-evaluation-btn` → opens `openAverageScoreDetailsDirectly(jobId, employeeId)`
- `.approver-action-btn` → opens update status modal (uses existing `data-applicant-update-status` handler)

## Testing

1. Deploy DynamicCRUD webpart
2. Navigate to ApproverDetails.aspx?JobID=X
3. Verify:
   - AverageScore displays correctly
   - Evaluation button shows only when evaluation exists
   - Action button always shows
   - Evaluation button opens modal with evaluation details
   - Action button opens modal with Selected/Not Selected dropdown
