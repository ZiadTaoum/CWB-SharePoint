# EvaluationDetails.aspx Fixes

## 1. Fix Actions Column Template (on the page)

### Problem
The Actions column is showing both the button AND "No Evaluation" text at the same time.

### Solution
In your **EvaluationDetails.aspx** page (or wherever you have the DynamicCRUD webpart configured), find the Actions column template and replace it with this exact code:

```html
<td>
  {{#if EvaluationFormUrl}}
    <a class="btn btn-sm btn-primary" href="{{EvaluationFormUrl}}" target="_self">Actions</a>
  {{else}}
    <span class="text-muted">No Evaluation</span>
  {{/if}}
</td>
```

### What this does
- If `EvaluationFormUrl` exists (applicant has an evaluation), show the Actions button
- Otherwise, show "No Evaluation" text
- **Never shows both at the same time**

---

## 2. Add Revoke and Details Buttons to Modal Popup

### Implementation Plan

The modal popup (Details view) needs two new buttons:

1. **Details Button** (always visible)
   - Opens `EvaluationForm.aspx?FormID={EvalItemId}` in read-only mode
   - Shows the submitted evaluation form

2. **Revoke Button** (conditional visibility)
   - Only visible if:
     - Current user is **Site Admin**, OR
     - Current user is the **evaluator who created the record** (Author/Created By)
   - When clicked:
     - Confirms with user
     - Deletes the Evaluated Job record
     - Refreshes the Employee Job list
     - Closes the modal

### Where to Add This Code

You need to modify the **Details/View modal template** for Employee Job items. This is typically configured in the DynamicCRUD webpart properties under "View Template" or "Details Template".

### Template Code

Add this section to your Employee Job details modal template (usually near the bottom, before the close button):

```html
<!-- Evaluation Actions Section (only show if evaluation exists) -->
{{#if EvaluationFormUrl}}
<div class="evaluation-actions-section" style="margin-top: 20px; padding-top: 20px; border-top: 1px solid #ddd;">
  <h5>Evaluation Actions</h5>
  <div class="btn-group" role="group">
    <!-- Details Button (always visible if evaluation exists) -->
    <a href="{{EvaluationFormUrl}}" 
       target="_blank" 
       class="btn btn-primary">
      <i class="fas fa-file-alt"></i> View Evaluation Details
    </a>
    
    <!-- Revoke Button (conditionally visible) -->
    <button type="button" 
            class="btn btn-danger revoke-evaluation-btn" 
            data-eval-id="{{__EvaluatedJobId}}"
            data-employee-job-id="{{Id}}"
            style="display: none;">
      <i class="fas fa-times-circle"></i> Revoke Evaluation
    </button>
  </div>
</div>
{{/if}}
```

### JavaScript Code (Add to Page or Custom Script)

Add this JavaScript to handle the Revoke button logic. You can add it to:
- A Script Editor webpart on the page
- Custom JavaScript file loaded on the page
- Or inline in the page

```javascript
(function() {
  'use strict';
  
  // Wait for modal to open and check permissions
  document.addEventListener('DOMContentLoaded', function() {
    // Use MutationObserver to detect when modal opens
    const observer = new MutationObserver(function(mutations) {
      mutations.forEach(function(mutation) {
        mutation.addedNodes.forEach(function(node) {
          if (node.nodeType === 1 && node.classList && node.classList.contains('modal')) {
            initializeEvaluationActions(node);
          }
        });
      });
    });
    
    observer.observe(document.body, { childList: true, subtree: true });
  });
  
  async function initializeEvaluationActions(modal) {
    const revokeBtn = modal.querySelector('.revoke-evaluation-btn');
    if (!revokeBtn) return;
    
    const evalId = revokeBtn.getAttribute('data-eval-id');
    if (!evalId) return;
    
    try {
      // Check if user can revoke
      const canRevoke = await checkRevokePermission(evalId);
      if (canRevoke) {
        revokeBtn.style.display = 'inline-block';
        revokeBtn.addEventListener('click', handleRevoke);
      }
    } catch (error) {
      console.error('[EvaluationDetails] Error checking revoke permission:', error);
    }
  }
  
  async function checkRevokePermission(evalId) {
    try {
      // Get current user
      const currentUserResponse = await fetch(
        `${_spPageContextInfo.webAbsoluteUrl}/_api/web/currentuser`,
        {
          headers: { 'Accept': 'application/json;odata=verbose' }
        }
      );
      const currentUserData = await currentUserResponse.json();
      const currentUserId = currentUserData.d.Id;
      const isSiteAdmin = currentUserData.d.IsSiteAdmin;
      
      // If site admin, allow revoke
      if (isSiteAdmin) {
        console.log('[EvaluationDetails] User is site admin - revoke allowed');
        return true;
      }
      
      // Get Evaluated Job record to check author
      const evalRecordResponse = await fetch(
        `${_spPageContextInfo.webAbsoluteUrl}/_api/web/lists/getbytitle('Evaluated Job')/items(${evalId})?$select=Id,AuthorId`,
        {
          headers: { 'Accept': 'application/json;odata=verbose' }
        }
      );
      const evalRecordData = await evalRecordResponse.json();
      const authorId = evalRecordData.d.AuthorId;
      
      // Check if current user is the author
      const isAuthor = currentUserId === authorId;
      console.log('[EvaluationDetails] Revoke permission check:', {
        currentUserId,
        authorId,
        isAuthor,
        isSiteAdmin
      });
      
      return isAuthor;
    } catch (error) {
      console.error('[EvaluationDetails] Error checking permissions:', error);
      return false;
    }
  }
  
  async function handleRevoke(event) {
    const btn = event.currentTarget;
    const evalId = btn.getAttribute('data-eval-id');
    const employeeJobId = btn.getAttribute('data-employee-job-id');
    
    // Confirm with user
    if (!confirm('Are you sure you want to revoke this evaluation? This action cannot be undone.')) {
      return;
    }
    
    btn.disabled = true;
    btn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Revoking...';
    
    try {
      // Get form digest for POST request
      const digestResponse = await fetch(
        `${_spPageContextInfo.webAbsoluteUrl}/_api/contextinfo`,
        {
          method: 'POST',
          headers: { 'Accept': 'application/json;odata=verbose' }
        }
      );
      const digestData = await digestResponse.json();
      const formDigest = digestData.d.GetContextWebInformation.FormDigestValue;
      
      // Delete the Evaluated Job record
      const deleteResponse = await fetch(
        `${_spPageContextInfo.webAbsoluteUrl}/_api/web/lists/getbytitle('Evaluated Job')/items(${evalId})`,
        {
          method: 'POST',
          headers: {
            'Accept': 'application/json;odata=verbose',
            'X-RequestDigest': formDigest,
            'IF-MATCH': '*',
            'X-HTTP-Method': 'DELETE'
          }
        }
      );
      
      if (deleteResponse.ok) {
        alert('Evaluation revoked successfully.');
        
        // Close modal
        const modal = btn.closest('.modal');
        if (modal) {
          const closeBtn = modal.querySelector('[data-dismiss="modal"]');
          if (closeBtn) closeBtn.click();
        }
        
        // Refresh the page to update the list
        window.location.reload();
      } else {
        throw new Error('Failed to delete evaluation record');
      }
    } catch (error) {
      console.error('[EvaluationDetails] Error revoking evaluation:', error);
      alert('Failed to revoke evaluation. Please try again or contact support.');
      btn.disabled = false;
      btn.innerHTML = '<i class="fas fa-times-circle"></i> Revoke Evaluation';
    }
  }
})();
```

---

## 3. Pass Evaluated Job ID to Modal

For the Revoke button to work, we need to pass the **Evaluated Job record ID** to the modal template.

### Update DynamicCrud.tsx Enrichment

Add this field to the enriched Employee Job items (around line 4244):

```typescript
return {
  ...r,
  AverageScore: avgScore === null ? `0/${maxScore}` : `${Math.round(avgScore * 100) / 100}/${maxScore}`,
  EvaluationFormUrl: evaluationFormUrl,
  EvaluatorStatus: evaluatorStatus,
  __EvaluatedJobId: evals.length > 0 ? evals[0].Id : null  // ADD THIS LINE
};
```

This ensures the modal template has access to `{{__EvaluatedJobId}}` for the Revoke button.

---

## Testing Checklist

### Actions Column Template
- [ ] Only "No Evaluation" shows when no evaluation exists
- [ ] Only Actions button shows when evaluation exists
- [ ] Never shows both at the same time

### Details Button
- [ ] Visible in modal when evaluation exists
- [ ] Opens EvaluationForm.aspx with correct FormID
- [ ] Shows read-only evaluation form

### Revoke Button
- [ ] Hidden by default
- [ ] Visible only for site admins
- [ ] Visible only for the evaluator who created the record
- [ ] Confirms before deleting
- [ ] Successfully deletes Evaluated Job record
- [ ] Refreshes page after deletion
- [ ] Updates Employee Job row to show "No Evaluation" after revoke

---

## Summary

1. **Fix Actions column**: Use `{{#if}}...{{else}}...{{/if}}` pattern
2. **Add modal buttons**: Details (always) + Revoke (conditional)
3. **Add JavaScript**: Permission checks and delete logic
4. **Update enrichment**: Pass `__EvaluatedJobId` to modal
5. **Test thoroughly**: Verify all scenarios work correctly
