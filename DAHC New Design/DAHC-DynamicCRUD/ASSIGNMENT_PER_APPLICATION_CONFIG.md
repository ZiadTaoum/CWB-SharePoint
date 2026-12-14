# Assignment Per-Application Configuration Guide

This document explains how to configure the DynamicCRUD web part for the three role-based home pages to implement **per-application assignment filtering**.

## Overview

Previously, evaluators/approvers/hiring managers were assigned at the **Vacancy** level, meaning they saw all applications for jobs they were assigned to. Now, assignments are at the **Employee Job** (application) level, so each user only sees the specific applications assigned to them.

## Architecture

- **Approvers**: Stored in `Approver` lookup field on `Employee Job` list → points to `Approvers` list
- **Hiring Managers**: Stored in `HiringManager` lookup field on `Employee Job` list → points to `Hiring Managers` list
- **Evaluators**: Stored in separate `Evaluated Job` list with `EvaluatorID` lookup → points to `Evaluators` list

## Configuration for Each Page

### 1. EvaluationHome.aspx

**Special handling**: Evaluators are tracked in the `Evaluated Job` list (not directly on Employee Job items).

**DynamicCRUD Web Part Settings:**
- **Items List**: `Employee Job`
- **Filter: Lookup List**: `Evaluators`
- **Filter: Lookup List Email Field**: `Email` (or whatever field stores evaluator email)
- **Filter: Lookup List Active Field**: `Active` (optional, if you want to filter only active evaluators)
- **Filter: Items Lookup Field**: *(Leave empty - special logic handles this)*

**How it works:**
1. System finds current user's ID in `Evaluators` list by email
2. Queries `Evaluated Job` list for all records where `EvaluatorIDId` matches that ID
3. Extracts the `EmployeeJobIDId` values from those records
4. Filters `Employee Job` list to show only those application IDs

### 2. ApproverHome.aspx

**Standard lookup filtering**: Approvers are stored directly on Employee Job items.

**DynamicCRUD Web Part Settings:**
- **Items List**: `Employee Job`
- **Filter: Items Lookup Field**: `Approver`
- **Filter: Lookup List**: `Approvers`
- **Filter: Lookup List Email Field**: `Email` (or whatever field stores approver email)
- **Filter: Lookup List Active Field**: `Active` (optional)

**How it works:**
1. System finds current user's ID in `Approvers` list by email
2. Filters `Employee Job` where `ApproverId eq <user's ID>`
3. User sees only applications where they are the assigned approver

### 3. HiringManagerHome.aspx

**Standard lookup filtering**: Hiring Managers are stored directly on Employee Job items.

**DynamicCRUD Web Part Settings:**
- **Items List**: `Employee Job`
- **Filter: Items Lookup Field**: `HiringManager`
- **Filter: Lookup List**: `Hiring Managers`
- **Filter: Lookup List Email Field**: `Email` (or whatever field stores hiring manager email)
- **Filter: Lookup List Active Field**: `Active` (optional)

**How it works:**
1. System finds current user's ID in `Hiring Managers` list by email
2. Filters `Employee Job` where `HiringManagerId eq <user's ID>`
3. User sees only applications where they are the assigned hiring manager

## Implementation Notes

### Code Changes Made

**File**: `DAHC New Design/DAHC-DynamicCRUD/src/webparts/dynamicCrud/components/DynamicCrud.tsx`

Added special filtering logic at line ~3694 that detects `EvaluationHome.aspx` and applies custom filtering via the `Evaluated Job` list. For ApproverHome and HiringManagerHome, the existing current user lookup filter logic (lines 3629-3692) handles the filtering automatically.

### Field Name Variations

The code handles common field name variations:
- `ApproverId` / `ApproverID`
- `HiringManagerId` / `HiringManagerID`
- `EvaluatorId` / `EvaluatorID`

### Active Field (Optional)

If your `Evaluators`, `Approvers`, or `Hiring Managers` lists have an `Active` (Yes/No) field to mark inactive users, configure the **Filter: Lookup List Active Field** setting. This ensures only active users can see their assignments.

### Security

If a user is not found in the respective lookup list (Evaluators/Approvers/Hiring Managers), the filter will show **no items** (`Id eq -1`). This prevents unauthorized access to applications.

## Testing Checklist

After deployment, verify:

1. **EvaluationHome.aspx**:
   - [ ] Evaluator sees only applications assigned to them in `Evaluated Job` list
   - [ ] Evaluator does NOT see applications assigned to other evaluators
   - [ ] Non-evaluator sees no applications

2. **ApproverHome.aspx**:
   - [ ] Approver sees only applications where they are the `Approver` lookup value
   - [ ] Approver does NOT see applications assigned to other approvers
   - [ ] Non-approver sees no applications

3. **HiringManagerHome.aspx**:
   - [ ] Hiring Manager sees only applications where they are the `HiringManager` lookup value
   - [ ] Hiring Manager does NOT see applications assigned to other hiring managers
   - [ ] Non-hiring-manager sees no applications

## Troubleshooting

### User sees no applications (but should)

1. Check browser console for `[DynamicCRUD]` log messages
2. Verify user's email exists in the respective lookup list (Evaluators/Approvers/Hiring Managers)
3. For evaluators: verify `Evaluated Job` list has records with correct `EvaluatorIDId` and `EmployeeJobIDId` values
4. For approvers/hiring managers: verify `Employee Job` items have the correct lookup field values

### User sees all applications (should see filtered)

1. Verify web part configuration settings are correct
2. Check that the lookup field names match exactly (case-sensitive)
3. Ensure the page URL contains the correct page name (e.g., `EvaluationHome.aspx`)

### Console Errors

Check for these specific error messages:
- `Current user lookup filter failed` - Issue resolving user ID from lookup list
- `Evaluator filter for EvaluationHome failed` - Issue querying Evaluated Job list
- `Current user not found in [List] list` - User email not in lookup list

## Migration from Vacancy-Level Assignments

If you previously had assignments on the `Vacancies` list:

1. **No automatic migration** - assignments must be manually set on Employee Job items
2. Consider creating a Power Automate flow or script to copy assignments from Vacancies to Employee Job items
3. Old Vacancies assignments are ignored by this new logic

## Related Files

- `DynamicCrud.tsx` (lines 3629-3771): Filtering logic
- `DynamicCrudWebPart.ts` (lines 80-84, 172-175): Property definitions
- `IDynamicCrudProps.ts` (lines 95-98): TypeScript interface
