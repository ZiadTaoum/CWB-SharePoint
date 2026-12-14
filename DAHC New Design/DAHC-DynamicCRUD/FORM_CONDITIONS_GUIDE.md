# Form Conditions Guide

## Overview

Form conditions allow you to dynamically control field behavior in create and edit forms based on other field values. This enables conditional field visibility, requirements, validation, and more.

---

## Available Actions

### 1. Disable Field Until Condition
**Syntax:** `FieldName disabled until OtherField=Value`

**Example:**
```
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
```

**Behavior:** The field is disabled (grayed out and non-editable) until the condition is met.

---

### 2. Make Field Required Conditionally
**Syntax:** `FieldName required when OtherField=Value`

**Example:**
```
ClosedOn required when Status=Closed
```

**Behavior:** The field becomes required only when the condition is met. When the condition is not met, the field is optional.

> **Important:** Keep the field as **optional** in SharePoint list settings. The form condition will handle making it required dynamically.

---

### 3. Show/Hide Field Conditionally
**Syntax:** 
- `FieldName show when OtherField=Value` - Show field when condition is met
- `FieldName hide when OtherField=Value` - Hide field when condition is met

**Example:**
```
ClosedOn show when Status=Closed
```

**Behavior:** The field (and its label) is shown or hidden based on the condition.

---

### 4. Date Comparison Validation
**Syntax:** `FieldName > OtherField` or `FieldName < OtherField`

**Example:**
```
BeReadyBy > ReceivedOn
```

**Behavior:** Validates that one date field is greater than or less than another date field. Shows validation error if condition is not met.

---

### 5. Limit Date to Today and Earlier
**Syntax:** `FieldName maxDate today`

**Example:**
```
ReceivedOn maxDate today
```

**Behavior:** Limits the date field to today or earlier dates. Users cannot select future dates. The date picker will prevent future date selection and show a validation error if a future date is entered.

---

## Complete Example

Here's a complete example for a Case management form:

```
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
ReceivedOn maxDate today
ImplementationStatus disabled until Decision=Approved
BeReadyBy disabled until Decision=Approved
BeReadyBy > ReceivedOn
```

**What this does:**
1. Shows and makes `ClosedOn` required only when `Status` equals "Closed"
2. Limits `ReceivedOn` to today or earlier (no future dates)
3. Disables `ImplementationStatus` until `Decision` equals "Approved"
4. Disables `BeReadyBy` until `Decision` equals "Approved"
5. Validates that `BeReadyBy` must be greater than `ReceivedOn`

---

## Usage

### In Property Pane

1. Go to web part property pane
2. Find **"Create Form Conditions"** or **"Edit Form Conditions"**
3. Enter one condition per line
4. Save the web part

### Where to Use

- **Create Form Conditions:** Apply to the create form (when adding new items)
- **Edit Form Conditions:** Apply to the edit form (when editing existing items)

You can use different conditions for create and edit forms if needed.

---

## Field Name Matching

Field names are matched case-insensitively. The system will find fields even if the case doesn't match exactly.

**Example:**
- Condition: `closedon show when status=Closed`
- Will match fields named: `ClosedOn`, `closedon`, `CLOSEDON`, etc.

---

## Best Practices

1. **Keep Fields Optional in SharePoint:** For conditionally required fields, keep them optional in SharePoint list settings. The form condition will handle the requirement dynamically.

2. **Test Conditions:** After setting up conditions, test them thoroughly:
   - Test when condition is met
   - Test when condition is not met
   - Test edge cases (empty values, etc.)

3. **Use Clear Field Names:** Use clear, consistent field names to avoid confusion.

4. **One Condition Per Line:** Each condition must be on its own line.

5. **Date Fields:** For date comparisons, ensure both fields are date type fields in your form template.

---

## Troubleshooting

### Field Not Showing/Hiding
- Check that the field name matches exactly (case-insensitive)
- Verify the condition syntax is correct
- Check browser console for errors

### Required Field Not Working
- Ensure the field is optional in SharePoint list settings
- Verify the condition syntax: `FieldName required when OtherField=Value`
- Check that the condition is being met (the other field has the expected value)

### Date Validation Not Working
- Ensure both fields are date type (`type="date"`) in your form template
- Check that field names match exactly
- Verify the comparison operator (`>` or `<`) is correct

### Date Max Validation Not Working
- Ensure the field is a date type (`type="date"`) in your form template
- Check the syntax: `FieldName maxDate today` (exactly as shown)

---

## Advanced Examples

### Multiple Conditions on Same Field
You can apply multiple conditions to the same field:

```
ClosedOn show when Status=Closed
ClosedOn required when Status=Closed
```

### Complex Workflow
```
Step1 disabled until Status=New
Step2 disabled until Step1=Completed
Step2 required when Step1=Completed
Step3 disabled until Step2=Completed
Step3 required when Step2=Completed
```

---

## Notes

- Conditions are evaluated in real-time as users interact with the form
- All conditions are re-evaluated when any watched field changes
- Validation errors are shown immediately when conditions are not met
- Hidden fields are not submitted with the form (they're completely hidden from the DOM)

