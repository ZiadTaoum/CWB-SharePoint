# Case Details - Three Web Parts Setup Guide

This guide explains how to set up the Case Details page using three separate GenericItemsDetails web parts.

## Overview

The Case Details page is split into three web parts:

1. **Main Web Part**: Case Overview, Attachments, and Status (three columns in one row)
2. **Comments Web Part**: Case Comments
3. **Patient Info Web Part**: Patient Information and References (stacked vertically)

---

## Web Part 1: Main Case Details

**Template File**: `case-details-main-template.html`

### Configuration

1. **List Title**: Your Cases list name (e.g., "Cases")
2. **ID Parameter Name**: `CustomID` (or your case ID parameter)
3. **Fallback Parameter Names**: `ID,Id,ItemID,itemId`
4. **List Select**: 
   ```
   Id,Title,CaseNumber,Status,Description,Types,BusinessFeedback,TechnicalFeedback,FinalDecision,ReceivedOn,ClosedOn,BeReadyBy,PortalDueDate,Photos
   ```
5. **List Expand**: `Photos` (if Photos is a lookup/image field)
6. **Details Template**: Copy content from `case-details-main-template.html`
7. **Custom CSS**: Copy content from `case-details-styles.css`

### Layout
- **Left Column**: Case Overview with collapsible sections (Type, Business Feedback, Technical Feedback, Final Decision)
- **Middle Column**: Case Attachments
- **Right Column**: Case Status & Dates

---

## Web Part 2: Case Comments

**Template File**: `case-details-comments-template.html`

### Configuration

1. **List Title**: Your Comments list name (e.g., "CaseComments")
2. **ID Parameter Name**: `CustomID` (should match the case ID from URL)
3. **Fallback Parameter Names**: `ID,Id,ItemID,itemId`
4. **List Select**: 
   ```
   Id,CaseId,CommentBody,CommentBy,CommentTime,UserDisplayName
   ```
5. **Details Template**: Copy content from `case-details-comments-template.html`
6. **Custom CSS**: Use the same CSS from `case-details-styles.css` (or create a minimal version)

### Notes
- This web part should filter comments by `CaseId` matching the current case
- You may need to use a filter in the template or configure the web part to filter by CaseId
- The template is a simple container - customize it based on your comments list structure

---

## Web Part 3: Patient Information & References

**Template File**: `case-details-patient-template.html`

### Configuration

1. **List Title**: Your Cases list name (same as Web Part 1)
2. **ID Parameter Name**: `CustomID` (should match the case ID from URL)
3. **Fallback Parameter Names**: `ID,Id,ItemID,itemId`
4. **List Select**: 
   ```
   Id,CaseNumber,PatientName,PatientContactNumber,PatientEmail,IvantiTicketID
   ```
5. **Details Template**: Copy content from `case-details-patient-template.html`
6. **Custom CSS**: Use the same CSS from `case-details-styles.css`

### Layout
- **Top Section**: Patient Information (Name, Contact Number, Email)
- **Bottom Section**: References (IVANTI Ticket ID, Case Number)

---

## Page Setup Instructions

1. **Create/Edit the Case Details Page**
   - Go to your Case Details page
   - Edit the page

2. **Add Web Part 1 (Main)**
   - Add GenericItemsDetails web part
   - Configure as described above
   - Place at the top of the page

3. **Add Web Part 2 (Comments)**
   - Add another GenericItemsDetails web part
   - Configure as described above
   - Place below Web Part 1

4. **Add Web Part 3 (Patient Info)**
   - Add another GenericItemsDetails web part
   - Configure as described above
   - Place below Web Part 2

5. **Apply CSS**
   - You can add the CSS to each web part's "Custom CSS" field
   - Or add it once to the page's custom CSS section (if available)
   - The CSS is shared across all three web parts

---

## CSS Notes

- The CSS file (`case-details-styles.css`) contains all styles needed for all three web parts
- Each web part can use the same CSS file
- The CSS uses specific class names that match the templates
- Responsive design is included - the three-column layout becomes single column on mobile

---

## Field Mapping Reference

### Main Web Part Fields
- `Title` - Case title
- `CaseNumber` or `Id` - Case ID
- `Status` - Case status
- `Description` - Case description
- `Types` - Case type
- `BusinessFeedback` - Business feedback
- `TechnicalFeedback` - Technical feedback
- `FinalDecision` - Final decision notes
- `ReceivedOn` - Date received
- `ClosedOn` - Date closed
- `BeReadyBy` - Be ready by date
- `PortalDueDate` - Portal due date
- `Photos` - Case attachments/photos

### Comments Web Part Fields
- `CaseId` - Links to the case
- `CommentBody` - The comment text
- `CommentBy` - Commenter email/name
- `CommentTime` - When commented
- `UserDisplayName` - Display name

### Patient Info Web Part Fields
- `PatientName` - Patient name
- `PatientContactNumber` - Contact number
- `PatientEmail` - Email address
- `IvantiTicketID` - IVANTI ticket reference
- `CaseNumber` or `Id` - Case number

---

## Troubleshooting

### Three columns not displaying correctly?
- Check that all three web parts are on the same page
- Verify the CSS is applied (check browser console for errors)
- Ensure the grid layout CSS is included

### Comments not showing?
- Verify the Comments list name matches
- Check that CaseId field exists and matches the case ID
- Verify the filter is working correctly

### Patient info not displaying?
- Ensure you're using the same list as the main web part
- Verify the field names match exactly
- Check that the ID parameter is the same across all web parts

---

## Alternative: Single Web Part

If you prefer to use a single web part instead of three, you can use the original `case-details-template.html` which combines everything into one template.

