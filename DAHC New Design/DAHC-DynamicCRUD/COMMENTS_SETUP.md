# Case Comments Setup Guide

This guide explains how to set up the comments functionality for the Case Details page.

## Comments List Structure

Your comments list should have the following fields:

### Required Fields

1. **CaseId** (Number)
   - Type: Number
   - Description: Links to the Case ID from the main Cases list
   - Required: Yes

2. **CommentBody** (Multiple lines of text)
   - Type: Multiple lines of text
   - Description: The actual comment text
   - Required: Yes

3. **CommentBy** (Single line of text)
   - Type: Single line of text
   - Description: Email or name of the person who made the comment
   - Required: Yes

4. **CommentTime** (Date and Time)
   - Type: Date and Time
   - Description: When the comment was created
   - Required: Yes
   - Default: Current date/time

5. **UserDisplayName** (Single line of text)
   - Type: Single line of text
   - Description: Display name of the commenter
   - Required: No (but recommended)

### Optional Fields

- **Author** (Person) - Can be used instead of CommentBy/UserDisplayName
- **Modified** (Date and Time) - Last modified date
- **Editor** (Person) - Last person who modified

## Template Configuration

In the case details template, update the comments container:

```html
<div id="case-comments-container-{{Id}}" 
     data-comments-list="YourCommentsListName" 
     data-case-id="{{Id}}">
  <!-- Comments will be loaded here -->
</div>
```

**Important:** Replace `YourCommentsListName` with your actual comments list name.

## How It Works

1. When the page loads, the script automatically:
   - Gets the Case ID from the template (`{{Id}}`)
   - Fetches all comments where `CaseId` equals the current case ID
   - Displays them in chronological order (newest first)

2. Comments are displayed with:
   - Avatar (first letter of author name)
   - Author name
   - Date
   - Comment text
   - Delete button (if user has permissions)

3. Delete functionality:
   - Users can delete comments (requires SharePoint permissions)
   - Confirmation dialog before deletion
   - Page automatically refreshes comments after deletion

## Alternative: Using Social Component

If you prefer to use the built-in social component (which uses "News Likes And Comments" list), you can replace the comments section with:

```html
<div class="case-section case-comments">
  <h2 class="case-section-title">Case Comments</h2>
  <div id="case-comments-container">
    {{socialComponent}}
  </div>
</div>
```

Then enable comments in the GenericItemsDetails web part property pane.

**Note:** The social component requires a specific list structure ("News Likes And Comments") and may need additional configuration.

## Troubleshooting

### Comments not loading?
1. Check that the `data-comments-list` attribute matches your list name exactly
2. Verify the CaseId field exists and contains the correct case ID
3. Check browser console for errors
4. Ensure the list is accessible from the English site

### Comments not displaying?
1. Verify the list has items with matching CaseId
2. Check that field names match exactly (CaseId, CommentBody, CommentBy, CommentTime, UserDisplayName)
3. Check browser console for API errors

### Delete not working?
1. Verify user has delete permissions on the comments list
2. Check browser console for errors
3. Ensure the list name in the template matches exactly

