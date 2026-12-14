# Case Comments Setup Guide

This guide explains how to set up the Case Comments section using `DahcNetwaysDynamicListing` web part.

## Files

1. **`case-details-comments-item-template.html`** - HTML template for a single comment item
2. **`case-details-comments-row-template.html`** - Row template that wraps all comments
3. **`case-details-styles.css`** - CSS styles for the comments section

## Setup Instructions

### Step 1: Configure DahcNetwaysDynamicListing Web Part

1. Add the `DahcNetwaysDynamicListing` web part to your page
2. Configure the following properties:

#### Basic Settings
- **Lists**: Select your comments list (e.g., "Case Comments")
- **Enable Single List**: Set to `true`
- **Items to Display**: Set to `0` (to show all comments) or a specific number

#### Template Settings
- **HTML Template**: Copy and paste the contents of `case-details-comments-item-template.html`
- **Row Template**: Copy and paste the contents of `case-details-comments-row-template.html`

#### Field Mapping
Ensure your comments list has the following fields:
- `CommentBy` - Person or Group field (or Single line of text)
- `CommentTime` - Date and Time field
- `CommentBody` - Multiple lines of text (or Rich text)

#### Date Format
- **Date Format**: Set to `dd-MMM-yyyy` or `dd-MON-YYYY` to match the template

### Step 2: Add Custom CSS

1. In the web part properties, find the **Custom CSS** field
2. Copy and paste the relevant CSS from `case-details-styles.css`:
   - `.case-section.case-comments` styles
   - `.case-comments-list` styles
   - `.case-comment-item` styles
   - `.case-comment-avatar` styles
   - `.case-comment-timeline` styles
   - `.case-comment-content` styles
   - `.case-comment-header` styles
   - `.case-comment-author` styles
   - `.case-comment-date` styles
   - `.case-comment-body` styles
   - `.case-comment-delete` styles

### Step 3: Template Field Placeholders

The item template uses these placeholders:
- `{{CommentBy}}` - Comment author name
- `{{CommentTime_date}}` - Comment date (formatted)
- `{{CommentBody}}` - Comment text content

**Note**: The `DahcNetwaysDynamicListing` component automatically handles date formatting. Use `{{CommentTime_date}}` for the date portion.

### Step 4: Avatar Initials

The avatar initials are automatically extracted from the `CommentBy` field:
- If the name has 2+ words: Takes first letter of first word + first letter of last word
- If the name has 1 word: Takes first 2 characters
- The script runs automatically after items are rendered

## Template Structure

### Item Template (htmlTemplate)
Each comment item structure:
```html
<div class="case-comment-item">
  <div class="case-comment-left">
    <!-- Avatar circle with initials -->
    <!-- Timeline line SVG -->
  </div>
  <div class="case-comment-content">
    <!-- Author, date, delete button -->
    <!-- Comment body text -->
  </div>
</div>
```

### Row Template (rowTemplate)
Wraps all comments:
```html
<div class="case-comments-container">
  <div class="case-section case-comments">
    <h2>Case Comments</h2>
    <div class="case-comments-list">
      {{items}} <!-- All comment items inserted here -->
    </div>
  </div>
</div>
```

## Styling

The comments section uses the same styling as the rest of the case details:
- Section border: `1px solid #E5EBF0`
- Border radius: `16px`
- Title: `#002F70`, `font-weight: 700`, `font-size: 20px`
- Avatar: `#32AFFC` background, white text
- Timeline line: `#E5EBF0` color
- Comment box: `#F8F9FB` background
- Author: `#002F70`, `font-weight: 500`, `font-size: 16px`
- Date: `#8099B2`, `font-weight: 400`, `font-size: 16px`
- Body: `#002F70`, `font-weight: 400`, `font-size: 14px`

## Troubleshooting

### Avatars not showing initials
- Check that `CommentBy` field contains text values
- Verify the script in `rowTemplate` is executing
- Check browser console for JavaScript errors

### Comments not displaying
- Verify list name matches in web part configuration
- Check that field names match template placeholders
- Ensure `Enable Single List` is set to `true`

### Date format issues
- Set **Date Format** property to match your template
- Use `{{CommentTime_date}}` for date portion
- Check that `CommentTime` field is a Date/Time field type

