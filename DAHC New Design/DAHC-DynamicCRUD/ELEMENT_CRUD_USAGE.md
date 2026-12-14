# Element-Based CRUD Usage Guide

## Overview

Instead of fixed buttons, you can now mark **any HTML element** in your custom header or anywhere in the page to trigger CRUD operations. This gives you complete control over the UI design.

---

## How It Works

When you enable CRUD operations (Create, Edit, Delete, Export) in the property pane, the component automatically finds and attaches click handlers to elements marked with specific classes or data attributes.

---

## Available Classes and Attributes

### 1. Create Operation
**Class:** `element-create`  
**Data Attribute:** `data-crud-action="create"`

**Example:**
```html
<!-- Using class -->
<button class="btn btn-primary element-create">
  + Add Case
</button>

<!-- Using data attribute -->
<div class="custom-button" data-crud-action="create">
  Create New Item
</div>

<!-- In custom header template -->
<div class="header-actions">
  <a href="#" class="element-create">Add New</a>
</div>
```

### 2. Edit Operation
**Class:** `element-edit`  
**Data Attribute:** `data-crud-action="edit"`  
**Required:** Must have `data-item-id` attribute or be inside an element with `data-item-id`

**Example:**
```html
<!-- In table row (item ID is automatically detected from parent tr) -->
<button class="btn element-edit">Edit</button>

<!-- With explicit item ID -->
<button class="btn element-edit" data-item-id="141">Edit</button>

<!-- In custom template -->
<div class="action-buttons">
  <span class="element-edit" data-item-id="{{Id}}">Edit Item</span>
</div>
```

### 3. Delete Operation
**Class:** `element-delete`  
**Data Attribute:** `data-crud-action="delete"`  
**Required:** Must have `data-item-id` attribute or be inside an element with `data-item-id`

**Example:**
```html
<!-- In table row -->
<button class="btn btn-danger element-delete">Delete</button>

<!-- With explicit item ID -->
<div class="delete-icon element-delete" data-item-id="141">
  🗑️
</div>
```

### 4. Export Operation
**Class:** `element-export`  
**Data Attribute:** `data-crud-action="export"`

**Example:**
```html
<!-- Using class -->
<button class="btn btn-outline-primary element-export">
  Export To Excel
</button>

<!-- Using data attribute -->
<a href="#" class="export-link" data-crud-action="export">
  Download CSV
</a>
```

---

## Item ID Detection

For Edit and Delete operations, the component automatically detects the item ID from:

1. **Direct attribute:** `data-item-id="141"`
2. **Parent element:** Looks for `data-item-id` on parent `<tr>` or closest ancestor
3. **Table rows:** All table rows automatically have `data-item-id` set

**Example:**
```html
<!-- Table row automatically has data-item-id -->
<tr data-item-id="141">
  <td>Title 1</td>
  <td>
    <!-- This button will automatically get item ID 141 -->
    <button class="element-edit">Edit</button>
  </td>
</tr>
```

---

## Usage in Custom Header Template

You can use these classes in your custom header HTML:

```html
<div class="custom-header">
  <h1>Manage Cases</h1>
  <div class="header-actions">
    <button class="btn btn-primary element-create">
      + Add Case
    </button>
    <button class="btn btn-outline-primary element-export">
      Export To Excel
    </button>
  </div>
</div>
```

---

## Usage in Table Actions

The built-in table actions already use these classes:

```html
<!-- Edit button in dropdown -->
<button class="dropdown-item element-edit" data-item-id="141">
  Edit
</button>

<!-- Delete button in dropdown -->
<button class="dropdown-item text-danger element-delete" data-item-id="141">
  Delete
</button>
```

---

## Complete Example

```html
<!-- Custom Header Template -->
<div class="page-header">
  <h1>Manage Cases</h1>
  <div class="actions">
    <button class="btn-primary element-create">Add Case</button>
    <button class="btn-secondary element-export">Export</button>
  </div>
</div>

<!-- In your custom template for each item -->
<div class="item-card" data-item-id="141">
  <h3>Title 1</h3>
  <div class="card-actions">
    <button class="btn-sm element-edit">Edit</button>
    <button class="btn-sm element-delete">Delete</button>
  </div>
</div>
```

---

## Important Notes

1. **Enable in Property Pane:** Make sure to enable the corresponding toggle in property pane:
   - Enable Create → `element-create` works
   - Enable Edit → `element-edit` works
   - Enable Delete → `element-delete` works
   - Enable Export → `element-export` works

2. **Event Listeners:** Listeners are automatically attached when:
   - Component mounts
   - Items are loaded/updated
   - Custom header template changes

3. **Multiple Elements:** You can have multiple elements with the same class - all will work

4. **Styling:** You have full control over styling - the component only adds functionality, not styles

5. **Item ID:** For edit/delete, ensure the element has access to the item ID either directly or through a parent element

6. **Tooltips:** When hovering over item titles (links) in the table, a tooltip will automatically show the item's Description field, preserving rich-text formatting such as lists and images. Tooltip HTML is restricted to a safe set of formatting tags, and image/link URLs must use HTTP or HTTPS.

7. **Title length:** The standard SharePoint `Title` field in create and edit forms is limited to 255 characters to match SharePoint's field limit.

8. **Pagination:** Use the "Show X entries" dropdown above the table to control how many items are displayed per page (10, 25, 50, 100, or All).

---

## Troubleshooting

**Element not triggering action:**
- Check if the CRUD operation is enabled in property pane
- Verify the class name is exactly `element-create`, `element-edit`, etc.
- For edit/delete, ensure `data-item-id` is available
- Check browser console for errors

**Item ID not found:**
- Add `data-item-id` attribute directly to the element
- Or ensure parent element (like `<tr>`) has `data-item-id`
- Table rows automatically have `data-item-id` set
