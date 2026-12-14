# DynamicCRUD - Form Only (Inline) Reference

## Property Pane (Form Only Mode)

- **Form Only Mode (Hide Table)**: ON
- **Source List (Read)**: set to the list that contains the item you want to prefill from.
- **Form Template**: HTML that will be rendered inline (always visible).
- **Form Conditions**: same syntax as existing conditions.
- **Document Library Name / Attachments Field Name / Case Attachments Lookup Field**: used by the existing upload logic.
- **Custom JS**: optional; used to provide custom multi-list write logic.

## URL Parameters (prefill)

The inline form prefill tries these URL params (first numeric one wins):

- `ID`
- `id`
- `ItemID`
- `itemId`
- `JobId`
- `jobId`

The value is currently treated as the SharePoint **Item ID** (used with `items.getById(id)`).

## Field naming conventions

### Basic binding

- If your list has a field named `FullName`, bind it like:

```html
<input class="form-control" name="FullName" />
```

On submit, it will be included in the payload.

### Readonly prefill

- To prefill and lock a field from the Source List item:

```html
<input class="form-control" name="FullName-readonly" />
```

Behavior:
- The engine will read `FullName` from the source item.
- It sets the input value.
- It sets `readOnly=true` for `input`/`textarea` and `disabled=true` for `select`.

### Do not submit marker

Use one of the following:

1) Attribute marker:
```html
<input class="form-control" name="DebugValue" data-skip-submit="true" />
```

2) Name suffix marker:
```html
<input class="form-control" name="DebugValue-nosubmit" />
```

or

```html
<input class="form-control" name="DebugValue-skip" />
```

Behavior:
- Field stays visible.
- Field is excluded from submission payload.

## Example: Simple inline form

```html
<div class="container">
  <div class="row">
    <div class="col-12 col-md-6 mb-3">
      <label class="form-label">Full Name</label>
      <input class="form-control" name="FullName" placeholder="Type your name" />
    </div>

    <div class="col-12 col-md-6 mb-3">
      <label class="form-label">Job Title (from source list)</label>
      <input class="form-control" name="JobTitle-readonly" />
    </div>

    <div class="col-12 mb-3">
      <label class="form-label">Notes (not submitted)</label>
      <textarea class="form-control" rows="3" name="Notes" data-skip-submit="true"></textarea>
    </div>

    <div class="col-12 mb-3">
      <label class="form-label">Attachment 1</label>
      <input class="form-control" type="file" name="Attachments" />
    </div>

    <div class="col-12 mb-3">
      <label class="form-label">Attachment 2</label>
      <input class="form-control" type="file" name="Attachments2" />
    </div>
  </div>
</div>
```

Notes:
- Document library uploads are controlled by property pane fields.
- The current upload pipeline expects a configured `attachmentsFieldName` (default `Attachments`).

## Custom JS: multi-list write hook

If you add JavaScript in the **Custom JS** property pane field, you can define a global function:

```js
window.FormFlowSubmit = async function(formData, env) {
  // formData: object extracted from the inline form
  // env.sp: PnP SPFI instance
  // env.context: SPFx context
  // env.siteRoot: optional site root
  // env.config: full DynamicModalService config (doc library options etc.)

  // Example: write to multiple lists
  const jobsList = 'Jobs';
  const applicationsList = 'Job Applications';

  // Create application
  const created = await env.sp.web.lists.getByTitle(applicationsList).items.add({
    Title: String(formData.Title || ''),
    FullName: String(formData.FullName || ''),
    JobId: Number(formData.JobId || 0)
  });

  const newId = created?.data?.Id;

  // Update another list
  if (newId) {
    await env.sp.web.lists.getByTitle(jobsList).items.getById(Number(formData.JobId)).update({
      LastApplicationId: newId
    });
  }
};
```

Behavior:
- If `window.FormFlowSubmit` exists, the inline form submit will call it.
- If not present, it falls back to default `handleFormSubmit(formData, 'create')`.
