import { getImageAttachmentRoot, imageUrlAttribute, resolveImageUrl } from './SharePointImage';
import { spfi, SPFI, SPFx } from "@pnp/sp";
import "@pnp/sp/lists";
import "@pnp/sp/fields";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import "@pnp/sp/site-users";
import { SPHttpClient } from "@microsoft/sp-http";
import { HistoryTrackingService, IAttachmentChangeRecord } from './HistoryTrackingService';
import { DynamicCrudWorkflow } from "./DynamicCrudWorkflow";
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import ReactQuill from 'react-quill';
import 'react-quill/dist/quill.snow.css';
import { ImageUploadService } from "./ImageUploadService";
// Image handling for rich text - images can be embedded in the HTML content
export interface IRelatedListConfig {
  listName?: string;
  formTemplate?: string;
}
// interface IImage {
//   src: string;
//   alt?: string;
//   width?: number;
//   height?: number;
// }

export interface IModalConfig {
  itemsList?: string;
  siteRoot?: string;
  enablePreview?: boolean;
  createFormTitle?: string;
  editFormTitle?: string;
  createFormTemplate?: string;
  editFormTemplate?: string;
  createFormConditions?: string;
  editFormConditions?: string;
  context?: any;
  isArabic?: boolean;
  workflowMappingJson?: string;
  workflowReadLists?: string[];
  workflowWriteLists?: string[];
  // Related lists configuration
  commentList?: IRelatedListConfig;
  commentFormConditions?: string;
  // Delete confirmation callback
  onDeleteConfirmed?: (itemId: number) => void | Promise<void>;
  // Delete permission check callback
  checkDeletePermission?: () => Promise<boolean>;
  // Rich Text Configuration
  enableRichText?: string;
  richTextFields?: string[];
  // Optional time selection in custom calendar
  enableTimePicker?: boolean;
  // Document Library Configuration for File Uploads
  documentLibraryName?: string; // Name of document library (e.g., "Case Attachments" or "Job Description Attachments")
  attachmentsFieldName?: string; // Field name in form template (default: "Attachments")
  caseAttachmentsLookupField?: string; // Lookup field name (e.g., "CaseAttachments" or "JobAttachments")
  customJs?: string;
  beforeSubmit?: string;
  AnnouncementTestEmail?: string;
  isAnnouncementForm?: string;
  isAnnouncementArchive?: string;
}

type IFieldMaxLengths = {
  internalNames: Map<string, number>;
  titles: Map<string, number>;
};

export class DynamicModalService {
  private modalContainer: HTMLElement | null = null;
  private deleteModalContainer: HTMLElement | null = null;
  private previewModalContainer: HTMLElement | null = null;
  private previewObjectUrls: string[] = [];
  private imagePreviewObjectUrls: Map<HTMLInputElement, string> = new Map();
  private inlineFormContainer: HTMLElement | null = null;
  private config: IModalConfig;
  private handlers: Map<Element, (e: Event) => void> = new Map();
  private historyService: HistoryTrackingService | null = null;
  private fieldMaxLengthRequests: Map<string, Promise<IFieldMaxLengths>> = new Map();
  // Store latest TinyMCE content for each field (keyed by field name)
  private tinyMCEContentCache: Map<string, string> = new Map();
  private activeRichTextRoots: Map<string, { mountPoint: HTMLElement; root: Root }> = new Map();
  private formErrorTextNode: Text | null = null;
  private activeActionsDropdown: HTMLElement | null = null;
  private actionsDropdownDocHandler: ((e: Event) => void) | null = null;
  private actionsDropdownToggleHandler: ((e: MouseEvent) => void) | null = null;
  private runtimeArabicOverride: boolean | null = null;
  // When true, suppresses all updateSubmitButtonState calls so the button does not
  // flicker/disable during the async Arabic lookup-field reload.
  private arabicToggleReloading = false;
  // Cache bilingual lookup data so Arabic toggle is instant (no re-fetch needed).
  // Key: `${parentListName}::${fieldInternalName}`, Value: fetched items + resolved Arabic field name.
  private _lookupBilingualCache: Map<string, { items: Array<any>; arabicField: string }> = new Map();
  // DynamicCrud retains this service across form opens.
  private readonly vacancyFields = new Map<string, Promise<any[]>>();
  private readonly lookupMetadata = new Map<string, Promise<any[]>>();
  private readonly lookupRows = new Map<string, Promise<any[]>>();
  private readonly lookupWebUrls = new Map<string, Promise<string>>();

  private cacheRequest<T>(cache: Map<string, Promise<T>>, key: string, load: () => Promise<T>): Promise<T> {
    let request = cache.get(key);
    if (!request) {
      request = load().catch(error => {
        if (cache.get(key) === request) cache.delete(key);
        throw error;
      });
      cache.set(key, request);
    }
    return request;
  }

  private getVacancyFields(sp: SPFI, listName: string): Promise<any[]> {
    return this.cacheRequest(this.vacancyFields, listName.toLowerCase(), () =>
      sp.web.lists.getByTitle(listName).fields.select(
        'InternalName', 'Title', 'Hidden', 'ReadOnlyField', 'Required', 'TypeAsString',
        'FieldTypeKind', 'Choices', 'LookupListId', 'LookupList', 'LookupWebId', 'MaxLength'
      )()
    );
  }

  private getLookupMetadata(list: any, key: string): Promise<any[]> {
    return this.cacheRequest(this.lookupMetadata, key, async () => {
      const storageKey = 'dynamic-crud.lookup-fields.v1:' + key;
      try {
        const stored = JSON.parse(sessionStorage.getItem(storageKey) || 'null');
        if (Array.isArray(stored) && stored.every(field =>
          typeof field?.InternalName === 'string' && typeof field?.Title === 'string')) return stored;
      } catch {
        // Browser storage can be unavailable.
      }

      const fields = await list.fields.select('InternalName', 'Title')();
      try {
        sessionStorage.setItem(storageKey, JSON.stringify(fields));
      } catch {
        // The in-memory cache remains available to this web part.
      }
      return fields;
    });
  }

  private findFormField(fields: any[], fieldName: string): any {
    const name = fieldName.toLowerCase();
    return fields.find(field => field.InternalName?.toLowerCase() === name)
      ?? fields.find(field => field.Title?.toLowerCase() === name);
  }



  private convertSingleSelectToRadios(select: HTMLSelectElement): void {
    if (!select || select.multiple) return;
    const fieldNameRaw = select.name || select.id;
    if (!fieldNameRaw) return;

    if (select.hasAttribute('data-radio-converted')) {
      // The language toggle updates the hidden select options. Refresh the visible labels.
      const radioGroup = select.previousElementSibling;
      if (radioGroup?.getAttribute('data-radio-group-for') !== fieldNameRaw) return;

      const optionsByValue = new Map(Array.from(select.options).map(option => [option.value, option.textContent || '']));
      radioGroup.querySelectorAll<HTMLInputElement>('input[type="radio"]').forEach(radio => {
        const label = radio.parentElement?.querySelector('label');
        const text = optionsByValue.get(radio.value);
        if (label && text !== undefined) label.textContent = text;
      });
      return;
    }
    const binding = this.parseFieldBinding(fieldNameRaw);
    const isReadonly = !!binding.readonly || select.getAttribute('data-binding-readonly') === 'true';
    const isRequired = select.hasAttribute('required');

    const radioGroup = document.createElement('div');
    radioGroup.className = 'dahc-radio-group';
    radioGroup.setAttribute('data-radio-group-for', fieldNameRaw);

    const options = Array.from(select.options).filter(o => !!o.value);
    let firstRadio: HTMLInputElement | null = null;

    options.forEach((opt) => {
      const wrapper = document.createElement('div');
      wrapper.className = 'form-check';

      const rb = document.createElement('input');
      rb.type = 'radio';
      rb.className = 'form-check-input';
      rb.name = `${fieldNameRaw}__radio`;
      rb.value = opt.value;
      rb.id = `rb_${fieldNameRaw}_${opt.value}`;
      rb.checked = opt.selected || select.value === opt.value;
      rb.disabled = isReadonly;

      // Add required to first radio if the select was required
      if (isRequired && !firstRadio) {
        rb.required = true;
        firstRadio = rb;
      }

      rb.addEventListener('change', () => {
        if (isReadonly) {
          rb.checked = opt.selected || select.value === opt.value;
          return;
        }
        if (!rb.checked) return;
        select.value = rb.value;
        Array.from(select.options).forEach(o => {
          o.selected = o.value === rb.value;
        });
        select.dispatchEvent(new Event('change', { bubbles: true }));

        // Update validity
        if (firstRadio) {
          firstRadio.setCustomValidity('');
        }
      });

      const lbl = document.createElement('label');
      lbl.className = 'form-check-label ms-2';
      lbl.htmlFor = rb.id;
      lbl.textContent = opt.textContent || '';

      wrapper.appendChild(rb);
      wrapper.appendChild(lbl);
      radioGroup.appendChild(wrapper);
    });

    // Remove required from hidden select and hide it
    select.removeAttribute('required');
    select.style.display = 'none';
    select.setAttribute('data-radio-converted', 'true');
    select.parentElement?.insertBefore(radioGroup, select);
  }

  // Backwards compatible helper used elsewhere in the file
  // Converts a single-select <select> into radio buttons.
  private convertSelectToRadioButtons(select: HTMLSelectElement): void {
    this.convertSingleSelectToRadios(select);
  }
  private actionsDropdownScrollHandler: (() => void) | null = null;
  private actionsDropdownResizeHandler: (() => void) | null = null;
  private staffIdeasDropdownDocHandler: ((e: MouseEvent) => void) | null = null;
  private staffIdeasDropdownScopeEl: HTMLElement | null = null;

  constructor(config: IModalConfig) {
    this.config = config;
    this.ensureActionsDropdownStyles();
    this.ensureRichTextStyles();
    this.ensureValidationStyles(); // styles for inline error messages
    this.ensureFileCardStyles();
    
  }

  private getEffectiveArabicFlag(): boolean {
    if (this.runtimeArabicOverride !== null) return this.runtimeArabicOverride;
    return !!this.config?.isArabic;
  }

  private isArabicToggleOptedIn(): boolean {
    const marker = 'data-enable-arabic-toggle="true"';
    const marker2 = "data-enable-arabic-toggle='true'";
    const create = String(this.config?.createFormTemplate || '');
    const edit = String(this.config?.editFormTemplate || '');
    return create.includes(marker) || create.includes(marker2) || edit.includes(marker) || edit.includes(marker2);
  }

  private applyArabicFormDirection(form: HTMLFormElement, isArabic: boolean): void {
    const elements = Array.from(form.querySelectorAll<HTMLElement>(
      'input, textarea, select, label, .custom-dropdown, [contenteditable="true"], .ql-editor'
    )).filter((element) => !element.closest('.dynamiccrud-arabic-toggle-wrapper'));

    elements.forEach((element) => {
      if (element.getAttribute('data-modal-direction-initialized') !== 'true') {
        element.setAttribute('data-modal-direction-initialized', 'true');
        element.setAttribute('data-modal-original-dir', element.getAttribute('dir') || '');
        element.setAttribute('data-modal-original-text-align', element.style.textAlign || '');
      }

      if (isArabic) {
        element.setAttribute('dir', 'rtl');
        if (!(element instanceof HTMLInputElement) || !['checkbox', 'radio', 'file'].includes(element.type)) {
          element.style.textAlign = 'right';
        }
      } else {
        const originalDir = element.getAttribute('data-modal-original-dir') || '';
        const originalTextAlign = element.getAttribute('data-modal-original-text-align') || '';
        if (originalDir) {
          element.setAttribute('dir', originalDir);
        } else {
          element.removeAttribute('dir');
        }
        element.style.textAlign = originalTextAlign;
      }
    });
  }

  private initializeArabicToggle(modalContainer: HTMLElement): void {
    const defaultForm = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
    const optedInForm = modalContainer.querySelector('form[data-enable-arabic-toggle="true"]') as HTMLFormElement | null;
    const anyOptInMarker = modalContainer.querySelector('[data-enable-arabic-toggle="true"]') as HTMLElement | null;
    const form = optedInForm || defaultForm;

    if (!form) return;

    const isEnabled = !!anyOptInMarker || this.isArabicToggleOptedIn();
    if (!isEnabled) return;

    this.applyArabicFormDirection(form, this.getEffectiveArabicFlag());

    try {
      form.setAttribute('data-enable-arabic-toggle', 'true');
    } catch {
      // ignore
    }

    const existing = modalContainer.querySelector('#dynamiccrud-arabic-toggle') as HTMLInputElement | null;
    if (existing) {
      existing.checked = this.getEffectiveArabicFlag();
      return;
    }

    const wrapper = document.createElement('div');
    wrapper.className = 'mb-3 d-flex align-items-center justify-content-end dynamiccrud-arabic-toggle-wrapper';

    const switchDiv = document.createElement('div');
    switchDiv.className = 'form-check form-switch dynamiccrud-arabic-toggle-switch';

    const input = document.createElement('input');
    input.type = 'checkbox';
    input.className = 'form-check-input dynamiccrud-arabic-toggle-input';
    input.id = 'dynamiccrud-arabic-toggle';
    input.checked = this.getEffectiveArabicFlag();

    const label = document.createElement('label');
    label.className = 'form-check-label';
    label.htmlFor = input.id;
    label.textContent = 'Arabic';

    switchDiv.appendChild(input);
    switchDiv.appendChild(label);
    wrapper.appendChild(switchDiv);
    form.insertBefore(wrapper, form.firstChild);

    input.addEventListener('change', async () => {
      this.runtimeArabicOverride = input.checked;
      this.arabicToggleReloading = true;

      // Snapshot all non-empty select values BEFORE populateLookupFields clears them.
      // populateLookupFields is called without itemData, so selectedIds=[]; every select
      // gets reset to its empty placeholder option - making required fields invalid.
      const form = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
      if (form) this.applyArabicFormDirection(form, input.checked);
      const selectSnapshot = new Map<string, string>();
      if (form) {
        (Array.from(form.querySelectorAll('select')) as HTMLSelectElement[]).forEach((sel) => {
          if (sel.value) selectSnapshot.set(sel.name || sel.id, sel.value);
        });
      }

      // Build synthetic itemData from the snapshot so populateLookupFields pre-selects
      // the correct option while rendering, avoiding a second DOM pass in `finally`.
      const syntheticItemData: Record<string, any> = {};
      selectSnapshot.forEach((value, key) => { syntheticItemData[key] = value; });

      try {
        if (this.config?.itemsList) {
          await this.populateLookupFields(modalContainer, this.config.itemsList, syntheticItemData, true);
          this.convertSelectsToStaffIdeasDropdowns(modalContainer);
          // Translate placeholders on ALL dropdowns (lookup + choice fields) instantly
          this._syncAllPlaceholders(modalContainer, input.checked);
        }
      } catch (e) {
        console.warn('[DynamicModalService] Failed to reload lookup fields after Arabic toggle', e);
      } finally {
        // Restore any non-lookup selects (choice fields) that convertSelectsToStaffIdeasDropdowns
        // may have reset, and ensure their custom-dropdown label is up to date.
        const f = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
        if (f && selectSnapshot.size > 0) {
          (Array.from(f.querySelectorAll('select')) as HTMLSelectElement[]).forEach((sel) => {
            const saved = selectSnapshot.get(sel.name || sel.id);
            if (!saved) return;
            if (sel.value === saved) return; // already correct (set during populateLookupFields fast-path)
            sel.value = saved;
            // Sync the custom dropdown button label
            const dd = sel.nextElementSibling as HTMLElement | null;
            if (dd && dd.classList.contains('custom-dropdown')) {
              const span = dd.querySelector('.custom-dropdown__value') as HTMLElement | null;
              if (span) {
                const opt = Array.from(sel.options).find((o) => o.value === saved);
                if (opt) {
                  span.textContent = opt.textContent || '';
                  span.classList.remove('custom-dropdown__value--placeholder');
                }
              }
            }
          });
        }
        if (f) this.applyArabicFormDirection(f, input.checked);
        setTimeout(() => {
          this.arabicToggleReloading = false;
          const f2 = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
          if (f2) this.updateSubmitButtonState(f2, true);
        }, 0);
      }
    });
  }

  /**
   * Always resolves the Arabic display field name for a lookup list, regardless of the current
   * language mode. Returns 'Title' if no Arabic field is found.
   */
  private async resolveArabicFieldName(lookupList: any, explicitOverride?: string, lookupMetadata?: any[]): Promise<string> {
    // If caller provides an explicit field name (from data-lookup-arabic-field attribute), trust it.
    if (explicitOverride && explicitOverride.trim()) {
      return explicitOverride.trim();
    }
    try {
      const candidates = ['TitleAr', 'TitleAR', 'Title_Ar', 'ArabicTitle', 'Arabic_x0020_Title', 'TitleArabic'];
      const fields = lookupMetadata ?? await lookupList.fields.select('InternalName', 'Title')();
      const match = (fields || []).find((f: any) => {
        const internal = String(f?.InternalName || '').trim();
        const title = String(f?.Title || '').trim();
        return candidates.some(c => c.toLowerCase() === internal.toLowerCase() || c.toLowerCase() === title.toLowerCase());
      });
      const resolved = String(match?.InternalName || 'Title');
      if (resolved === 'Title') {
        console.warn('[DynamicModalService] resolveArabicFieldName: no Arabic field found in list, falling back to Title. Add data-lookup-arabic-field="ArabicTitle" on the <select> element to override.');
      }
      return resolved;
    } catch (e) {
      console.warn('[DynamicModalService] resolveArabicFieldName: failed to fetch fields, falling back to Title.', e);
      return 'Title';
    }
  }

  private applyArabicTargetsToFormData(formData: Record<string, unknown>, modalContainer: HTMLElement): void {
    if (!this.getEffectiveArabicFlag()) return;

    const form = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
    if (!form) return;

    const elements = form.querySelectorAll('select, input, textarea');
    elements.forEach((el) => {
      const element = el as HTMLElement;
      const targetField = element.getAttribute('data-arabic-field');
      if (!targetField) return;

      if (el instanceof HTMLSelectElement) {
        const selected = el.options?.[el.selectedIndex];
        const txt = String(selected?.textContent || '').trim();
        if (txt) {
          (formData as any)[targetField] = txt;
        }
        return;
      }

      if (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement) {
        const v = String((el as any).value || '').trim();
        if (v) {
          (formData as any)[targetField] = v;
        }
      }
    });
  }

  private ensureActionsDropdownStyles(): void {
    const styleId = 'dynamic-crud-actions-dropdown-styles';
    if (document.getElementById(styleId)) return;

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      .dynamic-crud-actions-wrapper{position:relative;display:inline-block;}
      .dynamic-crud-actions-trigger{background:none;border:none;cursor:pointer;padding:4px;display:flex;align-items:center;justify-content:center;}
      .dynamic-crud-actions-menu{display:none;position:absolute;right:0;top:100%;background:#fff;border:1px solid #002F70;border-radius:4px;box-shadow:0 2px 4px rgba(0,0,0,0.1);z-index:1000;min-width:160px;max-width:360px;white-space:nowrap;box-sizing:border-box;}
      .dynamic-crud-actions-menu.is-open{display:block;}
      .dynamic-crud-actions-item{display:block;width:100%;padding:8px 12px;background:none;border:none;text-align:left;cursor:pointer;}
      .dynamic-crud-actions-item.is-danger{color:#dc3545;}
    `;
    document.head.appendChild(style);
  }

  // Generic helpers ---------------------------------------------------
  /**
   * Validate a "Group" checkbox set inside any container (modal or inline)
   * returns false if validation fails, with an inline error shown.
   */
  private validateGroupInContainer(container: HTMLElement, showError: boolean = true, focusField: boolean = true): boolean {
    const groupCheckboxes = container.querySelectorAll('input[name="Group"]') as NodeListOf<HTMLInputElement>;
    const anyChecked = Array.from(groupCheckboxes).some(cb => cb.checked);
    const validationMessage = this.config.isArabic ? 'يرجى اختيار مجموعة واحدة على الأقل' : 'Please select at least one Group';

    groupCheckboxes.forEach(cb => {
      cb.setCustomValidity(anyChecked ? '' : validationMessage);
    });

    if (!anyChecked && groupCheckboxes.length > 0) {
      if (showError) {
        this.displayGroupCheckboxError(
          groupCheckboxes[0],
          validationMessage
        );
      }
      if (focusField) {
        try {
          groupCheckboxes[0].focus();
          groupCheckboxes[0].scrollIntoView({ block: 'center', behavior: 'smooth' });
        } catch {
          // ignore
        }
      }
      return false;
    } else if (showError && anyChecked && groupCheckboxes.length > 0) {
      this.clearGroupCheckboxError(groupCheckboxes[0]);
    }
    return true;
  }

  private displayGroupCheckboxError(checkbox: HTMLInputElement, message: string): void {
    const groupContainer = this.getCheckboxGroupContainer(checkbox);
    if (!groupContainer) return;

    var label = document.querySelector('label.form-label[for="Group"]');
    if (label) {
      let errorElment = document.querySelector('.dynamic-error--inline-checkbox[data-group-error-for="Group"]') as HTMLElement | null;
      if (errorElment) {
        return;
      }
      else {
        
        let errorEl = document.createElement('div');
        errorEl.className = 'dynamic-error dynamic-error--inline-checkbox';
        errorEl.setAttribute('data-group-error-for', "Group");
        label.insertAdjacentElement("afterend", errorEl);
        errorEl.textContent = message;
      }
    }
    else {
      const allCheckboxes = Array.from(
        checkbox.form?.querySelectorAll(`input[type="checkbox"][name="${checkbox.name}"]`) || []
      ) as HTMLInputElement[];
      allCheckboxes.forEach((cb) => cb.classList.add('field-has-error'));

      groupContainer.classList.add('field-has-error');
      groupContainer.classList.remove('field-is-valid');

      let errorEl = groupContainer.querySelector(`.dynamic-error[data-group-error-for="${checkbox.name}"]`) as HTMLElement | null;
      if (!errorEl) {
        errorEl = document.createElement('div');
        errorEl.className = 'dynamic-error dynamic-error--inline-checkbox';
        errorEl.setAttribute('data-group-error-for', checkbox.name);
        this.insertGroupedCheckboxErrorElement(checkbox, errorEl);
      } else if (!errorEl.classList.contains('dynamic-error--inline-checkbox')) {
        errorEl.classList.add('dynamic-error--inline-checkbox');
        this.insertGroupedCheckboxErrorElement(checkbox, errorEl);
      }
      errorEl.textContent = message;
    }
  }

  private clearGroupCheckboxError(checkbox: HTMLInputElement): void {
    const groupContainer = this.getCheckboxGroupContainer(checkbox);
    if (!groupContainer) return;

    const allCheckboxes = Array.from(
      checkbox.form?.querySelectorAll(`input[type="checkbox"][name="${checkbox.name}"]`) || []
    ) as HTMLInputElement[];
    allCheckboxes.forEach((cb) => {
      cb.classList.remove('field-has-error');
      cb.classList.add('field-is-valid');
    });

    const errorElements = Array.from(
      groupContainer.querySelectorAll(`.dynamic-error[data-group-error-for="${checkbox.name}"]`)
    ) as HTMLElement[];
    errorElements.forEach((errorEl) => errorEl.remove());

    groupContainer.classList.remove('field-has-error');
    groupContainer.classList.add('field-is-valid');
  }

  private ensureRichTextStyles(): void {
    const styleId = 'dynamic-crud-richtext-styles';
    if (document.getElementById(styleId)) return;

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      /* Rich Text Editor Container */
      .dynamic-richtext-container {
        border: 1px solid #ddd;
        border-radius: 8px;
        padding: 12px;
        background: #fff;
        min-height: 200px;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        line-height: 1.6;
      }

      /* Rich Text Toolbar */
      .dynamic-richtext-toolbar {
        border-bottom: 1px solid #e1e1e1;
        padding-bottom: 8px;
        margin-bottom: 12px;
        display: flex;
        flex-wrap: wrap;
        gap: 4px;
        align-items: center;
      }

      /* Rich Text Content Area */
      .dynamic-richtext-content {
        min-height: 150px;
        padding: 8px 0;
        outline: none;
        font-size: 14px;
        color: #333;
      }

      .dynamic-richtext-content:focus {
        outline: none;
      }

      /* Rich Text Content Styling */
      .dynamic-richtext-content p {
        margin: 0 0 12px 0;
        line-height: 1.6;
      }

      .dynamic-richtext-content p:last-child {
        margin-bottom: 0;
      }

      .dynamic-richtext-content h1,
      .dynamic-richtext-content h2,
      .dynamic-richtext-content h3,
      .dynamic-richtext-content h4,
      .dynamic-richtext-content h5,
      .dynamic-richtext-content h6 {
        margin: 16px 0 8px 0;
        font-weight: 600;
        color: #002F70;
      }

      .dynamic-richtext-content ul,
      .dynamic-richtext-content ol {
        margin: 12px 0;
        padding-left: 24px;
      }

      .dynamic-richtext-content li {
        margin-bottom: 4px;
        line-height: 1.5;
      }

      .dynamic-richtext-content blockquote {
        border-left: 4px solid #002F70;
        padding-left: 16px;
        margin: 16px 0;
        font-style: italic;
        color: #666;
      }

      .dynamic-richtext-content a {
        color: #0078d4;
        text-decoration: none;
      }

      .dynamic-richtext-content a:hover {
        text-decoration: underline;
      }

      .dynamic-richtext-content strong,
      .dynamic-richtext-content b,
      .dynamic-richtext-container .ql-editor strong,
      .dynamic-richtext-container .ql-editor b,
      .dynamic-richtext-container .ql-editor .ql-bold,
      .dynamic-richtext-container .ql-editor span[style*="font-weight:700"],
      .dynamic-richtext-container .ql-editor span[style*="font-weight: 700"],
      .dynamic-richtext-container .ql-editor span[style*="font-weight:bold"],
      .dynamic-richtext-container .ql-editor span[style*="font-weight: bold"] {
        font-weight: 700 !important;
        color: #002F70;
      }

      .dynamic-richtext-content em,
      .dynamic-richtext-content i {
        font-style: italic;
        color: #666;
      }

      .dynamic-richtext-content u {
        text-decoration: underline;
      }

      /* Image Upload Button */
      .dynamic-richtext-image-btn {
        background: #0078d4;
        color: white;
        border: none;
        padding: 6px 12px;
        border-radius: 4px;
        cursor: pointer;
        font-size: 12px;
        margin-left: 8px;
        display: inline-flex;
        align-items: center;
        gap: 4px;
      }

      .dynamic-richtext-image-btn:hover {
        background: #106ebe;
      }

      .dynamic-richtext-image-btn svg {
        width: 14px;
        height: 14px;
      }

      /* Image in content */
      .dynamic-richtext-content img {
        max-width: 100%;
        height: auto;
        border-radius: 4px;
        margin: 8px 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      }

      /* Image resize styles - show resize handles on hover */
      .dynamic-richtext-content .ql-editor {
        min-height: 150px;
      }

      .dynamic-richtext-content .ql-editor img {
        max-width: 100%;
        height: auto;
        cursor: pointer;
        transition: box-shadow 0.2s ease;
      }

      .dynamic-richtext-content .ql-editor img.ql-active {
        outline: 2px solid #002F70;
        box-shadow: 0 4px 8px rgba(0,0,0,0.2);
      }

      /* Quill image resize handles */
      .dynamic-richtext-content .ql-editor ._imageResize_wrapper {
        position: relative;
        display: inline-block;
        max-width: 100%;
      }

      .dynamic-richtext-content .ql-editor ._imageResize_wrapper img {
        display: block;
      }

      /* Show resize handles when image is selected */
      .dynamic-richtext-content .ql-editor img:focus,
      .dynamic-richtext-content .ql-editor img.ql-active {
        outline: 2px solid #002F70;
      }

      /* Ensure image container allows resizing */
      .dynamic-richtext-content .ql-editor .ql-img {
        display: block;
        max-width: 100%;
      }

      /* Alternative approach: CSS-based resize handles for better visibility */
      .dynamic-richtext-content .ql-editor img[style*="width"] {
        max-width: none !important;
      }

      /* Placeholder text */
      .dynamic-richtext-placeholder {
        color: #999;
        font-style: italic;
        position: absolute;
        pointer-events: none;
        user-select: none;
      }

      /* Focus state */
      .dynamic-richtext-container:focus-within {
        border-color: #0078d4;
        box-shadow: 0 0 0 2px rgba(0, 120, 212, 0.2);
      }

      /* Responsive design */
      @media (max-width: 768px) {
        .dynamic-richtext-toolbar {
          justify-content: center;
        }

        .dynamic-richtext-container {
          padding: 8px;
        }
      }
    `;
    document.head.appendChild(style);
  }

  // Validation helpers -------------------------------------------------
  private ensureValidationStyles(): void {
    const styleId = 'dynamic-crud-validation-styles';
    if (document.getElementById(styleId)) return;

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      /* Validation Error Styles */
      .dynamic-error {
        color: #dc3545;
        font-size: 1.3rem;
        margin-top: 4px;
        display: flex;
        align-items: flex-start;
        gap: 6px;
        animation: dynamicErrorFadeIn 0.2s ease-out;
      }

      .dynamic-error--inline-checkbox {
        display: inline-flex;
        margin-top: 0;
        margin-left: 8px;
        margin-right: 8px;
        vertical-align: middle;
        align-items: center;
        font-size: 14px !important;
        font-weight: 400 !important;
        line-height: 18px !important;
      }

      @keyframes dynamicErrorFadeIn {
        from {
          opacity: 0;
          transform: translateY(-4px);
        }
        to {
          opacity: 1;
          transform: translateY(0);
        }
      }

      .dynamic-error::before {
        content: '';
        display: inline-flex;
        flex-shrink: 0;
        width: 16px;
        height: 16px;
        background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16' fill='%23dc3545'%3E%3Cpath d='M8 1.5a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13zM0 8a8 8 0 1 1 16 0A8 8 0 0 1 0 8z'/%3E%3Cpath d='M7.25 4.5a.75.75 0 0 1 1.5 0v3a.75.75 0 0 1-1.5 0v-3zm0 6a1 1 0 1 1 0-2 1 1 0 0 1 0 2z'/%3E%3C/svg%3E");
        background-repeat: no-repeat;
        background-position: center;
        background-size: contain;
        margin-top: 2px;
      }

      .dynamic-error--inline-checkbox::before {
        margin-top: 0;
      }

      /* Field error state - for inputs, selects, textareas */
      .field-has-error {
        border-color: #dc3545 !important;
      }

      .field-has-error:focus {
        border-color: #dc3545 !important;
        box-shadow: 0 0 0 0.2rem rgba(220, 53, 69, 0.25) !important;
      }

      /* Valid field state */
      .field-is-valid {
        border-color: #198754 !important;
      }

      .field-is-valid:focus {
        border-color: #198754 !important;
        box-shadow: 0 0 0 0.2rem rgba(25, 135, 84, 0.25) !important;
      }

      /* Custom dropdown error state */
      .custom-dropdown.field-has-error .custom-dropdown__button {
        border-color: #dc3545 !important;
      }

      .custom-dropdown.field-is-valid .custom-dropdown__button {
        border-color: #198754 !important;
      }

      /* Error message for radio groups */
      .dahc-radio-group.field-has-error {
        padding: 8px;
        border-radius: 4px;
        background-color: rgba(220, 53, 69, 0.05);
        border: 1px solid rgba(220, 53, 69, 0.2);
      }

      /* Checkbox group error */
      .checkbox-group-error {
        display: flex;
        align-items: flex-start;
        gap: 6px;
        color: #dc3545;
        font-size: 0.875rem;
        margin-top: 4px;
        padding: 8px;
        background-color: rgba(220, 53, 69, 0.05);
        border-radius: 4px;
        border: 1px solid rgba(220, 53, 69, 0.2);
      }

      .checkbox-group-error::before {
        content: '';
        display: inline-flex;
        flex-shrink: 0;
        width: 16px;
        height: 16px;
        background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16' fill='%23dc3545'%3E%3Cpath d='M8 1.5a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13zM0 8a8 8 0 1 1 16 0A8 8 0 0 1 0 8z'/%3E%3Cpath d='M7.25 4.5a.75.75 0 0 1 1.5 0v3a.75.75 0 0 1-1.5 0v-3zm0 6a1 1 0 1 1 0-2 1 1 0 0 1 0 2z'/%3E%3C/svg%3E");
        background-repeat: no-repeat;
        background-position: center;
        background-size: contain;
        margin-top: 2px;
      }

      /* Arabic RTL support for error messages */
      [dir="rtl"] .dynamic-error,
      [dir="rtl"] .checkbox-group-error {
        flex-direction: row-reverse;
        text-align: right;
      }

      [dir="rtl"] .dynamic-error::before,
      [dir="rtl"] .checkbox-group-error::before {
        margin-left: 6px;
        margin-right: 0;
      }

      [dir="rtl"] .dynamic-error--inline-checkbox {
        margin-left: 0;
        margin-right: 8px;
      }

      /* Loading state for submit button */
      .btn-loading {
        pointer-events: none;
        opacity: 0.7;
      }

      .btn-loading::after {
        content: '';
        display: inline-block;
        width: 12px;
        height: 12px;
        margin-left: 8px;
        border: 2px solid #ffffff;
        border-top-color: transparent;
        border-radius: 50%;
        animation: dynamicBtnSpin 0.6s linear infinite;
      }

      @keyframes dynamicBtnSpin {
        to {
          transform: rotate(360deg);
        }
      }

      /* Success feedback */
      .field-success-message {
        color: #198754;
        font-size: 0.75rem;
        margin-top: 4px;
        display: flex;
        align-items: center;
        gap: 4px;
      }

      .field-success-message::before {
        content: '✓';
        font-weight: bold;
      }
    `;
    document.head.appendChild(style);
  }

  private ensureFileCardStyles(): void {
    const styleId = 'dynamic-crud-file-card-styles';
    if (document.getElementById(styleId)) return;
    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      .cv-current {
        background: #fff;
        border: 1px solid #e5e7eb;
        border-radius: 8px;
        padding: 10px 14px;
        margin-bottom: 8px;
      }
      .cv-selected-left {
        flex: 1;
        min-width: 0;
      }
      .cv-icon {
        flex-shrink: 0;
        display: flex;
        align-items: center;
        justify-content: center;
        border: none !important;
      }
      .cv-filename {
        font-size: 13px;
        font-weight: 500;
        color: #1f2937;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
        max-width: 220px;
      }
      .cv-filesize {
        font-size: 12px;
        color: #6b7280;
      }
      .cv-tile {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 32px;
        height: 32px;
        border-radius: 6px;
        background: #f3f4f6;
        text-decoration: none;
        flex-shrink: 0;
        transition: background 0.15s;
      }
      .cv-tile:hover { background: #e5e7eb; }
      .cv-selected-clear {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 32px;
        height: 32px;
        padding: 0;
        background: none;
        border: none !important;
        cursor: pointer;
        flex-shrink: 0;
      }
      .cv-selected-clear:disabled { opacity: 0.4; cursor: default; }
      .cv-current.cv-removing { opacity: 0.5; }
      .cv-current.cv-removing .cv-filename { text-decoration: line-through; color: #9ca3af; }
      .cv-current.cv-removing .cv-tile {
        opacity: 0.4;
        cursor: default;
        pointer-events: none;
      }
      .cv-file-list { display: flex; flex-direction: column; gap: 4px; }
    `;
    document.head.appendChild(style);
  }

  private displayFieldError(field: HTMLElement, message: string): void {
    if (!field) return;
    if (this.isValidationSuppressed(field)) return;

    // Handle different field types
    let target: HTMLElement = field;
    let errorHost: HTMLElement | null = target.parentElement;

    const isGroupedCheckbox =
      field instanceof HTMLInputElement &&
      field.type === 'checkbox' &&
      !!field.name &&
      field.form?.querySelectorAll(`input[type="checkbox"][name="${field.name}"]`).length! > 1;

    if (isGroupedCheckbox) {
      const groupContainer = this.getCheckboxGroupContainer(field);
      if (groupContainer) {
        target = groupContainer;
        errorHost = groupContainer;
      }
    }

    // If this field has been converted to a custom staff-ideas dropdown,
    // place the error beside the visible dropdown instead of the hidden <select>.
    if ((field as any).dataset?.staffIdeasDropdown === 'true') {
      const custom = field.nextElementSibling as HTMLElement | null;
      if (custom && custom.classList.contains('custom-dropdown')) {
        target = custom;
        errorHost = custom.parentElement;
      }
    }

    // If this field is wrapped in a date-input-wrapper
    if (field.parentElement && field.parentElement.classList.contains('date-input-wrapper')) {
      target = field.parentElement;
      errorHost = target.parentElement;
    }

    // If this is a rich text field with a visible container
    const rtContainer = field.nextElementSibling as HTMLElement | null;
    if (rtContainer && rtContainer.classList.contains('dynamic-richtext-container')) {
      target = rtContainer;
      errorHost = target.parentElement;
    }

    // If this is a radio group container, add error class to the group
    const radioGroup = target.closest('.dahc-radio-group') as HTMLElement | null;
    if (radioGroup) {
      radioGroup.classList.add('field-has-error');
      // Also add to individual radio inputs
      const radios = radioGroup.querySelectorAll('input[type="radio"]');
      radios.forEach((radio) => {
        (radio as HTMLElement).classList.add('field-has-error');
      });
    }

    // Add error class to the target element itself
    target.classList.add('field-has-error');
    target.classList.remove('field-is-valid');

    // Find or create error element
    let errorEl = isGroupedCheckbox
      ? (errorHost?.querySelector(`.dynamic-error[data-group-error-for="${(field as HTMLInputElement).name}"]`) as HTMLElement | null)
      : (target.nextElementSibling as HTMLElement | null);

    if (!errorEl || !errorEl.classList.contains('dynamic-error')) {
      errorEl = document.createElement('div');
      errorEl.className = isGroupedCheckbox ? 'dynamic-error dynamic-error--inline-checkbox' : 'dynamic-error';
      if (isGroupedCheckbox) {
        errorEl.setAttribute('data-group-error-for', (field as HTMLInputElement).name);
        this.insertGroupedCheckboxErrorElement(field as HTMLInputElement, errorEl);
      } else {
        target.parentElement?.insertBefore(errorEl, target.nextSibling);
      }
    } else if (isGroupedCheckbox && !errorEl.classList.contains('dynamic-error--inline-checkbox')) {
      errorEl.classList.add('dynamic-error--inline-checkbox');
      this.insertGroupedCheckboxErrorElement(field as HTMLInputElement, errorEl);
    }
    errorEl.textContent = message;

    // Also handle parent container for mb-3 wrapper
    const parentContainer = target.closest('.mb-3') as HTMLElement | null;
    if (parentContainer && !parentContainer.classList.contains('field-has-error')) {
      parentContainer.classList.add('field-has-error');
    }
  }

  private displayFormError(message: string): void {
    const form = this.modalContainer?.querySelector<HTMLFormElement>('#dynamic-crud-modal-form');
    const content = form?.parentElement;
    if (!content || !form) return;

    this.formErrorTextNode?.remove();
    this.formErrorTextNode = document.createTextNode(message);
    content.insertBefore(this.formErrorTextNode, form);
  }

  private clearFieldError(field: HTMLElement): void {
    if (!field) return;

    let target: HTMLElement = field;
    const isGroupedCheckbox =
      field instanceof HTMLInputElement &&
      field.type === 'checkbox' &&
      !!field.name &&
      field.form?.querySelectorAll(`input[type="checkbox"][name="${field.name}"]`).length! > 1;

    if (isGroupedCheckbox) {
      const groupContainer = this.getCheckboxGroupContainer(field);
      if (groupContainer) {
        target = groupContainer;
        const groupedErrors = Array.from(
          groupContainer.querySelectorAll(`.dynamic-error[data-group-error-for="${field.name}"]`)
        ) as HTMLElement[];
        groupedErrors.forEach((groupedError) => groupedError.remove());
      }
    }

    // Handle custom dropdowns - need to find the visible dropdown AND its parent container
    const isCustomDropdown = (field as any).dataset?.staffIdeasDropdown === 'true';
    let dropdownElement: HTMLElement | null = null;

    if (isCustomDropdown) {
      // Find the custom dropdown wrapper (the div with class 'custom-dropdown')
      dropdownElement = field.nextElementSibling as HTMLElement | null;
      if (dropdownElement && dropdownElement.classList.contains('custom-dropdown')) {
        target = dropdownElement;

        // Remove error from the hidden select field
        field.classList.remove('field-has-error');

        // Also find and remove any error element that's after the dropdown
        // The error might be after the dropdown OR after the hidden select
        const errorAfterDropdown = dropdownElement.nextElementSibling as HTMLElement | null;
        if (errorAfterDropdown && errorAfterDropdown.classList.contains('dynamic-error')) {
          errorAfterDropdown.remove();
        }

        // Also check if there's an error element that might have been added to the parent container
        const parentContainer = dropdownElement.closest('.mb-3') as HTMLElement | null;
        if (parentContainer) {
          const errorInContainer = parentContainer.querySelector('.dynamic-error') as HTMLElement | null;
          if (errorInContainer) {
            errorInContainer.remove();
          }
          parentContainer.classList.remove('field-has-error');
        }
      }
    }

    // Handle date input wrappers
    if (field.parentElement && field.parentElement.classList.contains('date-input-wrapper')) {
      const dateWrapper = field.parentElement;
      dateWrapper.classList.remove('field-has-error');
      dateWrapper.classList.add('field-is-valid');
      const errorAfterWrapper = dateWrapper.nextElementSibling as HTMLElement | null;
      if (errorAfterWrapper && errorAfterWrapper.classList.contains('dynamic-error')) {
        errorAfterWrapper.remove();
      }
      const parentCol = dateWrapper.closest('.mb-3, .col-md-6, .col-md-4') as HTMLElement | null;
      if (parentCol) {
        const errorInCol = parentCol.querySelector('.dynamic-error') as HTMLElement | null;
        if (errorInCol) {
          errorInCol.remove();
        }
        parentCol.classList.remove('field-has-error');
      }
    }

    // Handle rich text containers
    const rtContainer = field.nextElementSibling as HTMLElement | null;
    if (rtContainer && rtContainer.classList.contains('dynamic-richtext-container')) {
      target = rtContainer;
      field.classList.remove('field-has-error');
    }

    // Clear error class from radio group
    const radioGroup = target.closest('.dahc-radio-group') as HTMLElement | null;
    if (radioGroup) {
      radioGroup.classList.remove('field-has-error');
      radioGroup.classList.add('field-is-valid');
      // Also remove from individual radio inputs
      const radios = radioGroup.querySelectorAll('input[type="radio"]');
      radios.forEach((radio) => {
        (radio as HTMLElement).classList.remove('field-has-error');
        (radio as HTMLElement).classList.add('field-is-valid');
      });
    }

    // Remove error class from target
    target.classList.remove('field-has-error');
    target.classList.add('field-is-valid');

    // Remove error element - check multiple locations
    // 1. Next sibling of target
    let errorEl = isGroupedCheckbox ? null : (target.nextElementSibling as HTMLElement | null);
    if (errorEl && errorEl.classList.contains('dynamic-error')) {
      errorEl.remove();
    }

    // 2. If target is the dropdown, also check after the hidden select (original field)
    if (isCustomDropdown && field && field.parentElement) {
      const selectNextSibling = field.nextElementSibling;
      if (selectNextSibling && selectNextSibling.classList.contains('dynamic-error')) {
        selectNextSibling.remove();
      }
    }

    // Also clear parent container
    const parentContainer = target.closest('.mb-3') as HTMLElement | null;
    if (parentContainer) {
      parentContainer.classList.remove('field-has-error');
      parentContainer.classList.add('field-is-valid');
    }
  }

  private getCheckboxGroupContainer(field: HTMLInputElement): HTMLElement | null {
    const form = field.form;
    const fieldName = field.name;
    if (!form || !fieldName) return field.closest('.mb-3') as HTMLElement | null;

    const checkboxes = Array.from(
      form.querySelectorAll(`input[type="checkbox"][name="${fieldName}"]`)
    ) as HTMLInputElement[];

    if (checkboxes.length === 0) {
      return field.closest('.mb-3') as HTMLElement | null;
    }

    const candidateSelectors = ['.mb-3', '.form-group', 'fieldset', '.ms-Grid-row', '.row'];

    for (const selector of candidateSelectors) {
      const candidates = Array.from(form.querySelectorAll(selector)) as HTMLElement[];
      const match = candidates.find((candidate) => checkboxes.every((checkbox) => candidate.contains(checkbox)));
      if (match) {
        return match;
      }
    }

    let commonAncestor: HTMLElement | null = checkboxes[0].parentElement;
    while (commonAncestor) {
      if (checkboxes.every((checkbox) => commonAncestor!.contains(checkbox))) {
        return commonAncestor;
      }
      commonAncestor = commonAncestor.parentElement;
    }

    return field.parentElement;
  }

  private getPrimaryCheckboxInGroup(field: HTMLInputElement): HTMLInputElement {
    const form = field.form;
    const fieldName = field.name;
    if (!form || !fieldName) {
      return field;
    }

    const firstCheckbox = form.querySelector(`input[type="checkbox"][name="${fieldName}"]`) as HTMLInputElement | null;
    return firstCheckbox || field;
  }

  private insertGroupedCheckboxErrorElement(field: HTMLInputElement, errorEl: HTMLElement): void {
    const primaryCheckbox = this.getPrimaryCheckboxInGroup(field);
    const wrapper = primaryCheckbox.closest('.form-check') as HTMLElement | null;
    const label = wrapper?.querySelector(`label[for="${primaryCheckbox.id}"]`) as HTMLElement | null;

    if (wrapper) {
      if (label && label.parentElement === wrapper) {
        wrapper.insertBefore(errorEl, label);
        return;
      }

      if (primaryCheckbox.nextSibling) {
        wrapper.insertBefore(errorEl, primaryCheckbox.nextSibling);
      } else {
        wrapper.appendChild(errorEl);
      }
      return;
    }

    const groupContainer = this.getCheckboxGroupContainer(field);
    groupContainer?.appendChild(errorEl);
  }

  private clearAllValidationStateInContainer(container: HTMLElement): void {
    if (!container) return;

    // Remove inline error messages
    const errors = Array.from(container.querySelectorAll('.dynamic-error')) as HTMLElement[];
    errors.forEach((el) => el.remove());

    // Remove staff-ideas invalid feedback blocks and outlines
    const staffFeedback = Array.from(container.querySelectorAll('.staffideas-invalid-feedback')) as HTMLElement[];
    staffFeedback.forEach((el) => el.remove());

    const customDropdowns = Array.from(container.querySelectorAll('.custom-dropdown')) as HTMLElement[];
    customDropdowns.forEach((dd) => {
      dd.style.outline = '';
      dd.style.outlineOffset = '';
    });

    // Clear error/valid classes on known wrappers and fields
    const classTargets = Array.from(
      container.querySelectorAll('.field-has-error, .field-is-valid, .dahc-radio-group, .mb-3')
    ) as HTMLElement[];

    classTargets.forEach((el) => {
      el.classList.remove('field-has-error');
      el.classList.remove('field-is-valid');
    });

    const inputs = Array.from(container.querySelectorAll('input, select, textarea')) as Array<
      HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement
    >;

    inputs.forEach((el) => {
      // Clear HTML5 validity state so each submit attempt is a fresh recompute
      try {
        el.setCustomValidity('');
      } catch {
        // ignore
      }

      (el as any).classList?.remove?.('field-has-error');
      (el as any).classList?.remove?.('field-is-valid');
    });
  }

  private isValidationSuppressed(element: HTMLElement | null): boolean {
    if (!element) return false;
    return !!element.closest('[data-suppress-validation="true"]');
  }

  private setValidationSuppressed(container: HTMLElement, suppressed: boolean): void {
    if (!container) return;
    if (suppressed) {
      container.setAttribute('data-suppress-validation', 'true');
      return;
    }

    container.removeAttribute('data-suppress-validation');
  }

  private attachInlineValidation(
    form: HTMLFormElement,
    mode: 'inline' | 'submitOnly' = 'inline'
  ): void {
    if (!form) return;
    const lengthLimitedFields = Array.from(
      form.querySelectorAll('input[name]')
    ) as HTMLInputElement[];
    lengthLimitedFields.forEach((field) => {
      if (!['text', 'email', 'url', 'tel', 'search'].includes(field.type)) return;

      if (field.getAttribute('data-max-length-validation-attached') === 'true') return;
      const validateFieldLength = (): void => this.validateTextInputLength(field);
      validateFieldLength();
      field.addEventListener('input', validateFieldLength);
      field.addEventListener('change', validateFieldLength);
      field.setAttribute('data-max-length-validation-attached', 'true');
    });
    void this.applyFieldMaxLengthValidation(form);
    if (form.getAttribute('data-inline-validation-attached') === 'true') return;

    form.setAttribute('data-inline-validation-attached', 'true');
    form.setAttribute('data-inline-validation-mode', mode);
    form.noValidate = true;
    form.setAttribute('novalidate', 'novalidate');

    // Handler for invalid event - shows error when field is invalid
    form.addEventListener('invalid', (e) => {
      e.preventDefault();
      if (this.isValidationSuppressed(form)) {
        return;
      }
      if (form.getAttribute('data-show-all-validation') !== 'true') {
        return;
      }
      const field = e.target as HTMLElement;
      let msg = '';
      if (
        field instanceof HTMLInputElement ||
        field instanceof HTMLSelectElement ||
        field instanceof HTMLTextAreaElement
      ) {
        // Custom email validation message for type="email"
        if (
          field instanceof HTMLInputElement &&
          field.type === 'email' &&
          field.value.trim() !== ''
        ) {
          const emailRegex = /^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/;
          if (!emailRegex.test(field.value.trim())) {
            msg = this.config.isArabic
              ? 'يرجى إدخال بريد إلكتروني صحيح مثل: example@domain.com'
              : 'Please enter a valid email address (e.g., example@domain.com)';
            field.setCustomValidity(msg);
          }
        }
        if (!msg) {
          msg =
            (field as any).validationMessage ||
            (this.config.isArabic ? 'هذا الحقل مطلوب' : 'This field is required');
        }
      }
      this.displayFieldError(field, msg);
      this.updateSubmitButtonState(form);
    }, true);

    if (mode === 'submitOnly') {
      const passiveValidationHandler = (event: Event): void => {
        if (event.target instanceof HTMLInputElement) {
          this.validateTextInputLength(event.target);
        }
        this.updateSubmitButtonState(form);
      };

      form.addEventListener('input', passiveValidationHandler, true);
      form.addEventListener('change', passiveValidationHandler, true);

      this.updateSubmitButtonState(form, true);

      const observer = new MutationObserver(() => {
        this.attachInlineValidation(form, mode);
        this.updateSubmitButtonState(form);
      });
      observer.observe(form, { childList: true, subtree: true, attributes: true, attributeFilter: ['required', 'disabled'] });
      return;
    }

    // Handler for clearing errors and validating on input/change
    const validationHandler = (e: Event): void => {
      const field = e.target as HTMLElement;

      // Only handle form field elements
      if (
        !(field instanceof HTMLInputElement) &&
        !(field instanceof HTMLSelectElement) &&
        !(field instanceof HTMLTextAreaElement)
      ) {
        return;
      }

      const htmlField = field as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
      if (htmlField instanceof HTMLInputElement) {
        this.validateTextInputLength(htmlField);
      }

      const isGroupedCheckbox =
        htmlField instanceof HTMLInputElement &&
        htmlField.type === 'checkbox' &&
        !!htmlField.name &&
        htmlField.form?.querySelectorAll(`input[type="checkbox"][name="${htmlField.name}"]`).length! > 1;

      if (isGroupedCheckbox) {
        if (htmlField.name === 'Group') {
          this.validateGroupInContainer(form, true, false);
          const groupCheckboxes = Array.from(
            form.querySelectorAll(`input[type="checkbox"][name="${htmlField.name}"]`)
          ) as HTMLInputElement[];
          if (groupCheckboxes.some((checkbox) => checkbox.checked)) {
            this.clearGroupCheckboxError(htmlField);
          }
        } else {
          const groupCheckboxes = Array.from(
            form.querySelectorAll(`input[type="checkbox"][name="${htmlField.name}"]`)
          ) as HTMLInputElement[];
          const anyChecked = groupCheckboxes.some((checkbox) => checkbox.checked);
          groupCheckboxes.forEach((checkbox) => checkbox.setCustomValidity(anyChecked ? '' : (this.config.isArabic ? 'يرجى اختيار قيمة واحدة على الأقل' : 'Please select at least one option')));

          if (anyChecked) {
            this.clearFieldError(htmlField);
          } else {
            this.displayFieldError(
              htmlField,
              this.config.isArabic ? 'يرجى اختيار قيمة واحدة على الأقل' : 'Please select at least one option'
            );
          }
        }

        this.updateSubmitButtonState(form);
        return;
      }

      // Custom validation for email fields
      if (htmlField instanceof HTMLInputElement && htmlField.type === 'email') {
        const emailRegex = /^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/;
        const isValidEmail = htmlField.value.trim() === '' || emailRegex.test(htmlField.value.trim());
        htmlField.setCustomValidity(isValidEmail ? '' : (this.config.isArabic ? 'يرجى إدخال بريد إلكتروني صحيح' : 'Please enter a valid email address.'));
      }

      // Special handling for textareas that were marked as required but had the attribute removed (e.g., by ReactQuill)
      let isValid = htmlField.validity.valid;
      if (htmlField instanceof HTMLTextAreaElement && htmlField.getAttribute('data-required-from-list') === 'true' && !htmlField.required) {
        isValid = this.hasMeaningfulRichTextContent(String(htmlField.value || ''));
      }

      // Special handling for date inputs that have readOnly = true (native validity.valid is true even when empty)
      if (htmlField instanceof HTMLInputElement && (htmlField.type === 'date' || htmlField.type === 'datetime-local')) {
        const isHidden = (htmlField.style.display === 'none') ||
          Boolean(htmlField.closest('[style*="display: none"]')) ||
          Boolean(htmlField.closest('.d-none'));
        if (isHidden) {
          htmlField.setCustomValidity('');
          this.clearFieldError(htmlField);
          isValid = true;
        } else {
          const isReq = htmlField.required || htmlField.hasAttribute('required') || htmlField.getAttribute('data-required-from-list') === 'true';
          if (isReq && !htmlField.disabled) {
            const hasVal = String(htmlField.value || '').trim() !== '';
            if (!hasVal) {
              isValid = false;
              htmlField.setCustomValidity(this.config.isArabic ? 'هذا الحقل مطلوب' : 'Please fill out this field.');
            } else {
              // Field has a value: clear any required validation error
              const currentMsg = htmlField.validationMessage;
              const reqMessages = ['هذا الحقل مطلوب', 'Please fill out this field.', 'This field is required', 'يرجى ملء هذا الحقل'];
              if (!currentMsg || reqMessages.indexOf(currentMsg) !== -1) {
                htmlField.setCustomValidity('');
                this.clearFieldError(htmlField);
                isValid = true;
              } else {
                isValid = false;
              }
            }
          } else if (!isReq || htmlField.disabled) {
            htmlField.setCustomValidity('');
            this.clearFieldError(htmlField);
            isValid = true;
          }
        }
      }

      if (isValid) {
        // Clear any existing error when field becomes valid
        this.clearFieldError(field);
        // Clear custom validity
        htmlField.setCustomValidity('');
      } else {
        // Show error message if field is invalid
        const msg =
          htmlField.validationMessage ||
          (this.config.isArabic ? 'يرجى ملء هذا الحقل' : 'Please fill out this field.');
        this.displayFieldError(field, msg);
      }

      // Update button state on every field change
      this.updateSubmitButtonState(form);
    };

    // Listen to input event for text inputs
    form.addEventListener('input', validationHandler, true);

    // Listen to change event for selects, checkboxes, radios
    form.addEventListener('change', validationHandler, true);

    // Also validate on blur for better UX
    form.addEventListener('blur', (e) => {
      return;
      const field = e.target as HTMLElement;

      if (
        !(field instanceof HTMLInputElement) &&
        !(field instanceof HTMLSelectElement) &&
        !(field instanceof HTMLTextAreaElement)
      ) {
        return;
      }

      const htmlField = field as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

      // Only show error on blur if field is invalid and hasn't been interacted with properly
      if (!htmlField.checkValidity()) {
        const msg =
          htmlField.validationMessage ||
          (this.config.isArabic ? 'هذا الحقل مطلوب' : 'This field is required');
        this.displayFieldError(field, msg);
      }

      this.updateSubmitButtonState(form);
    }, true);

    // Initial button state only; keep first render silent
    this.updateSubmitButtonState(form, true);

    // MutationObserver for dynamic content changes (dropdowns, conditions, etc.)
    const observer = new MutationObserver(() => {
      this.attachInlineValidation(form, mode);
      this.updateSubmitButtonState(form);
    });
    observer.observe(form, { childList: true, subtree: true, attributes: true, attributeFilter: ['required', 'disabled'] });
  }

  private validateTextInputLength(field: HTMLInputElement): void {
    if (!['text', 'email', 'url', 'tel', 'search'].includes(field.type)) return;
    const maxLength = field.maxLength;
    const isArabic = this.getEffectiveArabicFlag();
    field.setCustomValidity(
      maxLength >= 0 && field.value.length > maxLength
        ? (isArabic
          ? `يجب ألا يتجاوز هذا الحقل ${maxLength} حرفًا`
          : `This field must be ${maxLength} characters or fewer`)
        : ''
    );
  }

  private async applyFieldMaxLengthValidation(form: HTMLFormElement): Promise<void> {
    const listName = String(this.config.itemsList || '').trim();
    if (!listName || !this.config.context) return;
    const normalizeFieldName = (name: unknown): string => String(name || '')
      .replace(/_x([0-9a-f]{4})_/gi, (_match, code: string) => String.fromCharCode(parseInt(code, 16)))
      .toLowerCase()
      .replace(/[^a-z0-9]/g, '');

    let request = this.fieldMaxLengthRequests.get(listName);
    if (!request) {
      request = (async (): Promise<IFieldMaxLengths> => {
        const { getSP } = await import('../pnpjsConfig');
        const sp: SPFI = getSP(this.config.context, this.config.siteRoot);
        const fields = this.isVacancyPerformanceScope(listName)
          ? await this.getVacancyFields(sp, listName)
          : await sp.web.lists.getByTitle(listName).fields
            .select('InternalName', 'Title', 'TypeAsString', 'MaxLength')();
        const internalNames = new Map<string, number>();
        const titles = new Map<string, number>();

        (fields || []).forEach((field: any) => {
          if (String(field?.TypeAsString || '').toLowerCase() !== 'text') return;
          const maxLength = Number(field?.MaxLength);
          if (!Number.isFinite(maxLength) || maxLength <= 0) return;

          const internalName = normalizeFieldName(field?.InternalName);
          const title = normalizeFieldName(field?.Title);
          if (internalName) internalNames.set(internalName, maxLength);
          if (title && !titles.has(title)) titles.set(title, maxLength);
        });

        return { internalNames, titles };
      })();
      this.fieldMaxLengthRequests.set(listName, request);
    }

    try {
      const maxLengths = await request;
      const fields = Array.from(form.querySelectorAll<HTMLInputElement>('input[name]'));
      fields.forEach((field) => {
        if (!['text', 'email', 'url', 'tel', 'search'].includes(field.type)) return;

        const binding = this.parseFieldBinding(field.name);
        const normalizedName = normalizeFieldName(binding.fieldName);
        const maxLength = maxLengths.internalNames.get(normalizedName)
          ?? maxLengths.titles.get(normalizedName);
        if (maxLength === undefined) return;

        field.maxLength = maxLength;
        const isArabic = this.getEffectiveArabicFlag();
        this.validateTextInputLength(field);
        if (field.value.length > maxLength) {
          this.displayFieldError(
            field,
            isArabic
              ? `يجب ألا يتجاوز هذا الحقل ${maxLength} حرفًا`
              : `This field must be ${maxLength} characters or fewer`
          );
        }
      });
      this.updateSubmitButtonState(form, true);
    } catch (error) {
      this.fieldMaxLengthRequests.delete(listName);
      console.error('[DynamicModalService] Failed to load SharePoint field length limits:', error);
    }
  }

  private focusFirstInvalidField(form: HTMLFormElement): void {
    const firstInvalid = form.querySelector(':invalid, .field-has-error') as HTMLElement | null;
    if (!firstInvalid) return;

    if (firstInvalid && (firstInvalid.classList.contains('date-input-wrapper') || firstInvalid.parentElement?.classList.contains('date-input-wrapper'))) {
      const wrapper = firstInvalid.classList.contains('date-input-wrapper') ? firstInvalid : firstInvalid.parentElement!;
      try {
        wrapper.scrollIntoView({ block: 'center', behavior: 'smooth' });
      } catch { }
      return;
    }

    if (firstInvalid instanceof HTMLSelectElement && (firstInvalid as any).dataset?.staffIdeasDropdown === 'true') {
      const siblingDropdown = firstInvalid.nextElementSibling as HTMLElement | null;
      const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
        ? siblingDropdown
        : (firstInvalid.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

      if (dropdown) {
        const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
        if (btn) {
          try { btn.focus(); } catch { }
        }
        try {
          dropdown.scrollIntoView({ block: 'center', behavior: 'smooth' });
        } catch {
          // ignore
        }
        return;
      }
    }

    try {
      firstInvalid.focus();
    } catch {
      // ignore
    }

    try {
      firstInvalid.scrollIntoView({ block: 'center', behavior: 'smooth' });
    } catch {
      // ignore
    }
  }

  private validateFormWithCustomUi(form: HTMLFormElement): boolean {
    let isValid = false;

    try {
      form.setAttribute('data-show-all-validation', 'true');
      const allControls = form.querySelectorAll('input, select, textarea');
      allControls.forEach((ctrl) => {
        const isHidden = ((ctrl as HTMLElement).style.display === 'none') ||
          Boolean((ctrl as HTMLElement).closest('[style*="display: none"]')) ||
          Boolean((ctrl as HTMLElement).closest('.d-none'));
        if (isHidden && (ctrl as HTMLInputElement).validationMessage) {
          try {
            (ctrl as HTMLInputElement).setCustomValidity('');
            this.clearFieldError(ctrl as HTMLElement);
          } catch {
            // ignore
          }
        }
      });
      const isHtmlValid = form.checkValidity();
      const areCustomRequiredFieldsValid = this.validateRequiredFieldsInContainer(form, true);
      isValid = isHtmlValid && areCustomRequiredFieldsValid;

      if (!isValid) {
        this.focusFirstInvalidField(form);
      }
    } finally {
      form.removeAttribute('data-show-all-validation');
    }

    return isValid;
  }

  private hasMeaningfulRichTextContent(rawValue: string): boolean {
    const html = String(rawValue || '');
    const hasMedia = /<(img|video|iframe|object|embed|svg)\b/i.test(html);

    const text = html
      .replace(/<[^>]*>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .replace(/\u00a0/g, ' ')
      .replace(/\u200b/g, '')
      .replace(/\s+/g, ' ')
      .trim();

    return hasMedia || text.length > 0;
  }

  private validateRequiredFieldsInContainer(form: HTMLFormElement, showErrors: boolean): boolean {
    const fields = Array.from(form.querySelectorAll('input, select, textarea')) as Array<
      HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement
    >;

    let allValid = true;

    fields.forEach((field) => {
      if (field.disabled) return;

      // Check if field or its wrapper is hidden (e.g. display: none)
      const isCustomDropdownSelect = (field as any).dataset?.staffIdeasDropdown === 'true';
      const checkElement = isCustomDropdownSelect ? field.parentElement : field;
      if (!checkElement) return;

      const isHidden = (checkElement.style.display === 'none') ||
        Boolean(checkElement.closest('[style*="display: none"]')) ||
        Boolean(checkElement.closest('.d-none'));
      if (isHidden) return;

      const isRequired = field.hasAttribute('required') ||
        field.required ||
        field.getAttribute('data-required-from-list') === 'true' ||
        field.getAttribute('aria-required') === 'true';

      if (!isRequired) return;

      const isFileInput = field instanceof HTMLInputElement && field.type === 'file';
      let hasValue = false;

      if (isFileInput) {
        hasValue = !!(field.files && field.files.length > 0);
      } else if (field instanceof HTMLTextAreaElement) {
        hasValue = this.hasMeaningfulRichTextContent(String(field.value || ''));
      } else {
        hasValue = String(field.value || '').trim() !== '';
      }

      if (hasValue) {
        if (showErrors) {
          this.clearFieldError(field);
        }
        return;
      }

      allValid = false;

      if (!showErrors) {
        return;
      }

      const message = this.config.isArabic ? 'هذا الحقل مطلوب' : 'Please fill out this field.';

      if (!field.validationMessage) {
        field.setCustomValidity(message);
      }

      this.displayFieldError(field, field.validationMessage || message);
    });

    return allValid;
  }

  private ensureStaffIdeasDropdownGlobalHandlers(scopeEl: HTMLElement): void {
    this.staffIdeasDropdownScopeEl = scopeEl;
    if (this.staffIdeasDropdownDocHandler) return;

    this.staffIdeasDropdownDocHandler = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (!target) return;

      const scope = this.staffIdeasDropdownScopeEl;
      if (!scope) return;

      // Only handle clicks for dropdowns rendered inside our scope (DynamicCRUD modal/form).
      // This prevents interfering with StaffIdeas dropdowns elsewhere on the page.
      const clickedInsideScope = scope.contains(target);
      if (!clickedInsideScope) {
        const openDropdownsOutside = scope.querySelectorAll('.custom-dropdown.custom-dropdown--open');
        openDropdownsOutside.forEach((dd) => {
          dd.classList.remove('custom-dropdown--open');
          const menu = dd.querySelector('.custom-dropdown__menu') as HTMLElement | null;
          if (menu) {
            menu.remove();
          }
        });
        return;
      }

      const clickedInside = target.closest('.custom-dropdown');
      if (clickedInside && scope.contains(clickedInside)) return;

      const openDropdowns = scope.querySelectorAll('.custom-dropdown.custom-dropdown--open');
      openDropdowns.forEach((dd) => {
        dd.classList.remove('custom-dropdown--open');
        const menu = dd.querySelector('.custom-dropdown__menu') as HTMLElement | null;
        if (menu) {
          menu.remove();
        }
      });
    };

    document.addEventListener('click', this.staffIdeasDropdownDocHandler, true);
  }

  private convertSelectsToStaffIdeasDropdowns(container: HTMLElement): void {
    this.ensureStaffIdeasDropdownGlobalHandlers(container);

    const selects = Array.from(container.querySelectorAll('select')) as HTMLSelectElement[];

    selects.forEach((select) => {
      if (!select) return;
      if (select.multiple) return;

      if ((select as any).dataset?.staffIdeasDropdown === 'true') return;

      const parent = select.parentElement;
      if (!parent) return;

      // Avoid converting selects that are already hidden by other logic (e.g., multi-select -> checkboxes)
      if (select.style.display === 'none') return;

      // Create wrapper dropdown
      const binding = this.parseFieldBinding(select.name || select.id || '');
      const isReadonly = !!binding.readonly || select.getAttribute('data-binding-readonly') === 'true';
      const dropdown = document.createElement('div');
      dropdown.className = `custom-dropdown ${(select.disabled || isReadonly) ? 'custom-dropdown--disabled' : ''}`;

      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'custom-dropdown__button';
      button.disabled = select.disabled || isReadonly;
      button.setAttribute('aria-haspopup', 'listbox');

      const valueSpan = document.createElement('span');
      valueSpan.className = 'custom-dropdown__value';

      const arrowSpan = document.createElement('span');
      arrowSpan.className = 'custom-dropdown__arrow';
      arrowSpan.innerHTML = '<svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/></svg>';

      const getSelectedOption = (): HTMLOptionElement | null => {
        const selected = Array.from(select.options).find((o) => o.selected) || null;
        return selected;
      };

      const getPlaceholderOption = (): HTMLOptionElement | null => {
        const first = select.options && select.options.length > 0 ? select.options[0] : null;
        if (!first) return null;
        const v = (first.value ?? '').trim();
        if (v === '') return first;
        return null;
      };

      const updateButtonText = (): void => {
        const selected = getSelectedOption();
        const placeholderOpt = getPlaceholderOption();
        const placeholderText = placeholderOpt ? (placeholderOpt.textContent || '') : '';
        const selectedText = selected ? (selected.textContent || '') : '';
        const isPlaceholder = !!placeholderOpt && selected?.value === placeholderOpt.value;

        valueSpan.textContent = selectedText || placeholderText || '';

        if (isPlaceholder) {
          if (!valueSpan.classList.contains('custom-dropdown__value--placeholder')) {
            valueSpan.classList.add('custom-dropdown__value--placeholder');
          }
        } else {
          valueSpan.classList.remove('custom-dropdown__value--placeholder');
        }
      };

      const openMenu = (): void => {
        if (button.disabled) return;
        // Close other open dropdowns inside the same container
        const openInContainer = container.querySelectorAll('.custom-dropdown.custom-dropdown--open');
        openInContainer.forEach((dd) => {
          if (dd !== dropdown) {
            dd.classList.remove('custom-dropdown--open');
            const existingMenu = dd.querySelector('.custom-dropdown__menu') as HTMLElement | null;
            if (existingMenu) existingMenu.remove();
          }
        });
        if (dropdown.classList.contains('custom-dropdown--open')) return;
        dropdown.classList.add('custom-dropdown--open');

        const menu = document.createElement('div');
        menu.className = 'custom-dropdown__menu';

        const list = document.createElement('ul');
        list.className = 'custom-dropdown__list';
        list.setAttribute('role', 'listbox');

        const currentValue = select.value;

        const searchContainer = document.createElement('div');
        searchContainer.className = 'custom-dropdown__search-container search-form';

        var searchCloseBTN = document.createElement('button');
        searchCloseBTN.className = 'custom-dropdown__search-button dbSearchCloseBTN';
        searchCloseBTN.setAttribute('type', 'button');

        var searchCloseIcon = document.createElement('img');
        searchCloseIcon.setAttribute('src', `${this.config.context.pageContext.site.absoluteUrl}/Assets/DubaiHealth/images/Close.svg`);
        searchCloseBTN.appendChild(searchCloseIcon);

        var searchInput = document.createElement('input');
        searchInput.className = 'custom-dropdown__search-input';
        searchInput.setAttribute('type', 'text');
        searchInput.setAttribute('placeholder', this.getEffectiveArabicFlag() ? 'ابحث عن...' : 'Search For...');
        searchInput.setAttribute('aria-label', searchInput.getAttribute('placeholder') || '');



        var searchBTN = document.createElement('button');
        searchBTN.className = 'custom-dropdown__search-button dbSearchBTN';
        searchBTN.setAttribute('type', 'button');

        var searchIcon = document.createElement('img');
        searchIcon.setAttribute('src', `${this.config.context.pageContext.site.absoluteUrl}/Assets/DubaiHealth/images/search.svg`);
        searchBTN.appendChild(searchIcon);

        Array.from(select.options).forEach((opt, idx) => {
          //if(opt.disabled) return;
          const li = document.createElement('li');
          li.className = `custom-dropdown__item ${String(opt.value) === String(currentValue) ? 'custom-dropdown__item--selected' : ''}`;
          li.setAttribute('role', 'option');
          li.setAttribute('aria-selected', String(opt.value) === String(currentValue) ? 'true' : 'false');
          li.setAttribute('data-value', opt.value);
          li.textContent = opt.textContent || '';

          li.addEventListener('click', (ev) => {
            ev.preventDefault();
            ev.stopPropagation();

            if (button.disabled) return;

            select.value = opt.value;
            select.dispatchEvent(new Event('change', { bubbles: true }));

            // Clear validation error and show valid state when dropdown option is selected
            // This ensures the field becomes valid immediately after selection
            if (select.checkValidity()) {
              // Clear any existing error on the hidden select
              select.setCustomValidity('');
              // Clear error visual state from dropdown button
              dropdown.classList.remove('field-has-error');
              dropdown.classList.add('field-is-valid');
              // Remove error message element if exists
              const existingError = dropdown.nextElementSibling;
              if (existingError && existingError.classList.contains('dynamic-error')) {
                existingError.remove();
              }
            }

            updateButtonText();
            dropdown.classList.remove('custom-dropdown--open');
            menu.remove();
          });

          // Preserve placeholder option too (usually first)
          // This keeps behavior consistent with native select.
          list.appendChild(li);
        });


        searchInput.addEventListener('input', (e: Event) => {

          //
          const filter = (e.target as HTMLInputElement).value.toLowerCase();
          searchCloseBTN.style.display = filter === "" ? "none" : "flex";
          Array.from(list.children).forEach((li) => {
            const text = li.textContent || '';
            if (text.toLowerCase().includes(filter)) {
              (li as HTMLElement).style.display = '';
            } else { (li as HTMLElement).style.display = 'none'; }
          });
        });

        searchCloseBTN.addEventListener('click', () => {
          searchInput.value = '';
          searchCloseBTN.style.display = 'none';

          const filter = searchInput.value.toLowerCase();
          Array.from(list.children).forEach((li) => {
            const text = li.textContent || '';
            if (text.toLowerCase().includes(filter)) {
              (li as HTMLElement).style.display = '';
            } else { (li as HTMLElement).style.display = 'none'; }
          });
        });

        menu.addEventListener('keydown', (e: KeyboardEvent) => {
          var selectedElement = Array.from(list.children).find((li) => li.classList.contains('custom-dropdown__item--selected')) as HTMLElement | null;

          if (selectedElement) {

            if (e.key === 'ArrowDown') {
              e.preventDefault();
              var nextElement = selectedElement.nextElementSibling as HTMLElement | null;
              if (nextElement && nextElement.style.display !== 'none') {
                selectedElement.classList.remove('custom-dropdown__item--selected');
                selectedElement.setAttribute('aria-selected', 'false');
                nextElement.classList.add('custom-dropdown__item--selected');
                nextElement.setAttribute('aria-selected', 'true');
                nextElement.scrollIntoView({ block: 'nearest' });
                select.value = nextElement.getAttribute('data-value') || '';
                select.dispatchEvent(new Event('change', { bubbles: true }));
                if (select.checkValidity()) {
                  // Clear any existing error on the hidden select
                  select.setCustomValidity('');
                  // Clear error visual state from dropdown button
                  dropdown.classList.remove('field-has-error');
                  dropdown.classList.add('field-is-valid');
                  // Remove error message element if exists
                  const existingError = dropdown.nextElementSibling;
                  if (existingError && existingError.classList.contains('dynamic-error')) {
                    existingError.remove();
                  }
                }
                updateButtonText();
              }
            }

            if (e.key === 'ArrowUp') {
              e.preventDefault();
              var prevElement = selectedElement.previousElementSibling as HTMLElement | null;
              if (prevElement && prevElement.style.display !== 'none') {
                selectedElement.classList.remove('custom-dropdown__item--selected');
                selectedElement.setAttribute('aria-selected', 'false');
                prevElement.classList.add('custom-dropdown__item--selected');
                prevElement.setAttribute('aria-selected', 'true');
                prevElement.scrollIntoView({ block: 'nearest' });
                select.value = prevElement.getAttribute('data-value') || '';
                select.dispatchEvent(new Event('change', { bubbles: true }));
                if (select.checkValidity()) {
                  // Clear any existing error on the hidden select
                  select.setCustomValidity('');
                  // Clear error visual state from dropdown button
                  dropdown.classList.remove('field-has-error');
                  dropdown.classList.add('field-is-valid');
                  // Remove error message element if exists
                  const existingError = dropdown.nextElementSibling;
                  if (existingError && existingError.classList.contains('dynamic-error')) {
                    existingError.remove();
                  }
                }
                updateButtonText();
              }

            }

            if (e.key === 'Enter') {
              e.preventDefault();
              menu.remove();
            }
          }

        });

        searchContainer.appendChild(searchCloseBTN);
        searchContainer.appendChild(searchInput);
        searchContainer.appendChild(searchBTN);
        menu.appendChild(searchContainer);
        menu.appendChild(list);
        dropdown.appendChild(menu);
        searchInput.focus();
      };

      const closeMenu = (): void => {
        dropdown.classList.remove('custom-dropdown--open');
        const menu = dropdown.querySelector('.custom-dropdown__menu') as HTMLElement | null;
        if (menu) menu.remove();
      };

      button.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if (button.disabled) return;
        if (dropdown.classList.contains('custom-dropdown--open')) {
          closeMenu();
        } else {
          openMenu();
        }
      });

      // Keep button text in sync if other code changes select value
      select.addEventListener('change', () => {
        updateButtonText();
      });

      button.appendChild(valueSpan);
      button.appendChild(arrowSpan);
      dropdown.appendChild(button);

      // Hide original select but keep it in DOM so FormData still includes it
      // NOTE: Do NOT use display:none for required fields; browsers skip constraint validation
      // for elements that are not rendered. Instead, visually hide it while keeping it in the
      // layout/DOM for validation + form submission.
      select.style.position = 'absolute';
      select.style.left = '-9999px';
      select.style.width = '1px';
      select.style.height = '1px';
      select.style.opacity = '0';
      select.style.pointerEvents = 'none';
      select.tabIndex = -1;
      select.setAttribute('aria-hidden', 'true');
      parent.insertBefore(dropdown, select.nextSibling);
      (select as any).dataset.staffIdeasDropdown = 'true';

      updateButtonText();
    });
  }

  /**
   * Normalize lookup field values for SharePoint (Lookup / LookupMulti).
   * Converts values like { Departments: "12" } or { Group: ["1","2"] }
   * into { DepartmentsId: 12 } or { GroupId: [1,2] } based on field schema.
   */
  // private async normalizeLookupFieldValues(
  //   formData: Record<string, unknown>,
  //   listName: string,
  //   sp: SPFI
  // ): Promise<Record<string, unknown>> {
  //   const normalized: Record<string, unknown> = { ...formData };
  //   const schemaCache = new Map<string, any>();
  //   const fieldExistsCache = new Map<string, boolean>();

  //   const getFieldSchema = async (fieldName: string): Promise<any | null> => {
  //     const internalName = fieldName.endsWith('Id') ? fieldName.substring(0, fieldName.length - 2) : fieldName;
  //     const key = internalName.toLowerCase();
  //     if (schemaCache.has(key)) return schemaCache.get(key);
  //     try {
  //       const field = await sp.web.lists.getByTitle(listName)
  //         .fields.getByInternalNameOrTitle(internalName)
  //         .select('InternalName', 'TypeAsString', 'FieldTypeKind')();
  //       schemaCache.set(key, field);
  //       return field;
  //     } catch {
  //       schemaCache.set(key, null);
  //       return null;
  //     }
  //   };

  //   const fieldExists = async (fieldName: string): Promise<boolean> => {
  //     const key = fieldName.toLowerCase();
  //     if (fieldExistsCache.has(key)) return fieldExistsCache.get(key)!;
  //     try {
  //       await sp.web.lists.getByTitle(listName)
  //         .fields.getByInternalNameOrTitle(fieldName)
  //         .select('InternalName')();
  //       fieldExistsCache.set(key, true);
  //       return true;
  //     } catch {
  //       fieldExistsCache.set(key, false);
  //       return false;
  //     }
  //   };

  //   const toNumeric = (v: unknown): number | null => {
  //     if (v === null || v === undefined || v === '' || v === 'null') return null;
  //     const n = Number(String(v).trim());
  //     return Number.isFinite(n) ? n : null;
  //   };

  //   for (const [key, value] of Object.entries(formData)) {
  //     // Get base name (strip Id) to check schema
  //     const baseFieldName = key.endsWith('Id') ? key.substring(0, key.length - 2) : key;
  //     const fieldSchema = await getFieldSchema(baseFieldName);

  //     if (!fieldSchema) continue;

  //     const isLookup = (fieldSchema.FieldTypeKind === 6) ||
  //       (fieldSchema.TypeAsString === 'Lookup' || fieldSchema.TypeAsString === 'LookupMulti');

  //     if (!isLookup) continue;

  //     const internalName = fieldSchema.InternalName || baseFieldName;
  //     const idFieldName = `${internalName}Id`;

  //     // Check if the list actually accepts this Id field
  //     const exists = await fieldExists(idFieldName);
  //     if (!exists) continue;

  //     // 1. Handle Multiple Lookups (Requires Array of Numbers)
  //     if (fieldSchema.TypeAsString === 'LookupMulti' || fieldSchema.FieldTypeKind === 7) {
  //       const rawValues = Array.isArray(value) ? value : (value ? String(value).split(',') : []);
  //       const ids = rawValues
  //         .map(v => toNumeric(v))
  //         .filter((v): v is number => v !== null);

  //       normalized[idFieldName] = ids; // Sending [2, 3]
  //       if (key !== idFieldName) delete normalized[key];
  //     }
  //     // 2. Handle Single Lookups (Requires a Single Number)
  //     else {
  //       const id = toNumeric(value);
  //       if (id !== null) {
  //         normalized[idFieldName] = id; // Sending 2 (as a number)
  //         if (key !== idFieldName) delete normalized[key];
  //       } else {
  //         // If value is empty, set to null to clear the lookup
  //         normalized[idFieldName] = null;
  //         if (key !== idFieldName) delete normalized[key];
  //       }
  //     }
  //   }

  //   return normalized;
  // }
  private async normalizeLookupFieldValues(
    formData: Record<string, any>,
    listName: string,
    sp: SPFI,
    parallelReads: boolean = false
  ): Promise<Record<string, any>> {
    const normalized: Record<string, any> = { ...formData };
    const schemaCache = new Map<string, any>();
    let allFieldSchemasRequest: Promise<any[]> | null = null;

    const getFieldSchema = async (internalName: string): Promise<any | null> => {
      const key = internalName.toLowerCase();

      if (schemaCache.has(key)) return schemaCache.get(key);

      try {
        // Use a safe query instead of getByInternalNameOrTitle which throws 400 for missing fields.
        const escaped = internalName.replace(/'/g, "''");
        const fieldCollection = sp.web.lists.getByTitle(listName).fields;
        const fields = await fieldCollection
          .filter(`InternalName eq '${escaped}' or Title eq '${escaped}'`)
          .select('InternalName', 'Title', 'TypeAsString', 'FieldTypeKind')();

        let field = fields && fields.length > 0 ? fields[0] : null;
        if (!field) {
          if (!allFieldSchemasRequest) {
            allFieldSchemasRequest = fieldCollection
              .select('InternalName', 'Title', 'TypeAsString', 'FieldTypeKind')
              .top(5000)();
          }
          const allFields = await allFieldSchemasRequest;
          const normalizedName = internalName.toLowerCase();
          const comparableName = internalName.replace(/[^a-z0-9]/gi, '').toLowerCase();
          const matchingFields = allFields.filter((candidate: any) => {
            const candidateInternalName = String(candidate?.InternalName || '');
            const candidateTitle = String(candidate?.Title || '');
            return candidateInternalName.toLowerCase() === normalizedName ||
              candidateTitle.toLowerCase() === normalizedName ||
              candidateInternalName.replace(/[^a-z0-9]/gi, '').toLowerCase() === comparableName ||
              candidateTitle.replace(/[^a-z0-9]/gi, '').toLowerCase() === comparableName;
          });
          field = matchingFields.length === 1 ? matchingFields[0] : null;
        }

        schemaCache.set(key, field);
        return field;
      } catch {
        schemaCache.set(key, null);
        return null;
      }
    };

    const resolveFieldSchema = async (key: string): Promise<any | null> => {
      const field = await getFieldSchema(key);
      if (field || !key.endsWith('Id')) return field;

      // Only treat "Id" as a lookup suffix after checking for a field named EmployeeId, for example.
      const lookup = await getFieldSchema(key.slice(0, -2));
      return lookup?.TypeAsString === 'Lookup' || lookup?.TypeAsString === 'LookupMulti' ? lookup : null;
    };

    const toNumeric = (v: any): number | null => {
      if (v === null || v === undefined || v === '') return null;
      // FIX: If it's an array, take the first element; otherwise use the value
      const val = Array.isArray(v) ? v[0] : v;
      const n = parseInt(String(val), 10);
      return isNaN(n) ? null : n;
    };

    // Warm the existing per-submit schema cache in bounded groups. Keep the
    // original key order for normalization and preserve the same query/fallback.
    if (parallelReads) {
      const uniqueFields = new Map<string, string>();
      for (const key of Object.keys(formData)) {
        if (key.startsWith('_') || key.endsWith('__radio')) continue;
        const cacheKey = key.toLowerCase();
        if (!uniqueFields.has(cacheKey)) uniqueFields.set(cacheKey, key);
      }
      const fields = Array.from(uniqueFields.values());
      const concurrency = 4;
      for (let i = 0; i < fields.length; i += concurrency) {
        await Promise.all(fields.slice(i, i + concurrency).map(key => resolveFieldSchema(key)));
      }
    }

    for (const key of Object.keys(formData)) {
      // Never attempt schema lookups for internal markers (file pending/files/etc.)
      if (key.startsWith('_')) {
        continue;
      }

      // UI-only helper: radio buttons created from selects (e.g., Evaluation__radio)
      if (key.endsWith('__radio')) {
        delete normalized[key];
        continue;
      }

      const value = formData[key];
      const fieldSchema = await resolveFieldSchema(key);

      if (!fieldSchema) {
        // Remove unknown fields to avoid SharePoint "property does not exist" errors on add/update.
        delete normalized[key];
        continue;
      }

      // Normalize to true InternalName to prevent casing/title mismatches (e.g., Closingdate vs ClosingDate)
      const schemaInternalName: string = fieldSchema.InternalName || key;
      let effectiveKey = key;
      if (schemaInternalName && schemaInternalName !== key) {
        normalized[schemaInternalName] = normalized[key];
        delete normalized[key];
        effectiveKey = schemaInternalName;
      }

      // IMPORTANT: Do NOT rely on FieldTypeKind for Lookup detection here.
      // In SharePoint, FieldTypeKind values can overlap/confuse (e.g., 6 is often Choice),
      // which can incorrectly convert Choice fields like "Status" into "StatusId".
      const isLookup = fieldSchema.TypeAsString === 'Lookup';
      const isMultiLookup = fieldSchema.TypeAsString === 'LookupMulti';

      if (isLookup || isMultiLookup) {
        const internalName = fieldSchema.InternalName;
        const idKey = internalName.endsWith('Id') ? internalName : `${internalName}Id`;

        // Remove the original key to prevent duplicate data issues
        delete normalized[effectiveKey];

        if (isMultiLookup) {
          // Force into an array of numbers
          let rawValues: any[] = [];
          if (Array.isArray(value)) rawValues = value;
          else if (typeof value === 'string') rawValues = value.split(',').map(s => s.trim());
          else rawValues = [value];

          normalized[idKey] = rawValues
            .map(v => parseInt(String(v), 10))
            .filter(v => !isNaN(v));
        }
        else {
          // SINGLE-LOOKUP FIX: Ensure it is a number, not [number]
          normalized[idKey] = toNumeric(value);
        }
      }
    }

    return normalized;
  }
  private formatFileSizeShort(bytes: number): string {
    if (!bytes || bytes <= 0) return '0 B';
    const k = 1024;
    const sizes = ['B', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    const v = bytes / Math.pow(k, i);
    const rounded = v >= 10 ? Math.round(v) : Math.round(v * 10) / 10;
    return `${rounded} ${sizes[i]}`;
  }

  private setInputFiles(input: HTMLInputElement, files: File[]): void {
    const dt = new DataTransfer();
    files.forEach(f => dt.items.add(f));
    input.files = dt.files;
  }

  private initializeImageFieldPreviews(container: HTMLElement): void {
    const imageInputs = container.querySelectorAll<HTMLInputElement>(
      'input[type="file"][data-preview-image]'
    );

    imageInputs.forEach((input) => {
      if (input.hasAttribute('data-image-preview-listener')) return;
      input.setAttribute('data-image-preview-listener', 'true');

      const fieldName = input.name;
      if (!fieldName) return;

      let preview = Array.from(
        container.querySelectorAll<HTMLImageElement>('img[data-image-preview-for]')
      ).find((image) => image.getAttribute('data-image-preview-for') === fieldName);

      if (!preview) {
        preview = document.createElement('img');
        preview.setAttribute('data-image-preview-for', fieldName);
        preview.alt = `${fieldName} preview`;
        preview.style.cssText = 'display:none;max-width:350px;max-height:300px;object-fit:contain;margin-top:12px;border:1px solid #ddd;border-radius:4px;';
        input.insertAdjacentElement('afterend', preview);
      }

      const originalSource = preview.getAttribute('src') || '';
      preview.style.display = originalSource ? '' : 'none';

      input.addEventListener('change', () => {
        const previousUrl = this.imagePreviewObjectUrls.get(input);
        if (previousUrl) {
          URL.revokeObjectURL(previousUrl);
          this.imagePreviewObjectUrls.delete(input);
        }

        const selectedFile = input.files?.[0];
        if (!selectedFile) {
          if (originalSource) {
            preview!.src = originalSource;
            preview!.style.display = '';
          } else {
            preview!.removeAttribute('src');
            preview!.style.display = 'none';
          }
          return;
        }

        if (selectedFile.type && !selectedFile.type.startsWith('image/')) return;

        const objectUrl = URL.createObjectURL(selectedFile);
        this.imagePreviewObjectUrls.set(input, objectUrl);
        preview!.src = objectUrl;
        preview!.style.display = 'block';
      });
    });
  }

  private clearImageFieldPreviewUrls(): void {
    this.imagePreviewObjectUrls.forEach((url) => URL.revokeObjectURL(url));
    this.imagePreviewObjectUrls.clear();
  }

  private initializeFileUploadUI(container: HTMLElement): void {
    this.initializeImageFieldPreviews(container);

    const attachmentsField = this.config.attachmentsFieldName || 'Attachments';
    const fileInput = container.querySelector(`input[name="${attachmentsField}"][type="file"]`) as HTMLInputElement | null;
    if (!fileInput) {
      return;
    }

    const isManageCareerUpload = this.isManageCareerPage();
    const allowMultipleFiles = !isManageCareerUpload;

    if (allowMultipleFiles) {
      fileInput.setAttribute('multiple', 'multiple');
    } else {
      fileInput.removeAttribute('multiple');
    }

    const alreadyInitialized = fileInput.hasAttribute('data-dynamic-crud-file-ui');
    if (!alreadyInitialized) {
      fileInput.setAttribute('data-dynamic-crud-file-ui', 'true');
    }

    const getSelectedFiles = (): File[] => {
      const anyInput = fileInput as any;
      return (anyInput._dynamicCrudSelectedFiles as File[] | undefined) || [];
    };
    const setSelectedFiles = (files: File[]): void => {
      const anyInput = fileInput as any;
      anyInput._dynamicCrudSelectedFiles = files;
      this.setInputFiles(fileInput, files);
    };

    const mergeSelectedFiles = (incomingFiles: File[]): File[] => {
      if (!allowMultipleFiles) {
        return incomingFiles.slice(0, 1);
      }

      const existingFiles = getSelectedFiles();
      const mergedFiles = [...existingFiles];
      const seen = new Set(existingFiles.map((file) => `${file.name}::${file.size}::${file.lastModified}`));

      incomingFiles.forEach((file) => {
        const key = `${file.name}::${file.size}::${file.lastModified}`;
        if (seen.has(key)) {
          return;
        }

        seen.add(key);
        mergedFiles.push(file);
      });

      return mergedFiles;
    };

    const getValidationErrors = (): string[] => {
      const anyInput = fileInput as any;
      return (anyInput._dynamicCrudValidationErrors as string[] | undefined) || [];
    };
    const setValidationErrors = (errors: string[]): void => {
      (fileInput as any)._dynamicCrudValidationErrors = errors;
    };

    // Validation is opt-in via data-max-size-mb.
    // Fallback to 5MB for forms that use document-library attachments (Cases/Jobs) and Vacancies,
    // so oversized files are rejected immediately in the modal.
    const maxSizeMBAttr = fileInput.getAttribute('data-max-size-mb');
    const isVacanciesForm = String(this.config.itemsList || '').toLowerCase() === 'vacancies';
    const hasDocumentAttachmentFlow = !!this.config.documentLibraryName || !!this.config.caseAttachmentsLookupField;
    const shouldApplyDefaultMaxSize = isVacanciesForm || hasDocumentAttachmentFlow;
    const effectiveMaxSizeMB = maxSizeMBAttr !== null
      ? (parseFloat(maxSizeMBAttr) || 5)
      : (shouldApplyDefaultMaxSize ? 5 : null);
    const MAX_FILE_SIZE_BYTES: number | null = effectiveMaxSizeMB !== null
      ? effectiveMaxSizeMB * 1024 * 1024
      : null;

    const getAcceptedExtensions = (): Set<string> => {
      const acceptAttr = fileInput.getAttribute('accept') || '';
      if (!acceptAttr.trim()) return new Set<string>();
      return new Set<string>(
        acceptAttr.split(',')
          .map(s => s.trim().toLowerCase())
          .filter(s => s.startsWith('.'))
          .map(s => s.slice(1))
      );
    };

    const validateFiles = (files: File[]): { valid: File[]; errors: string[] } => {
      // No validation configured for this form — accept everything
      if (MAX_FILE_SIZE_BYTES === null) {
        return { valid: files, errors: [] };
      }
      const allowedExts = getAcceptedExtensions();
      const valid: File[] = [];
      const errors: string[] = [];
      files.forEach(f => {
        const ext = f.name.includes('.') ? f.name.split('.').pop()!.toLowerCase() : '';
        if (allowedExts.size > 0 && !allowedExts.has(ext)) {
          errors.push(this.config.isArabic
            ? `"${f.name}": نوع الملف غير مسموح به`
            : `"${f.name}": file type not allowed`);
          return;
        }
        if (f.size > MAX_FILE_SIZE_BYTES) {
          errors.push(this.config.isArabic
            ? `"${f.name}": حجم الملف يتجاوز الحد الأقصى البالغ ${effectiveMaxSizeMB} ميغابايت (${this.formatFileSizeShort(f.size)})`
            : `"${f.name}": exceeds the ${effectiveMaxSizeMB} MB size limit (${this.formatFileSizeShort(f.size)})`);
          return;
        }
        valid.push(f);
      });
      return { valid, errors };
    };

    const ensureListContainer = (): HTMLElement => {
      let list = container.querySelector('#fileList') as HTMLElement | null;
      if (!list) {
        list = document.createElement('div');
        list.id = 'fileList';
        list.style.marginTop = '10px';
        fileInput.parentElement?.appendChild(list);
      }
      return list;
    };

    const renderSelected = (): void => {
      const list = ensureListContainer();
      const files = getSelectedFiles();

      const selectedWrap = document.createElement('div');
      selectedWrap.className = 'dynamic-crud-selected-files';

      const title = document.createElement('div');
      title.style.fontWeight = 'bold';
      title.style.marginBottom = '8px';
      title.textContent = this.config.isArabic
        ? (allowMultipleFiles ? 'الملفات المحددة:' : 'الملف المحدد:')
        : (allowMultipleFiles ? 'Selected Files:' : 'Selected File:');
      selectedWrap.appendChild(title);

      if (files.length === 0) {
        const empty = document.createElement('div');
        empty.style.opacity = '0.7';
        empty.textContent = this.config.isArabic ? 'لا توجد ملفات محددة' : 'No files selected';
        selectedWrap.appendChild(empty);
      } else {
        files.forEach((f, idx) => {
          const card = document.createElement('div');
          card.className = 'cv-current cv-selected';
          card.id = `cvCurrentWrap-selected-${Date.now()}-${idx}`;
          card.style.display = 'block';
          const safeName = f.name.replace(/</g, '&lt;').replace(/>/g, '&gt;');
          const objectUrl = URL.createObjectURL(f);
          card.innerHTML = `
            <div class="d-flex">
              <div class="cv-selected-left d-flex gap-3 align-items-center">
                <div class="cv-icon">
                  <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
                    <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
                  </svg>
                </div>
                <div class="d-flex flex-column gap-2">
                  <div class="cv-filename">${safeName}</div>
                  <div class="cv-filesize">${this.formatFileSizeShort(f.size)}</div>
                </div>
              </div>
              <div class="justify-content-end align-items-center d-flex gap-2">
                <a class="cv-tile" href="${objectUrl}" rel="noopener" target="_blank" download="${safeName}">
                  <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"/>
                  </svg>
                </a>
                <button type="button" class="cv-selected-clear" aria-label="${this.config.isArabic ? 'إزالة الملف' : 'Remove file'}">
                  <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" stroke-width="1.5"/>
                    <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
                  </svg>
                </button>
              </div>
            </div>
          `;
          (card.querySelector('.cv-selected-clear') as HTMLButtonElement).addEventListener('click', () => {
            const cur = getSelectedFiles();
            const next = cur.filter((_, i) => i !== idx);
            setSelectedFiles(next);
            renderSelected();

            const form = container.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
            if (form) {
              this.updateSubmitButtonState(form, true);
            }
          });
          selectedWrap.appendChild(card);
        });
      }

      const existing = list.querySelector('.existing-attachments-container');
      list.innerHTML = '';
      if (existing) {
        list.appendChild(existing);
      }

      const validationErrors = getValidationErrors();
      if (validationErrors.length > 0) {
        const errorWrap = document.createElement('div');
        errorWrap.className = 'dynamic-crud-file-errors';
        errorWrap.style.cssText = 'margin-bottom:8px;padding:8px 12px;background:#FFF3CD;border:1px solid #FFEAA7;border-radius:6px;';
        validationErrors.forEach(msg => {
          const p = document.createElement('div');
          p.style.cssText = 'color:#856404;font-size:12px;margin-bottom:2px;';
          p.textContent = '\u26a0 ' + msg;
          errorWrap.appendChild(p);
        });
        list.appendChild(errorWrap);
      }

      list.appendChild(selectedWrap);
    };


    if (!alreadyInitialized) {
      fileInput.addEventListener('change', () => {
        const newlyPicked = fileInput.files ? Array.from(fileInput.files) : [];
        if (newlyPicked.length === 0) return;
        const { valid, errors } = validateFiles(newlyPicked);
        setValidationErrors(errors);
        const merged = mergeSelectedFiles(valid);
        // Always sync the input file list so rejected files are removed.
        setSelectedFiles(merged);
        if (errors.length > 0) {
          fileInput.setCustomValidity(this.config.isArabic ? 'ملفات غير صالحة. تحقق من النوع والحجم.' : 'Invalid files selected. Check file type and size.');
          this.displayFieldError(fileInput, fileInput.validationMessage);
        } else {
          fileInput.setCustomValidity('');
          this.clearFieldError(fileInput);
        }
        renderSelected();
      });
    }

    // Enable drag & drop on the upload box if present.
    // This intentionally routes dropped files through the same merge+render logic as the input change handler.
    const findDropTarget = (): HTMLElement | null => {
      // Common template uses: <label class="upload-box" id="uploadBox" for="Attachments">...
      const byId = container.querySelector('#uploadBox') as HTMLElement | null;
      if (byId) return byId;

      // Prefer label bound to this input (works when attachmentsFieldName changes)
      if (fileInput.id) {
        const byFor = container.querySelector(`label[for="${CSS.escape(fileInput.id)}"]`) as HTMLElement | null;
        if (byFor) return byFor;
      }

      // Fallback: nearest visual upload wrapper
      const byClass = container.querySelector('.upload-box') as HTMLElement | null;
      if (byClass) return byClass;

      return null;
    };

    const wireUploadPickerTrigger = (): void => {
      const dropTarget = findDropTarget();
      if (!dropTarget) {
        return;
      }

      const uploadContent = dropTarget.querySelector('.upload-content') as HTMLElement | null;
      if (!uploadContent) {
        return;
      }

      if (dropTarget.tagName.toLowerCase() === 'label' && dropTarget.hasAttribute('for')) {
        dropTarget.removeAttribute('for');
      }

      if (!dropTarget.hasAttribute('data-dynamic-crud-upload-click-guard')) {
        dropTarget.setAttribute('data-dynamic-crud-upload-click-guard', 'true');
        dropTarget.addEventListener('click', (e: MouseEvent) => {
          const target = e.target as HTMLElement | null;
          if (!target) {
            return;
          }

          const isFileInputClick = target === fileInput || !!target.closest('input[type="file"]');
          const allowedTarget = isFileInputClick
            ? target
            : target.closest('.upload-content, .cv-selected-clear, .cv-tile');
          if (!allowedTarget) {
            e.preventDefault();
            e.stopPropagation();
          }
        }, true);
      }

      if (!uploadContent.hasAttribute('data-dynamic-crud-picker-trigger')) {
        uploadContent.setAttribute('data-dynamic-crud-picker-trigger', 'true');
        uploadContent.setAttribute('role', 'button');
        uploadContent.setAttribute('tabindex', '0');

        uploadContent.addEventListener('click', (e: MouseEvent) => {
          e.preventDefault();
          e.stopPropagation();
          fileInput.click();
        });

        uploadContent.addEventListener('keydown', (e: KeyboardEvent) => {
          if (e.key !== 'Enter' && e.key !== ' ') {
            return;
          }

          e.preventDefault();
          e.stopPropagation();
          fileInput.click();
        });
      }
    };

    wireUploadPickerTrigger();


    if (!alreadyInitialized) {
      const dropTarget = findDropTarget();
      if (dropTarget) {
        const boundKey = 'data-dynamic-crud-dnd';
        if (!dropTarget.hasAttribute(boundKey)) {
          dropTarget.setAttribute(boundKey, 'true');

          const prevent = (e: DragEvent) => {
            e.preventDefault();
            e.stopPropagation();
          };

          ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(evt => {
            dropTarget.addEventListener(evt, prevent as any);
          });

          dropTarget.addEventListener('drop', (e: DragEvent) => {
            prevent(e);
            const dt = e.dataTransfer;
            const dropped = dt && dt.files ? Array.from(dt.files) : [];
            if (dropped.length === 0) return;
            const { valid, errors } = validateFiles(dropped);
            setValidationErrors(errors);
            const merged = mergeSelectedFiles(valid);
            // Always sync the input file list so rejected files are removed.
            setSelectedFiles(merged);
            if (errors.length > 0) {
              fileInput.setCustomValidity(this.config.isArabic ? 'ملفات غير صالحة. تحقق من النوع والحجم.' : 'Invalid files selected. Check file type and size.');
              this.displayFieldError(fileInput, fileInput.validationMessage);
            } else {
              fileInput.setCustomValidity('');
              this.clearFieldError(fileInput);
            }
            renderSelected();
          });
        }
      }
    }

    // Initial render (important for edit forms where existing attachments may be shown)
    renderSelected();
  }

  /**
   * Update configuration (useful when props change)
   */
  public updateConfig(config: Partial<IModalConfig>): void {
    if ((config.context !== undefined && config.context !== this.config.context) ||
        (config.siteRoot !== undefined && config.siteRoot !== this.config.siteRoot)) {
      this.vacancyFields.clear();
      this.lookupMetadata.clear();
      this.lookupRows.clear();
      this.lookupWebUrls.clear();
      this._lookupBilingualCache.clear();
      this.fieldMaxLengthRequests.clear();
    }
    this.config = { ...this.config, ...config };
    console.log('[DynamicModalService] Config updated', {
      isAnnouncementForm: this.config.isAnnouncementForm,
      isAnnouncementArchiveForm: this.config.isAnnouncementArchive,
      beforeSubmit: this.config.beforeSubmit,
      AnnouncementTestEmail: this.config.AnnouncementTestEmail,
      hasTemplate: !!this.config.createFormTemplate,
      templateLength: this.config.createFormTemplate?.length || 0
    });
  }

  /**
   * Attach event listeners to all elements with modal trigger classes
   */
  public async attachModalListeners(): Promise<void> {
    

    this.ensureActionsDropdownStyles();

    // Remove existing listeners first
    this.detachModalListeners();

    // Attach create modal listeners
    const createElements = document.querySelectorAll('.open-create-modal, [data-modal="create"]');
    

    createElements.forEach(element => {
      if (!element.hasAttribute('data-modal-listener')) {
        const handler = (e: Event) => {
          e.preventDefault();
          e.stopPropagation();
          void this.openCreateModal();
        };
        element.addEventListener('click', handler);
        element.setAttribute('data-modal-listener', 'create');
        this.handlers.set(element, handler);
      }
    });

    // Attach edit modal listeners
    const editElements = document.querySelectorAll('.element-modal-edit, .open-edit-modal, [data-modal="edit"]');
    editElements.forEach(element => {
      if (!element.hasAttribute('data-modal-listener')) {
        const handler = (e: Event) => {
          e.preventDefault();
          e.stopPropagation();

          const clickedEl = (e.currentTarget as Element | null) || element;
          const resolvedItemId = this.getItemIdFromElement(clickedEl);
          if (!resolvedItemId) return;

          void this.openEditModal(resolvedItemId);
        };
        element.addEventListener('click', handler);
        element.setAttribute('data-modal-listener', 'edit');
        this.handlers.set(element, handler);
      }
    });

    // Attach delete confirmation modal listeners
    const deleteElements = document.querySelectorAll('.element-delete, [data-crud-action="delete"]');
    

    // Check delete permission if callback is provided
    let hasDeletePermission = true;
    if (this.config.checkDeletePermission) {
      try {
        
        hasDeletePermission = await this.config.checkDeletePermission();
        
      } catch (error) {
        console.error('[DynamicModalService] Error checking delete permission:', error);
        hasDeletePermission = false; // Deny on error for safety
      }
    } else {
      
    }

    deleteElements.forEach(element => {
      if (!hasDeletePermission) {
        // Hide delete button from DOM entirely when user lacks permission
        (element as HTMLElement).style.display = 'none';
        (element as HTMLElement).setAttribute('aria-hidden', 'true');
        (element as HTMLElement).setAttribute('data-delete-hidden', 'true');
        (element as HTMLElement).classList.add('element-delete--hidden');
        return;
      }
      if (!element.hasAttribute('data-delete-listener')) {
          const handler = async (e: Event) => {
            e.preventDefault();
            e.stopPropagation();

            const clickedEl = (e.currentTarget as Element | null) || element;
            const resolvedItemId = this.getItemIdFromElement(clickedEl);
            if (!resolvedItemId) return;

            

            // Double-check permissions on click (in case they changed or check failed initially)
            if (this.config.checkDeletePermission) {
              try {
                const hasPermission = await this.config.checkDeletePermission();
                if (!hasPermission) {
                  console.warn('[DynamicModalService] ❌ Delete permission denied on click');
                  const isArabic = this.config.isArabic || false;
                  this.displayFormError(isArabic
                    ? "ليس لديك صلاحية لحذف العناصر. يجب أن تكون مالك الموقع أو عضواً في المجموعة المحددة."
                    : "You do not have permission to delete items. You must be a site owner or a member of the specified group.");
                  return;
                }
                
              } catch (error) {
                console.error('[DynamicModalService] Error checking permission on click:', error);
                const isArabic = this.config.isArabic || false;
                this.displayFormError(isArabic
                  ? "حدث خطأ أثناء التحقق من الصلاحيات"
                  : "An error occurred while checking permissions");
                return;
              }
            }

            
            this.openDeleteConfirmationModal(resolvedItemId);
          };
          element.addEventListener('click', handler);
          element.setAttribute('data-delete-listener', 'delete');
          this.handlers.set(element, handler);
        }
    });

    // Attach comment modal listeners
    const commentElements = document.querySelectorAll('.open-comment-modal, [data-modal="comment"], .element-comment');
    
    commentElements.forEach(element => {
      if (!element.hasAttribute('data-modal-listener')) {
        const handler = (e: Event) => {
          e.preventDefault();

          const clickedEl = (e.currentTarget as Element | null) || element;
          const resolvedItemId = this.getItemIdFromElement(clickedEl);
          if (!resolvedItemId) return;

          this.openCommentModal(resolvedItemId);
        };
        element.addEventListener('click', handler);
        element.setAttribute('data-modal-listener', 'comment');
        this.handlers.set(element, handler);
      }
    });
    const cloneElements = document.querySelectorAll('.element-modal-clone');
    cloneElements.forEach(element => {
      if (!element.hasAttribute('data-modal-listener')) {
        const itemId = this.getItemIdFromElement(element);
        if (itemId) {
          const handler = (e: Event) => {
            e.preventDefault();
            e.stopPropagation();
            // Call a modified version of openEditModal or pass a flag
            void this.openEditAsNewModal(itemId);
          };
          element.addEventListener('click', handler);
          element.setAttribute('data-modal-listener', 'clone');
          this.handlers.set(element, handler);
        }
      }
    });

    const closeActiveActionsDropdown = (): void => {
      if (this.activeActionsDropdown) {
        this.activeActionsDropdown.classList.remove('is-open');
        this.activeActionsDropdown.style.display = '';
        this.activeActionsDropdown.style.left = '';
        this.activeActionsDropdown.style.top = '';
        this.activeActionsDropdown.style.right = '';
        this.activeActionsDropdown.style.bottom = '';
        this.activeActionsDropdown.style.transform = '';
        this.activeActionsDropdown.style.transformOrigin = '';
        this.activeActionsDropdown.style.visibility = '';
        this.activeActionsDropdown.style.position = '';
        this.activeActionsDropdown.style.zIndex = '';
        this.activeActionsDropdown.style.width = '';
        this.activeActionsDropdown.style.minWidth = '';
        this.activeActionsDropdown.style.maxWidth = '';
        this.activeActionsDropdown.style.whiteSpace = '';
        this.activeActionsDropdown.style.boxSizing = '';
      }
      this.activeActionsDropdown = null;
    };

    const positionDropdown = (trigger: HTMLElement, dropdown: HTMLElement): void => {
      dropdown.classList.add('is-open');
      dropdown.style.display = '';

      // Prefer "anchored" dropdown if markup provides a local wrapper (your template does).
      // Example: <div style="position: relative"> <button/> <div style="position: absolute">...</div></div>
      const wrapper = dropdown.parentElement as HTMLElement | null;
      const wrapperStyle = wrapper ? window.getComputedStyle(wrapper) : null;
      const dropdownStyle = window.getComputedStyle(dropdown);
      const canAnchorToWrapper = !!(wrapper && wrapper.contains(trigger) && wrapperStyle && wrapperStyle.position !== 'static' && dropdownStyle.position === 'absolute');

      // Ensure it can size to its content (avoid max-width: 100px issues)
      dropdown.style.boxSizing = 'border-box';
      dropdown.style.width = 'max-content';
      dropdown.style.minWidth = '160px';
      dropdown.style.maxWidth = '360px';
      dropdown.style.whiteSpace = 'nowrap';

      if (canAnchorToWrapper) {
        // Anchor to the trigger, but keep the menu inside the nearest overflow/scroll container.
        // Important: many layouts wrap the table in a div with overflow:auto; absolute menus can
        // cause that wrapper to become scrollable. We avoid that by using fixed positioning.
        const findOverflowContainer = (el: HTMLElement | null): HTMLElement | null => {
          let cur: HTMLElement | null = el;
          while (cur && cur !== document.body) {
            const cs = window.getComputedStyle(cur);
            const overflow = `${cs.overflow} ${cs.overflowX} ${cs.overflowY}`.toLowerCase();
            if (overflow.includes('auto') || overflow.includes('scroll') || overflow.includes('hidden')) {
              return cur;
            }
            cur = cur.parentElement;
          }
          return null;
        };

        const overflowContainer =
          (trigger.closest('.table-wrapper') as HTMLElement | null) ||
          findOverflowContainer(trigger.parentElement as HTMLElement | null) ||
          (trigger.closest('table') as HTMLElement | null) ||
          null;

        const containerRect = overflowContainer ? overflowContainer.getBoundingClientRect() : null;

        // If we have a real container rect, prefer fixed positioning clamped to it.
        // This prevents the dropdown from contributing to scrollbars/overflow.
        if (overflowContainer && containerRect) {
          dropdown.style.position = 'fixed';
          dropdown.style.zIndex = '10000';

          // Anchor to trigger (above/below) but stay within the overflow container bounds.
          // Use fixed positioning so the menu never affects the table wrapper scrollbars.
          dropdown.style.visibility = 'hidden';
          dropdown.style.left = '';
          dropdown.style.right = '';
          dropdown.style.top = '';
          dropdown.style.bottom = '';
          dropdown.style.transformOrigin = '';
          dropdown.style.transform = 'translate(0px, 0px)';
          void dropdown.offsetHeight;

          const baseRect = dropdown.getBoundingClientRect();
          const triggerRect = trigger.getBoundingClientRect();
          const menuRect = dropdown.getBoundingClientRect();
          const pad = 8;

          const spaceBelow = containerRect.bottom - triggerRect.bottom;
          const spaceAbove = triggerRect.top - containerRect.top;
          const openUp = spaceBelow < (menuRect.height + pad) && spaceAbove > (menuRect.height + pad);

          // Prefer right-align to the trigger
          let left = triggerRect.right - menuRect.width;
          let top = openUp ? (triggerRect.top - menuRect.height) : triggerRect.bottom;

          // Clamp inside container bounds
          const minLeft = containerRect.left + pad;
          const maxLeft = containerRect.right - menuRect.width - pad;
          const minTop = containerRect.top + pad;
          const maxTop = containerRect.bottom - menuRect.height - pad;

          left = Math.max(minLeft, Math.min(left, maxLeft));
          top = Math.max(minTop, Math.min(top, maxTop));

          // Position using ONLY transform (no inline left/right/top/bottom).
          dropdown.style.transformOrigin = openUp ? 'bottom right' : 'top right';
          const dx = left - baseRect.left;
          const dy = top - baseRect.top;
          dropdown.style.transform = `translate(${Math.round(dx)}px, ${Math.round(dy)}px)`;
          dropdown.style.visibility = '';

          return;
        }

        // Default case: absolute positioning within wrapper
        dropdown.style.position = 'absolute';
        dropdown.style.zIndex = '1000';

        // Initial (default): open down, right-aligned to trigger.
        dropdown.style.right = '0';
        dropdown.style.left = '';
        dropdown.style.top = '100%';
        dropdown.style.bottom = '';

        // Measure with the default placement applied
        void dropdown.offsetHeight;

        const triggerRect = trigger.getBoundingClientRect();
        const dropdownRect = dropdown.getBoundingClientRect();
        const wrapperRect = wrapper ? wrapper.getBoundingClientRect() : null;

        const bounds = containerRect || {
          left: 0,
          right: window.innerWidth,
          top: 0,
          bottom: window.innerHeight
        };

        const spaceBelow = bounds.bottom - triggerRect.bottom;
        const spaceAbove = triggerRect.top - bounds.top;
        const dropdownHeight = dropdownRect.height;
        const pad = 10;

        // Flip up if needed
        const shouldOpenUp = spaceBelow < (dropdownHeight + pad) && spaceAbove > (dropdownHeight + pad);
        if (shouldOpenUp) {
          dropdown.style.top = '';
          dropdown.style.bottom = '100%';
          void dropdown.offsetHeight;
        }

        // Clamp horizontally within bounds
        const finalDropdownRect = dropdown.getBoundingClientRect();
        if (wrapperRect) {
          const overLeft = bounds.left - finalDropdownRect.left;
          const overRight = finalDropdownRect.right - bounds.right;

          if (overLeft > 0) {
            dropdown.style.right = '';
            const desiredLeft = Math.max(0, bounds.left - wrapperRect.left);
            dropdown.style.left = `${Math.round(desiredLeft)}px`;
          } else if (overRight > 0) {
            dropdown.style.left = '';
            const desiredRight = Math.max(0, wrapperRect.right - bounds.right);
            dropdown.style.right = `${Math.round(desiredRight)}px`;
          }
        }

        return;
      }

      // Fallback: fixed positioning for other/legacy markup
      dropdown.style.position = 'fixed';
      dropdown.style.zIndex = '10000';

      // Measure after forcing visible
      dropdown.style.left = '-9999px';
      dropdown.style.top = '-9999px';
      void dropdown.offsetHeight;

      const triggerRect = trigger.getBoundingClientRect();
      const dropdownRect = dropdown.getBoundingClientRect();

      const viewportW = window.innerWidth;
      const viewportH = window.innerHeight;

      const table = trigger.closest('table') as HTMLElement | null;
      const tableRect = table ? table.getBoundingClientRect() : null;

      const minLeft = Math.max(0, tableRect ? tableRect.left : 0);
      const maxLeft = Math.min(viewportW, tableRect ? tableRect.right : viewportW) - dropdownRect.width;
      const minTop = Math.max(0, tableRect ? tableRect.top : 0);
      const maxTop = Math.min(viewportH, tableRect ? tableRect.bottom : viewportH) - dropdownRect.height;

      // Anchor to trigger (prefer below-left), clamp to viewport/table
      let left = triggerRect.left;
      let top = triggerRect.bottom;

      if (top + dropdownRect.height > (tableRect ? Math.min(viewportH, tableRect.bottom) : viewportH)) {
        top = triggerRect.top - dropdownRect.height;
      }

      // If it overflows right, align to trigger's right edge
      if (left + dropdownRect.width > (tableRect ? Math.min(viewportW, tableRect.right) : viewportW)) {
        left = triggerRect.right - dropdownRect.width;
      }

      left = Math.max(minLeft, Math.min(left, maxLeft));
      top = Math.max(minTop, Math.min(top, maxTop));

      dropdown.style.left = `${Math.round(left)}px`;
      dropdown.style.top = `${Math.round(top)}px`;
    };

    const normalizeActionsMenu = (triggerEl: HTMLElement, dropdown: HTMLElement): void => {
      const wrapper = dropdown.parentElement as HTMLElement | null;
      if (wrapper) wrapper.classList.add('dynamic-crud-actions-wrapper');
      triggerEl.classList.add('dynamic-crud-actions-trigger');
      dropdown.classList.add('dynamic-crud-actions-menu');

      // style reset: allow CSS classes to drive appearance
      triggerEl.removeAttribute('style');
      dropdown.removeAttribute('style');

      const items = dropdown.querySelectorAll('.dynamic-crud-actions-item, .element-modal-edit, .element-delete') as NodeListOf<HTMLElement>;
      items.forEach((btn) => {
        btn.classList.add('dynamic-crud-actions-item');
        if (btn.classList.contains('element-delete')) {
          btn.classList.add('is-danger');
        }
        const isDeleteBtn = btn.classList.contains('element-delete') || btn.getAttribute('data-crud-action') === 'delete';
        const isHidden = btn.style.display === 'none' || btn.getAttribute('aria-hidden') === 'true' || btn.hasAttribute('data-delete-hidden') || btn.classList.contains('element-delete--hidden');
        btn.removeAttribute('style');
        if (isDeleteBtn && isHidden) {
          btn.style.display = 'none';
          btn.setAttribute('aria-hidden', 'true');
          btn.setAttribute('data-delete-hidden', 'true');
          btn.classList.add('element-delete--hidden');
        }
      });

      triggerEl.setAttribute('data-actions-trigger', 'true');
      dropdown.setAttribute('data-actions-dropdown', 'true');
      wrapper?.setAttribute('data-actions-wrapper', 'true');

      // Prevent inline onclick from interfering
      try {
        triggerEl.removeAttribute('onclick');
        dropdown.removeAttribute('onclick');
      } catch (_) {
        // ignore
      }
    };

    // ✅ Delegated toggling: works even if rows are re-rendered after initial attachment.
    if (!this.actionsDropdownToggleHandler) {
      this.actionsDropdownToggleHandler = (e: MouseEvent) => {
        const target = e.target as HTMLElement | null;
        if (!target) return;

        // Ignore comment triggers (mobile cards can place comment and actions in the same container)
        if (target.closest('.element-comment, .open-comment-modal, [data-modal="comment"]')) {
          return;
        }

        // Never intercept clicks on the actual menu items (Edit/Delete).
        // These have their own listeners and must be allowed to run.
        if (target.closest('.element-modal-edit, .element-delete')) {
          return;
        }

        // Do NOT intercept clicks inside the dropdown menu itself.
        // Otherwise we preventDefault/stopPropagation and the Edit/Delete handlers won't run.
        if (target.closest('[data-actions-dropdown="true"]')) {
          return;
        }

        // Prefer explicit triggers if already marked
        let triggerEl = target.closest('[data-actions-trigger="true"]') as HTMLElement | null;

        // Otherwise detect a button that has a sibling dropdown containing the actions
        if (!triggerEl) {
          const btn = target.closest('button') as HTMLButtonElement | null;
          if (!btn) return;

          // Guard: never treat Edit/Delete buttons as the dropdown trigger.
          if (btn.classList.contains('element-modal-edit') || btn.classList.contains('element-delete')) {
            return;
          }

          const isMenuLikeTrigger =
            btn.getAttribute('aria-haspopup') === 'menu' ||
            btn.classList.contains('dynamic-crud-actions-trigger') ||
            !!btn.closest('[data-actions-wrapper="true"], .dynamic-crud-actions-wrapper');

          if (!isMenuLikeTrigger) return;

          const parent = btn.parentElement as HTMLElement | null;
          const candidate = parent
            ? ((parent.querySelector('.dynamic-crud-actions-menu') || parent.querySelector('[role="menu"]')) as HTMLElement | null)
            : null;
          const hasActions = !!candidate && (candidate.querySelector('button, a, [role="menuitem"], .element-modal-edit, .element-delete') != null);
          if (!hasActions) return;

          triggerEl = btn;
        }

        // Resolve dropdown relative to trigger
        const wrapper = triggerEl.parentElement as HTMLElement | null;
        const dropdown = (wrapper
          ? ((wrapper.querySelector('.dynamic-crud-actions-menu') || wrapper.querySelector('[role="menu"]')) as HTMLElement | null)
          : null);
        if (!dropdown) return;

        normalizeActionsMenu(triggerEl, dropdown);

        e.preventDefault();
        e.stopPropagation();

        const isOpen = dropdown.classList.contains('is-open');
        if (this.activeActionsDropdown && this.activeActionsDropdown !== dropdown) {
          closeActiveActionsDropdown();
        }

        if (isOpen) {
          closeActiveActionsDropdown();
          return;
        }

        this.activeActionsDropdown = dropdown;
        positionDropdown(triggerEl, dropdown);
      };

      document.addEventListener('click', this.actionsDropdownToggleHandler, true);
    }

    if (!this.actionsDropdownDocHandler) {
      this.actionsDropdownDocHandler = (e: Event) => {
        if (!this.activeActionsDropdown) return;
        const target = e.target as HTMLElement | null;
        if (!target) {
          closeActiveActionsDropdown();
          return;
        }
        const clickedInsideDropdown = !!target.closest('[data-actions-dropdown="true"]');
        const clickedTrigger = !!target.closest('[data-actions-trigger="true"]');
        if (!clickedInsideDropdown && !clickedTrigger) {
          closeActiveActionsDropdown();
        }
      };
      document.addEventListener('click', this.actionsDropdownDocHandler, true);
    }

    if (!this.actionsDropdownScrollHandler) {
      this.actionsDropdownScrollHandler = () => {
        closeActiveActionsDropdown();
      };
      window.addEventListener('scroll', this.actionsDropdownScrollHandler, true);
    }

    if (!this.actionsDropdownResizeHandler) {
      this.actionsDropdownResizeHandler = () => {
        closeActiveActionsDropdown();
      };
      window.addEventListener('resize', this.actionsDropdownResizeHandler);
    }

  }
  /***
   * Clone Element From existing
   * 
   */
  /**
 * Opens a modal with existing item data but submits as a NEW item
 */
  private async openEditAsNewModal(itemId: number): Promise<void> {
    
    const formTemplate = (this.config.createFormTemplate || this.config.editFormTemplate || '').trim();
    const cloneFormConditions = this.config.createFormConditions || this.config.editFormConditions;

    // 1. QUICK VALIDATION
    if (!formTemplate || formTemplate.length === 0) {
      console.warn('[DynamicModalService] Edit form template is empty or not configured');
      return;
    }
    if (!this.config.itemsList || !this.config.context) {
      console.error('[DynamicModalService] Configuration error - missing itemsList or context');
      return;
    }

    // 2. OPEN MODAL IMMEDIATELY WITH LOADING STATE
    this.renderModal({
      title: this.config.isArabic ? "جاري التحميل..." : "Loading...",
      body: `
      <div id="dynamic-modal-initial-loader" class="dynamiccrud-modal__loader" style="display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 40px;">
        <div class="spinner dynamiccrud-modal__spinner" style="border: 4px solid #f3f3f3; border-top: 4px solid #3498db; border-radius: 50%; width: 40px; height: 40px; animation: spin 1s linear infinite;"></div>
        <p style="margin-top: 15px;">${this.config.isArabic ? 'الرجاء الانتظار...' : 'Please wait...'}</p>
      </div>
      <style>@keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }</style>
      `,
      onSubmit: (formData: Record<string, unknown>) => this.handleFormSubmit(formData, 'create'),
      onClose: () => this.closeModal(),
      formConditions: cloneFormConditions,
      validationMode: 'submitOnly',
      deferLoadingLifecycle: true
    });

    try {
      // 3. START DATA FETCHING
      const { getSP } = await import("../pnpjsConfig");
      const targetSP: SPFI = getSP(this.config.context, this.config.siteRoot);

      // Fetch everything needed
      const [item, requiredFields, choiceFieldsData, lookupFieldsData] = await Promise.all([
        targetSP.web.lists.getByTitle(this.config.itemsList).items.getById(itemId).select('*')(),
        this.getRequiredFields(this.config.itemsList),
        this.fetchChoiceFields(this.config.itemsList),
        this.fetchLookupFields(this.config.itemsList)
      ]);

      // Initialize override from the item when present so edit opens in the correct language mode.
      // Legacy/SharePoint payloads can return boolean-like strings or numbers.
      const rawIsArabic = (item as any)?.IsArabic;
      const normalizedIsArabic = String(rawIsArabic ?? '').trim().toLowerCase();
      if (
        rawIsArabic === true ||
        rawIsArabic === 1 ||
        normalizedIsArabic === 'true' ||
        normalizedIsArabic === '1' ||
        normalizedIsArabic === 'yes' ||
        normalizedIsArabic === 'y'
      ) {
        this.runtimeArabicOverride = true;
      } else if (
        rawIsArabic === false ||
        rawIsArabic === 0 ||
        normalizedIsArabic === 'false' ||
        normalizedIsArabic === '0' ||
        normalizedIsArabic === 'no' ||
        normalizedIsArabic === 'n'
      ) {
        this.runtimeArabicOverride = false;
      } else {
        this.runtimeArabicOverride = null;
      }

      // 4. PROCESS TEMPLATE (Existing Logic)
      let processedTemplate = this.replaceDynamicPlaceholders(formTemplate, itemId);
      processedTemplate = this.markRequiredFieldsInTemplate(processedTemplate, requiredFields);
      processedTemplate = this.injectChoiceOptions(processedTemplate, choiceFieldsData);
      processedTemplate = this.injectLookupOptions(processedTemplate, lookupFieldsData);
      processedTemplate = this.populateEditForm(processedTemplate, item, requiredFields,
        await getImageAttachmentRoot(targetSP, this.config.itemsList, [item]));

      // 5. UPDATE THE MODAL BODY WITH THE ACTUAL FORM
      const modalContainer = document.getElementById('dynamic-crud-modal-container');
      if (modalContainer) {
        this.setValidationSuppressed(modalContainer, true);
        // Update Title
        const titleEl = modalContainer.querySelector('.modal-header h2, .modal-title');
        if (titleEl) titleEl.innerHTML = this.config.isArabic ? "اضافة العنصر" : "Send Announcement";

        // Replace Loader with actual Form Content
        const bodyContainer = (modalContainer.querySelector('#dynamic-crud-modal-body') as HTMLElement | null)
          || (modalContainer.querySelector('.modal-body') as HTMLElement | null);
        if (bodyContainer) {
          bodyContainer.innerHTML = this.renderForm(processedTemplate);
        }
      }

      // 6. ALL YOUR EXISTING POST-RENDER LOGIC (Unchanged)
      // Wrap in a function or leave as is to ensure DOM is updated
      const finalizeUI = async () => {
        const modalContainer = document.getElementById('dynamic-crud-modal-container');
        if (modalContainer && this.config.itemsList) {
          const richTextFields = this.config.richTextFields || [];
          richTextFields.forEach((fieldName: string) => {
            const textarea = modalContainer.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
            if (textarea && item[fieldName]) {
              const content = String(item[fieldName]);
              textarea.value = content;
              textarea.innerHTML = content;
              const escapedContent = content.replace(/"/g, '&quot;').replace(/'/g, '&#39;');
              textarea.setAttribute('data-initial-content', escapedContent);
              textarea.dispatchEvent(new Event('input', { bubbles: true }));
            }
          });

          if (this.config.documentLibraryName) {
            try {
              const existingAttachments = await this.loadExistingAttachments(itemId, targetSP);
              if (existingAttachments.length > 0) {
                this.renderExistingAttachments(modalContainer, existingAttachments);
              }
            } catch (attachmentsError: any) {
              console.error('[DynamicModalService] Error loading existing attachments:', attachmentsError);
            }
          }

          this.initializeFileUploadUI(modalContainer);

          this.initializeArabicToggle(modalContainer);

          // Initialize rich text editors FIRST - this creates the mount points
          await this.initializeRichText(modalContainer);

          // NOW populate rich text content - after editor is initialized
          // this.populateRichTextContent(modalContainer, item);

          setTimeout(async () => {
            if (modalContainer && this.config.itemsList) {
              await this.populateChoiceFields(modalContainer, this.config.itemsList, item);
              await this.populateLookupFields(modalContainer, this.config.itemsList, item);
            }
          }, 1000);

          this.convertSelectsToStaffIdeasDropdowns(modalContainer);
          this.markRequiredFieldsInDOM(modalContainer, requiredFields);
          this.initializeDateCalendars(modalContainer);
          this.initializeNumericFieldValidation(modalContainer);
          this.initializeLettersOnlyValidation(modalContainer);
          // this.populateRichTextContent(modalContainer, item);
          if (cloneFormConditions) {
            this.applyFormConditions(modalContainer, cloneFormConditions);
          }

          const formEl = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
          if (formEl) {
            this.attachInlineValidation(formEl, 'submitOnly');
          }

          await this.waitForModalPaint();

          // If your service uses an internal loading overlay as well, hide it here
          setTimeout(async () => {
            
            this.hideModalLoadingIndicators(modalContainer);
          }, 5000);
          //this.hideModalLoadingIndicators(modalContainer);

          // Final safety net to hide loader



        }
      };

      // Execute the finalization
      await finalizeUI();
      const currentModalContainer = document.getElementById('dynamic-crud-modal-container') as HTMLElement | null;
      if (currentModalContainer) {
        setTimeout(() => {
          this.clearAllValidationStateInContainer(currentModalContainer);
          this.setValidationSuppressed(currentModalContainer, false);
        }, 1000);
      }

    } catch (err: any) {
      console.error('[DynamicModalService] Error loading item for edit:', err);
      this.closeModal(); // Close on error so user isn't stuck on loader
    }
  }
  /**
   * Detach all modal event listeners
   */
  public detachModalListeners(): void {
    this.handlers.forEach((handler, element) => {
      element.removeEventListener('click', handler);
      element.removeAttribute('data-modal-listener');
      element.removeAttribute('data-modal-item-id');
      element.removeAttribute('data-delete-listener');
      element.removeAttribute('data-delete-item-id');
    });
    this.handlers.clear();

    if (this.actionsDropdownDocHandler) {
      document.removeEventListener('click', this.actionsDropdownDocHandler, true);
      this.actionsDropdownDocHandler = null;
    }
    if (this.actionsDropdownToggleHandler) {
      document.removeEventListener('click', this.actionsDropdownToggleHandler, true);
      this.actionsDropdownToggleHandler = null;
    }
    if (this.actionsDropdownScrollHandler) {
      window.removeEventListener('scroll', this.actionsDropdownScrollHandler, true);
      this.actionsDropdownScrollHandler = null;
    }
    if (this.actionsDropdownResizeHandler) {
      window.removeEventListener('resize', this.actionsDropdownResizeHandler);
      this.actionsDropdownResizeHandler = null;
    }
    this.activeActionsDropdown = null;
  }

  /**
   * Get item ID from element attributes
   */
  private getItemIdFromElement(element: Element): number | null {
    const itemId =
      element.getAttribute('data-item-id') ||
      element.getAttribute('data-id') ||
      element.getAttribute('data-modal-item-id') ||
      element.getAttribute('data-delete-item-id') ||
      element.getAttribute('data-crud-item-id') ||
      element.closest('[data-item-id]')?.getAttribute('data-item-id') ||
      element.closest('[data-modal-item-id]')?.getAttribute('data-modal-item-id') ||
      element.closest('[data-delete-item-id]')?.getAttribute('data-delete-item-id') ||
      element.closest('[data-crud-item-id]')?.getAttribute('data-crud-item-id') ||
      element.closest('tr')?.getAttribute('data-item-id');

    if (itemId) {
      const id = Number(itemId);
      return isNaN(id) ? null : id;
    }

    return null;
  }

  /**
   * Replace dynamic placeholders in form template
   * Supported placeholders:
   * - {{ItemId}} - Current item ID (for related lists)
   * - {{Editor.email}} - Current user's display name (kept for backward compatibility, but now uses display name)
   * - {{Date.now}} - Current date/time in ISO format
   */
  private replaceDynamicPlaceholders(template: string, itemId?: number | null): string {
    let processed = template;

    // Replace {{ItemId}}
    if (itemId !== null && itemId !== undefined) {
      processed = processed.replace(/\{\{ItemId\}\}/g, itemId.toString());
    }

    // Replace {{Editor.email}} with current user's display name (preferred) or email as fallback
    if (this.config.context && this.config.context.pageContext && this.config.context.pageContext.user) {
      const userName = this.config.context.pageContext.user.displayName ||
        this.config.context.pageContext.user.email ||
        this.config.context.pageContext.user.loginName ||
        '';
      processed = processed.replace(/\{\{Editor\.email\}\}/g, userName);
    }

    // Replace {{Date.now}} with current date/time in ISO format
    const nowISO = new Date().toISOString();
    processed = processed.replace(/\{\{Date\.now\}\}/g, nowISO);

    return processed;
  }

  /**
   * Open create modal with custom form template
   */
  public async openCreateModal(): Promise<void> {
    console.log('[DynamicModalService] Opening create modal', {
      hasTemplate: !!this.config.createFormTemplate,
      templateLength: this.config.createFormTemplate?.length || 0
    });
    this.runtimeArabicOverride = null;

    const formTemplate = (this.config.createFormTemplate || '').trim();

    // 1. Instant Validation
    if (!formTemplate || formTemplate.length === 0) {
      console.warn('[DynamicModalService] Form template is empty or not configured');
      return;
    }

    // 2. OPEN MODAL IMMEDIATELY WITH LOADING STATE
    this.renderModal({
      title: this.config.isArabic ? "جاري التحميل..." : "Loading...",
      body: `
      <div id="dynamic-modal-initial-loader" class="dynamiccrud-modal__loader" style="display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 50px;">
        <div class="spinner dynamiccrud-modal__spinner" style="border: 4px solid #f3f3f3; border-top: 4px solid #3498db; border-radius: 50%; width: 40px; height: 40px; animation: spin 1s linear infinite;"></div>
        <p style="margin-top: 15px; font-family: sans-serif;">${this.config.isArabic ? 'الرجاء الانتظار...' : 'Please wait...'}</p>
      </div>
      <style>@keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }</style>
    `,
      onSubmit: (formData: Record<string, unknown>) => this.handleFormSubmit(formData, 'create'),
      onClose: () => this.closeModal(),
      formConditions: this.config.createFormConditions,
      deferLoadingLifecycle: true
    });

    try {
      // 3. FETCH DATA IN BACKGROUND (Parallelized for speed)
      const [requiredFields, choiceFieldsData, lookupFieldsData] = await Promise.all([
        this.getRequiredFields(this.config.itemsList || ''),
        this.fetchChoiceFields(this.config.itemsList || ''),
        this.fetchLookupFields(this.config.itemsList || '')
      ]);

      // 4. PROCESS TEMPLATE
      
      let processedTemplate = this.replaceDynamicPlaceholders(formTemplate);
      processedTemplate = this.markRequiredFieldsInTemplate(processedTemplate, requiredFields);
      processedTemplate = this.injectChoiceOptions(processedTemplate, choiceFieldsData);
      processedTemplate = this.injectLookupOptions(processedTemplate, lookupFieldsData);

      // 5. UPDATE EXISTING MODAL DOM
      const modalContainer = document.getElementById('dynamic-crud-modal-container');
      if (modalContainer) {
        const isManageCareerVacancyCreate = (window?.location?.pathname || '').toLowerCase().includes('/english/admin/managecareer/sitepages/');

        // Update Title
        const titleEl = modalContainer.querySelector('.modal-header h2, .modal-title');
        if (titleEl) {
          titleEl.textContent = String(this.config.createFormTitle || '').trim() || (
            this.config.isArabic
              ? "إضافة حالة جديدة"
              : isManageCareerVacancyCreate ? "Add Vacancy" : (this.config.beforeSubmit === "true" ? "Send Announcement" : "Add Case")
          );
        }

        // Replace Loader with actual Form
        const bodyContainer = (modalContainer.querySelector('#dynamic-crud-modal-body') as HTMLElement | null)
          || (modalContainer.querySelector('.modal-body') as HTMLElement | null);
        if (bodyContainer) {
          bodyContainer.innerHTML = this.renderForm(processedTemplate);
        }

        // 6. INITIALIZE PLUGINS (Post-render logic)
        // Use a short timeout to ensure innerHTML is painted
        setTimeout(async () => {
          this.markRequiredFieldsInDOM(modalContainer, requiredFields);

          // Fallback: Populate fields if template injection didn't work
          await this.populateChoiceFields(modalContainer, this.config.itemsList || '');
          await this.populateLookupFields(modalContainer, this.config.itemsList || '');
          this.applyDefaultOpenStatus(modalContainer);

          this.initializeArabicToggle(modalContainer);

          this.convertSelectsToStaffIdeasDropdowns(modalContainer);

          // Initialize rich text editors and calendars
          await this.initializeRichText(modalContainer);
          const createForm = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
          if (createForm) this.applyArabicFormDirection(createForm, this.getEffectiveArabicFlag());
          this.initializeDateCalendars(modalContainer);
          this.initializeNumericFieldValidation(modalContainer);
          this.initializeLettersOnlyValidation(modalContainer);
          this.initializeFileUploadUI(modalContainer);

          if (this.config.createFormConditions) {
            this.applyFormConditions(modalContainer, this.config.createFormConditions);
          }

          const formEl = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
          if (formEl) {
            this.attachInlineValidation(formEl, 'inline');
          }

          await this.waitForModalPaint();

          // If your service uses an internal loading overlay as well, hide it here
          this.hideModalLoadingIndicators(modalContainer);
        }, 100);
      }

    } catch (err: any) {
      console.error('[DynamicModalService] Error loading create form data:', err);
      // Close modal on error so user isn't stuck with a spinner
      this.closeModal();
    }
  }

  /**
   * Open edit modal with item data pre-populated
   */
  private async openEditModal(itemId: number): Promise<void> {
    
    this.runtimeArabicOverride = null;
    const formTemplate = (this.config.editFormTemplate || '').trim();

    // 1. Instant Validation
    if (!formTemplate || formTemplate.length === 0) {
      console.warn('[DynamicModalService] Edit form template is empty or not configured');
      return;
    }
    if (!this.config.itemsList || !this.config.context) {
      console.error('[DynamicModalService] Configuration error - missing itemsList or context');
      return;
    }

    // 2. OPEN MODAL IMMEDIATELY (Shell First)
    // This gives the user instant feedback while PnPjs works in the background
    this.renderModal({
      title: this.config.isArabic ? "جاري التحميل..." : "Loading...",
      body: `
            <div id="dynamic-modal-initial-loader" class="dynamiccrud-modal__loader" style="display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 50px;">
                <div class="spinner dynamiccrud-modal__spinner" style="border: 4px solid #f3f3f3; border-top: 4px solid #3498db; border-radius: 50%; width: 40px; height: 40px; animation: spin 1s linear infinite;"></div>
                <p style="margin-top: 15px; font-family: sans-serif;">${this.config.isArabic ? 'الرجاء الانتظار...' : 'Please wait while loading data...'}</p>
            </div>
            <style>@keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }</style>
        `,
      onSubmit: (formData: Record<string, unknown>) => this.handleFormSubmit(formData, 'edit', undefined, itemId),
      onClose: () => this.closeModal(),
      formConditions: this.config.editFormConditions,
      deferLoadingLifecycle: true
    });

    try {
      // 3. FETCH DATA (Now running while modal is already visible)
      const { getSP } = await import("../pnpjsConfig");
      const targetSP: SPFI = getSP(this.config.context, this.config.siteRoot);

      // Fetch existing attachment data alongside other independent reads.
      // Rendering and upload UI initialization remain in their original order.
      const attachmentRead = this.config.documentLibraryName && this.isVacancyPerformanceScope(this.config.itemsList)
        ? this.loadExistingAttachments(itemId, targetSP)
        : undefined;

      // Fetch all dependencies in parallel for maximum speed
      const [item, requiredFields, choiceFieldsData, lookupFieldsData] = await Promise.all([
        targetSP.web.lists.getByTitle(this.config.itemsList).items.getById(itemId).select('*')(),
        this.getRequiredFields(this.config.itemsList),
        this.fetchChoiceFields(this.config.itemsList),
        this.fetchLookupFields(this.config.itemsList)
      ]);

      // Initialize override from the item when present so edit opens in the correct language mode.
      // Legacy/SharePoint payloads can return boolean-like strings or numbers.
      const rawIsArabic = (item as any)?.IsArabic;
      const normalizedIsArabic = String(rawIsArabic ?? '').trim().toLowerCase();
      if (
        rawIsArabic === true ||
        rawIsArabic === 1 ||
        normalizedIsArabic === 'true' ||
        normalizedIsArabic === '1' ||
        normalizedIsArabic === 'yes' ||
        normalizedIsArabic === 'y'
      ) {
        this.runtimeArabicOverride = true;
      } else if (
        rawIsArabic === false ||
        rawIsArabic === 0 ||
        normalizedIsArabic === 'false' ||
        normalizedIsArabic === '0' ||
        normalizedIsArabic === 'no' ||
        normalizedIsArabic === 'n'
      ) {
        this.runtimeArabicOverride = false;
      } else {
        this.runtimeArabicOverride = null;
      }

      // 4. PROCESS TEMPLATE (Your original logic)
      let processedTemplate = this.replaceDynamicPlaceholders(formTemplate, itemId);
      processedTemplate = this.markRequiredFieldsInTemplate(processedTemplate, requiredFields);
      processedTemplate = this.injectChoiceOptions(processedTemplate, choiceFieldsData);
      processedTemplate = this.injectLookupOptions(processedTemplate, lookupFieldsData);
      processedTemplate = this.populateEditForm(processedTemplate, item, requiredFields,
        await getImageAttachmentRoot(targetSP, this.config.itemsList, [item]));

      // 5. UPDATE EXISTING MODAL DOM
      const modalContainer = document.getElementById('dynamic-crud-modal-container');
      if (modalContainer) {
        // Update Title
        const titleEl = modalContainer.querySelector('.modal-header h2, .modal-title');
        const isManageCareerVacancyEdit = (window?.location?.pathname || '').toLowerCase().includes('/english/admin/managecareer/sitepages/');
        if (titleEl) {
          titleEl.textContent = String(this.config.editFormTitle || '').trim() || (
            this.config.isArabic
              ? "تعديل العنصر"
              : isManageCareerVacancyEdit ? "Edit Vacancy" : (this.config.beforeSubmit === "true" ? "Edit Announcement" : "Edit Case")
          );
        }

        // Swap Loader for the actual Form
        const bodyContainer = (modalContainer.querySelector('#dynamic-crud-modal-body') as HTMLElement | null)
          || (modalContainer.querySelector('.modal-body') as HTMLElement | null);
        if (bodyContainer) {
          bodyContainer.innerHTML = this.renderForm(processedTemplate);
        }

        // 6. INITIALIZE PLUGINS & POPULATE FIELDS (Your original post-render logic)
        // We use a slight timeout to ensure the browser has painted the new innerHTML
        setTimeout(async () => {
          const richTextFields = this.config.richTextFields || [];
          richTextFields.forEach((fieldName: string) => {
            const textarea = modalContainer.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
            if (textarea && item[fieldName]) {
              const content = String(item[fieldName]);
              textarea.value = content;
              textarea.innerHTML = content;
              const escapedContent = content.replace(/"/g, '&quot;').replace(/'/g, '&#39;');
              textarea.setAttribute('data-initial-content', escapedContent);
              textarea.dispatchEvent(new Event('input', { bubbles: true }));
            }
          });

          if (this.config.documentLibraryName) {
            try {
              const existingAttachments = await (attachmentRead || this.loadExistingAttachments(itemId, targetSP));
              if (existingAttachments.length > 0) {
                this.renderExistingAttachments(modalContainer, existingAttachments);
              }
            } catch (attachmentsError: any) {
              console.error('[DynamicModalService] Error loading existing attachments:', attachmentsError);
            }
          }

          this.initializeFileUploadUI(modalContainer);
          this.markRequiredFieldsInDOM(modalContainer, requiredFields);
          await this.populateChoiceFields(modalContainer, this.config.itemsList!, item);
          await this.populateLookupFields(modalContainer, this.config.itemsList!, item);
          this.convertSelectsToStaffIdeasDropdowns(modalContainer);
          this.initializeArabicToggle(modalContainer);
          await this.initializeRichText(modalContainer);
          const editForm = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
          if (editForm) this.applyArabicFormDirection(editForm, this.getEffectiveArabicFlag());
          this.initializeDateCalendars(modalContainer);
          this.initializeNumericFieldValidation(modalContainer);
          this.initializeLettersOnlyValidation(modalContainer);
          if (this.config.editFormConditions) {
            this.applyFormConditions(modalContainer, this.config.editFormConditions);
          }

          const formEl = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
          if (formEl) {
            this.attachInlineValidation(formEl, 'inline');
            this.configureEditDirtyCheck(formEl, true);
            // Edit modal must start with preview disabled until a real change is made.
            formEl.removeAttribute('data-allow-preview-without-changes');
            this.updateSubmitButtonState(formEl, true);
          }

          await this.waitForModalPaint();

          // this.populateRichTextContent(modalContainer, item);
          // If your service uses an internal loading overlay as well, hide it here
          //setTimeout(async () => { this.hideModalLoadingIndicators(modalContainer);}, 50);
          this.hideModalLoadingIndicators(modalContainer);

          // Final safety net to hide loader

        }, 50);


      }

    } catch (err: any) {
      console.error('[DynamicModalService] Error loading item for edit:', err);
      // If it fails, close the empty modal so user isn't stuck
      this.closeModal();
    }
  }

  /**
   * Format file size in human-readable format
   */
  private formatFileSize(bytes: number): string {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
  }

  /**
   * Load existing attachments for an item being edited
   */
  private async loadExistingAttachments(itemId: number, sp: SPFI): Promise<Array<{ id: number; name: string; url: string; size: number; sizeFormatted: string }>> {
    if (!this.config.documentLibraryName) {
      
      return [];
    }

    try {
      const caseAttachmentsField = this.config.caseAttachmentsLookupField || 'CaseAttachments';

      // Get current CaseAttachments lookup value from Cases list
      const caseItem = await sp.web.lists.getByTitle(this.config.itemsList!)
        .items.getById(itemId)
        .select(`${caseAttachmentsField}/Id`)
        .expand(caseAttachmentsField)();

      // Get existing attachment IDs
      const attachmentIds: number[] = [];
      const currentAttachments = caseItem[caseAttachmentsField];
      if (currentAttachments) {
        if (Array.isArray(currentAttachments)) {
          attachmentIds.push(...currentAttachments.map((a: any) => a.Id));
        } else {
          attachmentIds.push(currentAttachments.Id);
        }
      }

      if (attachmentIds.length === 0) {
        
        return [];
      }

      

      // Fetch file details from document library
      const uniqueIds = Array.from(new Set(attachmentIds));
      const batchSize = 50;
      const attachmentFileMap = new Map<number, { Name: string; ServerRelativeUrl: string; Length: number }>();

      for (let i = 0; i < uniqueIds.length; i += batchSize) {
        const batch = uniqueIds.slice(i, i + batchSize);
        const filterConditions = batch.map(id => `Id eq ${id}`).join(' or ');

        try {
          const attachmentItems = await sp.web.lists
            .getByTitle(this.config.documentLibraryName)
            .items
            .filter(filterConditions)
            .select('Id', 'File/Name', 'File/ServerRelativeUrl', 'File/Length')
            .expand('File')();

          attachmentItems.forEach((attItem: any) => {
            if (attItem.File) {
              attachmentFileMap.set(attItem.Id, {
                Name: attItem.File.Name,
                ServerRelativeUrl: attItem.File.ServerRelativeUrl,
                Length: attItem.File.Length || 0
              });
            }
          });
        } catch (batchError: any) {
          console.warn('[DynamicModalService] Error fetching batch of attachments:', batchError);
        }
      }

      // Get base URL for absolute URLs
      const web = await sp.web.select('Url')();
      const webUrl = web.Url;
      const webUrlObj = new URL(webUrl);
      const baseUrl = webUrlObj.origin;

      // Map attachments with file details
      const attachments = attachmentIds
        .filter((id: number) => attachmentFileMap.has(id))
        .map((id: number) => {
          const fileInfo = attachmentFileMap.get(id)!;
          return {
            id: id,
            name: fileInfo.Name,
            url: `${baseUrl}${fileInfo.ServerRelativeUrl}`,
            size: fileInfo.Length,
            sizeFormatted: this.formatFileSize(fileInfo.Length)
          };
        });

      console.log('[DynamicModalService] Loaded existing attachments', {
        count: attachments.length,
        attachmentNames: attachments.map(a => a.name)
      });

      return attachments;
    } catch (error: any) {
      console.error('[DynamicModalService] Error loading existing attachments:', error);
      return [];
    }
  }

  /**
   * Render existing attachments in the edit form
   */
  private renderExistingAttachments(container: HTMLElement, attachments: Array<{ id: number; name: string; url: string; size: number; sizeFormatted: string }>): void {
    if (!attachments || attachments.length === 0) {
      return;
    }

    // Find the attachments field container
    const attachmentsField = this.config.attachmentsFieldName || 'Attachments';
    const fileInput = container.querySelector(`input[name="${attachmentsField}"][type="file"]`) as HTMLInputElement | null;

    if (!fileInput) {
      console.warn('[DynamicModalService] File input not found for attachments field, will use fallback insertion point:', attachmentsField);
    }

    // Create container for existing attachments
    let existingAttachmentsContainer = container.querySelector('.existing-attachments-container') as HTMLElement;

    if (!existingAttachmentsContainer) {
      existingAttachmentsContainer = document.createElement('div');
      existingAttachmentsContainer.className = 'existing-attachments-container';
      existingAttachmentsContainer.style.marginTop = '10px';
      existingAttachmentsContainer.style.marginBottom = '10px';

      if (fileInput && fileInput.parentElement) {
        // Preferred: insert directly before the file input
        fileInput.parentElement.insertBefore(existingAttachmentsContainer, fileInput);
      } else {
        // Fallback: append at the end of the form (or modal body) so the attachments are always visible
        const form = container.querySelector('#dynamic-crud-modal-form, form') as HTMLElement | null;
        const insertTarget = form || container;
        insertTarget.appendChild(existingAttachmentsContainer);
        
      }
    }

    // Clear existing content
    existingAttachmentsContainer.innerHTML = '';

    // Add label
    const label = document.createElement('div');
    label.style.fontWeight = 'bold';
    label.style.marginBottom = '8px';
    label.textContent = this.config.isArabic
      ? (this.isManageCareerPage() ? 'المرفق الحالي:' : 'المرفقات الحالية:')
      : (this.isManageCareerPage() ? 'Current Attachment:' : 'Current Attachments:');
    existingAttachmentsContainer.appendChild(label);

    // Add each attachment
    attachments.forEach((attachment) => {
      const attachmentItem = document.createElement('div');
      attachmentItem.className = 'existing-attachment-item cv-current cv-selected';
      attachmentItem.id = `cvCurrentWrap-existing-${attachment.id}`;
      attachmentItem.style.display = 'block';
      attachmentItem.setAttribute('data-attachment-id', attachment.id.toString());
      attachmentItem.setAttribute('data-attachment-name', String(attachment.name || '').trim());

      const safeName = attachment.name.replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
      const downloadUrl = attachment.url.includes('?') ? attachment.url : `${attachment.url}?download=1`;
      const safeDownloadUrl = downloadUrl.replace(/"/g, '&quot;');

      attachmentItem.innerHTML = `
        <div class="d-flex">
          <div class="cv-selected-left d-flex gap-3 align-items-center">
            <div class="cv-icon">
              <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <div class="d-flex flex-column gap-2">
              <div class="cv-filename">${safeName}</div>
              <div class="cv-filesize">${attachment.sizeFormatted}</div>
            </div>
          </div>
          <div class="justify-content-end align-items-center d-flex gap-2">
            <a class="cv-tile" href="${safeDownloadUrl}" rel="noopener" target="_blank" download="${safeName}" data-interception="off">
              <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"/>
              </svg>
            </a>
            <button type="button" class="cv-selected-clear" aria-label="${this.config.isArabic ? 'حذف المرفق' : 'Remove attachment'}">
              <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" stroke-width="1.5"/>
                <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </button>
          </div>
        </div>
      `;

      (attachmentItem.querySelector('.cv-selected-clear') as HTMLButtonElement).addEventListener('click', () => {
        const downloadLink = attachmentItem.querySelector('.cv-tile') as HTMLAnchorElement | null;
        attachmentItem.classList.add('cv-removing');
        (attachmentItem.querySelector('.cv-selected-clear') as HTMLButtonElement).disabled = true;
        attachmentItem.setAttribute('data-remove', 'true');
        if (downloadLink) {
          downloadLink.setAttribute('aria-disabled', 'true');
          downloadLink.setAttribute('tabindex', '-1');
          downloadLink.title = this.config.isArabic ? 'سيتم حذف المرفق' : 'Attachment will be removed';
          downloadLink.addEventListener('click', (e) => {
            e.preventDefault();
            e.stopPropagation();
          }, { once: true });
        }

        const form = container.querySelector('#dynamic-crud-modal-form') as HTMLFormElement | null;
        if (form) {
          this.updateSubmitButtonState(form, true);
        }
      });

      existingAttachmentsContainer.appendChild(attachmentItem);
    });
  }

  /**
   * Get attachment IDs to remove from the form
   */
  private getAttachmentsToRemove(container: HTMLElement): IAttachmentChangeRecord[] {
    const toRemove: IAttachmentChangeRecord[] = [];
    const existingAttachments = container.querySelectorAll('.existing-attachment-item[data-remove="true"]');

    existingAttachments.forEach((item) => {
      const attachmentId = item.getAttribute('data-attachment-id');
      if (attachmentId) {
        const parsedId = parseInt(attachmentId, 10);
        if (!Number.isFinite(parsedId)) {
          return;
        }

        const fileNameEl = item.querySelector('.cv-filename') as HTMLElement | null;
        const fileLink = item.querySelector('a') as HTMLAnchorElement | null;
        const name = String(
          item.getAttribute('data-attachment-name') ||
          fileNameEl?.textContent ||
          fileLink?.getAttribute('download') ||
          ''
        ).trim();
        const url = String(fileLink?.href || '').trim();

        toRemove.push({
          id: parsedId,
          name: name || undefined,
          url: url || undefined
        });
      }
    });

    return toRemove;
  }

  /**
   * Get required fields from SharePoint list
   */
  private async getRequiredFields(listName: string): Promise<Set<string>> {
    const requiredFields = new Set<string>();
    if (!this.config.context || !listName) return requiredFields;

    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);

      const fields = this.isVacancyPerformanceScope(listName)
        ? (await this.getVacancyFields(sp, listName)).filter(field => !field.Hidden && !field.ReadOnlyField)
        : await sp.web.lists.getByTitle(listName).fields
          .filter("Hidden eq false and ReadOnlyField eq false")
          .select("InternalName", "Title", "Required", "TypeAsString")();

      fields.forEach((field: any) => {
        // SharePoint Yes/No fields accept false. HTML required on a checkbox accepts only true.
        if (field.Required === true && field.TypeAsString !== 'Boolean') {
          requiredFields.add(field.InternalName);
          requiredFields.add(field.Title);
        }
      });

      
    } catch (err: any) {
      console.warn('[DynamicModalService] Could not fetch required fields:', err);
    }

    return requiredFields;
  }

  /**
   * Get Enhanced Rich Text fields from SharePoint list
   */
  private async getEnhancedRichTextFields(listName: string): Promise<string[]> {
    const richTextFields: string[] = [];
    if (!this.config.context || !listName) return richTextFields;

    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);

      const fields = await sp.web.lists.getByTitle(listName)
        .fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName", "Title", "TypeAsString", "RichTextMode")();

      fields.forEach((field: any) => {
        // Check if field is Enhanced Rich Text
        // TypeAsString can be "Note" and RichTextMode can be "FullHtml" for Enhanced Rich Text
        // Also check for RichText = true as an alternative indicator
        const isEnhancedRichText = field.TypeAsString === 'Note' &&
          (field.RichTextMode === 'FullHtml' || field.RichText === true || field.RichTextMode === 2);

        if (isEnhancedRichText) {
          richTextFields.push(field.InternalName);
          richTextFields.push(field.Title);
          console.log('[DynamicModalService] Found Enhanced Rich Text field:', {
            internalName: field.InternalName,
            title: field.Title,
            typeAsString: field.TypeAsString,
            richTextMode: field.RichTextMode,
            richText: field.RichText
          });
        } else if (field.TypeAsString === 'Note') {
          // Log Note fields that aren't Enhanced Rich Text for debugging
          console.log('[DynamicModalService] Found Note field (not Enhanced Rich Text):', {
            internalName: field.InternalName,
            title: field.Title,
            richTextMode: field.RichTextMode,
            richText: field.RichText
          });
        }
      });

      
    } catch (err: any) {
      console.warn('[DynamicModalService] Could not fetch Enhanced Rich Text fields:', err);
    }

    return richTextFields;
  }

  /**
   * Mark required fields in template string
   */
  private markRequiredFieldsInTemplate(template: string, requiredFields: Set<string>): string {
    if (!requiredFields || requiredFields.size === 0) return template;

    let processed = template;

    requiredFields.forEach((fieldName) => {
      // Escape special regex characters
      const escapedFieldName = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

      // Add required attribute to input fields
      processed = processed.replace(
        new RegExp(`(<input[^>]*name=["']${escapedFieldName}["'][^>]*)(/?>)`, 'gi'),
        (match, before, after) => {
          // Skip if already has required attribute or is a file input
          if (match.includes('required') || match.includes('type="file"') || match.includes("type='file'")) {
            return match;
          }
          return `${before} required${after}`;
        }
      );

      // Add required attribute to select fields
      processed = processed.replace(
        new RegExp(`(<select[^>]*name=["']${escapedFieldName}["'][^>]*)(/?>)`, 'gi'),
        (match, before, after) => {
          if (match.includes('required')) {
            return match;
          }
          return `${before} required${after}`;
        }
      );

      // Add required attribute to textarea fields
      processed = processed.replace(
        new RegExp(`(<textarea[^>]*name=["']${escapedFieldName}["'][^>]*)(/?>)`, 'gi'),
        (match, before, after) => {
          if (match.includes('required')) {
            return match;
          }
          return `${before} required${after}`;
        }
      );

      // Add asterisk to label if it exists (before the closing tag)
      processed = processed.replace(
        new RegExp(`(<label[^>]*for=["']${escapedFieldName}["'][^>]*>)([^<]*?)(</label>)`, 'gi'),
        (match, openTag, labelText, closeTag) => {
          if (labelText.includes('*') || labelText.includes('required')) {
            return match;
          }
          return `${openTag}${labelText} <span style="color: red;">*</span>${closeTag}`;
        }
      );
    });

    return processed;
  }

  /**
   * Mark required fields in the DOM after form is rendered
   */
  private markRequiredFieldsInDOM(container: HTMLElement, requiredFields: Set<string>): void {
    if (!requiredFields || requiredFields.size === 0) return;

    // Find all form inputs, selects, and textareas
    const formFields = container.querySelectorAll('input, select, textarea');

    formFields.forEach((field) => {
      const htmlField = field as HTMLElement;
      const fieldName = htmlField.getAttribute('name');

      if (fieldName && requiredFields.has(fieldName)) {
        if (field instanceof HTMLInputElement || field instanceof HTMLSelectElement || field instanceof HTMLTextAreaElement) {
          const hasSavedImage = field instanceof HTMLInputElement &&
            field.type === 'file' &&
            field.hasAttribute('data-preview-image') &&
            Array.from(container.querySelectorAll<HTMLImageElement>('img[data-image-preview-for]')).some((image) => {
              const src = image.getAttribute('src') || '';
              return image.getAttribute('data-image-preview-for') === fieldName &&
                src.trim() !== '' &&
                !src.includes('{{');
            });

          if (hasSavedImage) {
            field.required = false;
            field.removeAttribute('required');
            field.removeAttribute('data-required-from-list');
            field.removeAttribute('aria-required');
          } else {
            field.required = true;
            field.setAttribute('data-required-from-list', 'true');
          }
        }

        // Add visual indicator (asterisk) to label if it exists
        const label = container.querySelector(`label[for="${fieldName}"]`) ||
          container.querySelector(`label:has(input[name="${fieldName}"])`) ||
          htmlField.closest('label') ||
          htmlField.previousElementSibling;

        if (label && label.tagName === 'LABEL') {
          if (!label.innerHTML.includes('*') && !label.innerHTML.includes('required')) {
            label.innerHTML = label.innerHTML + ' <span style="color: red;">*</span>';
          }
        } else if (htmlField.previousSibling && htmlField.previousSibling.nodeType === Node.TEXT_NODE) {
          // If there's text before the field, add asterisk
          const textNode = htmlField.previousSibling;
          if (textNode.textContent && !textNode.textContent.includes('*')) {
            textNode.textContent = textNode.textContent.trim() + ' *';
          }
        }
      }
    });

    
  }

  /**
   * Populate edit form template with item data
   */
  private populateEditForm(template: string, item: any, requiredFields?: Set<string>, attachmentRoot = ''): string {
    let processed = template;
    const inlineImageFields = new Set<string>();
    template.replace(/<img\b[^>]*\bsrc\s*=\s*["'][^"']*\{\{(\w+)_url\}\}[^"']*["']/gi, (tag, fieldName: string) => {
      inlineImageFields.add(fieldName.toLowerCase());
      return tag;
    });

    processed = processed.replace(/\{\{(\w+)_url\}\}/gi, (_match, fieldName: string) => {
      let value = item?.[fieldName];
      if (value === undefined || value === null) {
        const matchingKey = Object.keys(item || {}).find(
          key => key.toLowerCase() === String(fieldName || '').toLowerCase()
        );
        if (matchingKey) value = item[matchingKey];
      }
      return imageUrlAttribute(resolveImageUrl(value, attachmentRoot, item.Id));
    });

    // Replace {{FieldName}} placeholders with actual values
    const fieldRegex = /\{\{(\w+)\}\}/g;
    processed = processed.replace(fieldRegex, (match, fieldName) => {
      const value = item[fieldName];
      if (value === null || value === undefined) return '';
      if (typeof value === 'object' && !Array.isArray(value)) {
        // Handle lookup fields
        return value.Title || value.Name || value.Label || '';
      }
      if (Array.isArray(value)) {
        // Handle multi-select fields
        return value.map((v: any) => v.Title || v.Name || v.Label || v).join(', ');
      }
      return String(value);
    });

    // Pre-fill input, select, and textarea values
    // Find all form fields and set their values
    // Use processed template to find fields after placeholder replacement
    const fieldRegex2 = /name\s*=\s*["']([^"']+)["']/g;
    let match;
    const processedFields = new Set<string>();
    // Reset regex lastIndex to search from beginning
    fieldRegex2.lastIndex = 0;
    while ((match = fieldRegex2.exec(processed)) !== null) {
      const fieldName = match[1];
      if (processedFields.has(fieldName)) {
        continue; // Skip if already processed
      }
      processedFields.add(fieldName);

      // Try to get field value - check multiple possible field name variations
      let fieldValue = item[fieldName];
      if (fieldValue === null || fieldValue === undefined) {
        // Try case-insensitive match
        const itemKeys = Object.keys(item);
        const matchingKey = itemKeys.find(k => k.toLowerCase() === fieldName.toLowerCase());
        if (matchingKey) {
          fieldValue = item[matchingKey];
          
        }
      }

      console.log('[DynamicModalService] Processing field for edit form', {
        fieldName,
        hasValue: fieldValue !== null && fieldValue !== undefined,
        valueType: typeof fieldValue,
        valuePreview: typeof fieldValue === 'string' ? fieldValue.substring(0, 100) : String(fieldValue).substring(0, 100)
      });

      if (fieldValue !== null && fieldValue !== undefined) {
        const escapedFileFieldName = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const fileInput = new RegExp(
          `<input\\b(?=[^>]*\\bname=["']${escapedFileFieldName}["'])(?=[^>]*\\btype=["']file["'])[^>]*>`, 'i'
        );
        const matchedInput = processed.match(fileInput)?.[0];
        if (matchedInput) {
          const imageUrl = resolveImageUrl(fieldValue, attachmentRoot, item.Id);
          if (imageUrl && !inlineImageFields.has(fieldName.toLowerCase())) {
            const previewHtml = `<div class="mt-2" style="max-width: 300px;"><img data-image-preview-for="${imageUrlAttribute(fieldName)}" src="${imageUrlAttribute(imageUrl)}" alt="Current image" class="img-thumbnail" style="max-width: 100%; height: auto;" /><p class="text-muted small mt-1">Current image (upload new file to replace)</p></div>`;
            processed = processed.replace(fileInput, () => matchedInput + previewHtml);
          }
          continue;
        }

        const richTextFields = this.config.richTextFields || [];
        const isRichTextField = richTextFields
          .map(f => String(f || '').trim().toLowerCase())
          .includes(String(fieldName || '').trim().toLowerCase());

        let stringValue = '';
        if (typeof fieldValue === 'object' && !Array.isArray(fieldValue)) {
          stringValue = fieldValue.Title || fieldValue.Name || fieldValue.Label || String(fieldValue.Id || '');
        } else if (Array.isArray(fieldValue)) {
          stringValue = fieldValue.map((v: any) => v.Title || v.Name || v.Label || v).join(', ');
        } else {
          stringValue = String(fieldValue);
        }

        // Format date fields for HTML date/datetime-local inputs (requires yyyy-MM-dd or yyyy-MM-ddTHH:mm format)
        // Check if this is a date or datetime-local input field - do this BEFORE processing other field types
        const escapedFieldNameForDateCheck = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        // More flexible regex that handles attribute order (type before name, name before type, etc.)
        const isDateInput = processed.match(new RegExp(`<input[^>]*(?:name=["']${escapedFieldNameForDateCheck}["'][^>]*type=["'](date|datetime-local)["']|type=["'](date|datetime-local)["'][^>]*name=["']${escapedFieldNameForDateCheck}["'])[^>]*>`, 'i'));
        if (isDateInput && stringValue && stringValue.trim()) {
          // Convert ISO date string (2026-01-01T20:00:00Z) to yyyy-MM-dd or yyyy-MM-ddTHH:mm
          // Use same timezone handling as DahcNetwaysDynamicListing.formatDateTimeUniversal
          try {
            const dtRaw = new Date(stringValue);
            if (!isNaN(dtRaw.getTime())) {
              // --- Convert to Dubai timezone (same as DahcNetwaysDynamicListing) ---
              const dt = new Date(dtRaw.toLocaleString("en-US", { timeZone: "Asia/Dubai" }));

              // --- General Utils (matching DahcNetwaysDynamicListing pattern) ---
              const two = (n: number) => n.toString().padStart(2, "0");

              const year = dt.getFullYear();
              const month = two(dt.getMonth() + 1);
              const day = two(dt.getDate());

              // Check if it's datetime-local (needs time) or just date - handle attribute order
              const inputTypeMatch = processed.match(new RegExp(`<input[^>]*(?:name=["']${escapedFieldNameForDateCheck}["'][^>]*type=["'](datetime-local)["']|type=["'](datetime-local)["'][^>]*name=["']${escapedFieldNameForDateCheck}["'])[^>]*>`, 'i'));
              if (inputTypeMatch || this.config.enableTimePicker) {
                // datetime-local format: yyyy-MM-ddTHH:mm (use Dubai timezone time)
                const hours = two(dt.getHours());
                const minutes = two(dt.getMinutes());
                stringValue = `${year}-${month}-${day}T${hours}:${minutes}`;
              } else {
                // date format: yyyy-MM-dd (use Dubai timezone date)
                stringValue = `${year}-${month}-${day}`;
              }
              
            } else {
              console.warn('[DynamicModalService] Invalid date value for field:', fieldName, 'value:', stringValue);
            }
          } catch (e) {
            console.warn('[DynamicModalService] Could not format date field:', fieldName, e);
          }
        } else if (stringValue && /^\d{4}-\d{2}-\d{2}T/.test(stringValue)) {
          // If it looks like an ISO date but wasn't detected as date input, log it
          
        }

        // For rich text fields and date inputs, preserve value (don't escape)
        // For other fields, escape HTML
        let processedValue: string;
        if (isRichTextField) {
          // Don't escape HTML for rich text fields - TinyMCE needs the raw HTML
          processedValue = stringValue;
          
        } else if (isDateInput) {
          // Don't escape date values - they're already formatted correctly
          processedValue = stringValue;
          
        } else {
          // Escape HTML for all other fields
          processedValue = stringValue
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
        }

        // Escape field name for regex
        const escapedFieldName = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

        if (isDateInput && this.config.enableTimePicker) {
          processed = processed.replace(
            new RegExp(`(<input[^>]*name=["']${escapedFieldName}["'][^>]*type=["'])date(["'][^>]*>)`, 'i'),
            '$1datetime-local$2'
          );
          processed = processed.replace(
            new RegExp(`(<input[^>]*type=["'])date(["'][^>]*name=["']${escapedFieldName}["'][^>]*>)`, 'i'),
            '$1datetime-local$2'
          );
        }

        // Check field type before processing
        const isFileInput = processed.match(new RegExp(`<input[^>]*name=["']${escapedFieldName}["'][^>]*type=["']file["']`, 'i'));
        const isSelectField = processed.match(new RegExp(`<select[^>]*name=["']${escapedFieldName}["'][^>]*>`, 'i'));
        const isTextareaField = processed.match(new RegExp(`<textarea[^>]*name=["']${escapedFieldName}["'][^>]*>`, 'i'));

        // Skip file inputs - browsers don't allow setting their value
        if (isFileInput) {
          continue; // Skip file inputs
        }

        // Skip select and textarea - they're handled separately below
        if (isSelectField || isTextareaField) {
          // Don't try to set as input, will be handled below
        } else {
          const isCheckboxInput = processed.match(new RegExp(`<input[^>]*name=["']${escapedFieldName}["'][^>]*type=["']checkbox["']`, 'i')) ||
            processed.match(new RegExp(`<input[^>]*type=["']checkbox["'][^>]*name=["']${escapedFieldName}["']`, 'i'));

          if (isCheckboxInput) {
            const checked = fieldValue === true || fieldValue === 1 || fieldValue === '1' || String(fieldValue).toLowerCase() === 'true' || String(fieldValue).toLowerCase() === 'yes';
            processed = processed.replace(
              new RegExp(`(<input[^>]*name=["']${escapedFieldName}["'][^>]*type=["']checkbox["'][^>]*)(/?>)`, 'gi'),
              (m, p1, p2) => {
                let next = String(p1);
                next = next.replace(/\schecked(=["'][^"']*["'])?/gi, '');
                if (checked) {
                  next = `${next} checked`;
                }
                return `${next}${p2}`;
              }
            );
            processed = processed.replace(
              new RegExp(`(<input[^>]*type=["']checkbox["'][^>]*name=["']${escapedFieldName}["'][^>]*)(/?>)`, 'gi'),
              (m, p1, p2) => {
                let next = String(p1);
                next = next.replace(/\schecked(=["'][^"']*["'])?/gi, '');
                if (checked) {
                  next = `${next} checked`;
                }
                return `${next}${p2}`;
              }
            );
            continue;
          }

          // Set value for inputs - handle both with and without type attribute
          // First, try to match input with existing value attribute
          let inputReplaced = processed.replace(
            new RegExp(`(<input[^>]*name=["']${escapedFieldName}["'][^>]*)(value=["'][^"']*["'])([^>]*>)`, 'i'),
            `$1 value="${processedValue}"$3`
          );

          // If no replacement happened (no existing value), add value attribute
          if (inputReplaced === processed) {
            // Try to match input without value attribute
            inputReplaced = processed.replace(
              new RegExp(`(<input[^>]*name=["']${escapedFieldName}["'][^>]*)([^>]*>)`, 'i'),
              `$1 value="${processedValue}"$2`
            );
          }

          if (inputReplaced !== processed) {
            
            processed = inputReplaced;
          }
        }

        // Handle textarea separately (they don't use value attribute)
        // Escape field name for textarea regex
        const escapedFieldNameForTextarea = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

        // For rich text fields, set the content but TinyMCE will handle it after init
        if (isRichTextField) {
          // For rich text fields, set the raw HTML content in the textarea
          // TinyMCE will read it on initialization
          // Also store in data attribute as backup
          const escapedForAttr = stringValue.replace(/"/g, '&quot;').replace(/'/g, '&#39;');
          // Use more robust regex that handles multiline and different attribute orders
          const textareaPatterns = [
            new RegExp(`(<textarea[^>]*name=["']${escapedFieldNameForTextarea}["'][^>]*>)([\\s\\S]*?)(</textarea>)`, 'i'),
            new RegExp(`(<textarea[^>]*name=["']${escapedFieldNameForTextarea}["'][^>]*>)([\\s\\S]*?)(</textarea>)`, 'i')
          ];

          let textareaMatch: RegExpMatchArray | null = null;
          for (const pattern of textareaPatterns) {
            textareaMatch = processed.match(pattern);
            if (textareaMatch) break;
          }

          if (textareaMatch) {
            // Replace the textarea content, preserving the opening tag and adding data attribute
            const openingTag = textareaMatch[1];
            const closingTag = textareaMatch[3];

            // Build the new opening tag with data-initial-content attribute
            let newOpeningTag = openingTag;
            if (newOpeningTag.includes('data-initial-content=')) {
              // Replace existing data-initial-content
              newOpeningTag = newOpeningTag.replace(/data-initial-content=["'][^"']*["']/i, `data-initial-content="${escapedForAttr}"`);
            } else {
              // Add data-initial-content attribute (before the closing > of opening tag)
              newOpeningTag = newOpeningTag.replace(/>$/, ` data-initial-content="${escapedForAttr}">`);
            }

            // Replace the entire textarea element with content in both value attribute AND body
            // This ensures TinyMCE can read it from either location
            const newTextarea = newOpeningTag + stringValue + closingTag;
            processed = processed.replace(textareaMatch[0], newTextarea);

            console.log('[DynamicModalService] Set initial content for rich text field:', fieldName, {
              contentLength: stringValue.length,
              contentPreview: stringValue.substring(0, 100),
              hasDataAttr: newOpeningTag.includes('data-initial-content'),
              newTextareaPreview: newTextarea.substring(0, 150)
            });
          } else {
            console.warn('[DynamicModalService] Textarea not found for rich text field:', fieldName);
          }
        } else {
          // Regular textarea - set escaped content
          const textareaMatch = processed.match(new RegExp(`<textarea[^>]*name=["']${escapedFieldNameForTextarea}["'][^>]*>.*?</textarea>`, 'is'));
          if (textareaMatch) {
            processed = processed.replace(
              new RegExp(`(<textarea[^>]*name=["']${escapedFieldNameForTextarea}["'][^>]*>)(.*?)(</textarea>)`, 'is'),
              `$1${processedValue}$3`
            );
            
          }
        }

        // Handle select options
        const escapedFieldNameForSelect = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        // Use a more robust regex that handles multiline and different attribute orders
        const selectPatterns = [
          new RegExp(`<select[^>]*name=["']${escapedFieldNameForSelect}["'][^>]*>([\\s\\S]*?)</select>`, 'i'),
          new RegExp(`<select[^>]*name=["']${escapedFieldNameForSelect}["'][^>]*>([\\s\\S]*?)</select>`, 'i')
        ];

        let selectMatch: RegExpMatchArray | null = null;
        for (const pattern of selectPatterns) {
          selectMatch = processed.match(pattern);
          if (selectMatch) break;
        }

        if (selectMatch) {
          // Split by comma and trim, but also handle single values
          const options = stringValue.split(',').map(v => v.trim()).filter(v => v);
          

          if (options.length > 0) {
            // Get the full select element
            let selectContent = selectMatch[0];

            // First, remove any existing selected attributes from all options
            selectContent = selectContent.replace(/\s+selected=["'][^"']*["']/gi, '');
            selectContent = selectContent.replace(/\s+selected/gi, '');

            // Helper function to normalize strings for comparison
            const normalizeString = (str: string): string => {
              return str.trim().replace(/\s+/g, ' ').toLowerCase();
            };

            // Extract all option elements and their values/text for debugging
            const optionMatches = selectContent.match(/<option[^>]*>.*?<\/option>/gi) || [];
            const optionDetails = optionMatches.map((opt: string) => {
              const valueMatch = opt.match(/value=["']([^"']*)["']/i);
              const textMatch = opt.match(/>([^<]*)</i);
              return {
                value: valueMatch ? valueMatch[1] : '',
                text: textMatch ? textMatch[1].trim() : '',
                full: opt.substring(0, 100)
              };
            });
            

            // Then, add selected to matching options - try multiple matching strategies
            options.forEach((optionValue) => {
              const trimmedOption = optionValue.trim();
              if (!trimmedOption) return;

              const normalizedSearchValue = normalizeString(trimmedOption);
              let matched = false;

              

              // Strategy 1: Match by value attribute (exact, case-insensitive, normalized)
              // Try with double quotes
              let optionPattern = new RegExp(`(<option[^>]*value=["'])([^"']*)(["'][^>]*)([^>]*>)`, 'gi');
              let replacementCount = 0;
              selectContent = selectContent.replace(optionPattern, (match, p1, p2, p3, p4) => {
                const normalizedOptionValue = normalizeString(p2);
                const exactMatch = p2 === trimmedOption || p2.trim() === trimmedOption;
                const normalizedMatch = normalizedOptionValue === normalizedSearchValue;

                if (exactMatch || normalizedMatch) {
                  matched = true;
                  replacementCount++;
                  // Check if already has selected attribute
                  if (!p4.includes('selected') && !p4.includes('selected=')) {
                    return `${p1}${p2}${p3} selected="selected"${p4}`;
                  } else {
                    // Already selected, just return as is
                    return match;
                  }
                }
                return match;
              });

              if (matched && replacementCount > 0) {
                
                return;
              } else if (matched) {
                
                return;
              }

              // Strategy 2: Match by option text content (between > and </option>)
              optionPattern = new RegExp(`(<option[^>]*value=["'][^"']*["'][^>]*>)([^<]*)(</option>)`, 'gi');
              replacementCount = 0;
              selectContent = selectContent.replace(optionPattern, (match, p1, p2, p3) => {
                const normalizedOptionText = normalizeString(p2);
                const exactMatch = p2.trim() === trimmedOption;
                const normalizedMatch = normalizedOptionText === normalizedSearchValue;

                if (exactMatch || normalizedMatch) {
                  matched = true;
                  replacementCount++;
                  // Check if already has selected attribute
                  if (!p1.includes('selected') && !p1.includes('selected=')) {
                    // Add selected attribute to the opening tag
                    const newP1 = p1.replace(/>$/, ' selected="selected">');
                    return `${newP1}${p2}${p3}`;
                  } else {
                    // Already selected
                    return match;
                  }
                }
                return match;
              });

              if (matched && replacementCount > 0) {
                
                return;
              } else if (matched) {
                
                return;
              }

              // Strategy 3: Match by value without quotes
              optionPattern = new RegExp(`(<option[^>]*value=)([^\\s>]+)([^>]*>)`, 'gi');
              selectContent = selectContent.replace(optionPattern, (match, p1, p2, p3) => {
                const normalizedOptionValue = normalizeString(p2.replace(/["']/g, ''));
                if (normalizedOptionValue === normalizedSearchValue || p2.replace(/["']/g, '') === trimmedOption) {
                  matched = true;
                  if (!p3.includes('selected')) {
                    return `${p1}${p2}${p3.replace(/>$/, ' selected="selected">')}`;
                  }
                }
                return match;
              });

              if (matched) {
                
                return;
              }

              // Strategy 4: Match by value attribute with HTML entities decoded
              // Try decoding common HTML entities
              const decodedSearchValue = trimmedOption
                .replace(/&amp;/g, '&')
                .replace(/&lt;/g, '<')
                .replace(/&gt;/g, '>')
                .replace(/&quot;/g, '"')
                .replace(/&#39;/g, "'")
                .replace(/&nbsp;/g, ' ');

              optionPattern = new RegExp(`(<option[^>]*value=["'])([^"']*)(["'][^>]*)([^>]*>)`, 'gi');
              selectContent = selectContent.replace(optionPattern, (match, p1, p2, p3, p4) => {
                const decodedOptionValue = p2
                  .replace(/&amp;/g, '&')
                  .replace(/&lt;/g, '<')
                  .replace(/&gt;/g, '>')
                  .replace(/&quot;/g, '"')
                  .replace(/&#39;/g, "'")
                  .replace(/&nbsp;/g, ' ');

                if (normalizeString(decodedOptionValue) === normalizeString(decodedSearchValue) || decodedOptionValue.trim() === decodedSearchValue.trim()) {
                  matched = true;
                  if (!p4.includes('selected')) {
                    return `${p1}${p2}${p3} selected="selected"${p4}`;
                  }
                }
                return match;
              });

              if (matched) {
                
                return;
              }

              // Strategy 5: Direct iteration through options (most reliable fallback)
              // Manually find and replace each option
              for (let i = 0; i < optionMatches.length; i++) {
                const opt = optionMatches[i];
                const valueMatch = opt.match(/value=["']([^"']*)["']/i);
                const textMatch = opt.match(/>([^<]*)</i);
                const optValue = valueMatch ? valueMatch[1] : '';
                const optText = textMatch ? textMatch[1].trim() : '';

                // Check if this option matches
                const valueMatches = optValue === trimmedOption ||
                  optValue.trim() === trimmedOption ||
                  normalizeString(optValue) === normalizedSearchValue;
                const textMatches = optText === trimmedOption ||
                  optText.trim() === trimmedOption ||
                  normalizeString(optText) === normalizedSearchValue;

                if (valueMatches || textMatches) {
                  // Found matching option - add selected attribute
                  if (!opt.includes('selected')) {
                    // Replace the option in selectContent
                    const newOpt = opt.replace(/(<option[^>]*)(>)/i, '$1 selected="selected"$2');
                    selectContent = selectContent.replace(opt, newOpt);
                    matched = true;
                    
                    break;
                  } else {
                    matched = true;
                    
                    break;
                  }
                }
              }

              if (!matched) {
                console.warn('[DynamicModalService] Could not match option value:', trimmedOption, 'in select field:', fieldName, 'Available options:', optionDetails);
              }
            });

            // Replace the select in processed template
            processed = processed.replace(
              selectMatch[0],
              selectContent
            );
            
          } else {
            console.warn('[DynamicModalService] Select element not found for field:', fieldName, 'in template');
          }
        } else {
          console.warn('[DynamicModalService] No options to select for field:', fieldName, 'stringValue:', stringValue);
        }
      }
    }

    return processed;
  }

  /**
   * Open delete confirmation modal
   */
  private openDeleteConfirmationModal(itemId: number): void {
    

    // Remove existing modal if any
    this.closeModal();

    const isArabic = this.config.isArabic || false;

    // Create modal container
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-delete-modal-container';
    modalContainer.innerHTML = `
      <!-- Modal Backdrop -->
      <div 
        class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-delete-modal" 
        style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
        data-delete-modal-action="backdrop"
      ></div>
      
      <!-- Delete Confirmation Modal -->
      <div 
        class="modal fade show dynamiccrud-modal dynamiccrud-delete-modal" 
        style="display: block; position: fixed; top: 0; left: 0; width: 100%; height: 100%; z-index: 1050; overflow: auto;"
        tabindex="-1"
        role="dialog"
        aria-modal="true"
      >
        <div 
          class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
          style="max-width: 400px; margin: 1.75rem auto;"
          data-delete-modal-action="dialog"
        >
          <div class="modal-content dynamiccrud-modal__content" style="border-radius: 12px; border: none; box-shadow: 0 10px 30px rgba(0,0,0,.25); padding: 24px; text-align: center;">
            <!-- Trash Icon -->
            <div class="dynamiccrud-modal__icon" style="margin-bottom: 16px;">
              <svg width="48" height="48" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin: 0 auto;">
                <path d="M14.2528 1.99988C15.743 1.99988 16.988 3.17804 16.9882 4.67664V5.57507H21.9999V6.98328H20.5594V18.5555C20.5594 20.5192 18.8321 21.9999 16.8456 21.9999H7.15222C5.1659 21.9997 3.43835 20.5191 3.43835 18.5555V6.98328H1.99988V5.57507H7.01062V4.67664C7.01076 3.17804 8.25578 1.99988 9.74597 1.99988H14.2528ZM4.84558 18.5555C4.84558 19.6181 5.8136 20.5915 7.15222 20.5917H16.8456C18.1844 20.5917 19.1532 19.6182 19.1532 18.5555V6.98328H4.84558V18.5555ZM10.5604 17.0057H9.1532V10.5692H10.5604V17.0057ZM14.8466 10.5692V17.0057H13.4403V10.5692H14.8466ZM9.74597 3.40808C8.99177 3.40808 8.41701 3.99601 8.41687 4.67664V5.57507H15.5819V4.67664C15.5818 3.99601 15.007 3.40808 14.2528 3.40808H9.74597Z" fill="#FF8F8A" />
              </svg>
            </div>

            <!-- Confirmation Message -->
            <div class="dynamiccrud-modal__body" style="margin-bottom: 24px; font-size: 16px; color: #333;">
              ${isArabic ? (
        `هل أنت متأكد أنك تريد <span style="color: #E0396D; font-weight: 600;">حذف</span> هذا العنصر؟`
      ) : (
        `Are you sure you want to <span style="color: #E0396D; font-weight: 600;">delete</span> this item?`
      )}
            </div>

            <!-- Action Buttons -->
            <div class="dynamiccrud-modal__actions" style="display: flex; gap: 12px; justify-content: center;">
              <button 
                type="button" 
                class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
                style="min-width: 120px; padding: 10px 16px; border-radius: 8px; font-weight: 500;"
                data-delete-modal-action="cancel"
              >
                ${isArabic ? "لا، إلغاء" : "No, Cancel"}
              </button>
              <button 
                type="button" 
                id="dynamic-crud-delete-confirm-btn"
                class="btn btn-danger dynamiccrud-btn dynamiccrud-btn--delete dynamiccrud-modal__btn dynamiccrud-modal__btn--delete"
                style="min-width: 120px; padding: 10px 16px; border-radius: 8px; font-weight: 600; background-color: #E0396D; border-color: #E0396D;"
              >
                ${isArabic ? "نعم، حذف" : "Yes, Delete"}
              </button>
            </div>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modalContainer);
    this.deleteModalContainer = modalContainer;

    const backdropEl = modalContainer.querySelector('[data-delete-modal-action="backdrop"]') as HTMLElement | null;
    const cancelEl = modalContainer.querySelector('[data-delete-modal-action="cancel"]') as HTMLButtonElement | null;
    const dialogEl = modalContainer.querySelector('[data-delete-modal-action="dialog"]') as HTMLElement | null;
    const confirmButton = modalContainer.querySelector('#dynamic-crud-delete-confirm-btn') as HTMLButtonElement | null;

    if (dialogEl) {
      dialogEl.addEventListener('click', (e) => e.stopPropagation());
    }

    if (backdropEl) {
      backdropEl.addEventListener('click', () => {
        this.closeModal();
      });
    }

    if (cancelEl) {
      cancelEl.addEventListener('click', () => {
        this.closeModal();
      });
    }

    if (confirmButton) {
      confirmButton.addEventListener('click', async () => {
        if (this.config.onDeleteConfirmed) {
          try {
            await this.config.onDeleteConfirmed(itemId);
            this.closeModal();
          } catch (err: any) {
            console.error('[DynamicModalService] Error in delete callback:', err);
            // Removed alert - use console logging instead
          }
        } else {
          this.closeModal();
        }
      });
    }

    // Close on backdrop click
    const backdrop = modalContainer.querySelector('.modal-backdrop');
    if (backdrop) {
      backdrop.addEventListener('click', () => {
        this.closeModal();
      });
    }
  }

  /**
   * Open comment modal for adding a comment to related list
   */
  public async openCommentModal(itemId?: number | null): Promise<void> {
    
    const commentConfig = this.config.commentList;

    if (!commentConfig || !commentConfig.listName || !commentConfig.formTemplate) {
      console.warn('[DynamicModalService] Comment list not configured');
      this.displayFormError(
        this.config.isArabic
          ? "يرجى تكوين قائمة التعليقات في إعدادات الويب بارت"
          : "Please configure the comment list in web part settings"
      );
      return;
    }

    const formTemplate = commentConfig.formTemplate.trim();
    if (!formTemplate || formTemplate.length === 0) {
      console.warn('[DynamicModalService] Comment form template is empty');
      this.displayFormError(
        this.config.isArabic
          ? "يرجى إضافة قالب نموذج التعليقات في إعدادات الويب بارت"
          : "Please add the comment form template in web part settings"
      );
      return;
    }

    const commentListName = commentConfig.listName;
    const commentRequiredFields = await this.getRequiredFields(commentListName);

    // Replace dynamic placeholders in template and apply required fields from comment list metadata
    let processedTemplate = this.replaceDynamicPlaceholders(formTemplate, itemId);
    processedTemplate = this.markRequiredFieldsInTemplate(processedTemplate, commentRequiredFields);

    this.renderModal({
      title: this.config.isArabic ? "إضافة تعليق" : "Add Comment",
      body: this.renderForm(processedTemplate),
      onSubmit: (formData: Record<string, unknown>) => {
        // Add itemId to form data if available (in case it wasn't in the template)
        if (itemId && !('CaseId' in formData) && !('CaseID' in formData)) {
          // Keep a canonical value available for later normalization.
          (formData as any).CaseId = itemId;
        }
        // Pass the parent itemId so we never lose the real CaseId (and don't fall back to the new comment item Id).
        void this.handleFormSubmit(formData, 'comment', commentConfig.listName, itemId || undefined);
      },
      onClose: () => this.closeModal(),
      commentListName: commentListName, // Pass comment list name to renderModal
      requiredFields: commentRequiredFields,
      formConditions: this.config.commentFormConditions
    });
  }

  private async ensureCommentLinkedToParentCase(
    cleanedFormData: Record<string, unknown>,
    commentListName: string,
    sp: SPFI,
    parentCaseId: number
  ): Promise<void> {
    // If it already exists in some form, do nothing.
    const existingKeys = Object.keys(cleanedFormData).map(k => k.toLowerCase());
    const hasCaseLinkField = existingKeys.some(k =>
      k === 'caseid' ||
      k === 'caseidid' ||
      k === 'caseid_id' ||
      k === 'caseidlookup' ||
      k === 'caseidlookupid' ||
      k === 'caseidlookup_id' ||
      k === 'caseidlookupid'
    );
    if (hasCaseLinkField) {
      return;
    }

    // Prefer explicit CaseId / CaseID if present (different casing).
    const directCaseId = (cleanedFormData as any).CaseId ?? (cleanedFormData as any).CaseID;
    if (directCaseId !== undefined && directCaseId !== null && String(directCaseId).trim() !== '') {
      return;
    }

    try {
      const fields = await sp.web.lists.getByTitle(commentListName)
        .fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select('InternalName', 'Title', 'TypeAsString')();

      const normalizeName = (s: string): string => String(s || '').replace(/\s+/g, '').toLowerCase();
      const isLikelyCaseIdField = (internalName: string, title: string): boolean => {
        const n = normalizeName(internalName);
        const t = normalizeName(title);

        // Prefer explicit matches.
        if (n === 'caseid' || n === 'caseidid' || t === 'caseid') return true;

        // Common variants.
        if (n === 'case' || t === 'case') return true;
        if (n.endsWith('caseid') || t.endsWith('caseid')) return true;

        // Many solutions use a lookup like "Case" (internal) with title "Case".
        // Don't match random "...case..." fields to avoid assigning CaseId to wrong fields.
        return false;
      };

      const candidates = fields
        .map((f: any) => ({
          internalName: String(f.InternalName || ''),
          title: String(f.Title || ''),
          type: String(f.TypeAsString || '')
        }))
        .filter((f: { internalName: string; title: string; type: string; }) => {
          return isLikelyCaseIdField(f.internalName, f.title) && (f.type === 'Lookup' || f.type === 'LookupMulti' || f.type === 'Number' || f.type === 'Text' || f.type === 'Note');
        });

      if (candidates.length === 0) return;

      // Pick the most likely field: exact match first, then lookup, then others.
      const exact = candidates.find((c: { internalName: string; }) => c.internalName.toLowerCase() === 'caseid') ||
        candidates.find((c: { internalName: string; }) => c.internalName.toLowerCase() === 'case') ||
        candidates.find((c: { type: string; }) => c.type === 'Lookup') ||
        candidates[0];

      const parentCaseIdAsNumber = Number(parentCaseId);
      const parentCaseIdAsString = String(parentCaseId);

      if (exact.type === 'Lookup' || exact.type === 'LookupMulti') {
        // REST expects <LookupInternalName>Id.
        const lookupIdField = exact.internalName.endsWith('Id') ? exact.internalName : `${exact.internalName}Id`;
        (cleanedFormData as any)[lookupIdField] = parentCaseIdAsNumber;
      } else if (exact.type === 'Number') {
        (cleanedFormData as any)[exact.internalName] = parentCaseIdAsNumber;
      } else {
        // Text / Note / unknown => safest is string to avoid Edm.String conversion errors.
        (cleanedFormData as any)[exact.internalName] = parentCaseIdAsString;
      }
    } catch (e) {
      console.warn('[DynamicModalService] Could not auto-map CaseId for comment list', e);
    }
  }

  /**
   * Render form from template
   */
  private renderForm(template: string): string {
    const normalized = this.normalizeTemplateMarkup(template);
    const enableArabicToggle = normalized.enableArabicToggle || this.isArabicToggleOptedIn();
    const arabicToggleAttr = enableArabicToggle ? ' data-enable-arabic-toggle="true"' : '';
    return `
      <div class="dynamic-form-container">
        <form id="dynamic-crud-modal-form" novalidate${arabicToggleAttr}>
          ${normalized.template}
        </form>
       
      </div>
    `;
  }

  private renderInlineForm(template: string): string {
    const normalized = this.normalizeTemplateMarkup(template);
    const arabicToggleAttr = normalized.enableArabicToggle ? ' data-enable-arabic-toggle="true"' : '';
    return `
      <form id="dynamic-crud-inline-form" novalidate${arabicToggleAttr}>
        ${normalized.template}
      </form>
      <div class="d-flex justify-content-end mt-3">
        <button type="button" class="btn btn-primary dynamic-submit-btn" id="dynamic-submit-btn">
          <span class="btn-text">${this.config.isArabic ? "حفظ" : this.config.beforeSubmit === "true" ? "Send" : "Save"}</span>
          <span class="spinner-border spinner-border-sm ms-2 d-none" role="status" aria-hidden="true"></span>
        </button>
      </div>
    `;
  }

  private buildDirtyCheckSignature(form: HTMLFormElement): string {
    const entries: Array<{ key: string; value: string }> = [];
    if (form.getAttribute('data-enable-arabic-toggle') === 'true') {
      entries.push({ key: '__runtimeArabicOverride', value: this.getEffectiveArabicFlag() ? 'true' : 'false' });
    }
    const removedAttachmentIds = Array.from(
      form.querySelectorAll('.existing-attachment-item[data-remove="true"][data-attachment-id]')
    )
      .map((el) => Number((el as HTMLElement).getAttribute('data-attachment-id')))
      .filter((id) => Number.isFinite(id) && id > 0)
      .sort((a, b) => a - b);

    removedAttachmentIds.forEach((id) => {
      entries.push({ key: '__removedExistingAttachmentId[]', value: String(id) });
    });

    const controls = Array.from(form.querySelectorAll('input, select, textarea')) as Array<
      HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement
    >;

    controls.forEach((control) => {
      const rawName = String((control as any).name || '').trim();
      if (!rawName) return;
      if (rawName.endsWith('__radio')) return;

      const binding = this.parseFieldBinding(rawName);
      if (binding.skipSubmit) return;
      if ((control as any).disabled) return;

      const fieldName = binding.fieldName || rawName;

      if (control instanceof HTMLInputElement) {
        const type = String(control.type || '').toLowerCase();

        if (type === 'checkbox') {
          if (control.checked) {
            entries.push({ key: `${fieldName}[]`, value: String(control.value || 'on') });
          }
          return;
        }

        if (type === 'radio') {
          if (control.checked) {
            entries.push({ key: fieldName, value: String(control.value || '') });
          }
          return;
        }

        if (type === 'file') {
          const files = control.files ? Array.from(control.files) : [];
          files.forEach((f) => {
            entries.push({
              key: `${fieldName}[]`,
              value: `${f.name}|${f.size}|${f.type}|${f.lastModified}`
            });
          });
          return;
        }

        entries.push({ key: fieldName, value: String(control.value || '') });
        return;
      }

      if (control instanceof HTMLSelectElement) {
        if (control.multiple) {
          Array.from(control.selectedOptions).forEach((opt) => {
            entries.push({ key: `${fieldName}[]`, value: String(opt.value || '') });
          });
          return;
        }

        entries.push({ key: fieldName, value: String(control.value || '') });
        return;
      }

      entries.push({ key: fieldName, value: String(control.value || '') });
    });

    entries.sort((a, b) => {
      if (a.key === b.key) return a.value.localeCompare(b.value);
      return a.key.localeCompare(b.key);
    });

    return JSON.stringify(entries);
  }

  private configureEditDirtyCheck(form: HTMLFormElement, enabled: boolean): void {
    if (!form) return;

    if (!enabled) {
      form.removeAttribute('data-require-dirty-check');
      form.removeAttribute('data-initial-dirty-signature');
      return;
    }

    const initialSignature = this.buildDirtyCheckSignature(form);
    form.setAttribute('data-require-dirty-check', 'true');
    form.setAttribute('data-initial-dirty-signature', initialSignature);
  }

  /**
   * Update submit button state based on form validity
   * Handles HTML5 validation + custom TinyMCE/Group checks
   */
  private updateSubmitButtonStateTimeout: any = null;
  private isUpdatingSubmitButtonState = false;

  /**
   * Update submit button state based on form validity (debounced)
   * Handles HTML5 validation + custom TinyMCE/Quill/Group checks
   */
  private updateSubmitButtonState(form: HTMLFormElement, immediate: boolean = false): void {
    if (this.isUpdatingSubmitButtonState) {
      return;
    }

    // Debounce rapid calls (editor typing)
    if (this.updateSubmitButtonStateTimeout && !immediate) {
      clearTimeout(this.updateSubmitButtonStateTimeout);
    }

    const updateNow = () => {
      this.isUpdatingSubmitButtonState = true;
      // Do not change button state while Arabic lookup fields are being reloaded.
      // The MutationObserver queues this callback while selects are temporarily empty;
      // suppressing it here prevents the button from flickering disabled.
      if (this.arabicToggleReloading) {
        this.isUpdatingSubmitButtonState = false;
        return;
      }
      const submitBtn =
        (form.parentElement?.querySelector('.dynamic-submit-btn') as HTMLButtonElement | null)
        || (form.closest('.dynamiccrud-modal')?.querySelector('.dynamiccrud-btn--submit') as HTMLButtonElement | null)
        || document.getElementById('dynamic-crud-modal-submit') as HTMLButtonElement | null
        || document.getElementById('dynamic-submit-btn') as HTMLButtonElement | null
        || (form.querySelector('.dynamic-submit-btn') as HTMLButtonElement | null);
      const testSubmitBtn =
        (form.closest('.dynamiccrud-modal')?.querySelector('#dynamic-crud-modal-submit-test') as HTMLButtonElement | null)
        || document.getElementById('dynamic-crud-modal-submit-test') as HTMLButtonElement | null;
      if (!submitBtn) {
        this.isUpdatingSubmitButtonState = false;
        return;
      }

      try {
        this.setValidationSuppressed(form, true);

        // 1. HTML5 native validation (non-event path)
        // Avoid form.checkValidity() here because it dispatches "invalid" events,
        // and our invalid handler also calls updateSubmitButtonState(), which can recurse.
        const controls = Array.from(form.querySelectorAll('input, select, textarea')) as Array<
          HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement
        >;
        const isHtmlValid = controls.every((ctrl) => {
          if (!ctrl.willValidate) return true;
          const isHidden = (ctrl.style.display === 'none') ||
            Boolean(ctrl.closest('[style*="display: none"]')) ||
            Boolean(ctrl.closest('.d-none'));
          if (isHidden) return true;
          return ctrl.validity.valid;
        });
        const isRequiredFieldsValid = this.validateRequiredFieldsInContainer(form, false);

        // 2. Custom rich text validation (Quill/TinyMCE)
        const isRichTextValid = this.isRichTextValid(form, false);

        // 3. Custom Group checkbox validation
        const isGroupValid = this.validateGroupInContainer(form, false, false);

        const isValid = isHtmlValid && isRequiredFieldsValid && isRichTextValid && isGroupValid;
        const requiresDirtyCheck = form.getAttribute('data-require-dirty-check') === 'true';
        const allowPreviewWithoutChanges = form.getAttribute('data-allow-preview-without-changes') === 'true';
        let hasChanges = true;
        if (requiresDirtyCheck) {
          const initialSignature = String(form.getAttribute('data-initial-dirty-signature') || '');
          const currentSignature = this.buildDirtyCheckSignature(form);
          hasChanges = initialSignature.length > 0 && currentSignature !== initialSignature;
        }

        // Update button state
        const wasValid = !submitBtn.disabled;
        const nowValid = isValid && (allowPreviewWithoutChanges || hasChanges);

        submitBtn.disabled = !nowValid;
        if (testSubmitBtn) {
          testSubmitBtn.disabled = !nowValid;
        }

        // Visual feedback
        submitBtn.classList.toggle('btn-success', nowValid);
        submitBtn.classList.toggle('btn-danger', !nowValid && !submitBtn.classList.contains('btn-loading'));
        submitBtn.classList.toggle('btn-outline-primary', !nowValid && !submitBtn.classList.contains('btn-loading'));

        // Title/tooltip feedback
        const isArabic = this.getEffectiveArabicFlag();
        if (nowValid) {
          submitBtn.title = isArabic ? 'النموذج صالح - جاهز للحفظ' : 'Form is valid - ready to submit';
          submitBtn.setAttribute('aria-label', isArabic ? 'جاهز للحفظ' : 'Ready to submit');
        } else if (requiresDirtyCheck && !hasChanges) {
          submitBtn.title = isArabic ? 'يرجى تعديل حقل واحد على الأقل' : 'Please edit at least one field';
          submitBtn.setAttribute('aria-label', isArabic ? 'لا توجد تغييرات' : 'No changes detected');
        } else {
          submitBtn.title = isArabic ? 'يرجى إصلاح الأخطاء أعلاه' : 'Please fix errors above';
          submitBtn.setAttribute('aria-label', isArabic ? 'النموذج يحتوي على أخطاء' : 'Form contains errors');
        }

        // Accessibility: announce state change
        if (wasValid !== nowValid) {
          submitBtn.setAttribute('aria-live', 'polite');
          setTimeout(() => submitBtn.removeAttribute('aria-live'), 1000);
        }
      } finally {
        this.setValidationSuppressed(form, false);
        this.isUpdatingSubmitButtonState = false;
      }
    };

    if (immediate || !this.updateSubmitButtonStateTimeout) {
      updateNow();
    } else {
      this.updateSubmitButtonStateTimeout = setTimeout(updateNow, 250);
    }
  }

  /**
   * Check if all rich text editors have content (for required fields)
   * Enhanced to handle both TinyMCE + ReactQuill, with better empty content detection
   */
  private isRichTextValid(form: HTMLFormElement, showErrors: boolean = false): boolean {
    // Find ALL rich text textareas (required + non-required for completeness)
    const richTextFields = this.config.richTextFields || [];
    if (richTextFields.length === 0) return true;

    const modalContainer = form.closest('#dynamic-crud-modal-container') as HTMLElement | null;
    const loadingOverlay = modalContainer?.querySelector('#dynamic-crud-modal-loading') as HTMLElement | null;
    if (loadingOverlay && loadingOverlay.style.display !== 'none' && loadingOverlay.style.visibility !== 'hidden') {
      return true;
    }

    const textareas = form.querySelectorAll('textarea') as NodeListOf<HTMLTextAreaElement>;

    for (const textarea of Array.from(textareas)) {
      const fieldName = textarea.getAttribute('name') || '';

      // Skip if not a configured rich text field
      if (!richTextFields.some(f => String(f).trim().toLowerCase() === fieldName.toLowerCase())) {
        continue;
      }

      // Skip non-required fields
      const isRequired = textarea.hasAttribute('required') || textarea.getAttribute('data-was-required') === 'true' || textarea.getAttribute('data-required-from-list') === 'true';
      if (!isRequired) {
        continue;
      }

      let content = '';

      // 1. Check TinyMCE first (higher priority)
      if (typeof window !== 'undefined' && (window as any).tinymce) {
        const editor = (window as any).tinymce.get(textarea.id || textarea.name);
        if (editor) {
          content = editor.getContent({ format: 'text' }).trim(); // Use text format to ignore whitespace-only HTML
          if (content) continue;
        }
      }

      // 2. Check ReactQuill
      const quillContainer = textarea.closest('.dynamic-richtext-container');
      if (quillContainer) {
        const quillEditor = quillContainer.querySelector('.ql-editor') as HTMLElement;
        if (quillEditor) {
          // Get plain text content (ignore formatting/whitespace)
          content = quillEditor.textContent?.trim() || quillEditor.innerText?.trim() || '';
          if (content) continue;
        }
      }

      // 3. Fallback: raw textarea content (for uninitialized editors)

      content = (textarea.value || textarea.innerHTML || '').replace(/<(?!img\b)[^>]*>/gi, '').trim();
      if (!content) {
        if (showErrors) {
          const msg = this.config.isArabic ? 'هذا الحقل مطلوب' : 'This field is required';
          this.displayFieldError(textarea, msg);
        }
        
        return false;
      }
      else {
        if (showErrors) {
          this.clearFieldError(textarea);
        }
      }
    }

    return true;
  }

  private normalizeTemplateMarkup(template: string): { template: string; enableArabicToggle: boolean } {
    const raw = String(template || '').trim();
    if (!raw) {
      return { template: '', enableArabicToggle: false };
    }

    const holder = document.createElement('div');
    holder.innerHTML = raw;
    const onlyChild = holder.childElementCount === 1 ? holder.firstElementChild : null;

    if (onlyChild && onlyChild.tagName.toLowerCase() === 'form') {
      const outerForm = onlyChild as HTMLFormElement;
      const enableArabicToggle = outerForm.getAttribute('data-enable-arabic-toggle') === 'true';
      return {
        template: outerForm.innerHTML,
        enableArabicToggle
      };
    }

    return { template: raw, enableArabicToggle: false };
  }

  private hideModalLoadingIndicators(modalContainer: HTMLElement): void {
    const initialLoader = modalContainer.querySelector('#dynamic-modal-initial-loader') as HTMLElement | null;
    if (initialLoader) {
      initialLoader.style.display = 'none';
      initialLoader.style.visibility = 'hidden';
    }

    const loadingOverlays = Array.from(modalContainer.querySelectorAll('#dynamic-crud-modal-loading')) as HTMLElement[];
    loadingOverlays.forEach((loadingOverlay) => {
      
      loadingOverlay.style.opacity = '0';
      loadingOverlay.style.pointerEvents = 'none';
      setTimeout(() => {
        loadingOverlay.style.display = 'none';
        loadingOverlay.style.visibility = 'hidden';
      }, 300);
    });

    const bodyContainer = modalContainer.querySelector('#dynamic-crud-modal-body') as HTMLElement | null;
    if (bodyContainer) {
      bodyContainer.style.visibility = 'visible';
    }
  }

  private async waitForModalPaint(): Promise<void> {
    await new Promise<void>((resolve) => {
      if (typeof window === 'undefined' || typeof window.requestAnimationFrame !== 'function') {
        setTimeout(resolve, 0);
        return;
      }

      window.requestAnimationFrame(() => {
        window.requestAnimationFrame(() => resolve());
      });
    });
  }
  private checkEnglishTemplateRequired(template: string): boolean {
    const hasHtmlElements = /<(img|table|hr|iframe|video|svg|tr|object|embed)\b[^>]*>/i.test(template);

    // 2. Check if there is any actual text content (ignoring empty spaces/nbsp)
    const hasTextContent = template ? template.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g, '').trim().length > 0 : false;
    // Show the column if there are elements OR text
    const isEmpty = !hasHtmlElements && !hasTextContent;
    return isEmpty;

  }
  private PrepareEmailBody(template: string, ArabicTemplate: string, departmentText: string): string {
    // 1. Check if the string contains "Self-Closing" or "Media" tags 
    // This catches <img>, <hr>, <br>, <iframe>, <video>, <svg>, <table>, etc.
    const hasHtmlElements = /<(img|table|hr|iframe|video|svg|tr|object|embed)\b[^>]*>/i.test(ArabicTemplate);

    // 2. Check if there is any actual text content (ignoring empty spaces/nbsp)
    const hasTextContent = ArabicTemplate ? ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g, '').trim().length > 0 : false;

    // Show the column if there are elements OR text
    const isArabicEmpty = !hasHtmlElements && !hasTextContent;

    const columnWidth = isArabicEmpty ? "100%" : "50%";
    /* <tr style="background:#fafafa;">
                    <td width="${columnWidth}" style="padding:10px 15px; border-bottom:1px solid #dcdcdc;">
                      <strong style="font-size:15px;">Announcement</strong>
                    </td>
                    ${!isArabicEmpty ? `
                    <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc; text-align:right;" dir="rtl">
                      <strong style="font-size:15px;">إعلان</strong>
                    </td>` : ''}
                  </tr>
                  <p style="text-align:center; font-size:16px; margin-bottom:15px;">
                    ${announcementTypeText} - ${announcementSubjectText}
                  </p>
                  */
    return `
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0">
      <style>
        /* Ensure images inside the Arabic body don't overflow the 50% column */
        .arabic-content img {
            max-width: 100% !important;
            height: auto !important;
        }
      </style>
    </head>
    <body style="margin:0; padding:20px; background:#f5f5f5; font-family:Segoe UI, Arial, sans-serif;">
      <p style="text-align:center; font-size:16px; margin-bottom:15px;">
        ${departmentText}
      </p>
      <table width="100%" cellpadding="0" cellspacing="0" role="presentation">
        <tr>
          <td align="center">
            <table width="700" cellpadding="0" cellspacing="0" style="background:#ffffff; border:1px solid #dcdcdc; border-radius:6px; table-layout: fixed;">
              
              <tr>
                <td width="${columnWidth}" valign="top" style="padding:15px; font-size:14px; line-height:1.6; ${!isArabicEmpty ? 'border-right:1px solid #e5e5e5;' : ''}">
                  <div class="english-content">
                    ${template}
                  </div>
                </td>
                ${!isArabicEmpty ? `
                <td width="50%" valign="top" dir="rtl" style="padding:15px; font-size:15px; line-height:1.8; text-align:right;">
                  <div class="arabic-content" style="direction: rtl; unicode-bidi: embed;">
                    ${ArabicTemplate}
                  </div>
                </td>` : ''}
              </tr>

            </table>
          </td>
        </tr>
      </table>
    </body>
    </html>
  `;
  }

  private getUrlNumericParam(paramNames: string[]): number | null {
    try {
      const params = new URLSearchParams(window.location.search);
      for (const n of paramNames) {
        const v = params.get(n);
        if (!v) continue;
        const num = Number(String(v).trim());
        if (Number.isFinite(num)) return num;
      }
      return null;
    } catch {
      return null;
    }
  }

  private parseFieldBinding(name: string): { fieldName: string; readonly: boolean; skipSubmit: boolean } {
    const trimmed = String(name || '').trim();
    const lower = trimmed.toLowerCase();
    const readonly = lower.endsWith('-readonly');
    const skipSubmit = lower.endsWith('-nosubmit') || lower.endsWith('-skip');
    const fieldName = trimmed.replace(/-(readonly|nosubmit|skip)$/i, '');
    return { fieldName, readonly, skipSubmit };
  }

  private async prefillInlineForm(listName: string, sp: SPFI, form: HTMLFormElement): Promise<void> {
    const isJobApplicant = /\/jobdetails\.aspx$/i.test(window.location.pathname) &&
      listName.trim().toLowerCase() === 'employee details';
    const list = sp.web.lists.getByTitle(listName);

    try {
      let item: any;
      if (isJobApplicant) {
        const email = this.config.context?.pageContext.user.email?.trim();
        if (!email) return;
        const matches = await list.items.filter("Email eq '" + email.replace(/'/g, "''") + "'")
          .orderBy('Id', false).top(1)();
        item = matches[0];
      } else {
        const itemId = this.getUrlNumericParam(['ID', 'id', 'ItemID', 'itemId', 'JobId', 'jobId']);
        if (!itemId) return;
        item = await list.items.getById(itemId).select('*')();
      }
      if (!item) return;

      const elements = form.querySelectorAll('input[name], select[name], textarea[name]');
      elements.forEach(el => {
        const element = el as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
        const binding = this.parseFieldBinding(element.name);
        if (!binding.fieldName) return;

        const value = (item as any)[binding.fieldName];
        if (value === undefined || value === null) return;

        if (element instanceof HTMLInputElement && element.type === 'checkbox') {
          element.checked = value === true || String(value).toLowerCase() === 'true' || value === 1 || value === '1';
        } else if (element instanceof HTMLInputElement && element.type === 'radio') {
          if (String(element.value) === String(value)) {
            element.checked = true;
          }
        } else {
          (element as any).value = String(value);
        }

        if (binding.readonly) {
          if (element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement) {
            element.readOnly = true;
          } else if (element instanceof HTMLSelectElement) {
            element.disabled = true;
          }
        }
      });
    } catch (e) {
      console.warn('[DynamicModalService] Prefill failed', e);
    }
  }

  public async renderInline(container: HTMLElement, template: string, formConditions?: string): Promise<void> {
    this.inlineFormContainer = container;
    this.inlineFormContainer.innerHTML = this.renderInlineForm(template);

    const form = this.inlineFormContainer.querySelector('#dynamic-crud-inline-form') as HTMLFormElement | null;
    if (!form) return;

    const submitBtn = this.inlineFormContainer.querySelector('#dynamic-submit-btn') as HTMLButtonElement | null;
    if (submitBtn) {
      submitBtn.addEventListener('click', async () => {
        this.clearAllValidationStateInContainer(form);
        // validate before submitting
        if (form) {
          if (!this.validateFormWithCustomUi(form)) {
            // if group field exists perform our custom check with message
            if (!this.validateGroupInContainer(form)) {
              // nothing else
            }
            return;
          }
          // custom group validation as well (for checkbox sets or converted dropdowns)
          if (!this.validateGroupInContainer(form)) {
            return;
          }
        }

        const formData = this.extractFormDataFromForm(form);
        await this.submitInline(formData);
      });
    }

    const { itemsList, siteRoot, context } = this.config;
    if (!itemsList || !context) return;
    const { getSP } = await import("../pnpjsConfig");
    const targetSP: SPFI = getSP(context, siteRoot);

    await this.populateChoiceFields(this.inlineFormContainer, itemsList);
    await this.initializeRichText(this.inlineFormContainer);
    this.initializeDateCalendars(this.inlineFormContainer);

    if (formConditions) {
      this.applyFormConditions(this.inlineFormContainer, formConditions);
    }

    await this.prefillInlineForm(itemsList, targetSP, form);

    // attach validation styles/handlers for inline form as well
    if (form) {
      this.attachInlineValidation(form);
    }
  }

  private async submitInline(formData: Record<string, unknown>): Promise<void> {
    const { siteRoot, context } = this.config;
    try {
      const { getSP } = await import("../pnpjsConfig");
      const targetSP: SPFI = getSP(context, siteRoot);

      const hook = (window as any).FormFlowSubmit;
      if (typeof hook === 'function') {
        await hook(formData, { sp: targetSP, context, siteRoot, config: this.config });
        return;
      }

      await this.handleFormSubmit(formData, 'create');
    } catch (e) {
      console.error('[DynamicModalService] Inline submit failed', e);
    }
  }

  /**
   * Parse form conditions from string
   * Examples:
   * - "ImplementationStatus disabled until Decision=Approved"
   * - "BeReadyBy > ReceivedDate"
   * - "FieldName required when OtherField=Value"
   */
  private parseConditions(conditionsString: string): Array<{
    targetField: string;
    action: 'disabled' | 'required' | 'validate' | 'show' | 'hide' | 'maxDate';
    condition?: {
      type: 'equals' | 'greaterThan' | 'lessThan' | 'notEmpty';
      field?: string;
      value?: string;
    };
  }> {
    const conditions: Array<{
      targetField: string;
      action: 'disabled' | 'required' | 'validate' | 'show' | 'hide' | 'maxDate';
      condition?: {
        type: 'equals' | 'greaterThan' | 'lessThan' | 'notEmpty';
        field?: string;
        value?: string;
      };
    }> = [];

    if (!conditionsString || !conditionsString.trim()) {
      return conditions;
    }

    const lines = conditionsString.split('\n').map(line => line.trim()).filter(line => line.length > 0);

    for (const line of lines) {
      try {
        // Pattern 1: "FieldName disabled until OtherField=Value"
        const disabledUntilMatch = line.match(/^(\w+)\s+disabled\s+until\s+(\w+)=(.+)$/i);
        if (disabledUntilMatch) {
          conditions.push({
            targetField: disabledUntilMatch[1],
            action: 'disabled',
            condition: {
              type: 'equals',
              field: disabledUntilMatch[2],
              value: disabledUntilMatch[3]
            }
          });
          continue;
        }

        // Pattern 2: "FieldName > OtherField" or "FieldName < OtherField"
        const comparisonMatch = line.match(/^(\w+)\s+([><])\s+(\w+)$/i);
        if (comparisonMatch) {
          conditions.push({
            targetField: comparisonMatch[1],
            action: 'validate',
            condition: {
              type: comparisonMatch[2] === '>' ? 'greaterThan' : 'lessThan',
              field: comparisonMatch[3]
            }
          });
          continue;
        }

        // Pattern 3: "FieldName required when OtherField=Value"
        const requiredWhenMatch = line.match(/^(\w+)\s+required\s+when\s+(\w+)=(.+)$/i);
        if (requiredWhenMatch) {
          conditions.push({
            targetField: requiredWhenMatch[1],
            action: 'required',
            condition: {
              type: 'equals',
              field: requiredWhenMatch[2],
              value: requiredWhenMatch[3]
            }
          });
          continue;
        }

        // Pattern 3b: "FieldName required" (always required)
        const unconditionalRequiredMatch = line.match(/^(\w+)\s+required$/i);
        if (unconditionalRequiredMatch) {
          conditions.push({
            targetField: unconditionalRequiredMatch[1],
            action: 'required',
            condition: undefined
          });
          continue;
        }

        // Pattern 4: "FieldName show when OtherField=Value" or "FieldName hide when OtherField=Value"
        const showWhenMatch = line.match(/^(\w+)\s+(show|hide)\s+when\s+(\w+)=(.+)$/i);
        if (showWhenMatch) {
          conditions.push({
            targetField: showWhenMatch[1],
            action: showWhenMatch[2].toLowerCase() as 'show' | 'hide',
            condition: {
              type: 'equals',
              field: showWhenMatch[3],
              value: showWhenMatch[4]
            }
          });
          continue;
        }

        // Pattern 5: "FieldName maxDate today" - limit date field to today and earlier
        const maxDateMatch = line.match(/^(\w+)\s+maxDate\s+today$/i);
        if (maxDateMatch) {
          conditions.push({
            targetField: maxDateMatch[1],
            action: 'maxDate',
            condition: undefined
          });
          continue;
        }

        console.warn('[DynamicModalService] Could not parse condition:', line);
      } catch (error) {
        console.warn('[DynamicModalService] Error parsing condition line:', line, error);
      }
    }

    return conditions;
  }

  /**
   * Apply form conditions to the modal form
   */
  // options.skipFields allows callers (e.g. clone mode) to prevent certain fields from being affected
  // by show/hide/required/disabled logic. This is useful when the form is reopened as 'clone' and
  // you want the rich text Body field to remain visible even if conditions would otherwise hide it.
  private applyFormConditions(
    container: HTMLElement,
    conditionsString: string,
    options?: { skipFields?: string[] }
  ): void {
    if (!conditionsString || !conditionsString.trim()) {
      
      return;
    }

    const conditions = this.parseConditions(conditionsString);
    if (conditions.length === 0) {
      console.warn('[DynamicModalService] No conditions parsed from string:', conditionsString);
      return;
    }

    const form = container.querySelector('#dynamic-crud-modal-form') as HTMLFormElement;
    if (!form) {
      console.error('[DynamicModalService] Form not found in container');
      return;
    }

    console.log('[DynamicModalService] Applying form conditions:', {
      conditionsCount: conditions.length,
      conditions: conditions,
      formFields: Array.from(form.querySelectorAll('[name]')).map((el: Element) => (el as HTMLInputElement).name)
    });

    // Function to evaluate a condition
    const evaluateCondition = (condition: {
      type: 'equals' | 'greaterThan' | 'lessThan' | 'notEmpty';
      field?: string;
      value?: string;
    }): boolean => {
      if (!condition.field) {
        return true;
      }

      // Store field name in a variable after null check (TypeScript knows it's defined now)
      const conditionFieldName = condition.field;

      // Try exact match first
      let fieldElement = form.querySelector(`[name="${conditionFieldName}"]`) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

      // If not found, try case-insensitive match
      if (!fieldElement) {
        const allFields = form.querySelectorAll('[name]');
        for (let i = 0; i < allFields.length; i++) {
          const field = allFields[i] as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
          if (field.getAttribute('name')?.toLowerCase() === conditionFieldName.toLowerCase()) {
            fieldElement = field;
            console.warn('[DynamicModalService] Found condition field with case-insensitive match:', {
              conditionField: conditionFieldName,
              actualField: field.getAttribute('name')
            });
            break;
          }
        }
      }

      if (!fieldElement) {
        const availableFields = Array.from(form.querySelectorAll('[name]')).map((el: Element) => (el as HTMLInputElement).getAttribute('name')).filter(Boolean);
        console.warn('[DynamicModalService] Condition field not found:', {
          conditionField: conditionFieldName,
          availableFields: availableFields,
          suggestion: availableFields.find(f => f?.toLowerCase().includes(conditionFieldName.toLowerCase()) || conditionFieldName.toLowerCase().includes(f?.toLowerCase() || ''))
        });
        return false;
      }

      const fieldValue = fieldElement.type === 'checkbox'
        ? (fieldElement as HTMLInputElement).checked
        : fieldElement.value;

      switch (condition.type) {
        case 'equals': {
          const actual = String(fieldValue ?? '').trim().toLowerCase();
          const expectedRaw = String(condition.value ?? '').trim();
          const expectedList = expectedRaw.split(/\|\||,|\|/).map(v => v.trim().toLowerCase()).filter(Boolean);
          return expectedList.includes(actual);
        }
        case 'notEmpty':
          return String(fieldValue).trim() !== '';
        case 'greaterThan':
        case 'lessThan': {
          // For date comparisons - only works with string values (date inputs)
          if (typeof fieldValue !== 'string') {
            return false;
          }
          const targetDate = new Date(fieldValue);
          // conditionFieldName is already defined and checked above
          const compareField = form.querySelector(`[name="${conditionFieldName}"]`) as HTMLInputElement;
          const compareDate = compareField && typeof compareField.value === 'string' ? new Date(compareField.value) : null;

          if (!targetDate || isNaN(targetDate.getTime()) || !compareDate || isNaN(compareDate.getTime())) {
            return false;
          }

          return condition.type === 'greaterThan'
            ? targetDate > compareDate
            : targetDate < compareDate;
        }
        default:
          return true;
      }
    };

    // Function to apply conditions
    const applyConditions = () => {
      for (const cond of conditions) {
        // skip fields that the caller has explicitly opted out of
        if (options?.skipFields && options.skipFields.includes(cond.targetField)) {
          continue;
        }

        const targetElement = form.querySelector(`[name="${cond.targetField}"]`) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
        if (!targetElement) {
          console.warn('[DynamicModalService] Target field not found for condition:', cond.targetField);
          continue;
        }

        const conditionMet = cond.condition ? evaluateCondition(cond.condition) : true;
        console.log('[DynamicModalService] Applying condition:', {
          targetField: cond.targetField,
          action: cond.action,
          condition: cond.condition,
          conditionMet
        });

        switch (cond.action) {
          case 'disabled':
            if (targetElement instanceof HTMLInputElement || targetElement instanceof HTMLSelectElement || targetElement instanceof HTMLTextAreaElement) {
              const wasDisabled = targetElement.disabled;
              targetElement.disabled = !conditionMet;
              // Update visual appearance
              if (targetElement.disabled) {
                targetElement.style.opacity = '0.6';
                targetElement.style.cursor = 'not-allowed';
                const dateWrapper = targetElement.parentElement?.classList.contains('date-input-wrapper')
                  ? targetElement.parentElement
                  : targetElement.closest('.date-input-wrapper');
                if (dateWrapper) {
                  dateWrapper.classList.add('date-input-wrapper--disabled');
                  (dateWrapper as HTMLElement).style.pointerEvents = 'none';
                  (dateWrapper as HTMLElement).style.cursor = 'not-allowed';
                  (dateWrapper as HTMLElement).style.opacity = '0.6';
                }
                // Clear the field value when it becomes disabled (transition from enabled → disabled)
                // OR whenever it is disabled but still holds a value (covers edit mode where the
                // field is populated after conditions run).
                const hadValue = targetElement.type === 'checkbox'
                  ? (targetElement as HTMLInputElement).checked
                  : String(targetElement.value || '').trim() !== '';

                if (!wasDisabled || hadValue) {
                  if (targetElement instanceof HTMLSelectElement) {
                    targetElement.value = '';
                    // The select may have been converted into a custom dropdown
                    // (StaffIdeas dropdown). Dispatch a change event so its visible
                    // button text resets back to the placeholder.
                    targetElement.dispatchEvent(new Event('change', { bubbles: true }));
                  } else if (targetElement.type === 'checkbox') {
                    (targetElement as HTMLInputElement).checked = false;
                  } else {
                    targetElement.value = '';
                    // For custom date inputs, also clear the friendly overlay text
                    // (the native input text is transparent, so the overlay is what the user sees).
                    if (targetElement.type === 'date' || targetElement.type === 'datetime-local') {
                      const displayEl = targetElement.parentElement?.querySelector('.date-input-display') as HTMLElement | null;
                      if (displayEl) {
                        displayEl.textContent = '';
                      }
                    }
                  }
                  // A disabled field can never be invalid: clear any custom validity and error UI
                  // so a stale "required" message doesn't block submit. This runs AFTER the
                  // change dispatch above so it also wipes any error that handler may have shown.
                  try {
                    (targetElement as HTMLInputElement).setCustomValidity('');
                  } catch {
                    // ignore
                  }
                  this.clearFieldError(targetElement);
                }
                // Mark the field so submit explicitly sends null to clear the SharePoint
                // column. Disabled controls are excluded from FormData, so without this the
                // old list value would persist.
                targetElement.setAttribute('data-condition-cleared', 'true');
              } else {
                targetElement.style.opacity = '1';
                targetElement.style.cursor = '';
                const dateWrapper = targetElement.parentElement?.classList.contains('date-input-wrapper')
                  ? targetElement.parentElement
                  : targetElement.closest('.date-input-wrapper');
                if (dateWrapper) {
                  dateWrapper.classList.remove('date-input-wrapper--disabled');
                  (dateWrapper as HTMLElement).style.pointerEvents = '';
                  (dateWrapper as HTMLElement).style.cursor = '';
                  (dateWrapper as HTMLElement).style.opacity = '1';
                }
                // Field is enabled again; it can now be submitted normally.
                targetElement.removeAttribute('data-condition-cleared');
              }
            }
            break;

          case 'required':
            if (targetElement instanceof HTMLInputElement || targetElement instanceof HTMLSelectElement || targetElement instanceof HTMLTextAreaElement) {
              const allReqForTarget = conditions.filter(c => c.action === 'required' && c.targetField.toLowerCase() === cond.targetField.toLowerCase());
              const anyMet = allReqForTarget.some(c => !c.condition || evaluateCondition(c.condition));
              if (anyMet) {
                targetElement.setAttribute('required', 'required');
                targetElement.required = true;
              } else {
                targetElement.removeAttribute('required');
                targetElement.required = false;
                this.clearFieldError(targetElement);
              }

              // Update visual asterisk on label
              const targetKey = cond.targetField.trim();
              const label = (form.querySelector(`label[for="${targetKey}"]`) ||
                form.querySelector(`label[for="${targetKey.toLowerCase()}"]`) ||
                form.querySelector(`label[for="${targetKey.toUpperCase()}"]`)) as HTMLLabelElement | null;
              if (label) {
                const existing = label.querySelector('span.dynamic-required-asterisk, span.text-danger') as HTMLSpanElement | null;
                if (anyMet) {
                  if (!existing) {
                    const star = document.createElement('span');
                    star.className = 'dynamic-required-asterisk text-danger';
                    star.textContent = '*';
                    star.style.marginLeft = '4px';
                    label.appendChild(star);
                  }
                } else if (existing && existing.classList.contains('dynamic-required-asterisk')) {
                  existing.remove();
                }
              }
            }
            break;

          case 'show': {
            // Show field when condition is met
            const fieldContainer = targetElement.closest('.mb-3') as HTMLElement || targetElement.parentElement as HTMLElement;
            if (fieldContainer) {
              if (conditionMet) {
                fieldContainer.style.display = '';
              } else {
                fieldContainer.style.display = 'none';
              }
            } else {
              // Fallback: hide/show the element itself
              if (conditionMet) {
                (targetElement as HTMLElement).style.display = '';
              } else {
                (targetElement as HTMLElement).style.display = 'none';
              }
            }
            break;
          }

          case 'hide': {
            // Hide field when condition is met (opposite of show)
            const hideContainer = targetElement.closest('.mb-3') as HTMLElement || targetElement.parentElement as HTMLElement;
            if (hideContainer) {
              if (conditionMet) {
                hideContainer.style.display = 'none';
              } else {
                hideContainer.style.display = '';
              }
            } else {
              // Fallback: hide/show the element itself
              if (conditionMet) {
                (targetElement as HTMLElement).style.display = 'none';
              } else {
                (targetElement as HTMLElement).style.display = '';
              }
            }
            break;
          }

          case 'maxDate': {
            // Set max date to today for date inputs
            if (targetElement.type === 'date') {
              const today = new Date();
              const year = today.getFullYear();
              const month = String(today.getMonth() + 1).padStart(2, '0');
              const day = String(today.getDate()).padStart(2, '0');
              const maxDateValue = `${year}-${month}-${day}`;
              (targetElement as HTMLInputElement).setAttribute('max', maxDateValue);

              // Add validation to prevent future dates
              const validateMaxDate = (): void => {
                if (targetElement.value && targetElement.value > maxDateValue) {
                  (targetElement as HTMLInputElement).setCustomValidity('Date cannot be in the future');
                } else {
                  (targetElement as HTMLInputElement).setCustomValidity('');
                }
              };

              targetElement.addEventListener('change', validateMaxDate);
              targetElement.addEventListener('input', validateMaxDate);
            }
            break;
          }

          case 'validate':
            // Date validation - add custom validation
            if (targetElement.type === 'date' && cond.condition?.field) {
              const condition = cond.condition;
              const conditionFieldName = String(condition.field);
              // Try exact match first, then case-insensitive match
              let compareField = form.querySelector(`[name="${conditionFieldName}"]`) as HTMLInputElement;

              // If not found, try case-insensitive search
              if (!compareField) {
                const allInputs = form.querySelectorAll('input[type="date"][name]');
                for (let i = 0; i < allInputs.length; i++) {
                  const input = allInputs[i] as HTMLInputElement;
                  if (input.getAttribute('name')?.toLowerCase() === conditionFieldName.toLowerCase()) {
                    compareField = input;
                    console.warn('[DynamicModalService] Found date field with case-insensitive match:', {
                      conditionField: conditionFieldName,
                      actualField: input.getAttribute('name')
                    });
                    break;
                  }
                }
              }

              if (compareField) {
                const toDateOnly = (d: Date): string => {
                  const yyyy = d.getFullYear();
                  const mm = String(d.getMonth() + 1).padStart(2, '0');
                  const dd = String(d.getDate()).padStart(2, '0');
                  return `${yyyy}-${mm}-${dd}`;
                };

                const addDays = (dateOnly: string, days: number): string | null => {
                  if (!dateOnly) return null;
                  const dt = new Date(dateOnly);
                  if (isNaN(dt.getTime())) return null;
                  dt.setDate(dt.getDate() + days);
                  return toDateOnly(dt);
                };

                const updateValidityAndPickerLimits = (): void => {
                  // Disable invalid selections in calendar
                  if (condition.type === 'greaterThan') {
                    const minExclusive = compareField.value ? addDays(compareField.value, 1) : null;
                    if (minExclusive) {
                      targetElement.setAttribute('min', minExclusive);
                    } else {
                      targetElement.removeAttribute('min');
                    }
                  }
                  if (condition.type === 'lessThan') {
                    const maxExclusive = compareField.value ? addDays(compareField.value, -1) : null;
                    if (maxExclusive) {
                      targetElement.setAttribute('max', maxExclusive);
                    } else {
                      targetElement.removeAttribute('max');
                    }
                  }

                  // Clear validation if either field is empty
                  if (!targetElement.value || !compareField.value) {
                    targetElement.setCustomValidity('');
                    return;
                  }

                  const targetDate = new Date(targetElement.value);
                  const compareDate = new Date(compareField.value);
                  if (isNaN(targetDate.getTime()) || isNaN(compareDate.getTime())) {
                    targetElement.setCustomValidity('');
                    return;
                  }

                  const isValid = condition.type === 'greaterThan'
                    ? targetDate > compareDate
                    : targetDate < compareDate;

                  if (!isValid) {
                    const compareFieldName = compareField.getAttribute('name') || conditionFieldName;
                    targetElement.setCustomValidity(
                      condition.type === 'greaterThan'
                        ? `This date must be greater than ${compareFieldName}`
                        : `This date must be less than ${compareFieldName}`
                    );
                  } else {
                    targetElement.setCustomValidity('');
                  }
                };

                // Apply immediately and keep updated while user changes either field
                updateValidityAndPickerLimits();
                targetElement.addEventListener('change', updateValidityAndPickerLimits);
                targetElement.addEventListener('input', updateValidityAndPickerLimits);
                compareField.addEventListener('change', updateValidityAndPickerLimits);
                compareField.addEventListener('input', updateValidityAndPickerLimits);
              } else {
                console.warn('[DynamicModalService] Compare field not found for date validation:', {
                  conditionField: cond.condition.field,
                  targetField: cond.targetField,
                  availableDateFields: Array.from(form.querySelectorAll('input[type="date"][name]')).map((el: Element) => (el as HTMLInputElement).getAttribute('name'))
                });
              }
            } else if (cond.condition?.field && targetElement.type !== 'date') {
              console.warn('[DynamicModalService] Date validation condition applied to non-date field:', {
                targetField: cond.targetField,
                fieldType: targetElement.type,
                expectedType: 'date'
              });
            }
            break;
        }
      }
    };

    // Apply conditions initially
    applyConditions();

    // Set up event listeners to re-evaluate conditions when fields change
    const watchedFields = new Set<string>();
    conditions.forEach(cond => {
      if (cond.condition?.field) {
        watchedFields.add(cond.condition.field);
      }
      watchedFields.add(cond.targetField);
    });

    // remove any watched fields that are in the skip list
    if (options?.skipFields && options.skipFields.length) {
      options.skipFields.forEach(f => watchedFields.delete(f));
    }

    watchedFields.forEach(fieldName => {
      const fieldElement = form.querySelector(`[name="${fieldName}"]`);
      if (fieldElement) {
        fieldElement.addEventListener('change', applyConditions);
        fieldElement.addEventListener('input', applyConditions);
      }
    });

    // Also validate on form submit
    form.addEventListener('submit', (e) => {
      applyConditions();
      // Trigger validation check
      if (!this.validateFormWithCustomUi(form)) {
        e.preventDefault();
      }
    });
  }

  private isVacancyPerformanceScope(listName?: string): boolean {
    return this.isManageCareerPage() && String(listName || '').trim().toLowerCase() === 'vacancies';
  }

  private isManageCareerPage(): boolean {
    try {
      const path = String(window?.location?.pathname || '').toLowerCase();
      return path.includes('/admin/managecareer');
    } catch {
      return false;
    }
  }

  private escapePreviewHtml(value: unknown): string {
    return String(value ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  private stringifyPreviewValue(value: unknown): string {
    const isArabic = this.getEffectiveArabicFlag();

    if (value === null || value === undefined) return '';
    if (typeof value === 'boolean') {
      return value
        ? (isArabic ? 'نعم' : 'Yes')
        : (isArabic ? 'لا' : 'No');
    }
    if (value instanceof File) {
      return value.name;
    }
    if (Array.isArray(value)) {
      const arr = value
        .map((v) => this.stringifyPreviewValue(v))
        .filter((v) => String(v || '').trim() !== '');
      return arr.join(', ');
    }
    if (typeof value === 'object') {
      const anyVal = value as any;
      if (typeof anyVal?.name === 'string' && anyVal.name.trim()) {
        return anyVal.name.trim();
      }
      if (typeof anyVal?.Title === 'string' && anyVal.Title.trim()) {
        return anyVal.Title.trim();
      }
      return String(value);
    }

    const raw = String(value);

    // Detect ISO date strings from date inputs (yyyy-MM-dd) and format as "dd MMM yyyy"
    const isoDateMatch = raw.trim().match(/^(\d{4})-(\d{2})-(\d{2})(T.*)?$/);
    if (isoDateMatch) {
      const year = parseInt(isoDateMatch[1], 10);
      const month = parseInt(isoDateMatch[2], 10) - 1;
      const day = parseInt(isoDateMatch[3], 10);
      const d = new Date(year, month, day);
      if (!isNaN(d.getTime()) && d.getFullYear() === year && d.getMonth() === month && d.getDate() === day) {
        const monthsShort = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const monthsAR = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
        const dayStr = String(d.getDate()).padStart(2, '0');
        const monthName = isArabic ? monthsAR[d.getMonth()] : monthsShort[d.getMonth()];
        let formatted = `${dayStr} ${monthName} ${d.getFullYear()}`;
        if (isArabic) {
          const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
          formatted = formatted.replace(/[0-9]/g, (c) => arabicDigits[parseInt(c)]);
        }
        return formatted;
      }
    }

    // Treat common empty rich-text placeholders as empty values.
    const normalizedHtml = raw
      .replace(/&nbsp;/gi, ' ')
      .replace(/\u00a0/g, ' ')
      .replace(/<br\s*\/?>/gi, ' ')
      .replace(/<[^>]*>/g, ' ')
      .replace(/\s{2,}/g, ' ')
      .trim();

    if (!normalizedHtml) {
      return '';
    }

    return normalizedHtml;
  }

  private getPreviewControlFromForm(form: HTMLFormElement, key: string): HTMLElement | null {
    const candidateNames = [
      key,
      key.endsWith('Id') ? key.substring(0, key.length - 2) : `${key}Id`
    ];

    for (const candidate of candidateNames) {
      if (!candidate) continue;
      const named = (form.elements as any).namedItem(candidate);
      if (named instanceof HTMLElement) return named;
      if (named && typeof named === 'object' && 'length' in named && named.length > 0) {
        return named[0] as HTMLElement;
      }
    }

    return null;
  }

  private getPreviewDisplayValueFromControl(
    form: HTMLFormElement,
    key: string,
    rawValue: unknown,
    control: HTMLElement | null
  ): unknown {
    if (!control) return rawValue;

    if (control instanceof HTMLSelectElement) {
      if (control.multiple) {
        const selectedTexts = Array.from(control.selectedOptions)
          .map((opt) => String(opt.textContent || '').trim())
          .filter(Boolean);
        return selectedTexts.length > 0 ? selectedTexts : rawValue;
      }

      const selected = control.selectedOptions?.[0] || control.options?.[control.selectedIndex];
      const selectedText = String(selected?.textContent || '').trim();
      return selectedText || rawValue;
    }

    if (control instanceof HTMLInputElement && control.type === 'radio') {
      const checked = form.querySelector(`input[type="radio"][name="${key}"]:checked`) as HTMLInputElement | null;
      if (!checked) return rawValue;

      const checkedId = checked.id || checked.name;
      const directLabel = checkedId
        ? (form.querySelector(`label[for="${checkedId}"]`) as HTMLLabelElement | null)
        : null;
      const wrappedLabel = checked.closest('label') as HTMLLabelElement | null;
      const radioLabel = String((directLabel?.textContent || wrappedLabel?.textContent || '')).trim();
      return radioLabel || checked.value || rawValue;
    }

    if (control instanceof HTMLInputElement && control.type === 'checkbox') {
      const checkboxes = Array.from(form.querySelectorAll(`input[type="checkbox"][name="${key}"]`)) as HTMLInputElement[];
      if (checkboxes.length > 1) {
        const checkedLabels = checkboxes
          .filter((cb) => cb.checked)
          .map((cb) => {
            const cbId = cb.id || cb.name;
            const directLabel = cbId
              ? (form.querySelector(`label[for="${cbId}"]`) as HTMLLabelElement | null)
              : null;
            const wrappedLabel = cb.closest('label') as HTMLLabelElement | null;
            return String((directLabel?.textContent || wrappedLabel?.textContent || cb.value || '')).trim();
          })
          .filter(Boolean);

        return checkedLabels.length > 0 ? checkedLabels : rawValue;
      }
    }

    return rawValue;
  }

  private isPreviewRichTextField(key: string, control: HTMLElement | null, value: unknown): boolean {
    const configured = (this.config?.richTextFields || [])
      .map((f) => String(f || '').trim().toLowerCase())
      .filter(Boolean);
    const normalizedKey = String(key || '').trim().toLowerCase();

    if (normalizedKey && configured.includes(normalizedKey)) {
      return true;
    }

    if (control instanceof HTMLTextAreaElement) {
      if (control.closest('.ck-editor, .ql-container, .dynamic-richtext-container')) {
        return true;
      }

      const raw = String(value ?? '').trim();
      if (/<\/?[a-z][\s\S]*?>/i.test(raw)) {
        return true;
      }
    }

    return false;
  }

  private sanitizePreviewRichTextHtml(rawHtml: string): string {
    const initial = String(rawHtml || '')
      .replace(/<script[\s\S]*?<\/script>/gi, '')
      .replace(/<iframe[\s\S]*?<\/iframe>/gi, '')
      .replace(/<object[\s\S]*?<\/object>/gi, '')
      .replace(/<embed[\s\S]*?<\/embed>/gi, '')
      .trim();

    if (!initial) return '';

    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(`<div>${initial}</div>`, 'text/html');
      const root = doc.body.firstElementChild as HTMLElement | null;
      if (!root) return '';

      root.querySelectorAll('script, iframe, object, embed').forEach((el) => el.remove());
      root.querySelectorAll('*').forEach((el) => {
        const attrs = Array.from(el.attributes);
        attrs.forEach((attr) => {
          const name = String(attr.name || '').toLowerCase();
          const value = String(attr.value || '').trim();
          if (name.startsWith('on')) {
            el.removeAttribute(attr.name);
            return;
          }

          if ((name === 'href' || name === 'src') && /^javascript\s*:/i.test(value)) {
            el.removeAttribute(attr.name);
          }
        });
      });

      return root.innerHTML.trim();
    } catch {
      return this.escapePreviewHtml(initial);
    }
  }

  private extractFileFieldKeyFromInternalKey(key: string): string | null {
    const m = key.match(/^_(.+)_files$/);
    if (!m || !m[1]) return null;
    return m[1];
  }

  private getPreviewFiles(value: unknown, control: HTMLElement | null): File[] {
    if (value instanceof File) {
      return [value];
    }

    if (Array.isArray(value)) {
      return value.filter((v): v is File => v instanceof File);
    }

    if (control instanceof HTMLInputElement && control.type === 'file' && control.files && control.files.length > 0) {
      return Array.from(control.files);
    }

    return [];
  }

  private clearPreviewObjectUrls(): void {
    this.previewObjectUrls.forEach((u) => {
      try {
        URL.revokeObjectURL(u);
      } catch {
        // ignore
      }
    });
    this.previewObjectUrls = [];
  }

  private buildPreviewAttachmentsHtml(
    existing: Array<{ name: string; url: string; size: string }>,
    newFiles: File[]
  ): string {
    const fileIconSvg = `<svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
      <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>`;

    const items: string[] = [];

    const resolveAttachmentName = (name: string, url: string, fallbackIndex: number): string => {
      const explicit = String(name || '').trim();
      if (explicit) return explicit;

      try {
        const rawUrl = String(url || '').trim();
        if (rawUrl) {
          const parsed = new URL(rawUrl, window.location.origin);
          const segment = parsed.pathname.split('/').filter(Boolean).pop() || '';
          const decoded = decodeURIComponent(segment).trim();
          if (decoded) return decoded;
        }
      } catch {
        // ignore and fall through
      }

      const rawUrl = String(url || '').trim();
      if (rawUrl) {
        const withoutQuery = rawUrl.split('?')[0] || '';
        const segment = withoutQuery.split('/').filter(Boolean).pop() || '';
        if (segment) {
          try {
            const decoded = decodeURIComponent(segment).trim();
            if (decoded) return decoded;
          } catch {
            const plain = segment.trim();
            if (plain) return plain;
          }
        }
      }

      return `Attachment ${fallbackIndex}`;
    };

    // When new files are added, show only the new ones (no saved ones)
    if (newFiles.length > 0) {
      newFiles.forEach((file, index) => {
        const objectUrl = URL.createObjectURL(file);
        this.previewObjectUrls.push(objectUrl);
        const cardId = `cvCurrentWrap-preview-new-${index + 1}`;
        const safeName = this.escapePreviewHtml(file.name || `file-${index + 1}`);
        const safeSize = this.escapePreviewHtml(this.formatFileSizeShort(file.size));
        items.push(`
          <div id="${cardId}" class="cv-current cv-selected" style="display: block;">
            <div class="d-flex">
              <div class="cv-selected-left d-flex gap-3 align-items-center">
                <div class="cv-icon">${fileIconSvg}</div>
                <div class="d-flex flex-column gap-2">
                  <div class="cv-filename">${safeName}</div>
                  <div class="cv-filesize">${safeSize}</div>
                </div>
              </div>
            </div>
          </div>`);
      });
    } else {
      // When no new files, show only the saved ones (preview is non-download)
      existing.forEach(({ name, url, size }, index) => {
        const cardId = `cvCurrentWrap-preview-existing-${items.length + 1}`;
        const resolvedName = resolveAttachmentName(name, url, index + 1);
        const safeName = this.escapePreviewHtml(resolvedName);
        const safeSize = size ? this.escapePreviewHtml(size) : '';
        items.push(`
          <div id="${cardId}" class="cv-current cv-selected" style="display: block;">
            <div class="d-flex">
              <div class="cv-selected-left d-flex gap-3 align-items-center">
                <div class="cv-icon">${fileIconSvg}</div>
                <div class="d-flex flex-column gap-2">
                  <div class="cv-filename">${safeName}</div>
                  ${safeSize ? `<div class="cv-filesize">${safeSize}</div>` : ''}
                </div>
              </div>
            </div>
          </div>`);
      });
    }

    if (!items.length) return '';
    return `<div class="cv-file-list">${items.join('')}</div>`;
  }

  private applyDefaultOpenStatus(container: HTMLElement): void {
    if (!this.isManageCareerPage()) return;

    const statusSelect = container.querySelector('select[name="Status"]') as HTMLSelectElement | null;
    if (!statusSelect) return;

    // Keep any explicit value already selected by template or user.
    if (String(statusSelect.value || '').trim() !== '') return;

    const openOption = Array.from(statusSelect.options).find((opt) => {
      const optionValue = String(opt.value || '').trim().toLowerCase();
      const optionText = String(opt.textContent || '').trim().toLowerCase();
      return optionValue === 'open' || optionText === 'open';
    });

    if (!openOption) return;

    statusSelect.value = openOption.value;
    openOption.selected = true;
    statusSelect.dispatchEvent(new Event('change', { bubbles: true }));
  }

  private buildPreviewRowsHtml(form: HTMLFormElement, formData: Record<string, unknown>): string {
    const rows: Array<{ key: string; label: string; html: string }> = [];
    this.clearPreviewObjectUrls();

    const normalizePreviewToken = (value: string): string =>
      String(value || '').toLowerCase().replace(/[\s_:\-]+/g, '');

    const isJobPurposeField = (key: string, label: string): boolean => {
      const keyToken = normalizePreviewToken(key);
      const labelToken = normalizePreviewToken(label);
      const targets = ['jobpurpose', 'arabicjobpurpose'];
      return targets.some((t) =>
        keyToken === t || labelToken === t || keyToken.includes(t) || labelToken.includes(t)
      );
    };

    const configuredRichTextTokens = new Set(
      (this.config?.richTextFields || [])
        .map((f) => normalizePreviewToken(String(f || '')))
        .filter(Boolean)
    );
    configuredRichTextTokens.add('jobpurpose');
    configuredRichTextTokens.add('arabicjobpurpose');

    // Extract only direct text nodes from a label — avoids contamination from child UI elements
    // (e.g. dropzone labels that wrap "Upload a file..." spans, or existing-attachment divs)
    const getDirectLabelText = (el: HTMLElement): string => {
      let text = '';
      el.childNodes.forEach((node) => {
        if (node.nodeType === Node.TEXT_NODE) text += node.textContent || '';
      });
      return text.replace(/\*/g, '').trim();
    };

    // Resolve a clean display label for a form control.
    // For file fields, label[for="fieldName"] IS the upload-box wrapper — reading its textContent
    // would pull in all the dropzone UI text. Skip it and look for a sibling form-label instead.
    const resolveLabel = (effectiveKey: string, control: HTMLElement | null, isFile: boolean): string => {
      let labelText = effectiveKey;
      if (isFile) {
        const groupEl = control?.closest('.mb-3') as HTMLElement | null;
        if (groupEl) {
          const sibling = Array.from(groupEl.querySelectorAll('label')).find((l) => {
            return !l.classList.contains('upload-box') &&
              l.getAttribute('for') !== effectiveKey &&
              l.getAttribute('for') !== (control as HTMLInputElement | null)?.id;
          }) as HTMLLabelElement | undefined;
          if (sibling) {
            const clean = getDirectLabelText(sibling) || String(sibling.textContent || '').replace(/\*/g, '').trim();
            if (clean) labelText = clean;
          }
        }
        return labelText;
      }
      if (!control) return labelText;
      const controlId = (control as HTMLInputElement).id || (control as HTMLInputElement).name;
      const directLabel = controlId
        ? (form.querySelector(`label[for="${controlId}"]`) as HTMLLabelElement | null)
        : null;
      const wrappedLabel = control.closest('label') as HTMLLabelElement | null;
      const groupLabel = control.closest('.mb-3')?.querySelector('label') as HTMLLabelElement | null;
      if (directLabel) {
        const clean = getDirectLabelText(directLabel) || String(directLabel.textContent || '').replace(/\*/g, '').trim();
        if (clean) labelText = clean;
      } else {
        const fallbackLabel = wrappedLabel || groupLabel;
        if (fallbackLabel) {
          const clean = getDirectLabelText(fallbackLabel);
          if (clean) labelText = clean;
        }
      }
      return labelText;
    };

    Object.entries(formData).forEach(([key, value]) => {
      if (!key) return;
      if (key.endsWith('__radio')) return;

      const mappedFileFieldKey = this.extractFileFieldKeyFromInternalKey(key);
      if (key.startsWith('_') && !mappedFileFieldKey) return;

      const effectiveKey = mappedFileFieldKey || key;
      const isFileField = !!mappedFileFieldKey;

      const control = this.getPreviewControlFromForm(form, effectiveKey);
      const previewFiles = this.getPreviewFiles(value, control);
      const hasPreviewFiles = previewFiles.length > 0;

      // For file fields, also collect existing saved attachments from the DOM
      let existingAttachmentItems: Array<{ name: string; url: string; size: string }> = [];
      if (isFileField) {
        form.querySelectorAll('.existing-attachment-item:not([data-remove="true"])').forEach((item) => {
          const link = item.querySelector('a.cv-tile, a') as HTMLAnchorElement | null;
          const nameEl = item.querySelector('.cv-filename') as HTMLElement | null;
          const fileNameFromHref = (() => {
            try {
              const href = String(link?.href || '').trim();
              if (!href) return '';
              const parsed = new URL(href, window.location.origin);
              const segment = parsed.pathname.split('/').filter(Boolean).pop() || '';
              return decodeURIComponent(segment).trim();
            } catch {
              return '';
            }
          })();
          const sizeEl = item.querySelector('.cv-filesize') as HTMLElement | null;
          if (link) {
            existingAttachmentItems.push({
              name: (nameEl?.textContent || link.getAttribute('download') || fileNameFromHref || '').trim(),
              url: link.href,
              size: (sizeEl?.textContent || '').trim(),
            });
          }
        });
      }

      const hasAnyAttachments = isFileField && (hasPreviewFiles || existingAttachmentItems.length > 0);
      let valueHtml = '';
      let usesRichTextHtml = false;
      if (hasAnyAttachments) {
        valueHtml = this.buildPreviewAttachmentsHtml(existingAttachmentItems, previewFiles);
      }

      const labelText = resolveLabel(effectiveKey, control, isFileField);

      const displayValue = hasPreviewFiles
        ? previewFiles.map((f) => f.name)
        : this.getPreviewDisplayValueFromControl(form, effectiveKey, value, control);

      const keyToken = normalizePreviewToken(effectiveKey);
      const labelToken = normalizePreviewToken(labelText);
      const isConfiguredRichText = configuredRichTextTokens.has(keyToken) || configuredRichTextTokens.has(labelToken);
      const isDetectedRichText = this.isPreviewRichTextField(effectiveKey, control, displayValue);

      if (!hasAnyAttachments && (isConfiguredRichText || isDetectedRichText)) {
        const richHtml = this.sanitizePreviewRichTextHtml(String(displayValue ?? ''));
        const normalizedText = this.stringifyPreviewValue(displayValue).trim();
        if (richHtml && normalizedText) {
          valueHtml = `<div class="dynamic-crud-preview-richtext">${richHtml}</div>`;
          usesRichTextHtml = true;
        }
      }

      const valueText = (hasAnyAttachments || usesRichTextHtml) ? '' : this.stringifyPreviewValue(displayValue).trim();
      if (!valueText && !valueHtml) return;

      rows.push({
        key: effectiveKey,
        label: labelText,
        html: `
        <div class="dynamic-crud-preview-item" data-field="${this.escapePreviewHtml(effectiveKey)}">
          <div class="dynamic-crud-preview-label">${this.escapePreviewHtml(labelText)}</div>
          <div class="dynamic-crud-preview-value">${valueHtml || this.escapePreviewHtml(valueText)}</div>
        </div>
      `
      });
    });

    // Second pass: catch file inputs whose _xxx_files key was absent from formData
    // (happens when no new file was picked — extractFormDataFromForm only adds the key
    //  when fileInput.files.length > 0, so existing SP attachments are otherwise invisible).
    const handledFileFields = new Set(
      Object.keys(formData)
        .map(k => this.extractFileFieldKeyFromInternalKey(k))
        .filter((k): k is string => k !== null)
    );
    form.querySelectorAll('input[type="file"][name]').forEach((el) => {
      const fileInput = el as HTMLInputElement;
      const fieldName = fileInput.getAttribute('name') || '';
      if (!fieldName || handledFileFields.has(fieldName)) return;

      const existingItems = Array.from(
        form.querySelectorAll('.existing-attachment-item:not([data-remove="true"])')
      ).map((item) => {
        const link = item.querySelector('a') as HTMLAnchorElement | null;
        const nameEl = item.querySelector('.cv-filename') as HTMLElement | null;
        const fileNameFromHref = (() => {
          try {
            const href = String(link?.href || '').trim();
            if (!href) return '';
            const parsed = new URL(href, window.location.origin);
            const segment = parsed.pathname.split('/').filter(Boolean).pop() || '';
            return decodeURIComponent(segment).trim();
          } catch {
            return '';
          }
        })();
        const sizeEl = (item.querySelector('.cv-filesize') || item.querySelector('span:last-of-type')) as HTMLElement | null;
        return link ? {
          name: (nameEl?.textContent || link.getAttribute('download') || fileNameFromHref || '').trim(),
          url: link.href,
          size: (sizeEl?.textContent || '').trim(),
        } : null;
      }).filter((x): x is { name: string; url: string; size: string } => x !== null);

      if (existingItems.length === 0) return;

      const valueHtml = this.buildPreviewAttachmentsHtml(existingItems, []);

      // Resolve label for this file input (skips the upload-box label[for])
      const labelText = resolveLabel(fieldName, fileInput, true);

      rows.push({
        key: fieldName,
        label: labelText,
        html: `
        <div class="dynamic-crud-preview-item" data-field="${this.escapePreviewHtml(fieldName)}">
          <div class="dynamic-crud-preview-label">${this.escapePreviewHtml(labelText)}</div>
          <div class="dynamic-crud-preview-value">${valueHtml}</div>
        </div>
      `
      });
    });

    const regularRows = rows.filter((r) => !isJobPurposeField(r.key, r.label));
    const jobPurposeRows = rows.filter((r) => isJobPurposeField(r.key, r.label));
    const orderedRows = [...regularRows, ...jobPurposeRows];

    // Always inject the Arabic? info row at the top of the preview list
    const arabicFlagRow = `
      <div class="dynamic-crud-preview-item" data-field="__isArabic">
        <div class="dynamic-crud-preview-label">Arabic?</div>
        <div class="dynamic-crud-preview-value">${this.getEffectiveArabicFlag() ? 'Yes' : 'No'}</div>
      </div>
    `;

    if (orderedRows.length === 0) {
      return `<div class="dynamic-crud-preview-list">${arabicFlagRow}</div>`;
    }

    return `
      <div class="dynamic-crud-preview-list">
        ${arabicFlagRow}
        ${orderedRows.map((r) => r.html).join('')}
      </div>
    `;
  }

  private ensurePreviewModalStyles(): void {
    const styleId = 'dynamic-crud-preview-modal-styles';
    if (document.getElementById(styleId)) return;

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      .dynamic-crud-preview-overlay {
        position: fixed;
        inset: 0;
        background: rgba(0, 0, 0, 0.55);
        z-index: 12000;
        display: flex;
        align-items: center;
        justify-content: center;
        padding: 20px;
      }

      .dynamic-crud-preview-dialog {
        background: #fff;
        width: min(900px, 96vw);
        max-height: 88vh;
        border-radius: 10px;
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.25);
        display: flex;
        flex-direction: column;
        overflow: hidden;
      }

      .dynamic-crud-preview-header {
        padding: 14px 18px;
        border-bottom: 1px solid #e5e7eb;
        font-weight: 700;
        font-size: 18px;
        color: #111827;
      }

      .dynamic-crud-preview-body {
        padding: 14px 18px;
        overflow: auto;
        max-height: calc(88vh - 122px);
      }

      .dynamic-crud-preview-footer {
        padding: 12px 18px;
        border-top: 1px solid #e5e7eb;
        display: flex;
        justify-content: flex-end;
        gap: 10px;
      }

      .dynamic-crud-preview-list {
        display: flex;
        flex-direction: column;
        gap: 10px;
      }

      .dynamic-crud-preview-item {
        border: 1px solid #e5e7eb;
        border-radius: 8px;
        padding: 10px 12px;
        background: #fff;
      }

      .dynamic-crud-preview-label {
        font-weight: 600;
        color: #1f2937;
        margin-bottom: 6px;
      }

      .dynamic-crud-preview-value {
        color: #111827;
        word-break: break-word;
      }

      .dynamic-crud-preview-richtext {
        color: #111827;
        line-height: 1.6;
      }

      .dynamic-crud-preview-richtext p {
        margin: 0 0 8px 0;
      }

      .dynamic-crud-preview-richtext p:last-child {
        margin-bottom: 0;
      }

      .dynamic-crud-preview-richtext ul,
      .dynamic-crud-preview-richtext ol {
        margin: 8px 0;
        padding-left: 1.25rem;
      }

      .dynamic-crud-preview-richtext li {
        margin-bottom: 3px;
      }

      .dynamic-crud-preview-richtext strong,
      .dynamic-crud-preview-richtext b {
        font-weight: 700;
      }

      .dynamic-crud-preview-richtext em,
      .dynamic-crud-preview-richtext i {
        font-style: italic;
      }

      .dynamic-crud-preview-richtext u {
        text-decoration: underline;
      }

      .dynamic-crud-preview-richtext a {
        color: #0078d4;
        text-decoration: underline;
      }

      .dynamic-crud-preview-empty {
        color: #6b7280;
      }

      .dynamic-crud-preview-file-list {
        margin: 0;
        padding-left: 18px;
      }

      .dynamic-crud-preview-file-item {
        margin-bottom: 6px;
      }

      .dynamic-crud-preview-file-link {
        text-decoration: underline;
        word-break: break-word;
      }

      .dahc-preview-att-list {
        display: flex;
        flex-direction: column;
        gap: 6px;
      }

      .dahc-preview-att-item {
        display: flex;
        align-items: center;
        gap: 8px;
        padding: 8px 10px;
        border: 1px solid #e5e7eb;
        border-radius: 6px;
        background: #f9fafb;
      }

      .dahc-preview-att-icon {
        color: #6b7280;
        flex-shrink: 0;
        display: flex;
        align-items: center;
      }

      .dahc-preview-att-name {
        flex: 1;
        color: #0078d4;
        text-decoration: none;
        word-break: break-all;
        font-size: 14px;
        min-width: 0;
      }

      .dahc-preview-att-name:hover {
        text-decoration: underline;
      }

      .dahc-preview-att-size {
        color: #6b7280;
        font-size: 12px;
        flex-shrink: 0;
        white-space: nowrap;
      }

      .dahc-preview-att-badge {
        font-size: 11px;
        font-weight: 600;
        padding: 2px 7px;
        border-radius: 4px;
        flex-shrink: 0;
        white-space: nowrap;
      }

      .dahc-preview-att-saved {
        background: #dcfce7;
        color: #166534;
      }

      .dahc-preview-att-new {
        background: #dbeafe;
        color: #1e40af;
      }
    `;

    document.head.appendChild(style);
  }

  private openManageCareerPreviewModal(
    form: HTMLFormElement,
    formData: Record<string, unknown>,
    onConfirmSubmit: () => void,
    canSubmit: boolean = true
  ): void {
    if (this.previewModalContainer) {
      this.previewModalContainer.remove();
      this.previewModalContainer = null;
    }

    this.ensurePreviewModalStyles();

    const previewRowsHtml = this.buildPreviewRowsHtml(form, formData);
    const overlay = document.createElement('div');
    overlay.id = 'dynamic-crud-preview-modal-container';
    overlay.innerHTML = `
      <div class="dynamic-crud-preview-overlay">
        <div class="dynamic-crud-preview-dialog" data-preview-dialog="true">
          <div class="dynamic-crud-preview-header">
            Preview
          </div>
          <div class="dynamic-crud-preview-body">
            ${previewRowsHtml}
          </div>
          <div class="dynamic-crud-preview-footer">
            <button type="button" id="dynamic-crud-preview-cancel" class="btn btn-secondary dynamic-crud-preview-cancel dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel">Back</button>
            <button type="button" id="dynamic-crud-preview-submit" class="btn btn-primary dynamic-crud-preview-submit" ${canSubmit ? '' : 'disabled'} title="${canSubmit ? '' : (this.config.isArabic ? 'يرجى تعديل حقل واحد على الأقل قبل الإرسال' : 'Please edit at least one field before submit')}">Submit</button>
          </div>
        </div>
      </div>
    `;

    const closePreview = (): void => {
      this.clearPreviewObjectUrls();
      if (this.previewModalContainer) {
        this.previewModalContainer.remove();
        this.previewModalContainer = null;
      }
    };

    overlay.addEventListener('click', (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (!target) return;
      if (target.getAttribute('data-preview-dialog') === 'true' || target.closest('[data-preview-dialog="true"]')) return;
      closePreview();
    });

    const cancelBtn = overlay.querySelector('#dynamic-crud-preview-cancel') as HTMLButtonElement | null;
    if (cancelBtn) {
      cancelBtn.addEventListener('click', () => {
        closePreview();
      });
    }

    const submitBtn = overlay.querySelector('#dynamic-crud-preview-submit') as HTMLButtonElement | null;
    if (submitBtn) {
      submitBtn.addEventListener('click', () => {
        if (submitBtn.disabled) {
          return;
        }
        closePreview();
        onConfirmSubmit();
      });
    }

    document.body.appendChild(overlay);
    this.previewModalContainer = overlay;
  }

  /**
   * Render modal with custom content
   */
  private renderModal(options: {
    title: string;
    body: string;
    onSubmit: (formData: Record<string, unknown>) => void;
    onClose: () => void;
    commentListName?: string; // Optional: for comment modals to auto-detect rich text fields
    requiredFields?: Set<string>;
    formConditions?: string; // Optional: form conditions to apply
    validationMode?: 'inline' | 'submitOnly';
    deferLoadingLifecycle?: boolean;
  }): void {
    // Remove existing modal if any
    this.closeModal();

    const useManageCareerPreviewFlow = (this.config.enablePreview ?? this.isManageCareerPage()) && !options.commentListName;
    const submitButtonText = useManageCareerPreviewFlow
      ? (this.config.isArabic ? 'معاينة' : 'Preview')
      : (this.config.isArabic ? 'حفظ' : this.config.beforeSubmit === 'true' ? 'Send' : 'Save');
    const submitButtonDisabledAttr = useManageCareerPreviewFlow ? 'disabled' : '';

    // Create modal container
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-modal-container';
    modalContainer.innerHTML = `
      <!-- Modal Backdrop -->
      <div 
        class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-main-modal" 
        style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
        data-modal-action="backdrop"
      ></div>
      
      <!-- Modal -->
      <div 
        class="modal fade show dynamiccrud-modal dynamiccrud-main-modal" 
        style="display: block; position: fixed; top: 0; left: 0; width: 100%; height: 100%; z-index: 1050; overflow: auto;"
        tabindex="-1"
        role="dialog"
        aria-modal="true"
      >
        <div 
          class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
          style="max-width: 600px; margin: 1.75rem auto;"
          data-modal-action="dialog"
        >
          <div class="modal-content dynamiccrud-modal__content" style="background: #fff; border-radius: 8px; border: none; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1); overflow: hidden; position: relative;">
            <div id="dynamic-crud-modal-loading" class="modal-loading-overlay" style="position: absolute; inset: 0; background: rgba(255, 255, 255, 0.95); display: flex; flex-direction: column; align-items: center; justify-content: center; z-index: 9999;">
              <div style="text-align: center; padding: 24px;">
                <div class="modal-loading-spinner" style="border: 5px solid #f0f0f0; border-top: 5px solid #002F70; border-radius: 50%; width: 50px; height: 50px; animation: dynamicModalSpin 0.8s linear infinite; margin: 0 auto 20px;"></div>
                <div style="color: #002F70; font-weight: 600; font-size: 16px; margin-bottom: 8px;">${this.config.isArabic ? "Ø¬Ø§Ø±ÙŠ ØªØ­Ù…ÙŠÙ„ Ø§Ù„Ù†Ù…ÙˆØ°Ø¬" : "Loading Form"}</div>
                <div style="color: #666; font-size: 13px; font-weight: 400;">${this.config.isArabic ? "Ø§Ù„Ø±Ø¬Ø§Ø¡ Ø§Ù„Ø§Ù†ØªØ¸Ø§Ø±..." : "Please wait..."}</div>
              </div>
              <style>
                @keyframes dynamicModalSpin {
                  0% { transform: rotate(0deg); }
                  100% { transform: rotate(360deg); }
                }
              </style>
            </div>
            <div class="modal-header dynamiccrud-modal__header" style="border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
              <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">
                ${options.title}
              </h5>
              <button 
                type="button" 
                class="btn-close" 
                data-modal-action="close"
                aria-label="${this.config.isArabic ? "إغلاق" : "Close"}"
                style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;"
              >
                ×
              </button>
            </div>
            
            <div class="modal-body dynamiccrud-modal__body" style="position: relative; padding: 1.5rem; max-height: 65vh; min-height: 420px; overflow-y: auto;">
              <div id="dynamic-crud-modal-body" style="position: relative; z-index: 1; visibility: ${options.deferLoadingLifecycle ? 'hidden' : 'visible'};">
                ${options.body}
              </div>
            </div>
            
            <div class="modal-footer dynamiccrud-modal__footer" style="border-top: 1px solid #dee2e6; padding: 1rem 1.5rem; display: flex; justify-content: flex-end; gap: 0.5rem;">
              <button 
                type="button" 
                class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel" 
                data-modal-action="cancel"
              >
                ${this.config.isArabic ? "إلغاء" : "Cancel"}
              </button>
              ${this.config.AnnouncementTestEmail ? ` <button 
                type="button" 
                class="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit-test dynamiccrud-modal__btn dynamiccrud-modal__btn--submit-test"
                id="dynamic-crud-modal-submit-test"
              >
                <span class="btn-text">${this.config.isArabic ? "تجربة الاعلان" : "Send Test Copy"}</span>
              </button>`: ``}
              <button 
                type="button" 
                class="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit"
                id="dynamic-crud-modal-submit"
                ${submitButtonDisabledAttr}
              >
                <span class="btn-text">${submitButtonText}</span>
              </button>
            </div>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modalContainer);
    this.modalContainer = modalContainer;

    const dialog = (modalContainer.querySelector('[data-modal-action="dialog"]') || modalContainer.querySelector('.dynamiccrud-modal__dialog')) as HTMLElement | null;
    if (dialog) {
      dialog.addEventListener('click', (e) => e.stopPropagation());
    }

    const backdrop = modalContainer.querySelector('[data-modal-action="backdrop"]') as HTMLElement | null;
    if (backdrop) {
      backdrop.addEventListener('click', () => {
        this.closeModal();
      });
    }

    const closeBtn = modalContainer.querySelector('[data-modal-action="close"]') as HTMLButtonElement | null;
    if (closeBtn) {
      closeBtn.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        this.closeModal();
      });
    }

    const cancelBtn = modalContainer.querySelector('[data-modal-action="cancel"]') as HTMLButtonElement | null;
    if (cancelBtn) {
      cancelBtn.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        this.closeModal();
      });
    }

    // Log form conditions if provided
    if (options.formConditions) {
      console.log('[DynamicModalService] Form conditions provided:', {
        conditionsLength: options.formConditions.length,
        conditionsPreview: options.formConditions.substring(0, 200)
      });
    } else {
      
    }

    // Helper function to hide loading overlay
    const hideFormLoading = (): void => {
      this.hideModalLoadingIndicators(modalContainer);
    };

    // Populate choice fields after modal is rendered
    if (!options.deferLoadingLifecycle) {
      setTimeout(async () => {
        const listToUse = options.commentListName || this.config.itemsList;
        let richTextFieldsForTinyMCE: string[] | undefined = undefined;

        if (options.requiredFields && options.requiredFields.size > 0) {
          this.markRequiredFieldsInDOM(modalContainer, options.requiredFields);
        }

        // For comment modals, auto-detect Enhanced Rich Text fields OR use all textareas
        if (options.commentListName) {
          
          richTextFieldsForTinyMCE = await this.getEnhancedRichTextFields(options.commentListName);
          if (richTextFieldsForTinyMCE.length > 0) {
            
          } else {
            
            // Fallback: Use ALL textareas in the comment form (simpler approach - same as main form logic)
            const form = modalContainer.querySelector('#dynamic-crud-modal-form');
            if (form) {
              const textareas = form.querySelectorAll('textarea[name]');
              const allTextareaFields: string[] = [];
              textareas.forEach((textarea) => {
                const fieldName = (textarea as HTMLTextAreaElement).getAttribute('name');
                if (fieldName) {
                  allTextareaFields.push(fieldName);
                  
                }
              });
              if (allTextareaFields.length > 0) {
                richTextFieldsForTinyMCE = allTextareaFields;
                
              }
            }
          }
        }

        if (listToUse) {
          void this.populateChoiceFields(modalContainer, listToUse).then(() => {
            // Initialize TinyMCE for rich text fields (scoped to modal to avoid conflicts)
            // Pass custom rich text fields for comments
            void this.initializeRichText(modalContainer, richTextFieldsForTinyMCE).then(() => {
              // Initialize calendars for date inputs
              this.initializeDateCalendars(modalContainer);

              // Initialize numeric field validation
              this.initializeNumericFieldValidation(modalContainer);
              this.initializeLettersOnlyValidation(modalContainer);

              // Wait a bit more to ensure TinyMCE and calendars are fully rendered
              setTimeout(() => {
                // Apply form conditions after all fields are populated and TinyMCE is initialized
                if (options.formConditions) {
                  this.applyFormConditions(modalContainer, options.formConditions!);
                }
                // Hide loading after TinyMCE and calendars are fully ready
                hideFormLoading();

                // attach inline validation now that all fields exist
                const formEl = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement;
                if (formEl) {
                  this.attachInlineValidation(formEl, options.validationMode || 'inline');
                }
              }, 300); // Increased delay to ensure TinyMCE and calendars are fully rendered
            });
          });
        } else {
          // Initialize CKEditor   even if no list (for comment forms, etc.)
          // Pass custom rich text fields for comments
          void this.initializeRichText(modalContainer, richTextFieldsForTinyMCE).then(() => {
            // Initialize calendars for date inputs
            this.initializeDateCalendars(modalContainer);

            // Initialize numeric field validation
            this.initializeNumericFieldValidation(modalContainer);
            this.initializeLettersOnlyValidation(modalContainer);

            // Wait a bit more to ensure TinyMCE and calendars are fully rendered
            setTimeout(() => {
              // Apply form conditions after all fields are populated and TinyMCE is initialized
              if (options.formConditions) {
                this.applyFormConditions(modalContainer, options.formConditions!);
              }
              // Hide loading after TinyMCE and calendars are fully ready
              hideFormLoading();
            }, 300); // Increased delay to ensure TinyMCE and calendars are fully rendered
          });
        }

        // Also apply form conditions after a longer delay as fallback (for edit forms where fields are populated later)
        if (options.formConditions) {
          setTimeout(() => {
            this.applyFormConditions(modalContainer, options.formConditions!);
            // Hide loading as fallback
            hideFormLoading();
            const formEl = modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement;
            if (formEl) {
              this.attachInlineValidation(formEl, options.validationMode || 'inline');
            }
          }, 800);
        }

        // Fallback: Always hide loading after 4 seconds maximum (safety net - increased for TinyMCE/calendar loading)
        setTimeout(() => {
          hideFormLoading();
        }, 4000);
      }, 100);
    }

    // Helper function to set loading state
    const setFormLoading = (isLoading: boolean): void => {
      const submitButton = modalContainer.querySelector('#dynamic-crud-modal-submit') as HTMLButtonElement;
      const form = document.getElementById('dynamic-crud-modal-form') as HTMLFormElement;

      if (submitButton) {
        if (isLoading) {
          submitButton.classList.add('btn-loading');
          submitButton.disabled = true;
        } else {
          submitButton.classList.remove('btn-loading');
          submitButton.disabled = false;
        }
      }

      if (form) {
        if (isLoading) {
          form.classList.add('form-loading');
        } else {
          form.classList.remove('form-loading');
        }
      }
    };

    // Helper function to validate Group; delegates to shared method
    const validateGroupField = (): boolean => {
      return this.validateGroupInContainer(modalContainer);
    };

    // Attach submit handler
    const submitButton = modalContainer.querySelector('#dynamic-crud-modal-submit');
    if (submitButton) {
      submitButton.addEventListener('click', async () => {
        const form = document.getElementById('dynamic-crud-modal-form') as HTMLFormElement;
        if (form) {

          // Small delay to ensure save completes
          setTimeout(async () => {
            this.clearAllValidationStateInContainer(form);
            // preserve email body content so submitting doesn't wipe it out if modal remains
            const bodyTextarea = form.querySelector('textarea[name="Body"]') as HTMLTextAreaElement;
            const arabicTextarea = form.querySelector('textarea[name="ArabicBody"]') as HTMLTextAreaElement;
            const savedBody = bodyTextarea ? bodyTextarea.value : '';
            const savedArabicBody = arabicTextarea ? arabicTextarea.value : '';

            // ✅ Validate Group field first (at least one checkbox must be selected)
            if (!validateGroupField()) {
              // restore body before aborting
              if (bodyTextarea) bodyTextarea.value = savedBody;
              if (arabicTextarea) arabicTextarea.value = savedArabicBody;
              return;
            }

            // ✅ Validate TinyMCE fields that were originally required
            let hasTinyMCEValidationError = false;
            if (typeof window !== 'undefined' && (window as any).tinymce) {
              const editorsArr = (((window as any).tinymce.editors || []) as any[]);
              editorsArr.forEach((editor: any) => {
                if (editor) {
                  const textarea = editor.getElement?.() as HTMLTextAreaElement;
                  if (textarea && textarea.getAttribute('data-was-required') === 'true') {
                    const content = String(editor.getContent?.({ format: 'text' }) || '').trim();
                    if (!content || content.length === 0) {
                      hasTinyMCEValidationError = true;
                      const fieldName = textarea.getAttribute('name') || 'field';
                      this.displayFieldError(textarea, this.config.isArabic
                        ? `يرجى إدخال قيمة لحقل ${fieldName}`
                        : `Please enter a value for ${fieldName} field`);
                      try {
                        editor.focus?.();
                      } catch (e) {
                        // ignore
                      }
                    }
                  }
                }
              });
            }

            if (hasTinyMCEValidationError) {
              return;
            }

            // Check HTML5 validation before submitting
            if (!this.validateFormWithCustomUi(form)) {
              // If the first invalid element is a hidden <select> that was converted
              // into a StaffIdeas dropdown, the browser tooltip is shown off-screen.
              // In that case, focus the visible dropdown button and show a clear message.
              const firstInvalid = form.querySelector(':invalid') as HTMLElement | null;
              if (firstInvalid && firstInvalid instanceof HTMLSelectElement && (firstInvalid as any).dataset?.staffIdeasDropdown === 'true') {
                const siblingDropdown = firstInvalid.nextElementSibling as HTMLElement | null;
                const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
                  ? siblingDropdown
                  : (firstInvalid.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

                if (dropdown) {
                  const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
                  if (btn) {
                    try { btn.focus(); } catch (e) { /* ignore */ }
                  }
                  try {
                    dropdown.scrollIntoView({ block: 'center', behavior: 'smooth' });
                  } catch (e) {
                    // ignore
                  }
                }

                const label = form.querySelector(`label[for="${firstInvalid.name || firstInvalid.id}"]`) as HTMLLabelElement | null;
                const fieldLabel = (label?.textContent || firstInvalid.name || firstInvalid.id || 'this field').trim();
                // Show inline validation message next to the visible dropdown (Bootstrap-style)
                const isRequiredMsg = this.config.isArabic
                  ? `يرجى اختيار قيمة لـ ${fieldLabel}`
                  : `Please select a value for ${fieldLabel}`;

                // This helper exists inside initializeDateCalendars scope; if for any reason
                // the field isn't in that scope, fall back to reportValidity.
                try {
                  const anyContainer = this.modalContainer || document.getElementById('dynamic-crud-modal-container');
                  const containerEl = (anyContainer as HTMLElement | null) || (form.closest('#dynamic-crud-modal-container') as HTMLElement | null);
                  if (containerEl) {
                    const selectEl = firstInvalid as HTMLSelectElement;
                    const siblingDropdown2 = selectEl.nextElementSibling as HTMLElement | null;
                    const dropdown2 = siblingDropdown2 && siblingDropdown2.classList.contains('custom-dropdown')
                      ? siblingDropdown2
                      : (selectEl.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

                    if (dropdown2) {
                      dropdown2.style.outline = '2px solid #dc3545';
                      dropdown2.style.outlineOffset = '2px';
                      const existing = dropdown2.querySelector('.staffideas-invalid-feedback') as HTMLElement | null;
                      const feedback = existing || document.createElement('div');
                      if (!existing) {
                        feedback.className = 'staffideas-invalid-feedback invalid-feedback';
                        feedback.style.display = 'block';
                        dropdown2.appendChild(feedback);
                      }
                      feedback.textContent = isRequiredMsg;
                    }
                  }
                } catch (e) {
                  // ignore
                }
              }
              // restore body before aborting
              if (bodyTextarea) bodyTextarea.value = savedBody;
              if (arabicTextarea) arabicTextarea.value = savedArabicBody;
              return;
            }

            if (this.config.isAnnouncementForm === "true") {
              const isAnnouncementValid = this.updateAnnouncementSubmitState(modalContainer, {
                showErrors: true,
                bodyTouched: true
              });

              if (!isAnnouncementValid) {
                if (bodyTextarea) bodyTextarea.value = savedBody;
                if (arabicTextarea) arabicTextarea.value = savedArabicBody;
                return;
              }
            }

            // Set loading state
            try {
              const formData = this.extractFormData();

              const submitNow = (): void => {
                setFormLoading(true);
                // Call onSubmit - it will call handleFormSubmit which is async
                // handleFormSubmit will reset loading state on error or closeModal will reset it on success
                options.onSubmit(formData);
              };

              if (useManageCareerPreviewFlow) {
                const requiresDirtyCheck = form.getAttribute('data-require-dirty-check') === 'true';
                const initialSignature = String(form.getAttribute('data-initial-dirty-signature') || '');
                const currentSignature = this.buildDirtyCheckSignature(form);
                const hasChanges = !requiresDirtyCheck || (initialSignature.length > 0 && currentSignature !== initialSignature);
                this.openManageCareerPreviewModal(form, formData, submitNow, hasChanges);
              } else {
                submitNow();
              }
            } catch (error) {
              console.error('[DynamicModalService] Error during form submission:', error);
              // Reset loading state on error
              setFormLoading(false);
            } finally {
              // restore the body fields if the modal is still open
              if (bodyTextarea) bodyTextarea.value = savedBody;
              if (arabicTextarea) arabicTextarea.value = savedArabicBody;
            }
            // Note: Loading state will be reset when modal closes (on success) or in handleFormSubmit error handler
          }, 50); // 50ms delay to ensure save completes
        }
      });
    }
    // Inside renderModal method...

    // 1. Find the "Send Test Copy" button
    // Inside renderModal method
    const testSubmitBtn = modalContainer.querySelector('#dynamic-crud-modal-submit-test') as HTMLButtonElement;

    if (testSubmitBtn) {
      testSubmitBtn.addEventListener('click', async () => {
        // 0. Get the form element
        const form = document.getElementById('dynamic-crud-modal-form') as HTMLFormElement;

        if (form) {
          this.clearAllValidationStateInContainer(form);
        }

        // preserve email body in case we need to restore
        const bodyTextarea = form?.querySelector('textarea[name="Body"]') as HTMLTextAreaElement;
        const arabicTextarea = form?.querySelector('textarea[name="ArabicBody"]') as HTMLTextAreaElement;
        const savedBody = bodyTextarea ? bodyTextarea.value : '';
        const savedArabicBody = arabicTextarea ? arabicTextarea.value : '';

        // 1. Validate Group field first (at least one checkbox must be selected)
        if (!validateGroupField()) {
          if (bodyTextarea) bodyTextarea.value = savedBody;
          if (arabicTextarea) arabicTextarea.value = savedArabicBody;
          return;
        }

        // 2. Validate TinyMCE fields that were originally required
        let hasTinyMCEValidationError = false;
        if (typeof window !== 'undefined' && (window as any).tinymce) {
          const editorsArr = (((window as any).tinymce.editors || []) as any[]);
          editorsArr.forEach((editor: any) => {
            if (editor) {
              const textarea = editor.getElement?.() as HTMLTextAreaElement;
              if (textarea && textarea.getAttribute('data-was-required') === 'true') {
                const content = String(editor.getContent?.({ format: 'text' }) || '').trim();
                if (!content || content.length === 0) {
                  hasTinyMCEValidationError = true;
                  const fieldName = textarea.getAttribute('name') || 'field';
                  const msg = this.config.isArabic
                    ? `يرجى إدخال قيمة لحقل ${fieldName}`
                    : `Please enter a value for ${fieldName} field`;
                  // show inline error under original textarea
                  this.displayFieldError(textarea, msg);
                  try {
                    editor.focus?.();
                  } catch (e) {
                    // ignore
                  }
                }
              }
            }
          });
        }

        if (hasTinyMCEValidationError) {
          return;
        }

        // 3. Validate form before proceeding
        if (form) {
          if (!this.validateFormWithCustomUi(form)) {
            // same hidden-select handling as normal send
            const firstInvalid = form.querySelector(':invalid') as HTMLElement | null;
            if (firstInvalid && firstInvalid instanceof HTMLSelectElement && (firstInvalid as any).dataset?.staffIdeasDropdown === 'true') {
              const siblingDropdown = firstInvalid.nextElementSibling as HTMLElement | null;
              const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
                ? siblingDropdown
                : (firstInvalid.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

              if (dropdown) {
                const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
                if (btn) { try { btn.focus(); } catch { } }
                try { dropdown.scrollIntoView({ block: 'center', behavior: 'smooth' }); } catch { }
              }

              const label = form.querySelector(`label[for="${firstInvalid.name || firstInvalid.id}"]`) as HTMLLabelElement | null;
              const fieldLabel = (label?.textContent || firstInvalid.name || firstInvalid.id || 'this field').trim();
              const isRequiredMsg = this.config.isArabic
                ? `يرجى اختيار قيمة لـ ${fieldLabel}`
                : `Please select a value for ${fieldLabel}`;

              try {
                const anyContainer = this.modalContainer || document.getElementById('dynamic-crud-modal-container');
                const containerEl = (anyContainer as HTMLElement | null) || (form.closest('#dynamic-crud-modal-container') as HTMLElement | null);
                if (containerEl) {
                  const selectEl = firstInvalid as HTMLSelectElement;
                  const siblingDropdown2 = selectEl.nextElementSibling as HTMLElement | null;
                  const dropdown2 = siblingDropdown2 && siblingDropdown2.classList.contains('custom-dropdown')
                    ? siblingDropdown2
                    : (selectEl.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

                  if (dropdown2) {
                    dropdown2.style.outline = '2px solid #dc3545';
                    dropdown2.style.outlineOffset = '2px';
                    const existing = dropdown2.querySelector('.staffideas-invalid-feedback') as HTMLElement | null;
                    const feedback = existing || document.createElement('div');
                    if (!existing) {
                      feedback.className = 'staffideas-invalid-feedback invalid-feedback';
                      feedback.style.display = 'block';
                      dropdown2.appendChild(feedback);
                    }
                    feedback.textContent = isRequiredMsg;
                  }
                }
              } catch {
                // ignore
              }
            }
            // restore body before aborting
            if (bodyTextarea) bodyTextarea.value = savedBody;
            if (arabicTextarea) arabicTextarea.value = savedArabicBody;
            return;
          }

          // custom group validation
          if (!this.validateGroupInContainer(form)) {
            if (bodyTextarea) bodyTextarea.value = savedBody;
            if (arabicTextarea) arabicTextarea.value = savedArabicBody;
            return;
          }
        }

        // 3a. Additional announcement-specific checks (mirrors updateAnnouncementSubmitState)
        if (this.config.isAnnouncementForm === "true") {
          const subject = (form.querySelector('#Subject') as HTMLInputElement)?.value.trim() || '';
          const dept = (form.querySelector('#Departments') as HTMLSelectElement)?.value || '';
          const type = (form.querySelector('#Types') as HTMLSelectElement)?.value || '';
          const recipients = (form.querySelector('#Group') as HTMLSelectElement)?.selectedOptions.length > 0;
          const enContent = (form.querySelector('textarea[name="Body"]') as HTMLTextAreaElement)?.value?.trim() || '';
          const arContent = (form.querySelector('textarea[name="ArabicBody"]') as HTMLTextAreaElement)?.value?.trim() || '';
          const isBodyValid = this.hasMeaningfulRichTextContent(enContent) || this.hasMeaningfulRichTextContent(arContent);
          const isFormValid = subject !== '' && dept !== '' && type !== '' && recipients;
          if (!isFormValid || !isBodyValid) {
            // update inline state so errors are visible
            this.updateAnnouncementSubmitState(modalContainer, { showErrors: true, bodyTouched: true });
            return;
          }
        }

        // 4. Extract current form data
        const formData = this.extractFormData();

        try {
          // 5. Visual feedback
          testSubmitBtn.disabled = true;
          const originalText = testSubmitBtn.innerHTML;
          testSubmitBtn.innerHTML = this.config.isArabic ? "جاري الإرسال..." : "Sending...";

          await this.handleFormSubmit(
            formData,
            'create',
            'Announcements Test',

          );
          testSubmitBtn.innerHTML = originalText;
        } catch (error) {
          console.error('[DynamicModalService] Error sending test copy:', error);
        } finally {
          testSubmitBtn.disabled = false;
          // restore email body once done
          if (bodyTextarea) bodyTextarea.value = savedBody;
          if (arabicTextarea) arabicTextarea.value = savedArabicBody;
        }
      });
    }
    // Prevent backdrop click from closing if clicking inside modal
    const modalDialog = modalContainer.querySelector('.modal-dialog');
    if (modalDialog) {
      modalDialog.addEventListener('click', (e) => e.stopPropagation());
    }
  }

  /**
   * Extract form data from the modal form
   */
  private extractFormDataFromForm(form: HTMLFormElement): Record<string, unknown> {
    const itemData: Record<string, unknown> = {};

    const shouldSkipSubmit = (element: Element | null, name?: string): boolean => {
      if (!element || !(element instanceof HTMLElement)) return true;
      if (!name) return true;
      if (name.endsWith('__radio')) return true;
      return false;
    };

    const formData = new FormData(form);

    // Extract all form field values
    formData.forEach((value, key) => {
      const input = form.querySelector(`[name="${key}"]`) as HTMLInputElement;
      if (shouldSkipSubmit(input, key)) {
        return;
      }
      if (input && input.type === 'file') {
        return;
      }

      if (key in itemData) {
        const existing = itemData[key];
        if (Array.isArray(existing)) {
          existing.push(value);
          itemData[key] = existing;
        } else {
          itemData[key] = [existing as any, value];
        }
      } else {
        itemData[key] = value;
      }

      
    });

    // Also check for select, textarea, and other input types
    const inputs = form.querySelectorAll('input, select, textarea');
    inputs.forEach((input) => {
      
      const element = input as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
      const name = element.name;
      
      if (!name) return;

      if (shouldSkipSubmit(element, name)) {
        return;
      }

      if (element.type === 'checkbox') {
        const checkbox = element as HTMLInputElement;
        const sameNameCheckboxes = form.querySelectorAll(`input[type="checkbox"][name="${name}"]`);
        if (sameNameCheckboxes.length > 1) {
          if (checkbox.checked) {
            const existing = itemData[name];
            if (existing === undefined) {
              itemData[name] = [checkbox.value];
            } else if (Array.isArray(existing)) {
              if (!existing.includes(checkbox.value)) {
                existing.push(checkbox.value);
              }
              itemData[name] = existing;
            } else {
              itemData[name] = [existing as any, checkbox.value];
            }
          }
        } else {
          itemData[name] = checkbox.checked;
        }
      } else if (element.type === 'radio') {
        const radio = form.querySelector(`input[type="radio"][name="${name}"]:checked`) as HTMLInputElement;
        if (radio) {
          itemData[name] = radio.value;
        }
      } else if (element.type === 'file') {
        const fileInput = element as HTMLInputElement;
        if (fileInput.files && fileInput.files.length > 0) {
          itemData[`_${name}_files`] = Array.from(fileInput.files);
        }
      } else if (element.tagName === 'TEXTAREA') {
        // const richTextFields = this.config.richTextFields || [];
        // const textarea = element as HTMLTextAreaElement;
        var textareaValue = element.value.includes("<img") ? element.value.replace(/<img\b/g, '<img style="width: 100%;"') : element.value;
        itemData[name] = textareaValue;
      } else {
        if (!(name in itemData) || itemData[name] === '') {
          itemData[name] = element.value;
        }
      }
    });

    // Explicitly null-out fields that were cleared because a form condition disabled them.
    // Disabled controls are excluded from FormData, so without this their old list value
    // would persist on edit. Sending null clears the SharePoint column.
    const conditionClearedFields = form.querySelectorAll('[data-condition-cleared="true"]');
    conditionClearedFields.forEach((el) => {
      const element = el as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
      const name = element.name;
      if (!name || shouldSkipSubmit(element, name)) return;
      if (element.type === 'file') return;
      itemData[name] = null;
    });

    // If Status is not 'Closed', ClosedOn / ClosedDate should be cleared (null) in SharePoint
    const statusInput = form.querySelector('[name="Status"], #Status, [name="CaseStatus"], #CaseStatus, [name="Case_x0020_Status"], #Case_x0020_Status') as HTMLInputElement | HTMLSelectElement | null;
    const currentStatusVal = String(statusInput?.value || '').trim().toLowerCase();
    const isStatusClosed = currentStatusVal === 'closed';
    if (!isStatusClosed) {
      if ('ClosedOn' in itemData || form.querySelector('[name="ClosedOn"], #ClosedOn')) {
        itemData['ClosedOn'] = null;
      }
      if ('ClosedDate' in itemData || form.querySelector('[name="ClosedDate"], #ClosedDate')) {
        itemData['ClosedDate'] = null;
      }
      if ('Closed_x0020_On' in itemData || form.querySelector('[name="Closed_x0020_On"], #Closed_x0020_On')) {
        itemData['Closed_x0020_On'] = null;
      }
    }

    console.log('[DynamicModalService] Form data extracted', {
      itemData,
      keys: Object.keys(itemData),
      richTextFields: this.config.richTextFields,
      descriptionLength: itemData.Description ? (itemData.Description as string).length : 0,
      descriptionPreview: itemData.Description ? (itemData.Description as string).substring(0, 100) : 'N/A'
    });

    return itemData;
  }

  private extractFormData(): Record<string, unknown> {
    const form = document.getElementById('dynamic-crud-modal-form') as HTMLFormElement;
    if (!form) {
      console.warn('[DynamicModalService] Form not found');
      return {};
    }

    return this.extractFormDataFromForm(form);
  }

  /**
   * Clean form data by removing empty strings and invalid values
   * Empty strings cause errors when saving to numeric fields in SharePoint
   */
  private cleanFormData(formData: Record<string, unknown>): Record<string, unknown> {
    const cleaned: Record<string, unknown> = {};

    for (const [key, value] of Object.entries(formData)) {
      // Skip internal file markers (prefixed with _ and suffixed with _pending or _files)
      if (key.startsWith('_') && (key.endsWith('_pending') || key.endsWith('_files'))) {
        continue;
      }

      // Skip empty strings (SharePoint can't convert "" to numbers)
      if (value === '') {
        continue;
      }

      // Skip empty file objects
      if (value && typeof value === 'object' && Object.keys(value).length === 0) {
        continue;
      }

      // Keep all other values (null, undefined, numbers, strings with content, etc.)
      cleaned[key] = value;
    }

    console.log('[DynamicModalService] Form data cleaned', {
      original: Object.keys(formData),
      cleaned: Object.keys(cleaned),
      removed: Object.keys(formData).filter(k => !(k in cleaned))
    });

    return cleaned;
  }
  private showSuccessSendTestCopy() {
    const message = document.getElementById('send-test-copy-message') as HTMLElement;

    // 1. Make the element visible
    message.style.display = 'block';

    // 2. Scroll the window to the element
    message.scrollIntoView({
      behavior: 'smooth', // Provides an animated scroll instead of a jump
      block: 'center'     // Positions the message in the center of the viewport
    });

    return;
  }
  private showEmailMissingSendTestCopy() {
    const message = document.getElementById('email-body-message') as HTMLElement;

    // 1. Make the element visible
    message.style.display = 'block';

    // 2. Scroll the window to the element
    message.scrollIntoView({
      behavior: 'smooth', // Provides an animated scroll instead of a jump
      block: 'center'     // Positions the message in the center of the viewport
    });

    return;
  }

  /**
   * Log a notification to the Career Notifications list (ManageCareer site)
   * @param jobTitle - The job title (e.g., "Accountant")
   * @param jobId - The Job ID (lookup to Vacancies)
   * @param userId - The applicant's SharePoint user ID
   * @param statusMessage - The notification message (e.g., "Your application for the position of Accountant has been submitted successfully.")
   */
  private async logCareerNotification(
    jobTitle: string,
    jobId: number | string | null,
    userId: number | string | null,
    statusMessage: string,
    userEmail?: string
  ): Promise<void> {
    try {
      const { getSP } = await import("../pnpjsConfig");
      const context = this.config.context;

      const manageCareerSP = getSP(context, '/English/admin/ManageCareer');

      try {
        const webInfo: any = await manageCareerSP.web.select('Url')();
        console.log('[DynamicModalService] Notifications target web', { url: webInfo?.Url });
      } catch {
        // ignore
      }

      const list = manageCareerSP.web.lists.getByTitle('Notifications');

      let normalizedUserId = (() => {
        if (typeof userId === 'number') {
          return (Number.isFinite(Number(userId)) && Number(userId) > 0) ? String(userId).trim() : '';
        }
        if (typeof userId === 'string') {
          const s = String(userId || '').trim();
          return s;
        }
        return '';
      })();

      const readNameId = (value: any): string => {
        const user = value?.UserId ?? value?.userID ?? value?.userId ?? value?.data?.UserId;
        const nameId = user?.NameId ?? user?.NameID ?? user?.nameId ?? user?.nameID;
        return nameId === null || nameId === undefined ? '' : String(nameId).trim();
      };

      if (!normalizedUserId && userEmail) {
        try {
          const applicantUser: any = await manageCareerSP.web.siteUsers
            .getByEmail(String(userEmail).trim())
            .select('Id', 'Email', 'UserId')();
          normalizedUserId = readNameId(applicantUser);
        } catch (resolveErr) {
          console.warn('[DynamicModalService] Applicant SharePoint user lookup by email failed', {
            userEmail, error: resolveErr
          });
        }

        if (!normalizedUserId) {
          try {
            const ensuredUser: any = await manageCareerSP.web.ensureUser(String(userEmail).trim());
            normalizedUserId = readNameId(ensuredUser);
          } catch (resolveErr) {
            console.warn('[DynamicModalService] Could not ensure applicant user to resolve UserId.NameId', {
              userEmail, error: resolveErr
            });
          }
        }

        if (!normalizedUserId) {
          console.warn('[DynamicModalService] Could not resolve notification UserID from applicant email', { userEmail });
        }
      }

      if (!normalizedUserId) {
        console.error('[DynamicModalService] Skipping career notification because UserID could not be resolved', {
          jobTitle,
          jobId,
          userEmail,
          statusMessage
        });
        return;
      }

      const resolveNotificationsUserEmail = async (): Promise<string> => {
        const provided = String(userEmail ?? '').trim();

        const isProbablyMetadataUrl = (s: string): boolean => {
          const v = String(s || '').toLowerCase();
          return v.includes('/_api/$metadata') || v.includes('$metadata#') || v.includes('sp.listdata') || v.includes('@element');
        };

        const isEmail = (s: string): boolean => {
          const v = String(s || '').trim();
          if (!v) return false;
          if (isProbablyMetadataUrl(v)) return false;
          // Basic email validation (good enough for SharePoint user emails)
          return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
        };

        if (isEmail(provided)) {
          return provided;
        }

        const candidateUserId = String(normalizedUserId || '').trim();
        if (!candidateUserId) return provided;

        const looksLikeEmail = (v: any): boolean => {
          const s = String(v ?? '').trim();
          return isEmail(s);
        };

        const tryLists = ['Employee Job', 'EmployeeJob', 'Employee Jobs', 'EmployeeJobList'];
        for (const listTitle of tryLists) {
          try {
            const empList = manageCareerSP.web.lists.getByTitle(listTitle);
            let rows: any[] = [];
            try {
              // Some tenants do not have an EmployeeId column on Employee Job, so we only query by EmployeeID (text)
              rows = await empList.items
                .select('Id', 'EmployeeID', 'EmployeeEmail', 'Title')
                .filter(`EmployeeID eq '${String(candidateUserId).replace(/'/g, "''")}'`)
                .top(1)();
            } catch {
            }

            const item = rows && rows[0];
            if (item) {
              const employeeEmailText = String((item as any)?.EmployeeEmail ?? '').trim();
              if (employeeEmailText && looksLikeEmail(employeeEmailText)) return employeeEmailText;

              const employeeIdText = String((item as any)?.EmployeeID ?? '').trim();
              if (employeeIdText && !isProbablyMetadataUrl(employeeIdText)) return employeeIdText;

              const values = Object.values(item || {});
              for (const v of values) {
                if (looksLikeEmail(v)) return String(v).trim();
              }
            }
          } catch {
          }
        }

        return provided;
      };

      const normalizedUserEmail = await resolveNotificationsUserEmail();

      const basePayload: any = {
        Title: jobTitle,
        // Notifications list schema (per tenant): UserID + UserEmail are Text fields
        UserID: normalizedUserId,
        UserEmail: String(normalizedUserEmail ?? '').trim(),
        Status: statusMessage,
        IsView: false
      };

      const normalizedJobId = String(jobId ?? '').trim();
      const payload: any = {
        ...basePayload,
        ...(normalizedJobId ? { JobID: normalizedJobId } : {})
      };

      try {
        await list.items.add(payload);
        console.log('[DynamicModalService] Career notification logged', {
          jobTitle,
          jobId,
          userId,
          userEmail,
          statusMessage,
          payload
        });
      } catch (e: any) {
        console.error('[DynamicModalService] Failed to log career notification:', e);
      }

    } catch (err) {
      console.error('[DynamicModalService] Failed to log career notification:', err);
    }
  }

  private async handleFormSubmit(
    formData: Record<string, unknown>,
    action: 'create' | 'edit' | 'delete' | 'comment' | 'clone',
    listNameOverride?: string,
    itemId?: number,
    mode: string = 'normal'
  ): Promise<void> {
    const listToUse = String(listNameOverride || this.config.itemsList || '').trim();
    const context = this.config.context;
    const siteRoot = this.config.siteRoot;
    mode = listNameOverride === 'Announcements Test' ? 'test' : mode;
    console.log('Action ::::', action, "Before Submit", this.config.beforeSubmit)

    if (!listToUse || listToUse.trim() === "") {
      console.error('[DynamicModalService] Items list not specified');
      return;
    }

    if (!context) {
      console.error('[DynamicModalService] Context error');
      return;
    }

    // Optional pre-submit hook
    if (this.config.beforeSubmit === "true") {
      console.log('Action ::::', action, "Before Submit", this.config.beforeSubmit)
      try {
        // 1. Get the Department Text from the dropdown
        const departmentDropdown = document.getElementById("Departments") as HTMLSelectElement;
        const departmentText = departmentDropdown?.options[departmentDropdown.selectedIndex]?.text || "";

        // 2. Extract Body and ArabicBody from the existing formData
        // Note: Use the internal names of your fields here (Body / ArabicBody)
        const bodyContent = formData['Body'] as string || "";
        const arabicBodyContent = formData['ArabicBody'] as string || "";
        if (this.checkEnglishTemplateRequired(bodyContent)) {
          this.showEmailMissingSendTestCopy();
          return;
        }

        // 3. Generate the EmailBody using your template method
        const finalEmailHtml = this.PrepareEmailBody(bodyContent, arabicBodyContent, departmentText);

        // 4. Append/Set the EmailBody field in formData so it gets saved to SharePoint
        formData['EmailBody'] = finalEmailHtml;
        if ('template' in formData) {
          delete formData['template'];
          
        }

        
      } catch (err) {
        console.error('[DynamicModalService] Error in beforeSubmit logic:', err);
      }
    }

    try {
      // Import getSP dynamically to avoid circular dependencies
      const { getSP } = await import("../pnpjsConfig");
      const targetSP: SPFI = getSP(context, siteRoot);

      const hasWorkflow = !!(this.config.workflowMappingJson && this.config.workflowMappingJson.trim() !== '') ||
        ((this.config.workflowWriteLists && this.config.workflowWriteLists.length > 0) || (this.config.workflowReadLists && this.config.workflowReadLists.length > 0));

      if (hasWorkflow && action === 'create') {
        const result = await DynamicCrudWorkflow.executeSubmit({
          runtime: { sp: targetSP, siteRoot, context, isArabic: this.config.isArabic },
          formData,
          configJson: this.config.workflowMappingJson,
          readLists: this.config.workflowReadLists,
          writeLists: this.config.workflowWriteLists
        });

        // this.closeModal();
        console.log('Handle Submit >>>>>>>>>>>>>>>> MOde', mode)
        if (mode !== 'test') {
          this.closeModal();
        } else {
          this.showSuccessSendTestCopy();
          this.resetFormLoadingState(); // Keep button active
        }
        const firstCreated = result.results.find(r => r && r.mode === 'create' && r.itemId);
        if (firstCreated?.itemId) {
          window.dispatchEvent(new CustomEvent('dynamicCrudItemCreated', { detail: { itemId: firstCreated.itemId } }));
        }
        return;
      }

      const effectiveArabic = this.getEffectiveArabicFlag();
      (formData as any).IsArabic = effectiveArabic;
      try {
        const modalContainer = document.getElementById('dynamic-crud-modal-container') as HTMLElement | null;
        if (modalContainer) {
          this.applyArabicTargetsToFormData(formData, modalContainer);
        }
      } catch {
        // ignore
      }

      // SharePoint strips data:image URIs from rich-text fields (<img src="data:...">).
      // Replace embedded base64 images with uploaded SharePoint URLs before submit.
      await this.replaceEmbeddedBase64ImagesInRichText(formData);

      // Separate file uploads from form data
      const processedFormData = await this.handleFileUploads(formData, listToUse, targetSP);

      // Normalize lookup payloads (Lookup / LookupMulti)
      const normalizedFormData = await this.normalizeLookupFieldValues(
        processedFormData, listToUse, targetSP,
        (action === 'create' || action === 'edit') && this.isVacancyPerformanceScope(listToUse)
      );

      // Clean form data - remove empty strings and invalid values
      const cleanedFormData = this.cleanFormData(normalizedFormData);

      // Ensure comment items are linked to their parent case (Comments list often uses a different internal lookup field name).
      if (action === 'comment' && itemId) {
        await this.ensureCommentLinkedToParentCase(cleanedFormData, listToUse, targetSP, itemId);
      }

      // ✅ AUTO-POPULATE PostedBy field for Vacancies (Jobs) list on create
      const isJobsList = (name?: string): boolean => {
        const n = String(name || '').trim().toLowerCase();
        if (!n) return false;
        // Jobs are stored in Vacancies list in this solution
        return n === 'vacancies' || n.includes('vacanc');
      };

      // Auto-populate PostedBy with current user name for Vacancies on create
      if (action === 'create' && isJobsList(listToUse) && !cleanedFormData.PostedBy) {
        try {
          const currentUser = await targetSP.web.currentUser();
          if (currentUser?.Title || currentUser?.Email) {
            cleanedFormData.PostedBy = currentUser.Title || currentUser.Email || 'Unknown';
            
          }
        } catch (userErr) {
          console.warn('[DynamicModalService] Could not get current user for PostedBy field:', userErr);
        }
      }

      // Vacancies: copy selected Job Title text into Title on create (Title is used across the solution)
      if (action === 'create' && isJobsList(listToUse) && !cleanedFormData.Title) {
        try {
          const possibleIds = ['JobTitle', 'JobTitleId', 'JobTitleID', 'JobTitleLookup', 'JobTitle_x003a_Id'];
          let titleText = '';
          for (const id of possibleIds) {
            const el = document.getElementById(id) as HTMLSelectElement | null;
            const selectedText = el?.options?.[el.selectedIndex]?.text;
            const t = String(selectedText || '').trim();
            if (t && t.toLowerCase() !== 'select' && t.toLowerCase() !== 'select...') {
              titleText = t;
              break;
            }
          }

          if (!titleText) {
            const jobTitleId = Number((cleanedFormData as any)?.JobTitleId);
            if (Number.isFinite(jobTitleId) && jobTitleId > 0) {
              try {
                const jobTitleField = await targetSP.web.lists
                  .getByTitle(listToUse)
                  .fields
                  .getByInternalNameOrTitle('JobTitle')
                  .select('LookupList')();

                const lookupListId = String((jobTitleField as any)?.LookupList || '').trim();
                if (lookupListId) {
                  const jt = await targetSP.web.lists
                    .getById(lookupListId)
                    .items.getById(jobTitleId)
                    .select('Title')();
                  titleText = String(jt?.Title || '').trim();
                }
              } catch {
                // ignore
              }
            }
          }

          if (titleText) {
            cleanedFormData.Title = titleText;
          }
        } catch {
          // ignore
        }
      }

      if (action === 'edit' && itemId) {
        

        // ✅ GET OLD VALUES BEFORE UPDATE for history tracking
        if (!this.historyService) {
          this.historyService = new HistoryTrackingService(targetSP, 'Case Logs');
        }

        const oldValues = await this.historyService.getOldItemValues(listToUse, itemId);
        // const oldPhotosValue = oldValues.Photos; // Store old Photos value before update - COMMENTED OUT: No Photos handling needed

        // Update the item
        await targetSP.web.lists.getByTitle(listToUse).items.getById(itemId).update(cleanedFormData);
        

        // Handle file uploads for updated item (Image fields) - use processedFormData which has _Photos_pending
        await this.uploadImageFiles(processedFormData, listToUse, targetSP, itemId);

        // ✅ HANDLE ATTACHMENT REMOVALS (if configured)
        if (this.config.documentLibraryName) {
          const modalContainer = document.getElementById('dynamic-crud-modal-container');
          if (modalContainer) {
            const attachmentsToRemove = this.getAttachmentsToRemove(modalContainer);
            if (attachmentsToRemove.length > 0) {
              console.log('[DynamicModalService] Processing attachment removals', {
                itemId,
                attachmentsToRemove
              });

              try {
                const caseAttachmentsField = this.config.caseAttachmentsLookupField || 'CaseAttachments';

                // Get current CaseAttachments lookup value
                const caseItem = await targetSP.web.lists.getByTitle(listToUse)
                  .items.getById(itemId)
                  .select(`${caseAttachmentsField}/Id`)
                  .expand(caseAttachmentsField)();

                // Get existing attachment IDs
                const existingAttachmentIds: number[] = [];
                const currentAttachments = caseItem[caseAttachmentsField];
                if (currentAttachments) {
                  if (Array.isArray(currentAttachments)) {
                    existingAttachmentIds.push(...currentAttachments.map((a: any) => a.Id));
                  } else {
                    existingAttachmentIds.push(currentAttachments.Id);
                  }
                }

                // Remove attachments marked for deletion
                const attachmentIdsToRemove = attachmentsToRemove
                  .map((a) => Number(a.id))
                  .filter((id) => Number.isFinite(id) && id > 0);
                const remainingAttachmentIds = existingAttachmentIds.filter(
                  id => !attachmentIdsToRemove.includes(id)
                );

                console.log('[DynamicModalService] Updating attachments after removal', {
                  originalCount: existingAttachmentIds.length,
                  removedCount: attachmentIdsToRemove.length,
                  remainingCount: remainingAttachmentIds.length
                });

                // Get field schema
                let attachmentsFieldInternalName = caseAttachmentsField;
                let isMultiLookup = false;
                try {
                  const fieldSchema = await targetSP.web.lists.getByTitle(listToUse)
                    .fields.getByInternalNameOrTitle(caseAttachmentsField)
                    .select('InternalName', 'TypeAsString', 'FieldTypeKind', 'AllowMultipleValues')();
                  attachmentsFieldInternalName = fieldSchema.InternalName || caseAttachmentsField;
                  const fieldSchemaAny: any = fieldSchema;
                  isMultiLookup = fieldSchemaAny.TypeAsString === 'LookupMulti' || fieldSchemaAny.AllowMultipleValues === true;
                } catch (fieldError: any) {
                  console.warn('[DynamicModalService] Could not get field schema, using configured name', fieldError);
                }

                const userName = context.pageContext.user.displayName || context.pageContext.user.email || context.pageContext.user.loginName || 'Unknown';
                const userEmail = context.pageContext.user.email || '';
                const updatePayload: any = {};
                const fieldNameWithId = `${attachmentsFieldInternalName}Id`;
                updatePayload[fieldNameWithId] = isMultiLookup ? remainingAttachmentIds : (remainingAttachmentIds.length > 0 ? remainingAttachmentIds[0] : null);

                console.log('[DynamicModalService] Updating attachment lookup after removal', {
                  attachmentsFieldInternalName,
                  isMultiLookup,
                  remainingAttachmentIds,
                  payload: updatePayload
                });

                await targetSP.web.lists.getByTitle(listToUse)
                  .items.getById(itemId)
                  .update(updatePayload);

                console.log('[DynamicModalService] ✅ Attachments updated after removal', {
                  remainingIds: remainingAttachmentIds
                });

                const historyServices: HistoryTrackingService[] = isJobsList(listToUse)
                  ? [new HistoryTrackingService(targetSP, 'Jobs Logs')]
                  : [this.historyService || new HistoryTrackingService(targetSP, 'Case Logs')];

                await Promise.all(
                  historyServices.map((service) => service.trackAttachmentDeletion(
                    itemId,
                    listToUse,
                    userName,
                    attachmentsToRemove,
                    userEmail
                  ))
                );
              } catch (removeError: any) {
                console.error('[DynamicModalService] Error removing attachments:', removeError);
                throw removeError;
              }
            }
          }
        }

        // ✅ UPLOAD FILES TO DOCUMENT LIBRARY (if configured)
        console.log('[DynamicModalService] File upload check (EDIT)', {
          hasDocLibConfig: !!this.config.documentLibraryName,
          documentLibraryName: this.config.documentLibraryName,
          hasProcessedFormData: !!processedFormData,
          attachmentsFieldName: this.config.attachmentsFieldName || 'Attachments',
          hasPendingFiles: processedFormData ? !!processedFormData[`_${this.config.attachmentsFieldName || 'Attachments'}_pending`] : false,
          processedFormDataKeys: processedFormData ? Object.keys(processedFormData).filter(k => k.includes('ttach') || k.includes('_pending')) : []
        });

        if (this.config.documentLibraryName && processedFormData) {
          const attachmentsField = this.config.attachmentsFieldName || 'Attachments';
          if (processedFormData[`_${attachmentsField}_pending`]) {
            
            await this.uploadFilesToDocumentLibrary(
              processedFormData,
              this.config.documentLibraryName,
              targetSP,
              itemId,
              attachmentsField
            );
          } else {
            console.warn('[DynamicModalService] No pending files found in processedFormData', {
              expectedKey: `_${attachmentsField}_pending`,
              availableKeys: Object.keys(processedFormData)
            });
          }
        } else {
          console.warn('[DynamicModalService] File upload skipped - missing configuration', {
            hasDocLibraryName: !!this.config.documentLibraryName,
            hasProcessedFormData: !!processedFormData
          });
        }

        // ✅ TRACK HISTORY after upload completes (similar to create flow)
        const userName = context.pageContext.user.displayName || context.pageContext.user.email || context.pageContext.user.loginName || 'Unknown';
        void this.historyService.trackUpdate(
          itemId,
          oldValues,
          cleanedFormData,
          listToUse,
          userName
        );

        // ✅ TRACK JOBS LOGS (per-field, same as Case Logs)
        if (isJobsList(listToUse)) {
          const jobsLogsService = new HistoryTrackingService(targetSP, 'Jobs Logs');
          const userName = context.pageContext.user.displayName || context.pageContext.user.email || context.pageContext.user.loginName || 'Unknown';
          const userEmail = context.pageContext.user.email || '';
          void jobsLogsService.trackUpdate(itemId, oldValues, cleanedFormData, listToUse, userName, userEmail);
        }

        // ✅ NOTIFY APPLICANTS when a Vacancy is Cancelled/Deactivated or IsActive becomes false
        if (isJobsList(listToUse)) {
          try {
            const oldStatus = String(oldValues?.Status ?? oldValues?.status ?? '').trim().toLowerCase();
            const newStatus = String(cleanedFormData?.Status ?? cleanedFormData?.status ?? '').trim().toLowerCase();

            const oldIsActive = oldValues?.IsActive !== undefined ? oldValues.IsActive : oldValues?.isActive;
            const newIsActive = cleanedFormData?.IsActive !== undefined ? cleanedFormData.IsActive : cleanedFormData?.isActive;

            const cancelledStatuses = ['cancelled', 'canceled', 'deactivated'];
            const statusBecameCancelled = cancelledStatuses.includes(newStatus) && !cancelledStatuses.includes(oldStatus);

            // IsActive changed to false (was true/1/undefined before, now explicitly false/0/"false"/"0")
            const wasActive =
              oldIsActive === true ||
              oldIsActive === 1 ||
              String(oldIsActive || '').trim().toLowerCase() === 'true' ||
              String(oldIsActive || '').trim() === '1' ||
              oldIsActive === undefined ||
              oldIsActive === null;
            const isNowInactive =
              newIsActive === false ||
              newIsActive === 0 ||
              String(newIsActive || '').trim().toLowerCase() === 'false' ||
              String(newIsActive || '').trim() === '0';
            const isActiveBecameFalse = wasActive && isNowInactive && newIsActive !== undefined && newIsActive !== null;

            if (statusBecameCancelled || isActiveBecameFalse) {
              let jobTitle = String(
                cleanedFormData?.Title ||
                oldValues?.Title ||
                (oldValues?.JobTitle && typeof oldValues.JobTitle === 'object' ? (oldValues.JobTitle as any).Title : oldValues?.JobTitle) ||
                ''
              ).trim();

              if (!jobTitle) {
                try {
                  const vacancyItem: any = await targetSP.web.lists
                    .getByTitle(listToUse)
                    .items.getById(itemId)
                    .select('Title', 'JobTitle/Title')
                    .expand('JobTitle')();
                  jobTitle = String(vacancyItem?.Title || vacancyItem?.JobTitle?.Title || '').trim();
                } catch {
                  try {
                    const vacancyItemFallback: any = await targetSP.web.lists
                      .getByTitle(listToUse)
                      .items.getById(itemId)
                      .select('Title')();
                    jobTitle = String(vacancyItemFallback?.Title || '').trim();
                  } catch {
                    // ignore
                  }
                }
              }

              const jobId = itemId;

              const reason = statusBecameCancelled
                ? String(cleanedFormData?.Status ?? cleanedFormData?.status ?? 'Cancelled').trim()
                : 'deactivated';

              console.log('[DynamicModalService] Vacancy cancelled/deactivated — notifying applicants', {
                jobId,
                jobTitle,
                reason,
                statusBecameCancelled,
                isActiveBecameFalse,
                oldStatus,
                newStatus,
                oldIsActive,
                newIsActive
              });

              // Query Employee Job list for all applicants who applied to this vacancy
              const manageCareerSP = getSP(context, '/English/admin/ManageCareer');
              const spClients = [manageCareerSP, targetSP];
              const employeeJobListNames = ['Employee Job', 'EmployeeJob'];
              const filterExpressions = [
                `JobIDId eq ${jobId}`,
                `JobIdId eq ${jobId}`,
                `JobID eq '${jobId}'`,
                `JobId eq '${jobId}'`
              ];
              let applicants: any[] = [];

              outerLoop:
              for (const spClient of spClients) {
                for (const ejListName of employeeJobListNames) {
                  try {
                    const ejList = spClient.web.lists.getByTitle(ejListName);

                    for (const filterExpr of filterExpressions) {
                      try {
                        // Use select('*') to avoid HTTP 400 when optional columns like EmployeeId/EmployeeEmail don't exist on a tenant
                        const rows = await ejList.items
                          .select('*')
                          .filter(filterExpr)
                          .top(5000)();

                        if (rows && rows.length > 0) {
                          applicants = rows;
                          break outerLoop;
                        }
                      } catch {
                        // Try next filter expression
                      }
                    }
                  } catch {
                    // Try next list name variant
                  }
                }
              }

              // Exclude draft or inactive applications so only submitted applicants are notified
              const activeApplicants = (applicants || []).filter((app: any) => {
                const appStatus = String(app?.Status ?? app?.ApplicantStatus ?? '').trim().toLowerCase();
                if (appStatus === 'draft' || appStatus === 'saved as draft') return false;
                const appActive = app?.IsActive !== undefined ? app.IsActive : app?.isActive;
                if (appActive === false || appActive === 0 || String(appActive ?? '').trim().toLowerCase() === 'false' || String(appActive ?? '').trim() === '0') {
                  return false;
                }
                return true;
              });

              if (activeApplicants.length > 0) {
                const displayJobTitle = jobTitle || `Job #${jobId}`;
                const notificationMessage = reason.toLowerCase() === 'deactivated'
                  ? `The position of ${displayJobTitle} has been deactivated and is no longer available.`
                  : `The position of ${displayJobTitle} has been cancelled and is no longer available.`;

                console.log('[DynamicModalService] Sending cancellation notifications to applicants', {
                  applicantCount: activeApplicants.length,
                  notificationMessage
                });

                const extractApplicantEmail = (it: any): string => {
                  const isProbablyMetadataUrl = (s: string): boolean => {
                    const v = String(s || '').toLowerCase();
                    return v.includes('/_api/$metadata') || v.includes('$metadata#') || v.includes('sp.listdata') || v.includes('@element');
                  };
                  const isEmail = (s: string): boolean => {
                    const v = String(s || '').trim();
                    if (!v || isProbablyMetadataUrl(v)) return false;
                    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
                  };
                  const candidates = [
                    it?.EmployeeEmail,
                    it?.Email,
                    it?.email,
                    it?.UserEmail,
                    it?.ApplicantEmail,
                    it?.EMail,
                    it?.EmployeeID,
                    it?.EmployeeId
                  ];
                  for (const c of candidates) {
                    const s = String(c ?? '').trim();
                    if (isEmail(s)) return s;
                  }
                  for (const v of Object.values(it || {})) {
                    const s = String(v ?? '').trim();
                    if (isEmail(s)) return s;
                  }
                  return String(it?.EmployeeEmail || it?.Email || it?.EmployeeID || '').trim();
                };

                // Fire-and-forget: notify each unique applicant without blocking the edit flow
                void (async () => {
                  const notifiedKeys = new Set<string>();
                  let notifiedCount = 0;

                  for (const applicant of activeApplicants) {
                    try {
                      const userId = applicant?.EmployeeId ?? applicant?.EmployeeID ?? null;
                      const userEmail = extractApplicantEmail(applicant);
                      const dedupeKey = `${String(userId ?? '').trim().toLowerCase()}|${String(userEmail || '').trim().toLowerCase()}`;
                      if (dedupeKey !== '|' && notifiedKeys.has(dedupeKey)) {
                        continue;
                      }
                      if (dedupeKey !== '|') {
                        notifiedKeys.add(dedupeKey);
                      }

                      await this.logCareerNotification(
                        displayJobTitle,
                        jobId,
                        userId,
                        notificationMessage,
                        userEmail
                      );
                      notifiedCount++;
                    } catch (notifErr) {
                      console.error('[DynamicModalService] Failed to notify applicant', {
                        applicantId: applicant?.Id,
                        error: notifErr
                      });
                    }
                  }

                  console.log('[DynamicModalService] ✅ All cancellation notifications sent', {
                    jobId,
                    jobTitle: displayJobTitle,
                    totalNotified: notifiedCount
                  });
                })();
              } else {
                console.log('[DynamicModalService] No applicants found for cancelled/deactivated vacancy', { jobId, jobTitle });
              }
            }
          } catch (vacancyCancelErr) {
            console.error('[DynamicModalService] Failed to process vacancy cancellation notifications', vacancyCancelErr);
          }
        }

        // ✅ TRACK PHOTOS UPDATE in history after upload completes - COMMENTED OUT: No Photos handling needed
        // if (processedFormData && Object.keys(processedFormData).some(key => key.startsWith('_') && key.endsWith('_pending'))) {
        //   // Photos were uploaded, track the update
        //   if (!this.historyService) {
        //     this.historyService = new HistoryTrackingService(targetSP, 'Case Logs');
        //   }
        //   void this.historyService.trackPhotosUpdate(itemId, listToUse, userName, oldPhotosValue);
        // }

        // Close modal
        console.log('Handle Submit >>>>>>>>>>>>>>>> MOde', mode)
        if (mode !== 'test') {
          this.closeModal();
        } else {
          this.showSuccessSendTestCopy();
        }

        // Dispatch event
        window.dispatchEvent(new CustomEvent('dynamicCrudItemUpdated', { detail: { itemId } }));

        // Removed alert - success is handled by reloading items
        
        // } else if (action === 'create' || action === 'comment') {
        //   

        //   // Create item and explicitly select Id to ensure we get it back
        //   const newItem = await targetSP.web.lists.getByTitle(listToUse).items.add(cleanedFormData);

        //   // Extract item ID - try multiple possible locations
        //   let itemId: number | undefined = undefined;
        //   if (newItem?.data?.Id) {
        //     itemId = newItem.data.Id;
        //   } else if ((newItem as any)?.data?.Id) {
        //     itemId = (newItem as any).data.Id;
        //   } else if ((newItem as any)?.Id) {
        //     itemId = (newItem as any).Id;
        //   } else {
        //     // Fallback: fetch the item by querying for the most recent item (not ideal but works)
        //     console.warn('[DynamicModalService] Could not extract ID from response, attempting to fetch latest item');
        //     try {
        //       const latestItems = await targetSP.web.lists.getByTitle(listToUse)
        //         .items.select('Id')
        //         .orderBy('Id', false)
        //         .top(1)();
        //       if (latestItems && latestItems.length > 0) {
        //         itemId = latestItems[0].Id;
        //       }
        //     } catch (fetchErr) {
        //       console.error('[DynamicModalService] Failed to fetch latest item ID:', fetchErr);
        //     }
        //   }

        //   

        //   // Handle file uploads for newly created item (Image fields) - use processedFormData which has _Photos_pending
        //   if (itemId) {
        //     
        //     await this.uploadImageFiles(processedFormData, listToUse, targetSP, itemId);

        //     // ✅ UPLOAD FILES TO DOCUMENT LIBRARY (if configured)
        //     if (this.config.documentLibraryName && processedFormData) {
        //       const attachmentsField = this.config.attachmentsFieldName || 'Attachments';
        //       if (processedFormData[`_${attachmentsField}_pending`]) {
        //         
        //         await this.uploadFilesToDocumentLibrary(
        //           processedFormData,
        //           this.config.documentLibraryName,
        //           targetSP,
        //           itemId,
        //           attachmentsField
        //         );
        //       }
        //     }
        //   } else {
        //     console.warn('[DynamicModalService] Cannot upload images - item ID is undefined');
        //   }

        //   // ✅ TRACK HISTORY
        //   if (itemId) {
        //     if (!this.historyService) {
        //       this.historyService = new HistoryTrackingService(targetSP, 'Case Logs');
        //     }
        //     const userName = context.pageContext.user.displayName || context.pageContext.user.email || context.pageContext.user.loginName || 'Unknown';

        //     if (action === 'create') {
        //       void this.historyService.trackCreation(
        //         itemId,
        //         cleanedFormData,
        //         listToUse,
        //         userName
        //       );
        //     } else if (action === 'comment') {
        //       // Track comment addition
        //       const caseId = cleanedFormData.CaseId || cleanedFormData.CaseID || itemId;
        //       void this.historyService.trackComment(
        //         Number(caseId),
        //         cleanedFormData,
        //         listToUse,
        //         userName
        //       );
        //     }
        //   }

        //   // Close modal
        //   this.closeModal();

        //   // Dispatch event based on action type
        //   if (action === 'create') {
        //     window.dispatchEvent(new CustomEvent('dynamicCrudItemCreated', { detail: { itemId } }));
        //   } else if (action === 'comment') {
        //     window.dispatchEvent(new CustomEvent('dynamicCrudCommentAdded', { detail: { itemId, caseId: cleanedFormData.CaseId } }));
        //   }

        //   const successMessage = action === 'comment'
        //     ? (this.config.isArabic ? "تم إضافة التعليق بنجاح!" : "Comment added successfully!")
        //     : (this.config.isArabic ? "تم إنشاء العنصر بنجاح!" : "Item created successfully!");

        //   // Removed alert - success is handled by reloading items
        //   
        // }
        // ... inside handleFormSubmit ...

        // Update this line to include 'clone'
      } else if (action === 'create' || action === 'comment' || action === 'clone') {

        

        if(listToUse === "Announcements" && action === "create") {
          cleanedFormData["Status"] = "Sending";
        }

        

        // 1. Create the item in SharePoint
        const newItem = await targetSP.web.lists.getByTitle(listToUse).items.add(cleanedFormData);

        // 2. Extract the new Item ID (using your existing robust extraction logic)
        let newItemId: number | undefined = undefined;
        if (newItem?.data?.Id) {
          newItemId = newItem.data.Id;
        } else if ((newItem as any)?.data?.Id) {
          newItemId = (newItem as any).data.Id;
        } else if ((newItem as any)?.Id) {
          newItemId = (newItem as any).Id;
        }

        if (newItemId) {
          

          await this.uploadImageFiles(processedFormData, listToUse, targetSP, newItemId);

          // Refresh the table after image fields have been saved.
          console.log('Handle Submit >>>>>>>>>>>>>>>> MOde', mode)
          if (mode !== 'test') {
            this.closeModal();
          } else {
            this.showSuccessSendTestCopy();
            this.resetFormLoadingState(); // Keep button active
          }
          // this.closeModal();
          if (action === 'clone') {
            window.dispatchEvent(new CustomEvent('dynamicCrudItemCloned', { detail: { newItemId, originalItemId: itemId } }));
          } else if (action === 'create') {
            window.dispatchEvent(new CustomEvent('dynamicCrudItemCreated', { detail: { itemId: newItemId } }));
          } else if (action === 'comment') {
            window.dispatchEvent(new CustomEvent('dynamicCrudCommentAdded', { detail: { itemId: newItemId, caseId: cleanedFormData.CaseId } }));
          }

          // 4. Run uploads + history tracking asynchronously (does not block showing the new item)
          void (async () => {
            try {
              if (!this.historyService) {
                this.historyService = new HistoryTrackingService(targetSP, 'Case Logs');
              }

              const userName = context.pageContext.user.displayName || 'Unknown';
              if (action === 'clone') {
                await this.historyService.trackCreation(
                  newItemId,
                  cleanedFormData,
                  listToUse,
                  `${userName} (Cloned from Item ${itemId || 'Unknown'})`
                );
              } else if (action === 'create') {
                await this.historyService.trackCreation(newItemId, cleanedFormData, listToUse, userName);
              } else if (action === 'comment') {
                const caseId = cleanedFormData.CaseId || cleanedFormData.CaseID || itemId || newItemId;
                await this.historyService.trackComment(Number(caseId), cleanedFormData, listToUse, userName);
              }

              // ✅ TRACK JOBS LOGS (per-field, same as Case Logs)
              if (action === 'create' && isJobsList(listToUse)) {
                const jobsLogsService = new HistoryTrackingService(targetSP, 'Jobs Logs');
                const userName = context.pageContext.user.displayName || context.pageContext.user.email || context.pageContext.user.loginName || 'Unknown';
                const userEmail = context.pageContext.user.email || '';
                await jobsLogsService.trackCreation(newItemId, cleanedFormData, listToUse, userName, userEmail);
              }

              // ✅ LOG CAREER NOTIFICATION for Employee Job creation
              const isEmployeeJobList = String(listToUse || '').trim().toLowerCase() === 'employee job';
              if (action === 'create' && isEmployeeJobList) {
                try {
                  // Get current user ID
                  const currentUser = await targetSP.web.currentUser();
                  const userId = currentUser?.Id;

                  if (userId) {
                    // Extract job title from cleanedFormData or fetch from created item
                    let jobTitle = String(cleanedFormData.Title || '').trim();
                    let jobId: number | null = null;

                    // Try to get JobID from cleanedFormData
                    const jobIdFromData = cleanedFormData.JobIDId || cleanedFormData.JobIdId || cleanedFormData.JobID || cleanedFormData.JobId;
                    if (jobIdFromData && Number.isFinite(Number(jobIdFromData))) {
                      jobId = Number(jobIdFromData);
                    }

                    // If no title, fetch from the created item
                    if (!jobTitle || !jobId) {
                      try {
                        const createdItem = await targetSP.web.lists.getByTitle(listToUse).items.getById(newItemId).select('Title', 'JobIDId', 'JobIdId', 'JobID', 'JobId')();
                        if (!jobTitle) {
                          jobTitle = String(createdItem.Title || '').trim();
                        }
                        if (!jobId) {
                          const jid = createdItem.JobIDId || createdItem.JobIdId || createdItem.JobID || createdItem.JobId;
                          if (jid && Number.isFinite(Number(jid))) {
                            jobId = Number(jid);
                          }
                        }
                      } catch (fetchErr) {
                        console.warn('[DynamicModalService] Could not fetch created Employee Job item for notification', fetchErr);
                      }
                    }

                    if (jobTitle) {
                      // Determine if draft or submitted based on ApplicantStatus field
                      const applicantStatus = String(cleanedFormData.ApplicantStatus || cleanedFormData.Status || '').trim();
                      const isDraft = applicantStatus.toLowerCase() === 'draft' || applicantStatus.toLowerCase() === 'saved as draft';

                      const statusMessage = isDraft
                        ? `Your application for the position of ${jobTitle} has been saved as a draft.`
                        : `Your application for the position of ${jobTitle} has been submitted successfully.`;

                      await this.logCareerNotification(jobTitle, jobId, userId, statusMessage);
                    }
                  }
                } catch (notifErr) {
                  console.error('[DynamicModalService] Failed to log career notification for Employee Job creation', notifErr);
                }
              }

              // After the "Case Created" history entry is written, proceed with uploads.
              // This prevents "Document Uploaded" logs from showing before "Case Created".

              // Upload files to document library (works for both Cases and Jobs)
              console.log('[DynamicModalService] File upload check (CREATE)', {
                hasDocLibConfig: !!this.config.documentLibraryName,
                documentLibraryName: this.config.documentLibraryName,
                hasProcessedFormData: !!processedFormData,
                attachmentsFieldName: this.config.attachmentsFieldName || 'Attachments',
                hasPendingFiles: processedFormData ? !!processedFormData[`_${this.config.attachmentsFieldName || 'Attachments'}_pending`] : false,
                processedFormDataKeys: processedFormData ? Object.keys(processedFormData).filter(k => k.includes('ttach') || k.includes('_pending')) : []
              });

              if (this.config.documentLibraryName && processedFormData) {
                const attachmentsField = this.config.attachmentsFieldName || 'Attachments';
                if (processedFormData[`_${attachmentsField}_pending`]) {
                  
                  await this.uploadFilesToDocumentLibrary(
                    processedFormData,
                    this.config.documentLibraryName,
                    targetSP,
                    newItemId,
                    attachmentsField
                  );
                } else {
                  console.warn('[DynamicModalService] No pending files found in processedFormData', {
                    expectedKey: `_${attachmentsField}_pending`,
                    availableKeys: Object.keys(processedFormData)
                  });
                }
              } else {
                console.warn('[DynamicModalService] File upload skipped - missing configuration', {
                  hasDocLibraryName: !!this.config.documentLibraryName,
                  hasProcessedFormData: !!processedFormData
                });
              }
            } catch (e) {
              console.error('[DynamicModalService] Post-create uploads/history failed:', e);
            }
          })();

          // 5. Success Logging
          // const successMsg = action === 'clone'
          //   ? (this.config.isArabic ? "تم استنساخ العنصر بنجاح!" : "Item cloned successfully!")
          //   : (this.config.isArabic ? "تم إنشاء العنصر بنجاح!" : "Item created successfully!");
          

        } else {
          console.warn('[DynamicModalService] Cannot complete post-creation tasks - item ID is undefined');
        }
      }
    } catch (err: any) {
      console.error('[DynamicModalService] Error saving item:', err);
      // Reset loading state on error
      this.resetFormLoadingState();
      // Show error message to user
      const errorMessage = this.config.isArabic
        ? "فشل حفظ العنصر. يرجى المحاولة مرة أخرى."
        : "Failed to save item. Please try again.";
      this.displayFormError(errorMessage);
    }
  }

  /**
   * Reset form loading state
   */
  private resetFormLoadingState(): void {
    if (!this.modalContainer) return;

    const submitButton = this.modalContainer.querySelector('#dynamic-crud-modal-submit') as HTMLButtonElement;
    const form = this.modalContainer.querySelector('#dynamic-crud-modal-form') as HTMLFormElement;

    if (submitButton) {
      submitButton.classList.remove('btn-loading');
      submitButton.disabled = false;
    }

    if (form) {
      form.classList.remove('form-loading');
    }
  }

  /**
   * Handle file uploads for Image fields - separate files from form data
   */
  private async handleFileUploads(formData: Record<string, unknown>, listName: string, sp: SPFI): Promise<Record<string, unknown>> {
    // Extract file uploads and store them separately for later processing
    const processedData = { ...formData };

    

    const normalizeToFilesArray = (value: unknown): File[] => {
      if (!value) return [];
      if (Array.isArray(value)) {
        return (value as unknown[]).filter(v => v instanceof File) as File[];
      }
      if (value instanceof File) {
        return [value];
      }
      // FileList is not an Array but is iterable-like
      const maybeFileList = value as any;
      if (typeof maybeFileList === 'object' && typeof maybeFileList.length === 'number' && typeof maybeFileList.item === 'function') {
        const files: File[] = [];
        for (let i = 0; i < maybeFileList.length; i++) {
          const f = maybeFileList.item(i);
          if (f instanceof File) files.push(f);
        }
        return files;
      }
      return [];
    };

    // Find all file fields (prefixed with _FieldName_files)
    for (const [key, value] of Object.entries(formData)) {
      if (key.startsWith('_') && key.endsWith('_files') && Array.isArray(value)) {
        // Extract field name: _Photos_files -> Photos
        const fieldName = key.replace(/^_/, '').replace(/_files$/, '');
        const files = value as File[];

        

        if (files.length > 0) {
          // Store files reference for later processing after item is created/updated
          const pendingKey = `_${fieldName}_pending`;
          processedData[pendingKey] = files;
          
        }

        // Remove the file reference from processed data (it will be handled separately)
        delete processedData[key];
      }
    }

    // Also support standard file inputs like { Attachments: FileList } or { Attachments: File }
    for (const [key, value] of Object.entries(formData)) {
      if (key.startsWith('_')) continue;
      if (key.endsWith('_pending') || key.endsWith('_files')) continue;

      const files = normalizeToFilesArray(value);
      if (files.length === 0) continue;

      const pendingKey = `_${key}_pending`;
      processedData[pendingKey] = files;
      
      delete (processedData as any)[key];
    }

    console.log('[DynamicModalService] handleFileUploads completed', {
      processedKeys: Object.keys(processedData),
      pendingKeys: Object.keys(processedData).filter(k => k.endsWith('_pending'))
    });

    return processedData;
  }
  /**
   * Checks if the current logged-in user is a Site Collection Administrator.
   * @returns {Promise<boolean>} True if admin, False otherwise.
   */
  // public async isUserAdmin(): Promise<boolean> {
  //   try {
  //     // For environments where the Department Staff list is not available, use Site Admin only.
  //     return await this.isUserSiteAdmin();

  //   } catch (error) {
  //     // Default to false for security
  //     return false;
  //   }
  // }

  // public async isUserSiteAdmin(): Promise<boolean> {
  //   try {
  //     const { getSP } = await import("../pnpjsConfig");
  //     const sp: SPFI = getSP(this.config.context, this.config.siteRoot);
  //     const currentUser = await sp.web.currentUser();

  //     // This returns true if they are a Site Collection Admin
  //     return !!currentUser.IsSiteAdmin;
  //   } catch (error) {
  //     console.error("Error checking SharePoint Admin status:", error);
  //     return false;
  //   }
  // }
  /**
 * Checks if the user is assigned to a department titled "Admin"
 */
  public async hasAdminDepartment(): Promise<boolean> {
    const departments = await this.getUserDepartments();
    
    // Check if any returned department title is exactly "Admin"
    return departments.some(dep => dep.Title === "Admin");
  }

  public async isUserAdmin(): Promise<boolean> {
    try {
      return await this.hasAdminDepartment();
    } catch {
      return false;
    }
  }

  public async isUserSiteAdmin(): Promise<boolean> {
    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);
      const currentUser = await sp.web.currentUser();
      return !!currentUser.IsSiteAdmin;
    } catch {
      return false;
    }
  }

  //     isDeptAdmin,
  //     hasAnyAccess: isSpAdmin || isDeptAdmin
  //   };
  // }
  /**
 * Fetches the IDs and Titles of departments assigned to the current user.
 * @returns {Promise<{Id: number, Title: string}[]>} Array of department objects.
 */
  public async getUserDepartments(): Promise<{ Id: number, Title: string }[]> {
    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);

      // 1️⃣ Get current user email
      const user = await sp.web.currentUser();
      const userEmail = user.Email || user.LoginName.split('|').pop();

      if (!userEmail) return [];

      // 2️⃣ Get Department IDs from Department Staff (NO Show filter here)
      const staffEntries = await sp.web.lists
        .getByTitle("Department Staff")
        .items
        .filter(`Email eq '${userEmail}'`)
        .select("Department/Id")
        .expand("Department")
        ();

      if (!staffEntries.length) return [];

      const departmentIds: number[] = [];

      staffEntries.forEach(entry => {
        if (entry.Department && Array.isArray(entry.Department)) {
          entry.Department.forEach((dep: any) => {
            departmentIds.push(dep.Id);
          });
        }
      });

      if (!departmentIds.length) return [];

      // 3️⃣ Now filter from Departments list using Show field
      const filterQuery = departmentIds.map(id => `Id eq ${id}`).join(" or ");

      const departments = await sp.web.lists
        .getByTitle("Departments")
        .items
        .filter(`(${filterQuery}) and Show eq 1`)
        .select("Id", "Title", "Order")
        .orderBy("Order", true)
        ();

      return departments.map(dep => ({
        Id: dep.Id,
        Title: dep.Title
      }));

    } catch (error) {
      console.error("Error fetching user departments:", error);
      return [];
    }
  }
  /**
   * Upload image files to SharePoint Image fields
   */
  private async uploadImageFiles(formData: Record<string, unknown>, listName: string, sp: SPFI, itemId: number): Promise<void> {
    const list = sp.web.lists.getByTitle(listName);
    const item = list.items.getById(itemId);

    for (const [key, value] of Object.entries(formData)) {
      if (!key.startsWith('_') || !key.endsWith('_pending') || !Array.isArray(value) || !value.length) continue;
      const fieldName = key.slice(1, -'_pending'.length);
      if (this.config.documentLibraryName && fieldName === (this.config.attachmentsFieldName || 'Attachments')) continue;

      try {
        const field = await list.fields.getByInternalNameOrTitle(fieldName).select('TypeAsString', 'InternalName')();
        const type = field.TypeAsString;
        if (type !== 'Thumbnail' && type !== 'Image' && type !== 'URL') continue;

        const file: File = value[0];
        const fileName = `${crypto.randomUUID()}_${file.name}`;
        const web = await sp.web.select('Url', 'ServerRelativeUrl')();
        const origin = new URL(web.Url).origin;
        const listInfo = await list.select('EnableAttachments', 'RootFolder/ServerRelativeUrl').expand('RootFolder')();
        let serverRelativeUrl: string;
        let uploadedName: string;

        if (type === 'Thumbnail' && listInfo.EnableAttachments) {
          const attachment = await item.attachmentFiles.add(fileName, file);
          const uploaded = await attachment.file.select('ServerRelativeUrl', 'FileName')();
          serverRelativeUrl = uploaded.ServerRelativeUrl;
          uploadedName = uploaded.FileName;
        } else {
          const folderPath = type === 'Thumbnail'
            ? `${web.ServerRelativeUrl.replace(/\/$/, '')}/SiteAssets`
            : listInfo.RootFolder.ServerRelativeUrl;
          const uploaded = await sp.web.getFolderByServerRelativePath(folderPath)
            .files.addUsingPath(fileName, file, { Overwrite: false });
          serverRelativeUrl = uploaded.ServerRelativeUrl;
          uploadedName = uploaded.Name;
        }

        if (!serverRelativeUrl) throw new Error('SharePoint did not return the uploaded image path.');

        if (type === 'Thumbnail') {
          const thumbnail = JSON.stringify({
            type: 'thumbnail',
            fileName: uploadedName || fileName,
            serverUrl: origin,
            serverRelativeUrl
          });
          const result = await item.validateUpdateListItem([{ FieldName: field.InternalName, FieldValue: thumbnail }]);
          const fieldResult = result.find(entry => entry.FieldName === field.InternalName);
          if (!fieldResult || fieldResult.HasException) {
            throw new Error(fieldResult?.ErrorMessage || 'SharePoint did not confirm the image field update.');
          }
        } else {
          await item.update({ [field.InternalName]: { Description: file.name, Url: origin + serverRelativeUrl } });
        }
      } catch (error) {
        console.error('[DynamicModalService] Image upload failed:', fieldName, error);
      }
    }
  }

  /**
   * Upload files to a document library and link them to a Case item
   * Supports: JPG, JPEG, PNG, PDF, DOC, DOCX, XLS, XLSX, MP4
   * Max size: 5MB per file
   */
  private async uploadFilesToDocumentLibrary(
    formData: Record<string, unknown>,
    documentLibraryName: string,
    sp: SPFI,
    caseItemId: number,
    fieldName: string = 'Attachments'
  ): Promise<void> {
    if (!caseItemId) {
      console.warn('[DynamicModalService] Cannot upload files - caseItemId is missing');
      return;
    }

    if (!documentLibraryName) {
      console.warn('[DynamicModalService] Document library name not specified');
      return;
    }

    
    console.log('[DynamicModalService] Starting file upload to document library', {
      documentLibraryName,
      caseItemId,
      fieldName,
      formDataKeys: Object.keys(formData)
    });

    // Allowed file types
    const allowedExtensions = ['.jpg', '.jpeg', '.png', '.pdf', '.doc', '.docx', '.xls', '.xlsx', '.mp4'];
    const allowedMimeTypes = [
      'image/jpeg', 'image/jpg', 'image/png',
      'application/pdf',
      'application/msword', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'application/vnd.ms-excel', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'video/mp4'
    ];
    const maxFileSize = 5 * 1024 * 1024; // 5MB in bytes

    try {
      // Find pending file uploads for the specified field
      const pendingKey = `_${fieldName}_pending`;
      const files = formData[pendingKey] as File[] | undefined;

      if (!files || !Array.isArray(files) || files.length === 0) {
        
        return;
      }

      console.log('[DynamicModalService] Processing file uploads', {
        fileCount: files.length,
        fileNames: files.map(f => f.name),
        fileSizes: files.map(f => `${(f.size / 1024 / 1024).toFixed(2)} MB`)
      });

      // Get document library
      let documentLibrary;
      try {
        documentLibrary = await sp.web.lists.getByTitle(documentLibraryName)
          .select('RootFolder/ServerRelativeUrl', 'Id')
          .expand('RootFolder')();
      } catch (libError: any) {
        console.error('[DynamicModalService] Error accessing document library:', libError);
        throw new Error(`Document library "${documentLibraryName}" not found or not accessible`);
      }

      const libraryRootFolder = documentLibrary.RootFolder.ServerRelativeUrl;
      console.log('[DynamicModalService] Document library found', {
        libraryRootFolder,
        libraryId: documentLibrary.Id
      });

      
      // Upload each file
      const uploadedFiles: Array<{ name: string; url: string; id: number }> = [];

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        

        // Validate file type
        const fileExtension = '.' + file.name.split('.').pop()?.toLowerCase();
        const isValidExtension = allowedExtensions.includes(fileExtension);
        const isValidMimeType = allowedMimeTypes.includes(file.type.toLowerCase());

        console.log('[DynamicModalService] File validation', {
          fileName: file.name,
          extension: fileExtension,
          mimeType: file.type,
          isValidExtension,
          isValidMimeType,
          fileSize: `${(file.size / 1024 / 1024).toFixed(2)} MB`
        });

        if (!isValidExtension && !isValidMimeType) {
          console.warn('[DynamicModalService] File type not allowed', {
            fileName: file.name,
            fileType: file.type,
            extension: fileExtension
          });
          continue; // Skip invalid files
        }

        // Validate file size
        if (file.size > maxFileSize) {
          console.warn('[DynamicModalService] File size exceeds 5MB limit', {
            fileName: file.name,
            fileSize: file.size,
            maxSize: maxFileSize
          });
          continue; // Skip oversized files
        }

        console.log('[DynamicModalService] Uploading file', {
          fileName: file.name,
          fileSize: file.size,
          fileType: file.type
        });

        try {
          // Read file as ArrayBuffer
          const fileContent = await this.readFileAsArrayBuffer(file);

          // Create unique filename to avoid conflicts
          const timestamp = Date.now();
          const sanitizedFileName = file.name.replace(/[^a-zA-Z0-9._-]/g, '_');
          const uniqueFileName = `${caseItemId}_${timestamp}_${sanitizedFileName}`;

          // Upload file to document library
          const folder = sp.web.getFolderByServerRelativePath(libraryRootFolder);
          await folder.files.addUsingPath(uniqueFileName, fileContent, { Overwrite: true });

          console.log('[DynamicModalService] File uploaded successfully to SharePoint', {
            uniqueFileName,
            originalFileName: file.name,
            fileSize: file.size
          });

          // Get the uploaded file's item ID
          const serverRelativeFilePath = `${libraryRootFolder}/${uniqueFileName}`;
          const uploadedFile = await sp.web.getFileByServerRelativePath(serverRelativeFilePath)
            .select('ServerRelativeUrl', 'Name', 'UniqueId')();

          // Get the list item ID directly from the file's list item (avoids OData filter timing issues)
          let fileItemId: number | null = null;
          try {
            const fileListItem = await (sp.web.getFileByServerRelativePath(serverRelativeFilePath) as any).getItem('Id');
            fileItemId = fileListItem?.Id ?? null;
          } catch {
            // Fallback: filter by FileLeafRef
            try {
              const fileItems = await sp.web.lists.getByTitle(documentLibraryName)
                .items
                .filter(`FileLeafRef eq '${uniqueFileName}'`)
                .select('Id')();
              fileItemId = fileItems && fileItems.length > 0 ? fileItems[0].Id : null;
            } catch {
              fileItemId = null;
            }
          }

          console.log('[DynamicModalService] Retrieved file item ID', {
            fileName: uniqueFileName,
            fileItemId: fileItemId
          });

          if (fileItemId) {
            // Update the document library item with CaseId or JobId lookup
            try {
              // Try to detect which field exists in the document library
              // Many document libraries use CaseId for both Cases and Jobs
              const isJobsList = this.config.itemsList === 'Vacancies' || this.config.itemsList === 'Jobs';
              let itemIdFieldName = 'CaseId'; // Default to CaseId (most common)
              let itemIdFieldType = 'Lookup';
              let isMultiLookup = false;

              // Build candidate list: start with the configured lookup field name (and its base
              // name without 'Id' suffix), then fall back to the generic guesses.
              const configuredLookupField = (this.config.caseAttachmentsLookupField || '').trim();
              const configuredBase = configuredLookupField.endsWith('Id')
                ? configuredLookupField.slice(0, -2)
                : configuredLookupField;
              const extraCandidates = [configuredLookupField, configuredBase].filter(f => f && f !== 'CaseId' && f !== 'JobID');
              const allCandidates = [...extraCandidates, 'CaseId', 'JobID'];
              const fieldsToTry = allCandidates.filter((f, i, arr) => arr.indexOf(f) === i);
              let fieldFound = false;

              for (const fieldName of fieldsToTry) {
                try {
                  const itemIdField = await sp.web.lists.getByTitle(documentLibraryName)
                    .fields.getByInternalNameOrTitle(fieldName)
                    .select('TypeAsString')();
                  itemIdFieldType = itemIdField.TypeAsString || 'Lookup';
                  isMultiLookup = itemIdFieldType === 'LookupMulti';
                  itemIdFieldName = fieldName;
                  fieldFound = true;
                  
                  break;
                } catch (fieldError: any) {
                  
                }
              }

              if (!fieldFound) {
                console.warn(`[DynamicModalService] No suitable reverse-link field found in document library. Skipping doc library item update — relationship managed via lookup field on main list.`);
              } else {
                // Only attempt the reverse-link update when a real field was found in the doc library
                const idValue = Number(caseItemId);
                const candidateFields = itemIdFieldName.endsWith('Id') || itemIdFieldName.endsWith('ID')
                  ? [itemIdFieldName, `${itemIdFieldName}Id`]
                  : [`${itemIdFieldName}Id`, itemIdFieldName];

                let reverseLinkUpdated = false;
                let reverseLinkPayload: any = null;
                for (const candidateField of candidateFields) {
                  try {
                    const updatePayload: any = {};
                    updatePayload[candidateField] = isMultiLookup ? [idValue] : idValue;

                    await sp.web.lists.getByTitle(documentLibraryName)
                      .items.getById(fileItemId)
                      .update(updatePayload);

                    reverseLinkUpdated = true;
                    reverseLinkPayload = updatePayload;
                    break;
                  } catch (candidateError: any) {
                    console.warn('[DynamicModalService] Reverse-link candidate failed, trying next', {
                      candidateField,
                      message: candidateError?.message
                    });
                  }
                }

                if (!reverseLinkUpdated) {
                  throw new Error(`Failed to reverse-link document using candidate fields: ${candidateFields.join(', ')}`);
                }

                console.log(`[DynamicModalService] File reverse-linked to ${isJobsList ? 'Job' : 'Case'}`, {
                  fileItemId,
                  itemId: caseItemId,
                  fileName: uniqueFileName,
                  fieldType: itemIdFieldType,
                  updatePayload: reverseLinkPayload
                });
              }

              // Get absolute URL for reference
              const web = await sp.web.select('Url')();
              const webUrl = web.Url;
              const webUrlObj = new URL(webUrl);
              const absoluteUrl = `${webUrlObj.origin}${uploadedFile.ServerRelativeUrl}`;

              uploadedFiles.push({
                name: file.name,
                url: absoluteUrl,
                id: fileItemId
              });
            } catch (updateError: any) {
              console.error('[DynamicModalService] Error linking file to Case', {
                fileItemId,
                error: updateError
              });
              // File is uploaded but not linked - still add to results
              const web = await sp.web.select('Url')();
              const webUrl = web.Url;
              const webUrlObj = new URL(webUrl);
              const absoluteUrl = `${webUrlObj.origin}${uploadedFile.ServerRelativeUrl}`;
              uploadedFiles.push({
                name: file.name,
                url: absoluteUrl,
                id: fileItemId
              });
            }
          }
        } catch (uploadError: any) {
          console.error('[DynamicModalService] Error uploading file', {
            fileName: file.name,
            error: uploadError
          });
          // Continue with next file even if one fails
        }
      }

      // Update Cases list with reverse lookup relationship
      if (uploadedFiles.length > 0 && this.config.itemsList) {
        try {
          const caseAttachmentsField = this.config.caseAttachmentsLookupField || 'CaseAttachments';

          // Get current CaseAttachments lookup value from Cases list
          // Note: Only select Id for lookup fields pointing to document libraries
          // Title is not accessible via projection for document library lookups
          const caseItem = await sp.web.lists.getByTitle(this.config.itemsList)
            .items.getById(caseItemId)
            .select(`${caseAttachmentsField}/Id`)
            .expand(caseAttachmentsField)();

          // Get existing attachment IDs (after any removals have been processed)
          const existingAttachmentIds: number[] = [];
          const currentAttachments = caseItem[caseAttachmentsField];
          if (currentAttachments) {
            if (Array.isArray(currentAttachments)) {
              existingAttachmentIds.push(...currentAttachments.map((a: any) => a.Id));
            } else {
              existingAttachmentIds.push(currentAttachments.Id);
            }
          }

          // Add new attachment IDs (removals were already processed in handleFormSubmit)
          const newAttachmentIds = uploadedFiles.map(f => f.id);
          const allAttachmentIdsArray = [...existingAttachmentIds, ...newAttachmentIds];
          const allAttachmentIds = Array.from(new Set(allAttachmentIdsArray));

          console.log('[DynamicModalService] Preparing to update Cases list with attachments', {
            caseItemId,
            fieldName: caseAttachmentsField,
            attachmentIds: allAttachmentIds,
            existingCount: existingAttachmentIds.length,
            newCount: newAttachmentIds.length
          });

          // Check if CaseAttachments is a multi-lookup field and get its internal name
          let isMultiLookup = false;
          let attachmentsFieldInternalName = caseAttachmentsField;
          let fieldEntityPropertyName = caseAttachmentsField;
          let fieldSchema: any = null;
          try {
            fieldSchema = await sp.web.lists.getByTitle(this.config.itemsList)
              .fields.getByInternalNameOrTitle(caseAttachmentsField)
              .select('TypeAsString', 'InternalName', 'EntityPropertyName', 'ReadOnlyField', 'Required')();
            isMultiLookup = fieldSchema.TypeAsString === 'LookupMulti';
            attachmentsFieldInternalName = fieldSchema.InternalName || caseAttachmentsField;
            fieldEntityPropertyName = fieldSchema.EntityPropertyName || attachmentsFieldInternalName;
            console.log('[DynamicModalService] CaseAttachments field info:', {
              TypeAsString: fieldSchema.TypeAsString,
              InternalName: attachmentsFieldInternalName,
              EntityPropertyName: fieldEntityPropertyName,
              ReadOnlyField: fieldSchema.ReadOnlyField,
              Required: fieldSchema.Required,
              isMultiLookup: isMultiLookup,
              configuredName: caseAttachmentsField
            });

            if (fieldSchema.ReadOnlyField) {
              console.warn('[DynamicModalService] ⚠️ CaseAttachments field is read-only! Cannot update via API.');
            }
          } catch (fieldError: any) {
            console.warn('[DynamicModalService] Could not determine CaseAttachments field type, falling back to single-lookup-safe mode', fieldError);
            isMultiLookup = false; // Safer default to avoid breaking single-lookup lists (e.g., Jobs)
          }

          // Update Cases list item with all attachment IDs
          // For LookupMulti fields with PnPjs in this solution, pass a plain array.
          let updateSucceeded = false;

          // Convert attachment IDs to numbers (ensure they're numeric)
          const numericAttachmentIds = allAttachmentIds.map(id => Number(id));

          if (isMultiLookup) {
            const fieldNameWithId = `${attachmentsFieldInternalName}Id`;
            const pnpjsPayload = {
              [fieldNameWithId]: numericAttachmentIds
            };

            console.log('[DynamicModalService] Updating LookupMulti field with PnPjs', {
              fieldName: fieldNameWithId,
              attachmentIds: numericAttachmentIds,
              payload: pnpjsPayload
            });

            // Use PnPjs update (modern PnPjs handles LookupMulti arrays correctly)
            try {
              await sp.web.lists.getByTitle(this.config.itemsList)
                .items.getById(caseItemId)
                .update(pnpjsPayload);

              
              updateSucceeded = true;
            } catch (pnperror: any) {
              console.error('[DynamicModalService] ❌ PnPjs update failed:', {
                error: pnperror.message,
                fieldName: fieldNameWithId,
                attachmentIds: numericAttachmentIds
              });
              // Don't set updateSucceeded = true - the update failed
            }
          } else {
            // Single lookup field — always store the newest uploaded file ID.
            // numericAttachmentIds = [...existingIds, ...newIds]; using [0] on edit would
            // keep the OLD file ID. Use the last new attachment ID instead.
            const fieldNameWithId = `${attachmentsFieldInternalName}Id`;
            const updatePayload: any = {};
            const numericNewIds = newAttachmentIds.map(id => Number(id)).filter(id => Number.isFinite(id) && id > 0);
            const singleId = numericNewIds.length > 0 ? numericNewIds[numericNewIds.length - 1] : (numericAttachmentIds.length > 0 ? numericAttachmentIds[0] : null);
            updatePayload[fieldNameWithId] = singleId;

            

            try {
              await sp.web.lists.getByTitle(this.config.itemsList)
                .items.getById(caseItemId)
                .update(updatePayload);
              
              updateSucceeded = true;
            } catch (updateError: any) {
              console.error('[DynamicModalService] Error updating single lookup field:', updateError);
            }
          }

          // Verify the update succeeded (with a small delay to allow SharePoint to process)
          if (updateSucceeded) {
            try {
              // Wait a bit for SharePoint to process the update
              await new Promise(resolve => setTimeout(resolve, 500));

              // Query the raw field value (CaseAttachmentsId) to verify
              const fieldNameWithId = `${attachmentsFieldInternalName}Id`;
              const verifyItem = await sp.web.lists.getByTitle(this.config.itemsList)
                .items.getById(caseItemId)
                .select(fieldNameWithId, `${attachmentsFieldInternalName}/Id`)
                .expand(attachmentsFieldInternalName)();

              // Check both the raw ID field and the expanded lookup
              const rawIds = verifyItem[fieldNameWithId];
              const verifyAttachments = verifyItem[attachmentsFieldInternalName];
              const verifyCount = Array.isArray(verifyAttachments) ? verifyAttachments.length : (verifyAttachments ? 1 : 0);

              console.log('[DynamicModalService] Verification results:', {
                rawFieldValue: rawIds,
                expandedCount: verifyCount,
                expectedIds: numericAttachmentIds
              });

              if (verifyCount > 0 || (Array.isArray(rawIds) && rawIds.length > 0)) {
                
              } else {
                console.warn('[DynamicModalService] ⚠️ Update reported success but verification shows 0 attachments');
                console.warn('[DynamicModalService] Raw field value:', rawIds);
                // Don't mark as failed - the update might still be processing
              }
            } catch (verifyError: any) {
              console.warn('[DynamicModalService] Could not verify update:', verifyError.message);
            }
          } else {
            console.error('[DynamicModalService] ❌ All update methods failed - CaseAttachments field not updated');
            console.warn('[DynamicModalService] Files are uploaded and linked via CaseId, but reverse lookup failed');
          }


          // Only log success if the update actually succeeded
          if (updateSucceeded) {
            console.log('[DynamicModalService] ✅ Updated Cases list with attachment references', {
              caseItemId,
              attachmentIds: allAttachmentIds,
              fieldName: caseAttachmentsField
            });
          } else {
            console.warn('[DynamicModalService] ⚠️ Failed to update Cases list with attachment references', {
              caseItemId,
              attachmentIds: allAttachmentIds,
              fieldName: caseAttachmentsField
            });
          }
        } catch (updateError: any) {
          console.error('[DynamicModalService] Error updating Cases list with attachments', updateError);
          // Don't fail the upload if this update fails
        }
      }

      
      console.log('[DynamicModalService] Upload summary', {
        totalFiles: files.length,
        successfullyUploaded: uploadedFiles.length,
        failed: files.length - uploadedFiles.length,
        uploadedFileIds: uploadedFiles.map(f => f.id),
        uploadedFileNames: uploadedFiles.map(f => f.name)
      });

      // ✅ Create history log entry for DocumentUploaded status (works for both Cases and Jobs)
      if (uploadedFiles.length > 0) {
        try {
          // Determine which history list to use based on the main list
          const isJobsList = this.config.itemsList === 'Vacancies' || this.config.itemsList === 'Jobs';
          const historyListName = isJobsList ? 'Jobs Logs' : 'Case Logs';
          const itemIdFieldName = isJobsList ? 'JobID' : 'CaseID';
          const itemIdFieldTitle = isJobsList ? 'Job ID' : 'Case ID';
          const attachmentsFieldName = isJobsList ? 'JobAttachments' : 'CaseAttachments';
          const itemType = isJobsList ? 'Job' : 'Case';

          // Get attachment IDs from uploaded files (these are the document library item IDs)
          const attachmentIds = uploadedFiles.map(f => f.id);

          // Get current user
          const currentUser = await sp.web.currentUser();
          // Prioritize display name (Title) over email, matching other places in the codebase
          const userName = currentUser.Title || currentUser.Email || currentUser.LoginName || 'Unknown';

          // Get field internal names from history list
          const historyFields = await sp.web.lists.getByTitle(historyListName)
            .fields.select('InternalName', 'Title', 'TypeAsString')();

          const fieldMap: Record<string, string> = {};
          let hasAttachmentsField = false;
          let attachmentsFieldType = 'LookupMulti';
          historyFields.forEach((field: any) => {
            fieldMap[field.Title] = field.InternalName;
            if (field.Title === itemIdFieldTitle) {
              fieldMap[itemIdFieldName] = field.InternalName;
            }
            if (field.Title === 'Updated By') {
              fieldMap['UpdatedBy'] = field.InternalName;
            }
            if (field.Title === attachmentsFieldName || field.Title === `${itemType} Attachments`) {
              fieldMap[attachmentsFieldName] = field.InternalName;
              hasAttachmentsField = true;
              attachmentsFieldType = field.TypeAsString || 'LookupMulti';
            }
          });

          const logRecord: any = {};
          logRecord[fieldMap['Title'] || 'Title'] = `${itemType} ${caseItemId} - Document Uploaded`;
          logRecord[fieldMap[itemIdFieldName] || fieldMap[itemIdFieldTitle] || itemIdFieldName] = String(caseItemId);
          logRecord[fieldMap['ChangedField'] || 'ChangedField'] = 'Document Uploaded';
          logRecord[fieldMap['ChangedValue'] || 'ChangedValue'] = uploadedFiles.map(f => f.name).join(', ');
          logRecord[fieldMap['Status'] || 'Status'] = 'DocumentUploaded';
          logRecord[fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy'] = userName;
          logRecord[fieldMap['Logs'] || 'Logs'] = JSON.stringify({
            uploadedFiles: uploadedFiles,
            timestamp: new Date().toISOString()
          });

          // Set attachments lookup field - points directly to document library
          // Only add if the field exists in the history list
          if (hasAttachmentsField) {
            const attachmentsField = fieldMap[attachmentsFieldName] || attachmentsFieldName;
            const attachmentsFieldId = `${attachmentsField}Id`;

            // Check if it's a multi-lookup or single lookup
            const isMultiLookup = attachmentsFieldType === 'LookupMulti';

            if (isMultiLookup) {
              // Multi-lookup: pass array
              logRecord[attachmentsFieldId] = attachmentIds;
            } else {
              // Single lookup: pass first ID only
              logRecord[attachmentsFieldId] = attachmentIds.length > 0 ? attachmentIds[0] : null;
            }

            console.log(`[DynamicModalService] Adding ${attachmentsFieldName} field to log record`, {
              fieldName: attachmentsFieldId,
              fieldType: attachmentsFieldType,
              isMultiLookup,
              value: logRecord[attachmentsFieldId]
            });
          } else {
            console.warn(`[DynamicModalService] ⚠️ ${attachmentsFieldName} field not found in ${historyListName}, skipping attachment field in log`);
          }

          await sp.web.lists.getByTitle(historyListName).items.add(logRecord);
          console.log(`[DynamicModalService] ✅ Created ${historyListName} entry for DocumentUploaded`, {
            itemId: caseItemId,
            attachmentIds,
            fileNames: uploadedFiles.map(f => f.name),
            hasAttachmentsField
          });
        } catch (logError: any) {
          console.error('[DynamicModalService] Error creating history log entry for DocumentUploaded:', logError);
          // Don't fail the upload if log entry creation fails
        }
      }

    } catch (err: any) {
      console.error('[DynamicModalService] ========== FILE UPLOAD ERROR ==========');
      console.error('[DynamicModalService] Error uploading files to document library:', err);
      console.error('[DynamicModalService] Error details:', {
        message: err?.message,
        stack: err?.stack,
        documentLibraryName,
        caseItemId,
        fieldName
      });
      // Don't throw - allow the item creation/update to succeed even if file upload fails
    }
  }

  /**
   * Read file as ArrayBuffer for upload
   */
  private readFileAsArrayBuffer(file: File): Promise<ArrayBuffer> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as ArrayBuffer);
      reader.onerror = reject;
      reader.readAsArrayBuffer(file);
    });
  }

  /**
   * Fetch choice field options from SharePoint
   */
  private async fetchChoiceFields(listName: string): Promise<Map<string, string[]>> {
    const choiceFields = new Map<string, string[]>();

    if (!this.config.context || !listName) {
      
      return choiceFields;
    }

    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);

      // Get all fields that are not hidden and not read-only
      const fields = this.isVacancyPerformanceScope(listName)
        ? (await this.getVacancyFields(sp, listName)).filter(field => !field.Hidden && !field.ReadOnlyField)
        : await sp.web.lists.getByTitle(listName).fields
          .filter("Hidden eq false and ReadOnlyField eq false")
          .select("InternalName", "TypeAsString", "Choices")();

      fields.forEach((field: any) => {
        if (field.TypeAsString && field.TypeAsString.includes('Choice')) {
          if (field.Choices && Array.isArray(field.Choices) && field.Choices.length > 0) {
            choiceFields.set(field.InternalName, field.Choices);
            
          }
        }
      });

      
    } catch (err: any) {
      console.warn('[DynamicModalService] Could not fetch choice fields:', err);
    }

    return choiceFields;
  }

  /**
   * Inject choice options into select elements in template
   */
  private injectChoiceOptions(template: string, choiceFields: Map<string, string[]>): string {
    let processed = template;

    choiceFields.forEach((choices, fieldName) => {
      const escapedFieldName = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const selectPattern = new RegExp(
        `(<select[^>]*(?:name|id)=["']${escapedFieldName}["'][^>]*>)([\\s\\S]*?)(</select>)`,
        'i'
      );

      const match = processed.match(selectPattern);
      if (match) {
        const [fullMatch, openTag, currentContent, closeTag] = match;

        // Check if options already exist (count > 1, accounting for placeholder)
        const optionCount = (currentContent.match(/<option/gi) || []).length;
        if (optionCount > 1) {
          
          return; // Skip this field - options already exist
        }

        // Keep first option if it's a placeholder (empty value)
        const firstOptionMatch = currentContent.match(/<option[^>]*value=["']?["']?[^>]*>.*?<\/option>/i);
        let placeholder = '';
        if (firstOptionMatch) {
          const firstOpt = firstOptionMatch[0];
          // Check if it's a placeholder (empty value or "All" or similar)
          if (firstOpt.includes('value=""') || firstOpt.includes("value=''") ||
            firstOpt.includes('value=') === false ||
            firstOpt.match(/value=["']([^"']*)["']/i)?.[1] === '') {
            placeholder = firstOpt + '\n';
          }
        }

        // Build options HTML - escape values and text to prevent XSS
        const escapeHtml = (str: string): string => {
          return str
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
        };

        const optionsHtml = choices.map(choice => {
          const escapedChoice = escapeHtml(choice);
          return `    <option value="${escapedChoice}">${escapedChoice}</option>`;
        }).join('\n');

        // Replace select content
        const newSelectContent = `${openTag}\n${placeholder}${optionsHtml}\n${closeTag}`;
        processed = processed.replace(fullMatch, newSelectContent);

        
      } else {
        const hiddenInputPattern = new RegExp(
          `<input(?=[^>]*(?:name|id)=["']${escapedFieldName}["'])(?=[^>]*type=["']hidden["'])[^>]*>`,
          'i'
        );
        if (!hiddenInputPattern.test(processed)) {
          
        }
      }
    });

    return processed;
  }

  /**
   * Populate choice fields dynamically by fetching options from SharePoint
   * NOTE: This method is now mainly used as a fallback. Options should be injected
   * into the template before rendering using injectChoiceOptions.
   */
  private async populateChoiceFields(modalContainer: HTMLElement, listName: string, itemData?: any): Promise<void> {
    if (!this.config.context || !listName) return;

    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);

      const fields = this.isVacancyPerformanceScope(listName) ? await this.getVacancyFields(sp, listName) : undefined;
      const selectElements = modalContainer.querySelectorAll('select');

      for (const select of Array.from(selectElements)) {
        const fieldNameRaw = select.name || select.id;
        if (!fieldNameRaw) continue;

        // Support form bindings like "Evaluation-readonly" / "Field-nosubmit"
        const binding = this.parseFieldBinding(fieldNameRaw);
        const fieldName = binding.fieldName;

        // Get existing value for comparison
        let selectedValue = itemData ? (itemData[fieldName] ?? itemData[fieldNameRaw]) : null;
        if ((selectedValue === undefined || selectedValue === null) && itemData) {
          const keys = Object.keys(itemData || {});
          const match = keys.find(k => k.toLowerCase() === String(fieldName).toLowerCase());
          if (match) selectedValue = (itemData as any)[match];
        }

        // --- FIX 1: HANDLE 'GROUP' CHECKBOX SELECTION ---
        if (fieldName === 'Group') {
          const wrapper = modalContainer.querySelector('[data-checkbox-group="Group"]') as HTMLElement;
          if (wrapper && wrapper.childElementCount === 0 && select.options.length > 1) {
            wrapper.innerHTML = '';
            Array.from(select.options)
              .filter((opt) => !!opt.value)
              .forEach((opt) => {
                const idStr = String(opt.value);
                const container = document.createElement('div');
                container.className = 'form-check';

                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.className = 'form-check-input';
                cb.name = 'Group';
                cb.value = idStr;
                cb.id = `Group_${idStr}`;

                // ✅ NEW: Actually check the checkbox if it matches itemData
                if (selectedValue === idStr || (Array.isArray(selectedValue) && selectedValue.indexOf(idStr) !== -1)) {
                  cb.checked = true;
                }

                const label = document.createElement('label');
                label.className = 'form-check-label';
                label.htmlFor = cb.id;
                label.textContent = opt.textContent || idStr;

                container.appendChild(cb);
                container.appendChild(label);
                wrapper.appendChild(container);
              });
          }
        }

        if (select.options.length > 1) {
          // NOTE: If options already exist, you might still want to 
          // loop through them and set .selected = true here!
          continue;
        }

        try {
          const field = fields ? this.findFormField(fields, fieldName) : await sp.web.lists.getByTitle(listName)
            .fields.getByInternalNameOrTitle(fieldName)
            .select('TypeAsString', 'Choices', 'InternalName')();

          if (field?.TypeAsString && field.TypeAsString.includes('Choice')) {
            const choiceField = field as any;
            if (choiceField.Choices && Array.isArray(choiceField.Choices)) {

              select.innerHTML = '';

              choiceField.Choices.forEach((choice: string) => {
                const option = document.createElement('option');
                option.value = choice;
                option.textContent = choice;

                // ✅ APPLY SELECTION
                if (selectedValue === choice || (Array.isArray(selectedValue) && selectedValue.indexOf(choice) !== -1)) {
                  option.selected = true;
                }

                select.appendChild(option);
              });

              // --- FIX 2: CONVERT TO CHECKBOXES IF MULTI-CHOICE ---
              // If the SharePoint field type is Multi-Choice, convert it
              if (field.TypeAsString === 'MultiChoice' || select.multiple) {
                this.convertMultiSelectsToCheckboxes(select);
              }

              // --- NEW: CONVERT TO RADIO BUTTONS IF DATA-RENDER="RADIO" OR CLASS "RENDER-RADIO" ---
              if (select.dataset.render === 'radio' || select.classList.contains('render-radio')) {
                this.convertSelectToRadioButtons(select);
              }

              if (binding.readonly) {
                select.setAttribute('data-binding-readonly', 'true');
              }
            }
          }
        } catch (fieldError: any) {
          console.error(`Error populating field ${fieldName}:`, fieldError);
        }
      }
    } catch (error) {
      console.error("Error populating lookup fields:", error);
    }
  }

  private async fetchLookupFields(listName: string): Promise<Map<string, Array<{ Id: number; Title: string }>>> {
    const lookupFields = new Map<string, Array<{ Id: number; Title: string }>>();
    if (this.isVacancyPerformanceScope(listName)) return lookupFields;

    if (!this.config.context || !listName) {
      
      return lookupFields;
    }

    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);
      let targetSp: SPFI = sp; // Initialize targetSp here so it's accessible throughout

      const normalizeGuid = (value: string): string => {
        const trimmed = String(value || '').trim();
        return trimmed.replace(/[{}]/g, '').toLowerCase();
      };

      const isGuid = (value: string): boolean => {
        const v = normalizeGuid(value);
        return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(v);
      };

      const resolveWebUrlById = async (webId: string): Promise<string | null> => {
        try {
          const normalized = normalizeGuid(webId);
          if (!this.config.context?.spHttpClient || !this.config.context?.pageContext?.site?.absoluteUrl) return null;

          const requestUrl = `${this.config.context.pageContext.site.absoluteUrl}/_api/site/openWebById('${normalized}')?$select=Url`;
          // Some tenants reject GET here (405). Some also reject nometadata (406).
          try {
            const resPost = await this.config.context.spHttpClient.post(
              requestUrl,
              SPHttpClient.configurations.v1,
              {
                headers: {
                  'accept': 'application/json;odata=verbose',
                  'content-type': 'application/json;odata=verbose'
                },
                body: ''
              }
            );
            if (resPost.ok) {
              const json: any = await resPost.json();
              const resolvedUrl = json?.d?.Url || json?.Url || null;
              return resolvedUrl;
            }

            // If POST is explicitly rejected, don't spam GET which may be blocked too
            if (resPost.status === 405 || resPost.status === 406) {
              return null;
            }
          } catch {
            // fallback to GET below
          }

          const resGet = await this.config.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1);
          if (!resGet.ok) return null;
          const json: any = await resGet.json();
          const resolvedUrl = json?.d?.Url || json?.Url || null;
          return resolvedUrl;
        } catch {
          return null;
        }
      };

      // Helper to check if a list has a 'Show' or 'IsActive' field and return the field name
      const getShowFieldName = async (list: any): Promise<string | null> => {
        try {
          // Try to get Show field
          await list.fields
            .getByInternalNameOrTitle("Show")
            .select("InternalName")();
          return "Show";
        } catch {
          // Try to get IsActive field
          try {
            await list.fields
              .getByInternalNameOrTitle("IsActive")
              .select("InternalName")();
            return "IsActive";
          } catch {
            return null;
          }
        }
      };

      // Get all lookup fields
      const fields = await sp.web.lists.getByTitle(listName)
        .fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName", "TypeAsString", "FieldTypeKind", "LookupListId", "LookupList", "LookupWebId")();

      const processLookupField = async (field: any): Promise<void> => {
        let fieldTargetSp = targetSp;
        const lookupField = field as any;

        // Check if it's a lookup field
        const isLookup = (lookupField.FieldTypeKind === 6) ||
          (lookupField.TypeAsString === 'Lookup' || lookupField.TypeAsString === 'LookupMulti');

        if (isLookup && lookupField.InternalName) {
          try {
            // Get the lookup list name
            let lookupListName = lookupField.LookupList;

            // If LookupList is a GUID, we need to get the list by ID
            let lookupItems: Array<{ Id: number; Title: string }> = [];

            if (lookupListName) {
              try {
                // targetSp is already initialized at top of function, just update it here if needed
                if (lookupField.LookupWebId && isGuid(String(lookupField.LookupWebId))) {
                  const webUrl = await resolveWebUrlById(String(lookupField.LookupWebId));
                  if (webUrl) {
                    fieldTargetSp = spfi(webUrl).using(SPFx(this.config.context));
                    targetSp = fieldTargetSp;
                  }
                }

                if (isGuid(lookupListName)) {
                  const lookupListByGuid = fieldTargetSp.web.lists.getById(normalizeGuid(lookupListName));
                  lookupItems = await lookupListByGuid.items
                    .select("Id", "Title")
                    .orderBy("Title", true)();

                  
                } else {
                  // Try to get items from the lookup list by title
                  const lookupList = fieldTargetSp.web.lists.getByTitle(lookupListName);
                  lookupItems = await lookupList.items
                    .select("Id", "Title")
                    .orderBy("Title", true)();

                  
                }
                // ✅ NEW: Apply Department Filtering for Announcements
                const isAnnouncement = this.config.isAnnouncementForm === "true";
                const isDeptField = lookupField.InternalName === "Departments" || lookupField.InternalName === "DepartmentsId";

                if (isAnnouncement && isDeptField) {
                  const isAdmin = await this.isUserAdmin();
                  if (!isAdmin) {
                    const userDepts = await this.getUserDepartments();

                    // DEBUG LOGS - Check these in your browser console
                    

                    if (userDepts && userDepts.length > 0) {
                      const allowedIds = userDepts.map(d => Number(d.Id));
                      

                      // const beforeCount = lookupItems.length;
                      lookupItems = lookupItems.filter(item => {
                        const itemId = Number(item.Id);
                        const isMatch = allowedIds.indexOf(itemId) !== -1;
                        return isMatch;
                      });
                      
                    } else {
                      console.warn("No departments found for user, clearing list");
                      lookupItems = [];
                    }
                  }
                }
              } catch (listError: any) {
                // If list name doesn't work, try by ID
                if (lookupField.LookupListId) {
                  try {
                    const lookupListById = sp.web.lists.getById(lookupField.LookupListId);
                    lookupItems = await lookupListById.items
                      .select("Id", "Title")
                      .orderBy("Title", true)();

                    
                  } catch (idError: any) {
                    console.warn(`[DynamicModalService] Could not fetch lookup items for field ${lookupField.InternalName}:`, idError);
                  }
                }
              }

              if (lookupItems.length > 0) {
                //  const targetSp = spfi(webUrl).using(SPFx(this.config.context));
                
                // Check if the lookup list has a 'Show' or 'IsActive' field and filter items accordingly
                const lookupMetadata = await (async (): Promise<any[]> => {
                  try {
                    return await fieldTargetSp.web.lists.getById(lookupListName).fields.select("InternalName", "Title")();
                  } catch { return []; }
                })();
                const listHasShowFieldResult = lookupMetadata.some((f: any) => f.InternalName === "Show" || f.Title === "Show" || f.InternalName === "IsActive" || f.Title === "IsActive");
                if (listHasShowFieldResult) {
                  // Get the actual field name that exists in the list
                  const showFieldName = await getShowFieldName(fieldTargetSp.web.lists.getById(lookupListName));
                  if (showFieldName) {
                    lookupItems = lookupItems.filter((item: any) => {
                      const showValue = item[showFieldName];
                      return showValue === true || showValue === 1 || showValue === 'true' || showValue === '1';
                    });
                    
                  }
                }
                lookupFields.set(lookupField.InternalName, lookupItems);
              }
            }
          } catch (fieldError: any) {
            console.warn(`[DynamicModalService] Error processing lookup field ${lookupField.InternalName}:`, fieldError);
          }
        }
      };
      for (const field of fields) await processLookupField(field);

    } catch (err: any) {
      console.warn('[DynamicModalService] Could not fetch lookup fields:', err);
    }

    return lookupFields;
  }

  /**
   * Inject lookup options into select elements in template
   */
  private injectLookupOptions(template: string, lookupFields: Map<string, Array<{ Id: number; Title: string }>>): string {
    let processed = template;

    lookupFields.forEach((items, fieldName) => {
      const escapedFieldName = fieldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const selectPattern = new RegExp(
        `(<select[^>]*(?:name|id)=["']${escapedFieldName}["'][^>]*>)([\\s\\S]*?)(</select>)`,
        'i'
      );

      const match = processed.match(selectPattern);
      if (match) {
        const [fullMatch, openTag, currentContent, closeTag] = match;

        // Check if options already exist (count > 1, accounting for placeholder)
        const optionCount = (currentContent.match(/<option/gi) || []).length;
        if (optionCount > 1) {
          
          return; // Skip this field - options already exist
        }

        // Keep first option if it's a placeholder (empty value)
        const firstOptionMatch = currentContent.match(/<option[^>]*value=["']?["']?[^>]*>.*?<\/option>/i);
        let placeholder = '';
        if (firstOptionMatch) {
          const firstOpt = firstOptionMatch[0];
          if (firstOpt.includes('value=""') || firstOpt.includes("value=''") ||
            firstOpt.includes('value=') === false ||
            firstOpt.match(/value=["']([^"']*)["']/i)?.[1] === '') {
            placeholder = firstOpt + '\n';
          }
        }

        // Build options HTML - escape values and text to prevent XSS
        const escapeHtml = (str: string): string => {
          return String(str)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
        };

        const optionsHtml = items.map(item => {
          const escapedTitle = escapeHtml(item.Title);
          const escapedId = escapeHtml(String(item.Id));
          return `    <option value="${escapedId}">${escapedTitle}</option>`;
        }).join('\n');

        // Replace select content
        const newSelectContent = `${openTag}\n${placeholder}${optionsHtml}\n${closeTag}`;
        processed = processed.replace(fullMatch, newSelectContent);

        
      } else {
        
      }
    });

    return processed;
  }
  /**
   * Dynamically converts any multi-select dropdown in the container into a checkbox list.
   */
  private convertMultiSelectsToCheckboxes(select: HTMLSelectElement): void {
    const fieldName = select.getAttribute('name') || select.id;
    const isRequired = select.hasAttribute('required');

    // Create the container
    const checkboxGroup = document.createElement('div');
    checkboxGroup.className = 'dynamic-checkbox-list-container mb-3';
    checkboxGroup.style.cssText = "max-height:200px; overflow-y:auto; border:1px solid #ced4da; padding:10px;";
    checkboxGroup.setAttribute('data-checkbox-group', fieldName);

    // Loop through the options we just added to the select
    Array.from(select.options).forEach((opt) => {
      if (!opt.value) return;

      const wrapper = document.createElement('div');
      wrapper.className = 'form-check';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.className = 'form-check-input';
      cb.name = fieldName;
      cb.value = opt.value;
      cb.id = `cb_${fieldName}_${opt.value}`;
      cb.checked = opt.selected;

      // We no longer mark individual checkboxes as "required" because the
      // browser will then focus the first one and show its default tooltip.
      // Instead we handle validation manually (see validateGroupField).
      // Still maintain custom validity updates on change below.

      // Sync checkbox back to the hidden select
      cb.addEventListener('change', () => {
        opt.selected = cb.checked;
        select.dispatchEvent(new Event('change', { bubbles: true }));

        // Update custom validity on all checkboxes in group when requirement exists
        if (isRequired) {
          const anyChecked = Array.from(select.options).some(o => o.selected);
          const allCheckboxes = checkboxGroup.querySelectorAll<HTMLInputElement>('input[type=checkbox]');
          allCheckboxes.forEach(chk => {
            chk.setCustomValidity(anyChecked ? '' : 'Please select at least one option');
          });

          if (anyChecked) {
            this.clearGroupCheckboxError(cb);
          }
        }
      });

      const lbl = document.createElement('label');
      lbl.className = 'form-check-label ms-2';
      lbl.htmlFor = cb.id;
      lbl.textContent = opt.text;

      wrapper.appendChild(cb);
      wrapper.appendChild(lbl);
      checkboxGroup.appendChild(wrapper);
    });

    // Remove required from hidden select (we'll validate via checkboxes manually)
    select.removeAttribute('required');
    select.style.display = 'none';
    select.parentElement!.insertBefore(checkboxGroup, select);

    // if this field was required, initialise custom validity based on current state
    if (isRequired) {
      const anyChecked = Array.from(select.options).some(o => o.selected);
      const allCheckboxes = checkboxGroup.querySelectorAll<HTMLInputElement>('input[type=checkbox]');
      allCheckboxes.forEach(chk => {
        chk.setCustomValidity(anyChecked ? '' : 'Please select at least one option');
      });
    }
  }
  /**
   * Populate lookup fields dynamically by fetching options from SharePoint
   */
  private async populateLookupFields(modalContainer: HTMLElement, listName: string, itemData?: any, forceRefresh: boolean = false): Promise<void> {
    const useVacancyCache = this.isVacancyPerformanceScope(listName);

    if (!this.config.context || !listName) {
      console.warn("!!! Function exited early: Missing context or listName");
      return;
    }
    try {
      const { getSP } = await import("../pnpjsConfig");
      const sp: SPFI = getSP(this.config.context, this.config.siteRoot);

      const normalizeGuid = (value: string): string => {
        const trimmed = String(value || '').trim();
        return trimmed.replace(/[{}]/g, '').toLowerCase();
      };

      const isGuid = (value: string): boolean => {
        const v = normalizeGuid(value);
        return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(v);
      };

      const context = this.config.context;
      const siteUrl = context.pageContext.site.absoluteUrl;
      const sourceUrl = siteUrl + (this.config.siteRoot?.trim() ? this.config.siteRoot : '');
      const fields = useVacancyCache && !forceRefresh ? await this.getVacancyFields(sp, listName) : undefined;
      const resolveWebUrlById = async (webId: string): Promise<string | null> => {
        try {
          const normalized = normalizeGuid(webId);
          if (!this.config.context?.spHttpClient || !this.config.context?.pageContext?.site?.absoluteUrl) return null;

          const requestUrl = `${this.config.context.pageContext.site.absoluteUrl}/_api/site/openWebById('${normalized}')?$select=Url`;
          // Some tenants reject GET here (405). Some also reject nometadata (406).
          try {
            const resPost = await this.config.context.spHttpClient.post(
              requestUrl,
              SPHttpClient.configurations.v1,
              {
                headers: {
                  'accept': 'application/json;odata=verbose',
                  'content-type': 'application/json;odata=verbose'
                },
                body: ''
              }
            );
            if (resPost.ok) {
              const json: any = await resPost.json();
              const resolvedUrl = json?.d?.Url || json?.Url || (json?.d?.OpenWebById?.Url || json?.d?.openWebById?.Url || json?.OpenWebById?.Url || json?.openWebById?.Url) || null;
              return resolvedUrl;
            }

            // If POST is explicitly rejected, don't spam GET which may be blocked too
            if (resPost.status === 405 || resPost.status === 406) {
              return null;
            }
          } catch {
            // fallback to GET below
          }

          const resGet = await this.config.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1);
          if (!resGet.ok) return null;
          const json: any = await resGet.json();
          const resolvedUrl = json?.d?.Url || json?.Url || (json?.d?.OpenWebById?.Url || json?.d?.openWebById?.Url || json?.OpenWebById?.Url || json?.openWebById?.Url) || null;
          return resolvedUrl;
        } catch {
          return null;
        }
      };

      const getWebUrlById = async (webId: string): Promise<string | null> => {
        const id = normalizeGuid(webId);
        if (useVacancyCache && id === normalizeGuid(context.pageContext.web.id.toString())) {
          return context.pageContext.web.absoluteUrl;
        }
        if (!useVacancyCache) return resolveWebUrlById(id);
        const key = siteUrl.toLowerCase() + '::' + id;
        return this.cacheRequest(this.lookupWebUrls, key, async () => {
          const url = await resolveWebUrlById(id);
          if (!url) throw new Error('Could not resolve lookup web ' + id);
          return url;
        }).catch(() => null);
      };

      // Helper to check if a list has a 'Show' or 'IsActive' field and return the field name
      const getShowFieldName = async (list: any, lookupMetadata?: any[]): Promise<string | null> => {
        try {
          const fieldNamesToCheck = ['Show', 'IsActive', 'isActive', 'Is_x0020_Active', 'Status', 'IsVisible', 'Active'];
          const fields = lookupMetadata ?? await list.fields.select('InternalName', 'Title')();

          for (const fieldName of fieldNamesToCheck) {
            const found = fields.find((f: any) =>
              f.InternalName.toLowerCase() === fieldName.toLowerCase() ||
              f.Title.toLowerCase() === fieldName.toLowerCase()
            );
            if (found) {
              
              return found.InternalName;
            }
          }
          return null;
        } catch (error) {
          console.warn('[DynamicModalService] Error checking for show field:', error);
          return null;
        }
      };

      // Find all select elements in the form
      const selectElements = modalContainer.querySelectorAll('select');

      const populateSelect = async (select: HTMLSelectElement): Promise<void> => {
        const fieldNameRaw = select.name || select.id;
        if (!fieldNameRaw) return;

        // Support form bindings like "Evaluation-readonly" / "Field-nosubmit"
        const binding = this.parseFieldBinding(fieldNameRaw);
        const fieldName = binding.fieldName;

        // ✅ NEW: Normalize the existing data from SharePoint (handles FieldName or FieldNameId)
        // --- 1. ROBUST DATA LOOKUP ---
        // Look for: 'FieldName', 'FieldNameId', or 'FieldNameID'
        // --- 1. IMPROVED DATA LOOKUP ---
        let rawLookupValue = itemData ? (
          itemData[fieldName] ??
          itemData[fieldName + 'Id'] ??
          itemData[fieldName + 'ID'] ??
          itemData[fieldNameRaw] ??
          itemData[fieldNameRaw + 'Id'] ??
          itemData[fieldNameRaw + 'ID']
        ) : null;

        // If the select itself is named "DepartmentsId", also check "Departments"
        if (!rawLookupValue && fieldName.endsWith('Id') && itemData) {
          rawLookupValue = itemData[fieldName.slice(0, -2)];
        }

        let selectedIds: number[] = [];
        if (Array.isArray(rawLookupValue)) {
          // SharePoint Multi-Lookup can be [1, 2] or [{Id: 1}, {Id: 2}]
          selectedIds = rawLookupValue.map(v => typeof v === 'object' ? Number(v.Id || v.ID) : Number(v));
        } else if (rawLookupValue) {
          // Single Lookup can be 5 or {Id: 5}
          selectedIds = [typeof rawLookupValue === 'object' ? Number(rawLookupValue.Id || rawLookupValue.ID) : Number(rawLookupValue)];
        }

        

        // --- 2. HANDLE EXISTING OPTIONS (Templates) ---
        // If forceRefresh is true, we rebuild options even if they already exist.
        // Also rebuild when Arabic is enabled so we can swap option labels to Arabic.
        const shouldRebuildOptions = forceRefresh || this.getEffectiveArabicFlag();

        // =====================================================================
        // FAST PATH: bilingual cache hit — language toggle, zero network calls
        // =====================================================================
        const cacheKeyFP = `${listName}::${fieldName}`;
        const cachedFP = this._lookupBilingualCache.get(cacheKeyFP);
        if (forceRefresh && cachedFP) {
          const isArabicMode = this.getEffectiveArabicFlag();
          const displayFieldName = isArabicMode ? cachedFP.arabicField : 'Title';

          // Persist English placeholder before first overwrite
          const rawPhText = (select.options.length > 0 && select.options[0].value === '')
            ? (select.options[0].textContent || '').trim() : '';
          if (!select.getAttribute('data-placeholder-en') && rawPhText) {
            select.setAttribute('data-placeholder-en', rawPhText);
          }
          const enPlaceholder = select.getAttribute('data-placeholder-en') || rawPhText || ('Select ' + fieldName + '...');
          const arPlaceholderFP = select.getAttribute('data-placeholder-ar') || '\u0627\u062e\u062a\u0631...';
          const placeholderText = isArabicMode ? arPlaceholderFP : enPlaceholder;

          select.innerHTML = '';
          if (!select.multiple) {
            const ph = document.createElement('option');
            ph.value = '';
            ph.textContent = placeholderText;
            ph.disabled = true;
            ph.hidden = true;
            if (selectedIds.length === 0) ph.selected = true;
            select.appendChild(ph);
          }

          let fpFoundValue = '';
          let fpSelectedTitle = '';
          const fpSelectedTitles: string[] = [];

          cachedFP.items.forEach((lookupItem: any) => {
            const option = document.createElement('option');
            option.value = String(lookupItem.Id);
            const displayText = String(
              displayFieldName && lookupItem[displayFieldName] !== undefined && lookupItem[displayFieldName] !== null
                ? lookupItem[displayFieldName]
                : lookupItem.Title
            ) || '';
            option.textContent = displayText;
            if (selectedIds.indexOf(Number(lookupItem.Id)) !== -1) {
              option.selected = true;
              fpSelectedTitles.push(displayText);
              if (!select.multiple) { fpFoundValue = String(lookupItem.Id); fpSelectedTitle = displayText; }
            }
            select.appendChild(option);
          });

          if (!select.multiple && fpFoundValue !== '') select.value = fpFoundValue;

          // Sync custom-dropdown UI if it already exists
          const fpDd = select.nextElementSibling as HTMLElement | null;
          if (fpDd && fpDd.classList.contains('custom-dropdown')) {
            const fpSpan = fpDd.querySelector('.custom-dropdown__value') as HTMLElement | null;
            if (fpSpan) {
              const fpText = select.multiple ? fpSelectedTitles.join(', ') : fpSelectedTitle;
              fpSpan.textContent = fpText || placeholderText;
              if (fpText) fpSpan.classList.remove('custom-dropdown__value--placeholder');
              else fpSpan.classList.add('custom-dropdown__value--placeholder');
            }
          }

          if (binding.readonly) select.setAttribute('data-binding-readonly', 'true');
          if (select.multiple) this.convertMultiSelectsToCheckboxes(select);
          if (!select.multiple && (select.getAttribute('data-render') === 'radio' || select.classList.contains('render-radio'))) {
            this.convertSingleSelectToRadios(select);
          }
          return; // skip ALL network calls for this field
        }
        // =====================================================================
        // On language toggle, skip any field not already in the bilingual cache.
        // Choice fields, plain-text fields, etc. have no Arabic counterpart to swap in
        // so there is nothing to do — and skipping them keeps all DOM updates synchronous.
        if (forceRefresh && !cachedFP) {
          return;
        }

        // Only take the early-exit (skip network path) when the bilingual cache is already warm.
        // If the cache is empty — e.g. because injectLookupOptions pre-filled the options before
        // populateLookupFields had a chance to run — we must fall through so we fetch Arabic data
        // and populate _lookupBilingualCache, otherwise the Arabic toggle will silently skip this field.
        if (!useVacancyCache && !shouldRebuildOptions && select.options.length > 1 && this._lookupBilingualCache.has(`${listName}::${fieldName}`)) {
          let selectedTitles: string[] = [];
          let lastFoundValue: string = "";

          Array.from(select.options).forEach(opt => {
            if (selectedIds.indexOf(Number(opt.value)) !== -1) {
              opt.selected = true;
              lastFoundValue = opt.value;
              selectedTitles.push(opt.textContent || "");
            }
          });

          // --- NEW: Sync the Custom UI for Template-based selects ---
          const customDropdown = select.nextElementSibling;
          if (customDropdown && customDropdown.classList.contains('custom-dropdown')) {
            const displaySpan = customDropdown.querySelector('.custom-dropdown__value');
            if (displaySpan && selectedTitles.length > 0) {
              // Update the text
              displaySpan.textContent = selectedTitles.join(", ");
              // Remove the placeholder styling
              displaySpan.classList.remove('custom-dropdown__value--placeholder');

              if (!select.multiple) {
                select.value = lastFoundValue;
              }
            }
          }

          if (select.multiple) this.convertMultiSelectsToCheckboxes(select);
          // If template wants radio rendering for single lookup, convert after selection sync
          if (!select.multiple && (select.getAttribute('data-render') === 'radio' || select.classList.contains('render-radio'))) {
            this.convertSingleSelectToRadios(select);
          }

          if (binding.readonly) {
            select.setAttribute('data-binding-readonly', 'true');
          }
          return;
        }
        try {
          // Get field definition
          const field = fields ? this.findFormField(fields, fieldName) : await sp.web.lists.getByTitle(listName)
            .fields.getByInternalNameOrTitle(fieldName)
            .select('TypeAsString', 'FieldTypeKind', 'LookupListId', 'LookupList', 'LookupWebId', 'InternalName')();

          // Check if it's a lookup field
          if (!field) return;
          const lookupField = field as any;
          const isLookup = (lookupField.FieldTypeKind === 6) ||
            (lookupField.TypeAsString === 'Lookup' || lookupField.TypeAsString === 'LookupMulti');

          if (isLookup && lookupField.LookupList) {
            try {
              const lookupListIdentifier = String(lookupField.LookupList);
              let targetSp: SPFI = sp;
              let targetUrl = sourceUrl;
              let cacheResolvedLookup = useVacancyCache;
              if (lookupField.LookupWebId && isGuid(String(lookupField.LookupWebId))) {
                const webUrl = await getWebUrlById(String(lookupField.LookupWebId));
                if (webUrl) {
                  targetUrl = webUrl;
                  targetSp = spfi(webUrl).using(SPFx(context));
                } else {
                  cacheResolvedLookup = false;
                }
              }

              // ... inside the for loop of populateLookupFields ...

              const lookupList = isGuid(lookupListIdentifier)
                ? targetSp.web.lists.getById(normalizeGuid(lookupListIdentifier))
                : targetSp.web.lists.getByTitle(lookupListIdentifier);

              // Resolve Arabic field name once (independent of current language flag)
              // so we can fetch both languages in a single request.
              // Honour an explicit override from the <select data-lookup-arabic-field="..."> attribute.
              const explicitArabicField = select.getAttribute('data-lookup-arabic-field') || undefined;
              const listKey = targetUrl.replace(/\/$/, '').toLowerCase() + '::' +
                (isGuid(lookupListIdentifier) ? normalizeGuid(lookupListIdentifier) : lookupListIdentifier);
              let sharedMetadata: any[] | undefined;
              if (useVacancyCache) {
                try {
                  sharedMetadata = await this.getLookupMetadata(lookupList, listKey);
                } catch {
                  cacheResolvedLookup = false;
                  sharedMetadata = [];
                }
              }
              const arabicFieldName = await this.resolveArabicFieldName(lookupList, explicitArabicField, sharedMetadata);
              const displayFieldName = this.getEffectiveArabicFlag() ? arabicFieldName : 'Title';

              const cacheKey = `${listName}::${fieldName}`;
              const showFieldName = await getShowFieldName(lookupList, sharedMetadata);
              const selectFields = ['Id', 'Title'];
              if (arabicFieldName !== 'Title') selectFields.push(arabicFieldName);
              if (showFieldName && !selectFields.includes(showFieldName)) selectFields.push(showFieldName);

              const loadItems = (): Promise<any[]> => {
                let query = lookupList.items.select(...selectFields).orderBy('Title', true);
                if (showFieldName) query = query.filter(showFieldName + ' eq 1');
                return query();
              };
              let lookupItems = cacheResolvedLookup
                ? await this.cacheRequest(this.lookupRows, JSON.stringify([listKey, arabicFieldName, showFieldName]), loadItems)
                : await loadItems();

              this._lookupBilingualCache.set(cacheKey, { items: lookupItems, arabicField: arabicFieldName });

              // 3. APPLY FILTERING LOGIC (Matching your fetchLookupFields logic)
              const isAnnouncement = this.config.isAnnouncementForm === "true";
              const isDeptField = fieldName === "Departments" || fieldName === "DepartmentsId";

              if (isAnnouncement && isDeptField) {
                const isAdmin = await this.isUserAdmin();
                if (!isAdmin) {
                  const userDepts = await this.getUserDepartments();
                  if (userDepts && userDepts.length > 0) {
                    const allowedIds = userDepts.map(d => Number(d.Id));
                    // ✅ This is where the actual filtering happens for the DOM
                    lookupItems = lookupItems.filter((item: any) => allowedIds.indexOf(Number(item.Id)) !== -1);
                    
                  } else {
                    lookupItems = [];
                  }
                }
              }

              // Add placeholder for single-select
              // Preserve the original English placeholder on first load so toggles can restore it.
              const existingPlaceholderText =
                (select.options.length > 0 && select.options[0].value === '')
                  ? (select.options[0].textContent || '').trim()
                  : '';
              if (!select.getAttribute('data-placeholder-en') && existingPlaceholderText) {
                select.setAttribute('data-placeholder-en', existingPlaceholderText);
              }
              const enPlaceholderNormal = select.getAttribute('data-placeholder-en') || existingPlaceholderText || ('Select ' + fieldName + '...');
              const arPlaceholderNormal = select.getAttribute('data-placeholder-ar') || '\u0627\u062e\u062a\u0631...';
              const placeholderTextNormal = this.getEffectiveArabicFlag() ? arPlaceholderNormal : enPlaceholderNormal;

              // 1. Clear the select and add the placeholder
              select.innerHTML = '';
              if (!select.multiple) {
                const placeholder = document.createElement('option');
                placeholder.value = "";
                placeholder.textContent = placeholderTextNormal;

                placeholder.disabled = true; // Prevents re-selecting the placeholder
                placeholder.hidden = true;   // Hides it from the list once a selection is made

                if (selectedIds.length === 0) {
                  placeholder.selected = true;
                }
                select.appendChild(placeholder);
              }

              let foundValue = "";
              let selectedTitle = "";
              const selectedTitles: string[] = [];

              lookupItems.forEach((lookupItem: any) => {
                const option = document.createElement('option');
                option.value = String(lookupItem.Id);
                const displayText = String(
                  (displayFieldName && lookupItem[displayFieldName] !== undefined && lookupItem[displayFieldName] !== null
                    ? lookupItem[displayFieldName]
                    : lookupItem.Title) || ''
                );
                option.textContent = displayText;

                if (selectedIds.indexOf(Number(lookupItem.Id)) !== -1) {
                  option.selected = true;
                  selectedTitles.push(displayText);
                  if (!select.multiple) {
                    foundValue = String(lookupItem.Id);
                    selectedTitle = displayText;
                  }
                }

                select.appendChild(option);
              });

              // Sync custom dropdown UI (if present)
              const customDropdown = select.nextElementSibling;
              if (customDropdown && customDropdown.classList.contains('custom-dropdown')) {
                const displaySpan = customDropdown.querySelector('.custom-dropdown__value');
                if (displaySpan) {
                  const text = select.multiple
                    ? (selectedTitles.length > 0 ? selectedTitles.join(', ') : '')
                    : (selectedTitle || '');

                  if (text) {
                    displaySpan.textContent = text;
                    displaySpan.classList.remove('custom-dropdown__value--placeholder');
                  }
                }
              }

              if (!select.multiple && foundValue !== "") {
                select.value = foundValue;
              }

              if (binding.readonly) {
                select.disabled = true;
              }

              // Proceed to checkbox conversion if needed
              if (select.multiple) {
                this.convertMultiSelectsToCheckboxes(select);
              }
              // If template wants radio rendering for single lookup, convert after selection sync
              if (!select.multiple && (select.getAttribute('data-render') === 'radio' || select.classList.contains('render-radio'))) {
                this.convertSingleSelectToRadios(select);
              }

              
            } catch (listError: any) {
              console.warn('[DynamicModalService] Could not fetch lookup list items for field:', fieldName, listError);
            }
          }
        } catch (fieldError: any) {
          // Field might not be a lookup, continue with next field
          return;
        }
      };

      const selects = Array.from(selectElements);
      if (useVacancyCache && !forceRefresh) {
        await Promise.all(selects.map(populateSelect));
      } else {
        for (const select of selects) await populateSelect(select);
      }
    } catch (err: any) {
      console.error('[DynamicModalService] Error populating lookup fields:', err);
    }
  }

  /**
   * Translate placeholder text on all single-select dropdowns (and their custom-dropdown UIs)
   * based on the current language mode. Stores the original English text in data-placeholder-en
   * on first call so it can be restored when switching back.
   */
  private _syncAllPlaceholders(container: HTMLElement, isArabic: boolean): void {
    (Array.from(container.querySelectorAll('select')) as HTMLSelectElement[]).forEach((sel) => {
      if (sel.multiple) return;
      const ph = sel.options.length > 0 && sel.options[0].value === '' ? sel.options[0] : null;
      if (!ph) return;
      // Persist the original English placeholder on first call
      if (!sel.getAttribute('data-placeholder-en')) {
        sel.setAttribute('data-placeholder-en', ph.textContent || '');
      }
      const enText = sel.getAttribute('data-placeholder-en') || '';
      const arText = sel.getAttribute('data-placeholder-ar') || '\u0627\u062e\u062a\u0631...';
      ph.textContent = isArabic ? arText : enText;
      // Sync the visible custom-dropdown span if it is currently showing the placeholder
      const dd = sel.nextElementSibling as HTMLElement | null;
      if (dd && dd.classList.contains('custom-dropdown')) {
        const span = dd.querySelector('.custom-dropdown__value') as HTMLElement | null;
        if (span && span.classList.contains('custom-dropdown__value--placeholder')) {
          span.textContent = ph.textContent;
        }
      }
    });

    (Array.from(container.querySelectorAll<HTMLInputElement>('.custom-dropdown__search-input'))).forEach((input) => {
      if (!input.getAttribute('data-placeholder-en')) {
        input.setAttribute('data-placeholder-en', 'Search For...');
      }
      input.placeholder = isArabic ? 'ابحث عن...' : input.getAttribute('data-placeholder-en') || 'Search For...';
      input.setAttribute('aria-label', input.placeholder);
    });
  }

  /**
   * Helper function to load a script dynamically
   */
  // private loadScript(src: string): Promise<void> {
  //   return new Promise((resolve, reject) => {
  //     // Check if script is already loaded
  //     const existingScript = document.querySelector(`script[src="${src}"]`) as HTMLScriptElement;
  //     if (existingScript) {
  //       if ((window as any).tinymce) {
  //         resolve();
  //         return;
  //       }
  //       // Wait for existing script to load
  //       existingScript.addEventListener('load', () => resolve());
  //       existingScript.addEventListener('error', () => reject(new Error(`Failed to load script: ${src}`)));
  //       return;
  //     }

  //     const script = document.createElement('script');
  //     script.src = src;
  //     script.async = true;
  //     script.onload = () => resolve();
  //     script.onerror = () => reject(new Error(`Failed to load script: ${src}`));
  //     document.head.appendChild(script);
  //   });
  // }

  private async initializeRichText(container: HTMLElement, customRichTextFields?: string[]): Promise<void> {
    // Use passed fields, or config fields, or auto-detect
    let richTextFields = customRichTextFields || this.config.richTextFields || [];

    // Auto-detection logic (if enabled but no fields specified)
    if (richTextFields.length === 0 && this.config.enableRichText === 'true') {
      richTextFields = Array.from(container.querySelectorAll('textarea[name]'))
        .map(ta => ta.getAttribute('name')!);
    }

    for (const fieldName of richTextFields) {
      const textarea = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
      const existingMount = this.activeRichTextRoots.get(fieldName);
      if (existingMount && !existingMount.mountPoint.isConnected) {
        existingMount.root.unmount();
        this.activeRichTextRoots.delete(fieldName);
      }
      if (!textarea || this.activeRichTextRoots.has(fieldName)) continue;

      // CRITICAL FIX: Remove 'required' from the textarea.
      // Browsers throw "An invalid form control is not focusable" if a hidden field is required.
      const wasRequired = textarea.required;
      if (wasRequired) {
        textarea.required = false;
        textarea.setAttribute('data-was-required', 'true');
      }

      // Hide the textarea
      textarea.style.display = 'none';

      // Create a mount point for the React component
      const mountPoint = document.createElement('div');
      mountPoint.id = `richtext-mount-${fieldName}`;
      mountPoint.className = 'dynamic-richtext-container';
      textarea.parentNode?.insertBefore(mountPoint, textarea.nextSibling);

      // Create a ref for ReactQuill to access the Quill instance
      const quillRef = React.createRef<ReactQuill>();

      const syncTextareaFromQuill = (): void => {
        if (!quillRef.current) return;
        try {
          const quill = quillRef.current.getEditor();
          textarea.value = String(quill.root?.innerHTML || '');
          textarea.dispatchEvent(new Event('input', { bubbles: true }));
          textarea.dispatchEvent(new Event('change', { bubbles: true }));
        } catch {
          // Ignore sync errors; onChange still handles normal flow.
        }
      };

      // Image upload handler for ReactQuill - supports both file upload and image URL
      const imageHandler = async () => {
        // Create a modal for choosing between file upload and URL input
        const modalOverlay = document.createElement('div');
        modalOverlay.id = 'quill-image-option-modal';
        modalOverlay.style.cssText = 'position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.5); z-index: 9999; display: flex; align-items: center; justify-content: center;';

        const isArabic = this.config.isArabic || false;

        modalOverlay.innerHTML = `
          <div style="background: white; border-radius: 8px; padding: 24px; max-width: 400px; width: 90%; box-shadow: 0 4px 20px rgba(0,0,0,0.3);">
            <h4 style="margin: 0 0 16px 0; color: #333; font-size: 18px;">${isArabic ? 'إضافة صورة' : 'Add Image'}</h4>
            
            <div style="display: flex; flex-direction: column; gap: 12px;">
<button id="quill-image-upload-btn" style="
                padding: 12px 16px;
                background: #0078d4; 
                color: white; 
                border: none; 
                border-radius: 6px; 
                cursor: pointer; 
                font-size: 14px;
                display: flex;
                align-items: center;
                justify-content: center;
                gap: 8px;
              ">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                  <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                  <polyline points="17 8 12 3 7 8"/>
                  <line x1="12" y1="3" x2="12" y2="15"/>
                </svg>
                ${isArabic ? 'رفع صورة من الجهاز' : 'Upload from device'}
              </button>
              
              <div style="display: flex; align-items: center; gap: 8px; color: #999;">
                <hr style="flex: 1; border: none; border-top: 1px solid #ddd;">
                <span style="font-size: 12px;">${isArabic ? 'أو' : 'OR'}</span>
                <hr style="flex: 1; border: none; border-top: 1px solid #ddd;">
              </div>
              
              <button id="quill-image-url-btn" style="
                padding: 12px 16px; 
                background: #107c10; 
                color: white; 
                border: none; 
                border-radius: 6px; 
                cursor: pointer; 
                font-size: 14px;
                display: flex;
                align-items: center;
                justify-content: center;
                gap: 8px;
              ">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                  <rect x="3" y="3" width="18" height="18" rx="2" ry="2"/>
                  <circle cx="8.5" cy="8.5" r="1.5"/>
                  <polyline points="21 15 16 10 5 21"/>
                </svg>
                ${isArabic ? 'إدراج صورة من رابط' : 'Insert image from URL'}
              </button>
            </div>
            
            <button id="quill-image-cancel-btn" style="
              margin-top: 16px;
              width: 100%;
              padding: 10px;
              background: transparent;
              border: 1px solid #ddd;
              border-radius: 6px;
              cursor: pointer;
              color: #666;
              font-size: 14px;
            ">
              ${isArabic ? 'إلغاء' : 'Cancel'}
            </button>
          </div>
        `;

        document.body.appendChild(modalOverlay);

        // Handle file upload button click
        const uploadBtn = modalOverlay.querySelector('#quill-image-upload-btn') as HTMLButtonElement;
        const urlBtn = modalOverlay.querySelector('#quill-image-url-btn') as HTMLButtonElement;
        const cancelBtn = modalOverlay.querySelector('#quill-image-cancel-btn') as HTMLButtonElement;

        const closeModal = () => {
          modalOverlay.remove();
        };

        cancelBtn.addEventListener('click', closeModal);
        modalOverlay.addEventListener('click', (e) => {
          if (e.target === modalOverlay) closeModal();
        });

        // File upload option
        uploadBtn.addEventListener('click', () => {
          closeModal();

          const input = document.createElement('input');
          input.setAttribute('type', 'file');
          input.setAttribute('accept', 'image/*');
          input.style.display = 'none';

          input.onchange = async () => {
            // Show loading indicator
            const loadingDiv = document.createElement('div');
            loadingDiv.id = 'quill-image-upload-loading';
            loadingDiv.innerHTML = `
              <div style="position: fixed; top: 50%; left: 50%; transform: translate(-50%, -50%);
                   background: rgba(0,0,0,0.7); color: white; padding: 20px; border-radius: 8px; z-index: 9999;
                   display: flex; align-items: center; gap: 10px;">
                <div style="width: 20px; height: 20px; border: 2px solid #fff; border-top-color: transparent;
                     border-radius: 50%; animation: spin 1s linear infinite;"></div>
                <span>${isArabic ? 'جاري رفع الصورة...' : 'Uploading image...'}</span>
              </div>
              <style>@keyframes spin { to { transform: rotate(360deg); } }</style>
            `;
            document.body.appendChild(loadingDiv);

            const file = input.files?.[0];
            if (!file) {
              loadingDiv.remove();
              console.error('[DynamicModalService] No file selected');
              return;
            }

            try {
              const processedFile = await this.compressImage(file, 400);

              // Continue with existing upload logic using 'processedFile'
              const finalFileName = file.name.replace(/\.[^/.]+$/, "") + ".jpg";

              const uploadedFileUrl = await this.uploadRichTextImage(
                processedFile,
                finalFileName
              );
              if (quillRef.current) {
                const quill = quillRef.current.getEditor();
                const range = quill.getSelection() || { index: quill.getLength(), length: 0 };

                // 3. Convert the result to a Full Path if it isn't already
                // If uploadedFileUrl is relative (/sites/...), prepending the origin makes it absolute
                const fullPathForEditor = uploadedFileUrl.startsWith('http')
                  ? uploadedFileUrl
                  : `${window.location.origin}${uploadedFileUrl}`;

                

                quill.insertEmbed(range.index, 'image', fullPathForEditor);
                quill.setSelection(range.index + 1, 0);
                syncTextareaFromQuill();
              }
              loadingDiv.remove();
            } catch (error) {
              console.error('[DynamicModalService] Image upload failed:', error);
              loadingDiv.remove();
              this.displayFieldError(input, isArabic
                ? 'تعذر رفع الصورة إلى SharePoint. لم يتم إدراج الصورة.'
                : 'Image upload to SharePoint failed. The image was not inserted.');
            }
          };

          // Trigger file picker
          document.body.appendChild(input);
          input.click();
          // Clean up after a delay
          setTimeout(() => {
            if (input.parentElement) {
              input.parentElement.removeChild(input);
            }
          }, 1000);
        });

        // ... inside the initializeRichText loop ...

        // URL option
        urlBtn.addEventListener('click', () => {
          closeModal();

          // Create URL input modal
          const urlModalOverlay = document.createElement('div');
          urlModalOverlay.id = 'quill-image-url-modal';
          urlModalOverlay.style.cssText = 'position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.5); z-index: 9999; display: flex; align-items: center; justify-content: center;';

          urlModalOverlay.innerHTML = `
    <div style="background: white; border-radius: 8px; padding: 24px; max-width: 450px; width: 90%; box-shadow: 0 4px 20px rgba(0,0,0,0.3);">
      <h4 style="margin: 0 0 16px 0; color: #333; font-size: 18px;">${isArabic ? 'رابط الصورة' : 'Image URL'}</h4>
      
      <div style="margin-bottom: 16px;">
        <label style="display: block; margin-bottom: 6px; color: #555; font-size: 14px;">${isArabic ? 'أدخل رابط الصورة:' : 'Enter image URL:'}</label>
        <input type="text" id="quill-image-url-input" placeholder="https://example.com/image.jpg" style="
          width: 100%;
          padding: 10px 12px;
          border: 1px solid #ccc;
          border-radius: 6px;
          font-size: 14px;
          box-sizing: border-box;
        "/>
      </div>
      
      <div style="display: flex; gap: 10px;">
        <button id="quill-url-cancel-btn" style="flex: 1; padding: 10px; background: transparent; border: 1px solid #ddd; border-radius: 6px; cursor: pointer; color: #666;">${isArabic ? 'إلغاء' : 'Cancel'}</button>
        <button id="quill-url-insert-btn" style="flex: 1; padding: 10px; background: #107c10; border: none; border-radius: 6px; cursor: pointer; color: white;">${isArabic ? 'إدراج' : 'Insert'}</button>
      </div>
    </div>
  `;

          document.body.appendChild(urlModalOverlay);

          const urlInput = urlModalOverlay.querySelector('#quill-image-url-input') as HTMLInputElement;
          const urlCancelBtn = urlModalOverlay.querySelector('#quill-url-cancel-btn') as HTMLButtonElement;
          const urlInsertBtn = urlModalOverlay.querySelector('#quill-url-insert-btn') as HTMLButtonElement;

          const closeUrlModal = () => urlModalOverlay.remove();
          urlCancelBtn.addEventListener('click', closeUrlModal);

          // PRIMARY LOGIC: Fetch from URL -> Upload to SharePoint -> Insert into Quill
          urlInsertBtn.addEventListener('click', async () => {
            const imageUrl = urlInput.value.trim();
            if (!imageUrl) return;

            // 1. Loading Indicator
            const loadingDiv = document.createElement('div');
            loadingDiv.innerHTML = `
        <div style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.6); z-index: 10000; display: flex; align-items: center; justify-content: center; flex-direction: column; color: white;">
          <div style="width: 40px; height: 40px; border: 4px solid #f3f3f3; border-top: 4px solid #3498db; border-radius: 50%; animation: spin 1s linear infinite; margin-bottom: 10px;"></div>
          <span>${isArabic ? 'جاري معالجة الصورة...' : 'Processing image...'}</span>
        </div>
        <style>@keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }</style>
    `;
            document.body.appendChild(loadingDiv);

            try {
              // 2. Extract and Validate Extension
              const urlPath = imageUrl.split('?')[0]; // Remove query strings
              const originalName = urlPath.split('/').pop() || 'image.png';
              const extension = originalName.split('.').pop()?.toLowerCase();

              // BLOCK SVG
              if (extension === 'svg') {
                this.displayFieldError(urlInput, isArabic ? 'ملفات SVG غير مسموح بها' : 'SVG files are not allowed.');
                loadingDiv.remove();
                return;
              }

              // 3. Sanitize Filename (Remove spaces, +, and special chars)
              // This keeps only alphanumeric and dots
              const sanitizedBaseName = originalName
                .replace(`.${extension}`, '') // Remove extension temporarily
                .replace(/[^a-zA-Z0-9]/g, '_'); // Replace special chars with underscore

              const fileName = `announcement_${Date.now()}_${sanitizedBaseName}.${extension}`;

              // 4. Fetch the image
              const response = await fetch(imageUrl);
              if (!response.ok) throw new Error('CORS or Network restriction');
              const blob = await response.blob();

              const processedFile = await this.compressImage(blob as File, 400);
              const finalFileName = fileName.replace(/\.[^/.]+$/, ".jpg"); // Ensure extension matches JPEG compression
              // Continue with existing upload logic using 'processedFile'
              const uploadedFileUrl = await this.uploadRichTextImage(
                processedFile,
                finalFileName // Ensure extension matches JPEG compression
              );
              // 7. Insert into Editor
              if (quillRef.current) {
                const quill = quillRef.current.getEditor();
                const range = quill.getSelection() || { index: quill.getLength(), length: 0 };
                const fullPathForEditor = uploadedFileUrl.startsWith('http')
                  ? uploadedFileUrl
                  : `${window.location.origin}${uploadedFileUrl}`;

                quill.insertEmbed(range.index, 'image', fullPathForEditor);
                quill.setSelection(range.index + 1, 0);
                syncTextareaFromQuill();
              }
              closeUrlModal();
            } catch (error) {
              console.error('[RichText] Processing failed. Falling back to direct URL.', error);

              // Fallback: Just insert the raw URL if upload/fetch fails
              if (quillRef.current) {
                const quill = quillRef.current.getEditor();
                const range = quill.getSelection() || { index: quill.getLength(), length: 0 };
                quill.insertEmbed(range.index, 'image', imageUrl);
                quill.setSelection(range.index + 1, 0);
                syncTextareaFromQuill();
              }
              closeUrlModal();
            } finally {
              if (loadingDiv.parentNode) loadingDiv.remove();
            }
          });
        });
      };

      const element = React.createElement(ReactQuill, {
        ref: quillRef,
        defaultValue: textarea.value || '',
        placeholder: textarea.placeholder || '',
        onChange: (value: string) => {
          textarea.value = value;
          textarea.setAttribute('data-announcement-body-touched', 'true');
          // Trigger input event for validation/listeners
          textarea.dispatchEvent(new Event('input', { bubbles: true }));
          textarea.dispatchEvent(new Event('change', { bubbles: true }));
          this.updateAnnouncementSubmitState(container, { bodyTouched: true });
        },
        theme: 'snow',
        formats: ['header', 'bold', 'italic', 'underline', 'strike', 'list', 'bullet', 'link', 'image'],
        modules: {
          toolbar: {
            container: [
              [{ 'header': [1, 2, false] }],
              ['bold', 'italic', 'underline', 'strike'],
              [{ 'list': 'ordered' }, { 'list': 'bullet' }],
              ['link', 'image'],
              ['clean']
            ],
            handlers: {
              image: imageHandler
            }
          }
        }
      });

      const root = createRoot(mountPoint);
      root.render(element);
      this.activeRichTextRoots.set(fieldName, { mountPoint, root });
    }
  }

  private dataUrlToBlob(dataUrl: string): Blob | null {
    try {
      const m = String(dataUrl || '').match(/^data:([^;]+);base64,(.+)$/i);
      if (!m) return null;
      const mime = m[1] || 'image/png';
      const b64 = m[2] || '';
      const binary = atob(b64);
      const len = binary.length;
      const bytes = new Uint8Array(len);
      for (let i = 0; i < len; i++) {
        bytes[i] = binary.charCodeAt(i);
      }
      return new Blob([bytes], { type: mime });
    } catch {
      return null;
    }
  }

  private getImageExtensionFromMime(mime: string): string {
    const m = String(mime || '').toLowerCase();
    if (m.includes('jpeg') || m.includes('jpg')) return 'jpg';
    if (m.includes('png')) return 'png';
    if (m.includes('webp')) return 'webp';
    if (m.includes('gif')) return 'gif';
    return 'jpg';
  }

  private async uploadRichTextImage(blob: Blob, fileName: string): Promise<string> {
    const ctx = this.config.context;
    if (!ctx || !ctx.spHttpClient || !ctx.pageContext?.web?.absoluteUrl || !ctx.pageContext?.web?.serverRelativeUrl) {
      throw new Error('SharePoint context is not available for rich-text image upload');
    }

    const imageService = new ImageUploadService(ctx.spHttpClient, ctx.pageContext.web.absoluteUrl);
    const webRel = String(ctx.pageContext.web.serverRelativeUrl || '').replace(/\/$/, '');
    const docLib = String(this.config.documentLibraryName || '').trim();
    const listName = String(this.config.itemsList || '').trim().toLowerCase();

    const normalizePath = (p: string): string => {
      let out = String(p || '').trim();
      if (!out) return '';
      out = out.replace(/\/Forms\/AllItems\.aspx.*$/i, '').replace(/\/$/, '');
      if (!out) return '';
      if (!out.startsWith('/')) out = `/${out}`;
      return out.replace(/\/\/+/g, '/');
    };

    const toServerRelativeFromInput = (input: string): string[] => {
      let raw = String(input || '').trim();
      if (!raw) return [];

      if (/^https?:\/\//i.test(raw)) {
        try {
          raw = new URL(raw).pathname;
        } catch {
          return [];
        }
      }

      raw = raw.replace(/\/$/, '');
      if (!raw) return [];

      if (raw.startsWith('/')) {
        const abs = normalizePath(raw);
        return abs ? [abs] : [];
      }

      const byWeb = normalizePath(`${webRel}/${raw}`);
      const byLibrary = normalizePath(`${webRel}/Library/${raw}`);
      return [byWeb, byLibrary].filter(Boolean);
    };

    // --- Step 1: try via list title (resolves permissions through list object, avoids folder-level 403) ---
    const listTitleCandidates: string[] = [];
    if (listName === 'vacancies' || listName === 'jobs') {
      listTitleCandidates.push('Job Description Attachments');
      listTitleCandidates.push('JobDescriptionAttachments');
    }
    if (docLib && !listTitleCandidates.includes(docLib)) {
      listTitleCandidates.push(docLib);
    }
    listTitleCandidates.push('Announcements', 'Site Assets', 'SiteAssets', 'Shared Documents');

    try {
      await this.logLibraryPermissionDiagnostics(listTitleCandidates);
    } catch (diagError) {
      console.warn('[DynamicModalService] Permission diagnostics failed', diagError);
    }

    let lastError: any = null;
    const deniedPaths: string[] = [];

    console.log('[DynamicModalService] uploadRichTextImage: attempting upload', {
      listTitleCandidates,
      webRel,
      listName,
      docLib: docLib || '(empty)'
    });

    for (const title of listTitleCandidates) {
      try {
        const url = await imageService.uploadImageByListTitle(blob, fileName, title);
        if (url) {
          
          return url;
        }
      } catch (e) {
        const message = e instanceof Error ? e.message : String(e || '');
        const is403 = /\b403\b/.test(message) || /access denied/i.test(message);
        if (is403) {
          deniedPaths.push(`[title] ${title}`);
        }
        // Use console.error so it shows even when console is filtered to errors only
        console.error('[DynamicModalService] Rich-text image upload FAILED for list title', { title, is403, message });
        lastError = e;
      }
    }

    // --- Step 2: fallback to folder-path candidates ---
    const candidates: string[] = [];
    const appendCandidates = (input: string): void => {
      const resolved = toServerRelativeFromInput(input);
      for (const c of resolved) {
        if (c && !candidates.includes(c)) {
          candidates.push(c);
        }
      }
    };

    if (listName === 'vacancies' || listName === 'jobs') {
      appendCandidates('JobDescriptionAttachments');
    }
    if (docLib) {
      appendCandidates(docLib);
    }
    appendCandidates(`${webRel}/SiteAssets`);
    appendCandidates(`${webRel}/Shared Documents`);

    for (const path of candidates) {
      try {
        const url = await imageService.uploadImage(blob, fileName, path);
        if (url) return url;
      } catch (e) {
        lastError = e;
        const message = e instanceof Error ? e.message : String(e || '');
        if (/\b403\b/.test(message) || /access denied/i.test(message)) {
          deniedPaths.push(path);
        }
        console.error('[DynamicModalService] Rich-text image upload FAILED for folder path', { path, message });
      }
    }

    console.error('[DynamicModalService] All upload attempts failed', {
      deniedPaths,
      allListTitleCandidates: listTitleCandidates,
      allFolderCandidates: candidates,
      webRel,
      listName,
      hint: 'Grant Contribute permission on "Job Description Attachments" library to the current user/group'
    });

    throw lastError || new Error('Failed to upload rich-text image to any known library');
  }

  private async logLibraryPermissionDiagnostics(listTitleCandidates: string[]): Promise<void> {
    const ctx = this.config.context;
    if (!ctx || !ctx.spHttpClient || !ctx.pageContext?.web?.absoluteUrl) {
      return;
    }

    const baseApi = `${ctx.pageContext.web.absoluteUrl}/_api/web`;
    const jsonHeaders = { 'Accept': 'application/json;odata=nometadata' };

    const getJson = async (url: string): Promise<any> => {
      const res = await ctx.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: jsonHeaders });
      if (!res.ok) {
        const t = await res.text();
        throw new Error(`${res.status} ${res.statusText} - ${t}`);
      }
      return res.json();
    };

    const uniqueTitles = Array.from(new Set((listTitleCandidates || []).map((t) => String(t || '').trim()).filter(Boolean)));
    if (uniqueTitles.length === 0) return;

    const currentUser = await getJson(`${baseApi}/currentuser?$select=Id,Title,LoginName,Email&$expand=Groups($select=Id,Title,LoginName)`);
    const userId = Number(currentUser?.Id || 0);
    const groups = Array.isArray(currentUser?.Groups) ? currentUser.Groups : [];
    const groupIds = new Set<number>(groups.map((g: any) => Number(g?.Id || 0)).filter((id: number) => id > 0));

    for (const title of uniqueTitles) {
      const escapedTitle = title.replace(/'/g, "''");
      try {
        const listInfo = await getJson(`${baseApi}/lists/getByTitle('${escapedTitle}')?$select=Title,HasUniqueRoleAssignments,RootFolder/ServerRelativeUrl&$expand=RootFolder`);
        const ra = await getJson(`${baseApi}/lists/getByTitle('${escapedTitle}')/RoleAssignments?$expand=Member,RoleDefinitionBindings&$select=Member/Id,Member/Title,Member/LoginName,Member/PrincipalType,RoleDefinitionBindings/Name`);

        const roleAssignments = Array.isArray(ra?.value) ? ra.value : [];
        const matchedAssignments = roleAssignments.filter((a: any) => {
          const memberId = Number(a?.Member?.Id || 0);
          return memberId === userId || groupIds.has(memberId);
        });

        const directRoles = new Set<string>();
        const groupRoles = new Set<string>();
        for (const a of matchedAssignments) {
          const memberId = Number(a?.Member?.Id || 0);
          const roles = Array.isArray(a?.RoleDefinitionBindings) ? a.RoleDefinitionBindings : [];
          for (const r of roles) {
            const roleName = String(r?.Name || '').trim();
            if (!roleName) continue;
            if (memberId === userId) directRoles.add(roleName); else groupRoles.add(roleName);
          }
        }

        const allRoles = new Set<string>([...Array.from(directRoles), ...Array.from(groupRoles)]);
        const hasWriteLikeRole = Array.from(allRoles).some((n) => /full control|design|edit|contribute/i.test(n));

        console.error('[DynamicModalService] Library permission diagnostic', {
          libraryTitle: String(listInfo?.Title || title),
          rootFolder: String(listInfo?.RootFolder?.ServerRelativeUrl || ''),
          hasUniqueRoleAssignments: !!listInfo?.HasUniqueRoleAssignments,
          currentUser: {
            id: userId,
            loginName: String(currentUser?.LoginName || ''),
            email: String(currentUser?.Email || ''),
            title: String(currentUser?.Title || '')
          },
          currentUserGroups: groups.map((g: any) => ({
            id: Number(g?.Id || 0),
            title: String(g?.Title || ''),
            loginName: String(g?.LoginName || '')
          })),
          matchedRoleAssignmentsCount: matchedAssignments.length,
          directRoles: Array.from(directRoles),
          groupRoles: Array.from(groupRoles),
          hasWriteLikeRole
        });
      } catch (e) {
        console.error('[DynamicModalService] Library permission diagnostic failed for title', {
          title,
          error: e instanceof Error ? e.message : String(e || '')
        });
      }
    }
  }

  private async replaceEmbeddedBase64ImagesInRichText(formData: Record<string, unknown>): Promise<void> {
    const richFields = (this.config.richTextFields || [])
      .map((f) => String(f || '').trim())
      .filter(Boolean);

    if (richFields.length === 0) return;

    for (const field of richFields) {
      const raw = formData[field];
      if (typeof raw !== 'string' || !raw.includes('data:image/')) {
        continue;
      }

      const holder = document.createElement('div');
      holder.innerHTML = raw;
      const images = Array.from(holder.querySelectorAll('img')) as HTMLImageElement[];
      let changed = false;
      let imageIndex = 0;

      for (const img of images) {
        const src = String(img.getAttribute('src') || '').trim();
        if (!src || !src.startsWith('data:image/')) {
          continue;
        }

        const blob = this.dataUrlToBlob(src);
        if (!blob) {
          throw new Error(`Could not parse embedded image in field ${field}`);
        }

        const compressed = await this.compressImage(blob, 400);
        const ext = this.getImageExtensionFromMime((compressed as Blob).type || blob.type || 'image/jpeg');
        const fileName = `rtimg_${Date.now()}_${imageIndex}.${ext}`;
        imageIndex += 1;

        const uploadedUrl = await this.uploadRichTextImage(compressed, fileName);
        img.setAttribute('src', uploadedUrl);
        changed = true;
      }

      if (changed) {
        formData[field] = holder.innerHTML;
        console.log('[DynamicModalService] Replaced embedded base64 images with SharePoint URLs', {
          field,
          length: String(formData[field] || '').length
        });
      }
    }
  }

  private async compressImage(file: File | Blob, maxSizeKB: number = 400): Promise<Blob> {
    const maxSizeBytes = maxSizeKB * 1024;

    // 1. If it's already small enough AND it's a web-friendly format, just return it.
    // We check type to ensure we don't accidentally pass through a TIFF or BMP 
    // that might not render well in all browsers.
    if (file.size <= maxSizeBytes && ['image/jpeg', 'image/png', 'image/webp'].includes(file.type)) {
      return file;
    }

    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.readAsDataURL(file);
      reader.onload = (event) => {
        const img = new Image();
        img.src = event.target?.result as string;
        img.onload = () => {
          const canvas = document.createElement('canvas');
          let { width, height } = img;

          // 2. Scale down if the image is massive (standardizing size helps compression)
          const maxDimension = 1920;
          if (width > maxDimension || height > maxDimension) {
            const ratio = Math.min(maxDimension / width, maxDimension / height);
            width *= ratio;
            height *= ratio;
          }

          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext('2d');

          // Fill white background (important for transparent PNGs converted to JPEG)
          if (ctx) {
            ctx.fillStyle = "#FFFFFF";
            ctx.fillRect(0, 0, width, height);
            ctx.drawImage(img, 0, 0, width, height);
          }

          // 3. Iterative compression
          let quality = 0.9;
          const attemptCompression = (q: number) => {
            // Exporting as image/jpeg is the "secret sauce" for high compression
            canvas.toBlob((blob) => {
              if (blob && (blob.size <= maxSizeBytes || q <= 0.2)) {
                resolve(blob);
              } else {
                attemptCompression(q - 0.1);
              }
            }, 'image/jpeg', q);
          };

          attemptCompression(quality);
        };
      };
      reader.onerror = (err) => reject(err);
    });
  }
  private updateAnnouncementSubmitState(
    container: HTMLElement,
    options: { showErrors?: boolean; bodyTouched?: boolean } = {}
  ): boolean {
    if (this.config.isAnnouncementForm !== "true") return true;
    const suppressValidationUi = this.isValidationSuppressed(container);
    const showErrors = options.showErrors === true && !suppressValidationUi;
    const submitBtn = container.querySelector('#dynamic-crud-modal-submit') as HTMLButtonElement;
    const testSubmitBtn = container.querySelector('#dynamic-crud-modal-submit-test') as HTMLButtonElement | null;
    const errorMsg = container.querySelector('#email-body-message') as HTMLElement;

    // 1. Check standard fields
    const subject = (container.querySelector('#Subject') as HTMLInputElement)?.value.trim();
    const dept = (container.querySelector('#Departments') as HTMLSelectElement)?.value;
    const type = (container.querySelector('#Types') as HTMLSelectElement)?.value;
    // determine recipients either from native select or from checkbox group
    let recipients = false;
    const groupSelect = container.querySelector('#Group') as HTMLSelectElement | null;
    if (groupSelect) {
      recipients = groupSelect.selectedOptions.length > 0;
    } else {
      const groupCheckboxes = container.querySelectorAll('input[name="Group"]') as NodeListOf<HTMLInputElement>;
      recipients = Array.from(groupCheckboxes).some(cb => cb.checked);
    }

    // 2. Check CKEditor content (English or Arabic)
    const enContent = (container.querySelector('textarea[name="Body"]') as HTMLTextAreaElement)?.value?.trim() || "";
    const arContent = (container.querySelector('textarea[name="ArabicBody"]') as HTMLTextAreaElement)?.value?.trim() || "";

    const isBodyValid = this.hasMeaningfulRichTextContent(enContent) || this.hasMeaningfulRichTextContent(arContent);
    const isFormValid = subject !== "" && dept !== "" && type !== "" && recipients;

    // show inline errors for each standard field
    if (showErrors) {
      const subjectEl = container.querySelector('#Subject') as HTMLElement | null;
      if (subjectEl) {
        if (!subject) {
          this.displayFieldError(subjectEl, this.config.isArabic ? 'هذا الحقل مطلوب' : 'Please enter a subject');
        } else {
          this.clearFieldError(subjectEl);
        }
      }
      const deptEl = container.querySelector('#Departments') as HTMLElement | null;
      if (deptEl) {
        if (!dept) {
          this.displayFieldError(deptEl, this.config.isArabic ? 'هذا الحقل مطلوب' : 'Please select a department');
        } else {
          this.clearFieldError(deptEl);
        }
      }
      const typeEl = container.querySelector('#Types') as HTMLElement | null;
      if (typeEl) {
        if (!type) {
          this.displayFieldError(typeEl, this.config.isArabic ? 'هذا الحقل مطلوب' : 'Please select a type');
        } else {
          this.clearFieldError(typeEl);
        }
      }
      const groupEl = container.querySelector('#Group') as HTMLElement | null;
      if (groupEl) {
        if (!recipients) {
          const firstGroupCheckbox = container.querySelector('input[type="checkbox"][name="Group"]') as HTMLInputElement | null;
          if (firstGroupCheckbox) {
            this.displayGroupCheckboxError(
              firstGroupCheckbox,
              this.config.isArabic ? 'يرجى اختيار مجموعة واحدة على الأقل' : 'Please select at least one Group'
            );
          } else {
            this.displayFieldError(
              groupEl,
              this.config.isArabic ? 'يرجى اختيار مجموعة واحدة على الأقل' : 'Please select at least one Group'
            );
          }
        } else {
          const firstGroupCheckbox = container.querySelector('input[type="checkbox"][name="Group"]') as HTMLInputElement | null;
          if (firstGroupCheckbox) {
            this.clearGroupCheckboxError(firstGroupCheckbox);
          } else {
            this.clearFieldError(groupEl);
          }
        }
      }

    }

    // 3. UI Updates
    if (submitBtn) {
      submitBtn.disabled = !(isFormValid && isBodyValid);
    }
    if (testSubmitBtn) {
      testSubmitBtn.disabled = !(isFormValid && isBodyValid);
    }

    if (errorMsg) {
      const bodyWasTouched =
        options.bodyTouched === true ||
        (container.querySelector('textarea[name="Body"][data-announcement-body-touched="true"], textarea[name="ArabicBody"][data-announcement-body-touched="true"]') !== null);
      errorMsg.style.display = isBodyValid || (!showErrors && !bodyWasTouched) ? 'none' : 'block';
    }

    // Sync to hidden EmailBody field if required by your backend
    const hiddenEmailBody = container.querySelector('#EmailBody') as HTMLInputElement;
    if (hiddenEmailBody) {
      hiddenEmailBody.value = enContent || arContent;
    }

    return isFormValid && isBodyValid;
  }
  // private async loadTinyMCEScript(): Promise<boolean> {
  //   try {
  //     // First check if TinyMCE is already loaded and working
  //     if (typeof window !== 'undefined' && (window as any).tinymce) {
  //       if (typeof (window as any).tinymce.init === 'function') {
  //         
  //         return true;
  //       }
  //     }

  //     // Check if script is already being loaded
  //     const existingScript = document.querySelector('script[src*="tinymce"]') as HTMLScriptElement;
  //     if (existingScript) {
  //       
  //       await this.loadScript(existingScript.src);
  //       if ((window as any).tinymce) {
  //         
  //         return true;
  //       }
  //     }

  //     // Load TinyMCE from CDN (using the same CDN URL pattern as user's example)
  //     const src = `https://cdn.tiny.cloud/1/gy4wk6jl0jjvhedvis36a3lk94q7qr3wz659wbk35xggc2gy/tinymce/6/tinymce.min.js`;
  //     
  //     await this.loadScript(src);

  //     if ((window as any).tinymce) {
  //       
  //       return true;
  //     } else {
  //       console.warn('[DynamicModalService] TinyMCE script loaded but tinymce object not available');
  //       return false;
  //     }
  //   } catch (error) {
  //     console.error('[DynamicModalService] Error loading TinyMCE:', error);
  //     console.warn('[DynamicModalService] TinyMCE not available. Rich text fields will work as regular textareas.');
  //     return false;
  //   }
  // }

  /**
   * Initialize TinyMCE for rich text fields (scoped to modal container to avoid conflicts)
   * @param container - The modal container element
   * @param customRichTextFields - Optional list of rich text field names (for comments, etc.)
   */
  // private async initializeTinyMCE(container: HTMLElement, customRichTextFields?: string[]): Promise<void> {
  //   // Use custom rich text fields if provided, otherwise use config
  //   let richTextFields = customRichTextFields || this.config.richTextFields || [];

  //   // If rich text is enabled but no fields were configured, auto-detect textareas in the form.
  //   // This is safer for scenarios where users forget to configure richTextFields in the property pane.
  //   if (!customRichTextFields && this.config.enableRichText === 'true' && (!richTextFields || richTextFields.length === 0)) {
  //     const detected: string[] = [];
  //     const textareas = container.querySelectorAll('textarea[name]');
  //     textareas.forEach((ta) => {
  //       const n = (ta as HTMLTextAreaElement).getAttribute('name');
  //       if (n) detected.push(n);
  //     });
  //     if (detected.length > 0) {
  //       richTextFields = detected;
  //       
  //     }
  //   }

  //   const normalizedRichTextFields = (richTextFields || []).map(f => String(f || '').trim().toLowerCase()).filter(Boolean);

  //   // Allow initialization if we have custom rich text fields (for comments) OR if rich text is enabled
  //   if (!richTextFields || richTextFields.length === 0) {
  //     
  //     return;
  //   }

  //   // For comments (customRichTextFields), allow initialization even if main form rich text is disabled
  //   // For main forms, require enableRichText to be 'true'
  //   if (!customRichTextFields && this.config.enableRichText !== 'true') {
  //     
  //     return;
  //   }

  //   

  //   // Check if TinyMCE is available (don't try to load it - user must provide it)
  //   const loaded = await this.loadCKEditorScript();
  //   if (!loaded) {
  //     console.warn('[DynamicModalService] TinyMCE not available. Rich text fields will work as regular textareas.');
  //     console.warn('[DynamicModalService] To enable TinyMCE, ensure it is loaded on the page before opening the modal.');
  //     // Don't return - let textareas work as normal textareas
  //     // But we can show a visual indicator
  //     const textareas = container.querySelectorAll('textarea');
  //     textareas.forEach((textarea) => {
  //       const fieldName = textarea.getAttribute('name');
  //       if (fieldName && richTextFields.includes(fieldName)) {
  //         textarea.style.minHeight = '200px';
  //         textarea.style.fontFamily = 'monospace';
  //         
  //       }
  //     });
  //     return;
  //   }

  //   // Wait a bit for TinyMCE to be fully ready
  //   await new Promise(resolve => setTimeout(resolve, 100));

  //   // Find all textareas in the modal that match rich text fields
  //   const textareas = container.querySelectorAll('textarea');
  //   const editorsToInit: Array<{ textarea: HTMLTextAreaElement; fieldName: string; uniqueId: string }> = [];

  //   textareas.forEach((textarea) => {
  //     const fieldName = textarea.getAttribute('name');
  //     if (fieldName && normalizedRichTextFields.includes(String(fieldName).trim().toLowerCase())) {
  //       // Create unique ID for this instance
  //       const uniqueId = `tinymce-${fieldName}-${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;
  //       textarea.setAttribute('id', uniqueId);
  //       textarea.setAttribute('data-tinymce-field', fieldName);

  //       // ✅ FIX: Remove required attribute from textarea (it will be hidden by TinyMCE)
  //       // We'll handle validation through TinyMCE's custom validation instead
  //       const wasRequired = textarea.hasAttribute('required');
  //       if (wasRequired) {
  //         textarea.removeAttribute('required');
  //         textarea.setAttribute('data-was-required', 'true'); // Store for later validation
  //         
  //       }

  //       editorsToInit.push({ textarea: textarea as HTMLTextAreaElement, fieldName, uniqueId });
  //     }
  //   });

  //   if (editorsToInit.length === 0) {
  //     
  //     return;
  //   }

  //   // Initialize all editors at once using selector (following user's pattern)
  //   const selectors = editorsToInit.map(e => `#${e.uniqueId}`).join(', ');
  //   const imageService = new ImageUploadService(
  //     this.config.context.spHttpClient,
  //     this.config.context.pageContext.web.absoluteUrl
  //   );

  //   try {
  //     // Configuration matching user's setupEditor pattern
  //     const editorConfig = {
  //       selector: selectors,
  //       height: 400,
  //       // Added 'code' for raw HTML view and 'media' for videos (matching user's pattern)
  //       plugins: 'lists link image table code media wordcount',
  //       // Updated toolbar to include font, size, and color (matching user's pattern)
  //       toolbar: 'undo redo | fontfamily fontsize | bold italic underline forecolor backcolor | ' +
  //         'alignleft aligncenter alignright alignjustify | ' +
  //         'bullist numlist outdent indent | link image media | code',
  //       menubar: true, // Set to true if you want 'Insert' and 'Format' menus
  //       /* Image specific settings */
  //       image_title: true,
  //       automatic_uploads: true,
  //       paste_data_images: true,

  //       images_upload_handler: async (
  //         blobInfo: any,
  //         progress: (percent: number) => void
  //       ): Promise<string> => {

  //         const file = blobInfo.blob();
  //         const fileName = `${Date.now()}_${blobInfo.filename()}`;
  //         // const libraryPath1 =
  //         //   '/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/Library/Announcements';
  //         const relativeUrl = this.config.context.pageContext.web.serverRelativeUrl + '/Library/Announcements';
  //         // const libraryPath =
  //         //   '/sites/UAT-DubaiHealth/English/admin/AnnouncementSystem/Library/Announcements';

  //         return await imageService.uploadImage(
  //           file,
  //           fileName,
  //           relativeUrl
  //         );
  //       },

  //       relative_urls: false,
  //       remove_script_host: false,
  //       convert_urls: true,
  //       file_picker_types: 'image',
  //       content_style: 'body { font-family:Helvetica,Arial,sans-serif; font-size:14px }',
  //       setup: (editor: any) => {
  //         editor.on('init', () => {
  //           // Try multiple ways to get the field name
  //           let fieldName = '';
  //           const textarea = editor.getContainer().querySelector('textarea');

  //           // Method 1: data-tinymce-field attribute
  //           fieldName = textarea?.getAttribute('data-tinymce-field') || '';

  //           // Method 2: name attribute from textarea
  //           if (!fieldName) {
  //             fieldName = textarea?.getAttribute('name') || '';
  //           }

  //           // Method 3: Try to find from editor ID (format: tinymce-{fieldName}-{timestamp}-{random})
  //           if (!fieldName && editor.id) {
  //             const idMatch = editor.id.match(/^tinymce-([^-]+)-/);
  //             if (idMatch && idMatch[1]) {
  //               fieldName = idMatch[1];
  //             }
  //           }

  //           

  //           // Store field name on editor for later retrieval
  //           (editor as any)._fieldName = fieldName;

  //           // Get initial content - try multiple sources, prioritizing DOM textarea element
  //           let initialContent = '';

  //           // Strategy 1: Read directly from the textarea element in DOM (most reliable)
  //           // TinyMCE wraps the textarea, so we need to get the original textarea
  //           const originalTextarea = textarea || editor.getContainer().querySelector('textarea[name="' + fieldName + '"]') as HTMLTextAreaElement;
  //           if (originalTextarea) {
  //             // Try textarea value first (this is what we set in populateEditForm)
  //             initialContent = originalTextarea.value || '';
  //             if (initialContent && initialContent.trim()) {
  //               
  //             }

  //             // Fallback to textarea textContent/innerHTML
  //             if (!initialContent || !initialContent.trim()) {
  //               initialContent = originalTextarea.textContent || originalTextarea.innerHTML || '';
  //               if (initialContent && initialContent.trim()) {
  //                 
  //               }
  //             }

  //             // Also check data-initial-content attribute
  //             if (!initialContent || !initialContent.trim()) {
  //               const dataContent = originalTextarea.getAttribute('data-initial-content');
  //               if (dataContent) {
  //                 // Decode HTML entities (data attribute is escaped)
  //                 initialContent = dataContent
  //                   .replace(/&quot;/g, '"')
  //                   .replace(/&#39;/g, "'")
  //                   .replace(/&amp;/g, '&')
  //                   .replace(/&lt;/g, '<')
  //                   .replace(/&gt;/g, '>');
  //                 
  //               }
  //             }
  //           }

  //           // Strategy 2: Try to find textarea by name in the modal container
  //           if (!initialContent || !initialContent.trim()) {
  //             const container = editor.getContainer().closest('#dynamic-crud-modal-container') || document;
  //             const textareaByName = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
  //             if (textareaByName && textareaByName !== originalTextarea) {
  //               initialContent = textareaByName.value || textareaByName.textContent || textareaByName.innerHTML || '';
  //               if (initialContent && initialContent.trim()) {
  //                 
  //               }
  //             }
  //           }

  //           // Clean up the content - remove any empty paragraph tags that TinyMCE might add
  //           if (initialContent) {
  //             // Remove leading/trailing whitespace but preserve HTML structure
  //             initialContent = initialContent.trim();
  //           }

  //           // Set content in TinyMCE immediately (editor is ready in init event)
  //           if (initialContent && initialContent.trim()) {
  //             // Set content immediately - editor is ready in init event
  //             try {
  //               // Use setContent with format: 'raw' to preserve HTML exactly as is
  //               editor.setContent(initialContent, { format: 'raw' });
  //               

  //               // Verify and re-set if needed after a short delay
  //               setTimeout(() => {
  //                 const currentContent = editor.getContent({ format: 'raw' });
  //                 // Check if content is empty or just default empty tags
  //                 const isEmpty = !currentContent ||
  //                   currentContent.trim() === '' ||
  //                   currentContent === '<p></p>' ||
  //                   currentContent === '<p><br></p>' ||
  //                   currentContent === '<p><br data-mce-bogus="1"></p>' ||
  //                   currentContent === '<p><br data-mce-bogus="1"></p><p></p>' ||
  //                   currentContent.trim().length < initialContent.trim().length / 2; // Content significantly shorter

  //                 if (isEmpty && initialContent && initialContent.trim()) {
  //                   editor.setContent(initialContent, { format: 'raw' });
  //                   
  //                 } else if (currentContent && currentContent.trim() && currentContent.trim() !== initialContent.trim()) {
  //                   // Content exists but is different - update it to match what we expect
  //                   editor.setContent(initialContent, { format: 'raw' });
  //                   
  //                 } else {
  //                   
  //                 }
  //               }, 300);

  //               // One more check after a longer delay to ensure content persists
  //               setTimeout(() => {
  //                 const finalContent = editor.getContent({ format: 'raw' });
  //                 if (!finalContent || finalContent.trim() === '' || finalContent === '<p></p>') {
  //                   if (initialContent && initialContent.trim()) {
  //                     editor.setContent(initialContent, { format: 'raw' });
  //                     
  //                   }
  //                 }
  //               }, 500);
  //             } catch (error) {
  //               console.error('[DynamicModalService] Error setting TinyMCE content:', error);
  //               // Fallback: try again after delay
  //               setTimeout(() => {
  //                 try {
  //                   editor.setContent(initialContent, { format: 'raw' });
  //                   
  //                 } catch (retryError) {
  //                   console.error('[DynamicModalService] Error setting TinyMCE content (retry):', retryError);
  //                 }
  //               }, 300);
  //             }
  //           } else {
  //             console.warn('[DynamicModalService] ⚠️ No initial content found for TinyMCE field:', fieldName, {
  //               textareaValue: textarea?.value?.substring(0, 50),
  //               textareaTextContent: textarea?.textContent?.substring(0, 50),
  //               textareaInnerHTML: textarea?.innerHTML?.substring(0, 50),
  //               dataInitialContent: textarea?.getAttribute('data-initial-content')?.substring(0, 50)
  //             });
  //           }

  //           // ✅ Store initial content in cache
  //           if (initialContent && initialContent.trim()) {
  //             this.tinyMCEContentCache.set(fieldName, initialContent);
  //           }
  //         });

  //         // ✅ CRITICAL: Track content changes in real-time
  //         // Listen to input, change, and keyup events to capture user edits
  //         // Always update cache on user events (we no longer trigger these programmatically)
  //         editor.on('input', () => {
  //           const fieldName = (editor as any)._fieldName || '';
  //           if (fieldName) {
  //             try {
  //               const currentContent = editor.getContent({ format: 'raw' });
  //               // Always update cache - these events are only fired by user interaction
  //               this.tinyMCEContentCache.set(fieldName, currentContent);
  //               
  //             } catch (e) {
  //               console.warn('[DynamicModalService] Error getting content on input:', e);
  //             }
  //           }
  //         });

  //         editor.on('change', () => {
  //           const fieldName = (editor as any)._fieldName || '';
  //           if (fieldName) {
  //             try {
  //               const currentContent = editor.getContent({ format: 'raw' });
  //               // Always update cache - these events are only fired by user interaction
  //               this.tinyMCEContentCache.set(fieldName, currentContent);
  //               
  //             } catch (e) {
  //               console.warn('[DynamicModalService] Error getting content on change:', e);
  //             }
  //           }
  //         });

  //         editor.on('keyup', () => {
  //           const fieldName = (editor as any)._fieldName || '';
  //           if (fieldName) {
  //             try {
  //               const currentContent = editor.getContent({ format: 'raw' });
  //               // Always update cache - these events are only fired by user interaction
  //               this.tinyMCEContentCache.set(fieldName, currentContent);
  //               // Only log occasionally to avoid spam
  //               if (Math.random() < 0.1) { // Log ~10% of keyup events
  //                 
  //               }
  //             } catch (e) {
  //               // Silently ignore keyup errors
  //             }
  //           }
  //         });
  //       }
  //     };

  //     (window as any).tinymce.init(editorConfig);
  //     
  //   } catch (error) {
  //     console.error('[DynamicModalService] Error initializing TinyMCE:', error);
  //   }
  // }

  /**
   * Populate TinyMCE editors with existing content (for edit forms)
   */
  // private populateTinyMCEContent(container: HTMLElement, item: any): void {
  //   if (typeof window === 'undefined' || !(window as any).tinymce) {
  //     return;
  //   }

  //   const richTextFields = this.config.richTextFields || [];
  //   if (richTextFields.length === 0) {
  //     return;
  //   }

  //   // Wait for TinyMCE to fully initialize (longer timeout to ensure editors are ready)
  //   setTimeout(() => {
  //     richTextFields.forEach((fieldName: string) => {
  //       const fieldValue = item[fieldName];
  //       if (fieldValue) {
  //         try {
  //           // Find the textarea with this field name
  //           const textarea = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
  //           if (textarea) {
  //             const editorId = textarea.getAttribute('id');
  //             let editor = null;

  //             if (editorId) {
  //               editor = (window as any).tinymce.get(editorId);
  //             }

  //             // If not found by ID, try to find by iterating all editors
  //             if (!editor) {
  //               const allEditors = (window as any).tinymce?.editors;
  //               if (allEditors && Array.isArray(allEditors)) {
  //                 for (let i = 0; i < allEditors.length; i++) {
  //                   const ed = allEditors[i];
  //                   if (ed && ed.getContainer) {
  //                     const edFieldName = ed.getContainer().querySelector('textarea')?.getAttribute('data-tinymce-field');
  //                     if (edFieldName === fieldName) {
  //                       editor = ed;
  //                       break;
  //                     }
  //                   }
  //                 }
  //               }
  //             }

  //             if (editor) {
  //               const expectedContent = String(fieldValue).trim();
  //               const currentContent = editor.getContent({ format: 'raw' });

  //               // Always set content to ensure it matches what we expect
  //               // Check if content is empty, significantly different, or doesn't match expected
  //               const isEmpty = !currentContent ||
  //                 currentContent.trim() === '' ||
  //                 currentContent === '<p></p>' ||
  //                 currentContent === '<p><br></p>' ||
  //                 currentContent === '<p><br data-mce-bogus="1"></p>';

  //               const isDifferent = currentContent.trim() !== expectedContent.trim() &&
  //                 currentContent.trim().length < expectedContent.trim().length * 0.8; // Content is significantly shorter

  //               if (isEmpty || isDifferent) {
  //                 editor.setContent(expectedContent, { format: 'raw' });
  //                 console.log('[DynamicModalService] ✅ Force-populated TinyMCE content for field:', fieldName, {
  //                   wasEmpty: isEmpty,
  //                   wasDifferent: isDifferent,
  //                   expectedLength: expectedContent.length,
  //                   currentLength: currentContent?.length || 0
  //                 });
  //               } else {
  //                 
  //               }
  //             } else {
  //               console.warn('[DynamicModalService] Could not find TinyMCE editor for field:', fieldName, 'editorId:', editorId);
  //             }
  //           } else {
  //             console.warn('[DynamicModalService] Textarea not found for field:', fieldName);
  //           }
  //         } catch (error) {
  //           console.warn('[DynamicModalService] Error setting TinyMCE content for field:', fieldName, error);
  //         }
  //       } else {
  //         
  //       }
  //     });
  //   }, 800); // Wait longer for TinyMCE to initialize
  // }
  // private populateRichTextContent(container: HTMLElement, item: any): void {
  //   // 1. Get the list of fields that should be rich text
  //   const richTextFields = this.config.richTextFields || [];
  //   if (richTextFields.length === 0 || !item) {
  //     return;
  //   }

  //   // 2. Use a timeout to ensure the promises from .create() have resolved
  //   setTimeout(() => {
  //     richTextFields.forEach((fieldName: string) => {
  //       const rawValue = item[fieldName];
  //       const mountPoint = this.activeRichTextRoots.get(fieldName);

  //       // determine what text to render: prefer item data, but if it's missing/empty
  //       // fall back to whatever resides in the textarea (populateEditForm or previous user input)
  //       let expectedContent = '';
  //       if (rawValue !== undefined && rawValue !== null && String(rawValue).trim() !== '') {
  //         expectedContent = String(rawValue);
  //       } else {
  //         const ta = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
  //         if (ta) {
  //           expectedContent = ta.value || ta.textContent || '';
  //         }
  //       }
  //       expectedContent = expectedContent.trim();

  //       if (mountPoint && expectedContent !== undefined) {
  //         // Also update the underlying textarea for form consistency
  //         const textarea = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
  //         if (textarea) {
  //           textarea.value = expectedContent;
  //         }

  //         // Re-render the React component with new value
  //         const element = React.createElement(ReactQuill, {
  //           value: expectedContent,
  //           onChange: (value: string) => {
  //             if (textarea) {
  //               textarea.value = value;
  //               textarea.dispatchEvent(new Event('input', { bubbles: true }));
  //               textarea.dispatchEvent(new Event('change', { bubbles: true }));
  //               this.updateAnnouncementSubmitState(container);
  //             }
  //           },
  //           theme: 'snow',
  //           modules: {
  //             toolbar: [
  //               ['image', 'bold', 'italic', 'underline', 'strike'],
  //               [{ 'header': [1, 2, false] }],
  //               ['bold', 'italic', 'underline', 'strike'],
  //               [{ 'list': 'ordered' }, { 'list': 'bullet' }],
  //               ['link'],
  //               ['clean']
  //             ]
  //           }
  //         });
  //         ReactDOM.render(element, mountPoint);
  //       } else if (!mountPoint) {
  //         console.warn(`[DynamicModalService] RichText mount point not found for field: ${fieldName}`);
  //       }
  //     });

  //     // Run validation once content is loaded to enable/disable the Send button
  //     // this.updateAnnouncementSubmitState(container);

  //   }, 500); // 500ms is usually enough for CKEditor to be ready
  // }
  /**
   * Initialize custom calendars for date input fields
   * Uses the same calendar component from DahcNetwaysDynamicListing
   */
  public initializeDateCalendars(container: HTMLElement): void {
    const enableTimePicker = !!this.config.enableTimePicker;
    const calendarInputSelector = enableTimePicker
      ? 'input[type="date"], input[type="datetime-local"]'
      : 'input[type="date"]';
    const dateInputs = container.querySelectorAll(calendarInputSelector) as NodeListOf<HTMLInputElement>;
    if (dateInputs.length === 0) {
      
      return;
    }

    

    // Inject CSS to hide native calendar icon and position custom icon
    if (!document.getElementById('dahc-date-input-styles')) {
      const style = document.createElement('style');
      style.id = 'dahc-date-input-styles';
      style.textContent = `
        /* Hide native calendar icon in Chrome, Edge, Safari */
        .date-input-wrapper input[type="date"]::-webkit-calendar-picker-indicator,
        .date-input-wrapper input[type="datetime-local"]::-webkit-calendar-picker-indicator {
          display: none;
          -webkit-appearance: none;
        }
        /* Hide native calendar icon in Firefox */
        .date-input-wrapper input[type="date"],
        .date-input-wrapper input[type="datetime-local"] {
          -moz-appearance: textfield;
        }
        .date-input-wrapper input[type="date"]::-moz-calendar-picker-indicator,
        .date-input-wrapper input[type="datetime-local"]::-moz-calendar-picker-indicator {
          display: none;
        }
        /* Position wrapper relative for absolute positioning of trigger */
        .date-input-wrapper {
          position: relative;
          display: inline-block;
          width: 100%;
        }
        /* Position trigger absolutely inside the input field (right side) */
        .date-input-wrapper .date-input-trigger {
          position: absolute;
          right: 8px;
          top: 50%;
          transform: translateY(-50%);
          margin-left: 0;
          z-index: 10;
          pointer-events: auto;
        }
        /* Add padding to input to make room for icon; hide native date text */
        .date-input-wrapper input[type="date"],
        .date-input-wrapper input[type="datetime-local"] {
          padding-right: 40px;
          color: transparent !important;
          -webkit-text-fill-color: transparent !important;
        }

        /* Disabled calendar day */
        .dahc-calendar-day-disabled {
          opacity: 0.4;
          pointer-events: none;
          cursor: not-allowed;
        }
        /* Disabled date input wrapper & trigger */
        .date-input-wrapper.date-input-wrapper--disabled,
        .date-input-wrapper.date-input-wrapper--disabled * {
          cursor: not-allowed !important;
        }
        .date-input-wrapper.date-input-wrapper--disabled {
          pointer-events: none !important;
          opacity: 0.6 !important;
        }
        .date-input-wrapper.date-input-wrapper--disabled .date-input-trigger {
          pointer-events: none !important;
          cursor: not-allowed !important;
        }
        .date-input-wrapper.date-input-wrapper--disabled input {
          cursor: not-allowed !important;
          pointer-events: none !important;
        }
        /* Friendly formatted date overlay ("05 Aug 2026") */
        .date-input-display {
          position: absolute;
          left: 0;
          top: 0;
          bottom: 0;
          right: 40px;
          display: flex;
          align-items: center;
          padding: 0 12px;
          pointer-events: none;
          z-index: 5;
          font-size: 16px;
          font-weight: 400;
          color: rgba(0, 47, 112, 1);
          background: transparent;
          white-space: nowrap;
          overflow: hidden;
        }
      `;
      document.head.appendChild(style);
    }

    // Inject CSS for form loading state
    if (!document.getElementById('dahc-form-loading-styles')) {
      const style = document.createElement('style');
      style.id = 'dahc-form-loading-styles';
      style.textContent = `
        /* Loading spinner for submit button */
        .btn-loading {
          position: relative;
          pointer-events: none;
          opacity: 0.7;
        }
        .btn-loading::after {
          content: "";
          position: absolute;
          width: 16px;
          height: 16px;
          top: 50%;
          left: 50%;
          margin-left: -8px;
          margin-top: -8px;
          border: 2px solid #ffffff;
          border-top-color: transparent;
          border-radius: 50%;
          animation: spin 0.6s linear infinite;
        }
        .btn-loading .btn-text {
          opacity: 0;
        }
        @keyframes spin {
          0% { transform: rotate(0deg); }
          100% { transform: rotate(360deg); }
        }
        /* Disable form inputs during loading */
        .form-loading input,
        .form-loading textarea,
        .form-loading select,
        .form-loading button:not(.btn-loading) {
          pointer-events: none;
          opacity: 0.6;
        }
      `;
      document.head.appendChild(style);
    }

    const isArabic = this.config.isArabic || false;
    const activeCalendars = new Map<HTMLInputElement, { calendarContainer: HTMLElement; isOpen: boolean; viewDate: Date; timeHour: string; timeMinute: string; timePeriod: 'AM' | 'PM' }>();

    // Hide calendar for an input (declared early so it can be used in handlers)
    const hideCalendar = (input: HTMLInputElement): void => {
      const data = activeCalendars.get(input);
      if (data && data.isOpen) {
        data.calendarContainer.style.opacity = '0';
        setTimeout(() => {
          if (data.calendarContainer.parentElement) {
            data.calendarContainer.remove();
          }
        }, 200);
        activeCalendars.set(input, { ...data, isOpen: false });
      }
    };

    // Global click handler to close calendars when clicking outside (only add once)
    let globalClickHandlerAdded = false;
    const handleClickOutside = (e: MouseEvent): void => {
      const target = e.target as HTMLElement;
      // Check if click is inside any calendar container, wrapper, or trigger
      const clickedCalendar = target.closest('.dahc-calendar-container') ||
        target.closest('.dahc-calendar-wrapper') ||
        target.closest('.dahc-custom-calendar-card');
      const clickedDateWrapper = target.closest('.date-input-wrapper');
      const clickedTrigger = target.closest('.date-input-trigger');

      // Only close if click is truly outside calendar, wrapper, and trigger
      if (!clickedCalendar && !clickedDateWrapper && !clickedTrigger) {
        // Close all open calendars
        activeCalendars.forEach((data, input) => {
          if (data.isOpen) {
            hideCalendar(input);
          }
        });
      }
    };

    // Global Escape key handler (only add once)
    let globalEscapeHandlerAdded = false;
    const handleEscapeKey = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        activeCalendars.forEach((data, input) => {
          if (data.isOpen) {
            hideCalendar(input);
          }
        });
      }
    };

    // Helper to convert to Arabic numerals
    const toArabicNumerals = (value: any): string => {
      const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
      return value.toString().replace(/[0-9]/g, (d: any) => arabicDigits[parseInt(d)]);
    };

    // Helper to format date for input value (yyyy-MM-dd)
    const formatDateForInput = (date: Date): string => {
      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');
      return `${year}-${month}-${day}`;
    };

    const formatDateTimeForInput = (date: Date): string => {
      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');
      const hours = String(date.getHours()).padStart(2, '0');
      const minutes = String(date.getMinutes()).padStart(2, '0');
      return `${year}-${month}-${day}T${hours}:${minutes}`;
    };

    // Helper to format date for friendly display ("05 Aug 2026")
    const formatDateForDisplay = (date: Date): string => {
      const monthsShort = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      const monthsAR = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
      const day = String(date.getDate()).padStart(2, '0');
      const month = date.getMonth();
      const year = date.getFullYear();
      const monthName = isArabic ? monthsAR[month] : monthsShort[month];
      let result = `${day} ${monthName} ${year}`;
      if (isArabic) {
        const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
        result = result.replace(/[0-9]/g, (d) => arabicDigits[parseInt(d)]);
      }
      return result;
    };

    const formatDateTimeForDisplay = (date: Date): string => {
      const base = formatDateForDisplay(date);
      const hours24 = date.getHours();
      const minutes = String(date.getMinutes()).padStart(2, '0');
      const period = hours24 >= 12 ? 'PM' : 'AM';
      const hours12 = hours24 % 12 || 12;
      return `${base} ${String(hours12).padStart(2, '0')}:${minutes} ${period}`;
    };

    const getTimePartsFromDate = (date: Date): { hour: string; minute: string; period: 'AM' | 'PM' } => {
      const hours24 = date.getHours();
      return {
        hour: String(hours24 % 12 || 12).padStart(2, '0'),
        minute: String(date.getMinutes()).padStart(2, '0'),
        period: hours24 >= 12 ? 'PM' : 'AM'
      };
    };

    const combineDateAndTime = (date: Date, hour: string, minute: string, period: 'AM' | 'PM'): string => {
      const combined = new Date(date);
      let hours = Number(hour) || 12;
      const minutes = Number(minute) || 0;
      hours = period === 'AM' ? (hours === 12 ? 0 : hours) : (hours === 12 ? 12 : hours + 12);
      combined.setHours(hours, minutes, 0, 0);
      return formatDateTimeForInput(combined);
    };

    // Helper to parse input value to Date
    const parseInputValue = (value: string): Date | null => {
      if (!value) return null;
      const normalized = value.includes('T') ? value : `${value}T00:00:00`;
      const date = new Date(normalized);
      if (isNaN(date.getTime())) return null;
      // Reject dates whose year falls outside a sane calendar range so that
      // untrusted input.value cannot drive downstream date math into edge states.
      const year = date.getFullYear();
      if (year < 1900 || year > 2100) return null;
      return date;
    };

    const normalizeFieldKey = (v: string): string => (v || '').toLowerCase().trim();

    const getFieldValue = (fieldNameOrId: string): string => {
      const key = normalizeFieldKey(fieldNameOrId);
      const el = container.querySelector(`[name="${fieldNameOrId}"], #${fieldNameOrId}`) as HTMLInputElement | HTMLSelectElement | null;
      if (el) return (el as any).value || '';

      const all = container.querySelectorAll('input, select, textarea') as NodeListOf<HTMLElement>;
      for (const node of Array.from(all)) {
        const name = normalizeFieldKey((node as any).name || '');
        const id = normalizeFieldKey((node as any).id || '');
        if (name === key || id === key) {
          return ((node as any).value || '') as string;
        }
      }
      return '';
    };

    const getDateField = (fieldNameOrId: string): HTMLInputElement | null => {
      const key = normalizeFieldKey(fieldNameOrId);
      const direct = container.querySelector(`[name="${fieldNameOrId}"], #${fieldNameOrId}`) as HTMLInputElement | null;
      if (direct && (direct.type === 'date' || direct.type === 'datetime-local')) return direct;

      const allDates = container.querySelectorAll(calendarInputSelector) as NodeListOf<HTMLInputElement>;
      for (const d of Array.from(allDates)) {
        const name = normalizeFieldKey(d.name || '');
        const id = normalizeFieldKey(d.id || '');
        if (name === key || id === key) return d;
      }
      return null;
    };

    const toDateOnly = (d: Date): Date => new Date(d.getFullYear(), d.getMonth(), d.getDate());

    const parseInputMinMax = (input: HTMLInputElement): { min?: Date; max?: Date } => {
      const min = input.min ? parseInputValue(input.min) : null;
      const max = input.max ? parseInputValue(input.max) : null;
      return {
        min: min ? toDateOnly(min) : undefined,
        max: max ? toDateOnly(max) : undefined
      };
    };

    const setDisabled = (el: HTMLInputElement | HTMLSelectElement | null, disabled: boolean): void => {
      if (!el) return;
      el.disabled = disabled;
      if (disabled) {
        (el as HTMLElement).setAttribute('aria-disabled', 'true');
      } else {
        (el as HTMLElement).removeAttribute('aria-disabled');
      }

      // Handle custom date picker wrapper
      if (el instanceof HTMLInputElement && (el.type === 'date' || el.type === 'datetime-local')) {
        const wrapper = el.parentElement?.classList.contains('date-input-wrapper')
          ? el.parentElement
          : el.closest('.date-input-wrapper');
        if (wrapper) {
          if (disabled) {
            wrapper.classList.add('date-input-wrapper--disabled');
            (wrapper as HTMLElement).style.pointerEvents = 'none';
            (wrapper as HTMLElement).style.cursor = 'not-allowed';
            (wrapper as HTMLElement).style.opacity = '0.6';
          } else {
            wrapper.classList.remove('date-input-wrapper--disabled');
            (wrapper as HTMLElement).style.pointerEvents = '';
            (wrapper as HTMLElement).style.cursor = '';
            (wrapper as HTMLElement).style.opacity = '1';
          }
        }
        if (disabled) {
          el.style.cursor = 'not-allowed';
          el.style.opacity = '0.6';
          hideCalendar(el);
        } else {
          el.style.cursor = '';
          el.style.opacity = '1';
        }
      }

      // If this <select> has been converted to a StaffIdeas custom dropdown,
      // keep the visible button state in sync with the hidden original select.
      if (el instanceof HTMLSelectElement && (el as any).dataset?.staffIdeasDropdown === 'true') {
        const siblingDropdown = el.nextElementSibling as HTMLElement | null;
        const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
          ? siblingDropdown
          : (el.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

        if (dropdown) {
          const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
          if (btn) {
            btn.disabled = disabled;
          }
          if (disabled) {
            dropdown.classList.add('custom-dropdown--disabled');
          } else {
            dropdown.classList.remove('custom-dropdown--disabled');
          }
        }
      }
    };

    const setRequired = (el: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null, required: boolean): void => {
      if (!el) return;
      if (required) {
        el.setAttribute('required', 'required');
        el.required = true;
      } else {
        el.removeAttribute('required');
        el.removeAttribute('data-was-required');
        el.required = false;
      }
    };

    const setRequiredIndicator = (fieldNameOrId: string, required: boolean): void => {
      const key = (fieldNameOrId || '').trim();
      if (!key) return;

      const label = (container.querySelector(`label[for="${key}"]`) ||
        container.querySelector(`label[for="${key.toLowerCase()}"]`) ||
        container.querySelector(`label[for="${key.toUpperCase()}"]`)) as HTMLLabelElement | null;

      if (!label) return;

      const existing = label.querySelector('span.dynamic-required-asterisk') as HTMLSpanElement | null;
      if (required) {
        if (!existing) {
          const star = document.createElement('span');
          star.className = 'dynamic-required-asterisk text-danger';
          star.textContent = '*';
          star.style.marginLeft = '4px';
          label.appendChild(star);
        }
      } else if (existing) {
        existing.remove();
      }
    };

    const setStaffIdeasValidationUI = (selectEl: HTMLSelectElement, isInvalid: boolean, message?: string): void => {
      const siblingDropdown = selectEl.nextElementSibling as HTMLElement | null;
      const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
        ? siblingDropdown
        : (selectEl.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

      if (!dropdown) return;

      const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
      if (btn) {
        if (isInvalid) {
          btn.classList.add('is-invalid');
        } else {
          btn.classList.remove('is-invalid');
        }
      }

      const fieldKey = (selectEl.name || selectEl.id || '').trim();
      const errorId = fieldKey ? `staffideas-error-${fieldKey}` : '';
      const existing = errorId ? (dropdown.querySelector(`#${errorId}`) as HTMLElement | null) : (dropdown.querySelector('.staffideas-invalid-feedback') as HTMLElement | null);

      if (!isInvalid) {
        if (existing) existing.remove();
        dropdown.style.outline = '';
        dropdown.style.outlineOffset = '';
        return;
      }

      dropdown.style.outline = '2px solid #dc3545';
      dropdown.style.outlineOffset = '2px';

      const feedback = existing || document.createElement('div');
      if (!existing) {
        feedback.className = 'staffideas-invalid-feedback invalid-feedback';
        feedback.style.display = 'block';
        if (errorId) feedback.id = errorId;
        dropdown.appendChild(feedback);
      }
      feedback.textContent = message || (this.config.isArabic ? 'هذا الحقل مطلوب' : 'This field is required');
    };

    const clearFieldValue = (el: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null): void => {
      if (!el) return;
      // Clear value when the field becomes not-applicable (disabled/not required)
      const prevValue = (el as any).value;
      if (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement) {
        el.value = '';
        if (el instanceof HTMLInputElement && (el.type === 'date' || el.type === 'datetime-local')) {
          const displayEl = el.parentElement?.querySelector('.date-input-display') as HTMLElement | null;
          if (displayEl) {
            displayEl.textContent = '';
          }
        }
      } else if (el instanceof HTMLSelectElement) {
        el.value = '';
      }
      const nextValue = (el as any).value;
      if (String(prevValue ?? '') !== String(nextValue ?? '')) {
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
      }
    };

    const setVisibleRequired = (input: HTMLInputElement | null, visible: boolean, required: boolean): void => {
      if (!input) return;
      const dateWrapper = input.closest('.date-input-wrapper') || input.parentElement;
      const containerWrapper = input.closest('#closedOnWrapper') ||
        input.closest('[class*="col-"]') ||
        input.closest('.ms-Grid-col') ||
        input.closest('.form-group') ||
        input.closest('.ms-Grid-row') ||
        input.closest('.mb-3') ||
        dateWrapper;
      if (containerWrapper && containerWrapper instanceof HTMLElement) {
        containerWrapper.style.display = visible ? '' : 'none';
      }
      if (dateWrapper && dateWrapper instanceof HTMLElement && dateWrapper !== containerWrapper) {
        dateWrapper.style.display = visible ? '' : 'none';
      }
      input.required = required;
      if (required) {
        input.setAttribute('required', 'required');
      } else {
        input.removeAttribute('required');
        input.removeAttribute('data-required-from-list');
        input.removeAttribute('aria-required');
      }
      if (!visible) {
        // Do not clear input.value when disappearing so value is preserved
        input.setCustomValidity('');
        this.clearFieldError(input);
      } else {
        // When appearing, ensure the friendly display overlay reflects the preserved value
        if (input.value) {
          const displayEl = input.parentElement?.querySelector('.date-input-display') as HTMLElement | null;
          if (displayEl) {
            const parsed = parseInputValue(input.value);
            if (parsed) {
              displayEl.textContent = enableTimePicker
                ? formatDateTimeForDisplay(parsed)
                : formatDateForDisplay(parsed);
            }
          }
        }
      }
    };

    let isApplyingBusinessRules = false;

    const applyBusinessRules = (): void => {
      if (isApplyingBusinessRules) {
        return;
      }

      isApplyingBusinessRules = true;
      try {
        // ClosedOn show/required when Status=Closed
        const statusVal = getFieldValue('Status') || getFieldValue('CaseStatus') || getFieldValue('Case_x0020_Status');
        const closedOnInput = getDateField('ClosedOn') || getDateField('ClosedDate') || getDateField('Closed_x0020_On');
        const isClosed = normalizeFieldKey(statusVal) === 'closed';
        setVisibleRequired(closedOnInput, isClosed, isClosed);
        setRequiredIndicator('ClosedOn', isClosed);
        setRequiredIndicator('ClosedDate', isClosed);
        setRequiredIndicator('Closed_x0020_On', isClosed);
        if (closedOnInput) {
          if (!isClosed) {
            closedOnInput.setCustomValidity('');
            this.clearFieldError(closedOnInput);
          } else if (!closedOnInput.value || String(closedOnInput.value).trim() === '') {
            const reqMsg = this.config.isArabic ? 'هذا الحقل مطلوب' : 'This field is required';
            closedOnInput.setCustomValidity(reqMsg);
          } else {
            closedOnInput.setCustomValidity('');
            this.clearFieldError(closedOnInput);
          }
        }

        // ReceivedOn max = today
        const receivedOnInput = getDateField('ReceivedOn');
        if (receivedOnInput) {
          const today = toDateOnly(new Date());
          receivedOnInput.max = formatDateForInput(today);
        }

        // Disable fields until Decision=Approved
        const decisionVal = getFieldValue('Decision');
        const normDecision = normalizeFieldKey(decisionVal);
        const isApproved = normDecision === 'approved';
        const isDecisionEmpty = !decisionVal || normDecision === '' || normDecision === 'select decision' || normDecision === '-- select decision --';
        const hasDecision = !isDecisionEmpty;

        const implementationStatusEl = (container.querySelector('[name="ImplementationStatus"], #ImplementationStatus') as HTMLInputElement | HTMLSelectElement | null);
        const beReadyByInput = getDateField('BeReadyBy');
        setDisabled(implementationStatusEl, !isApproved);
        setDisabled(beReadyByInput, !isApproved);

        // When Decision=Approved, fields must be enabled AND mandatory
        setRequired(implementationStatusEl, isApproved);
        setRequired(beReadyByInput, isApproved);

        setRequiredIndicator('ImplementationStatus', isApproved);
        setRequiredIndicator('BeReadyBy', isApproved);

        // Patient Reply is mandatory when Decision is anything other than "Select Decision" (empty)
        const patientReplyEl = (container.querySelector('[name="PatientReply"], #PatientReply') as HTMLTextAreaElement | HTMLInputElement | null);
        if (patientReplyEl) {
          setRequired(patientReplyEl, hasDecision);
          setRequiredIndicator('PatientReply', hasDecision);
          if (!hasDecision) {
            patientReplyEl.setCustomValidity('');
            this.clearFieldError(patientReplyEl);
          }
        }

        // Clear validation UI when field becomes not required
        if (implementationStatusEl instanceof HTMLSelectElement && !isApproved) {
          setStaffIdeasValidationUI(implementationStatusEl, false);
        }

        const receivedOnInputForValidation = getDateField('ReceivedOn');
        if (beReadyByInput) {
          if (!isApproved) {
            beReadyByInput.setCustomValidity('');
            this.clearFieldError(beReadyByInput);
          } else if (!beReadyByInput.value) {
            const reqMsg = this.config.isArabic ? 'هذا الحقل مطلوب' : 'This field is required';
            beReadyByInput.setCustomValidity(reqMsg);
          } else if (receivedOnInputForValidation?.value) {
            const beReadyDt = new Date(beReadyByInput.value);
            const receivedDt = new Date(receivedOnInputForValidation.value);
            if (!isNaN(beReadyDt.getTime()) && !isNaN(receivedDt.getTime()) && beReadyDt <= receivedDt) {
              beReadyByInput.setCustomValidity('Be Ready By must be greater than Received On');
            } else {
              beReadyByInput.setCustomValidity('');
            }
          } else {
            beReadyByInput.setCustomValidity('');
          }
        }

        // If Decision changes away from Approved, clear values to avoid stale data
        if (!isApproved) {
          clearFieldValue(implementationStatusEl);
          clearFieldValue(beReadyByInput);
        }
      } finally {
        isApplyingBusinessRules = false;
      }
    };

    // Render calendar HTML
    const renderCalendar = (viewDate: Date, selectedDate: Date | null, input: HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM' }): string => {
      const year = viewDate.getFullYear();
      const month = viewDate.getMonth();
      const firstDay = new Date(year, month, 1);
      const lastDay = new Date(year, month + 1, 0);
      const clampLoopBound = (value: number, max: number): number => {
        if (!Number.isSafeInteger(value)) {
          return 0;
        }

        return Math.min(Math.max(value, 0), max);
      };
      const daysInMonth = clampLoopBound(lastDay.getDate(), 31);
      const startingDayOfWeek = firstDay.getDay();
      const adjustedStartingDay = startingDayOfWeek === 0 ? 6 : startingDayOfWeek - 1;

      const prevMonth = new Date(year, month - 1, 0);
      const daysInPrevMonth = clampLoopBound(prevMonth.getDate(), 31);
      const trailingDays: number[] = [];
      for (let i = adjustedStartingDay - 1; i >= 0; i--) {
        trailingDays.push(daysInPrevMonth - i);
      }

      const currentMonthDays: number[] = [];
      for (let i = 1; i <= daysInMonth; i++) {
        currentMonthDays.push(i);
      }

      const remainingCells = clampLoopBound(42 - (trailingDays.length + currentMonthDays.length), 42);
      const leadingDays: number[] = [];
      for (let i = 1; i <= remainingCells; i++) {
        leadingDays.push(i);
      }

      const dayNames = isArabic
        ? ['الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت', 'الأحد']
        : ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sat', 'Su'];

      const monthNames = isArabic
        ? ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر']
        : ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

      const monthName = monthNames[month];
      const displayYear = isArabic ? toArabicNumerals(year) : year;

      const isSelected = (day: number, isPrev: boolean, isNext: boolean): boolean => {
        if (isPrev || isNext || !selectedDate) return false;
        const checkDate = new Date(year, month, day);
        return checkDate.toDateString() === selectedDate.toDateString();
      };

      const isToday = (day: number, isPrev: boolean, isNext: boolean): boolean => {
        if (isPrev || isNext) return false;
        const checkDate = new Date(year, month, day);
        const today = new Date();
        return checkDate.toDateString() === today.toDateString();
      };

      const { min, max } = parseInputMinMax(input);
      const isDisabledDay = (date: Date): boolean => {
        const d = toDateOnly(date);
        if (min && d.getTime() < min.getTime()) return true;
        if (max && d.getTime() > max.getTime()) return true;
        return false;
      };

      const calendarId = `calendar-${input.name || input.id || Date.now()}`;

      return `
        <div class="dahc-custom-calendar-card" id="${calendarId}">
          <div class="dahc-calendar-header">
            <button type="button" class="dahc-calendar-nav-btn dahc-calendar-nav-prev" data-action="prev">
              <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M10 12L6 8L10 4" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
              </svg>
            </button>
            <div class="dahc-calendar-month-year">${monthName} ${displayYear}</div>
            <button type="button" class="dahc-calendar-nav-btn dahc-calendar-nav-next" data-action="next">
              <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M6 4L10 8L6 12" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
              </svg>
            </button>
          </div>
          <div class="dahc-calendar-weekdays">
            ${dayNames.map(day => `<div class="dahc-calendar-weekday">${day}</div>`).join('')}
          </div>
          <div class="dahc-calendar-grid">
            ${trailingDays.map(day => {
        const date = new Date(year, month - 1, day);
        const disabled = isDisabledDay(date);
        return `<div class="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-prev ${disabled ? 'dahc-calendar-day-disabled' : ''}" data-date="${formatDateForInput(date)}" ${disabled ? 'data-disabled="true"' : ''}>
                <span class="dahc-calendar-day-number">${isArabic ? toArabicNumerals(day) : day}</span>
              </div>`;
      }).join('')}
            ${currentMonthDays.map(day => {
        const date = new Date(year, month, day);
        const selected = isSelected(day, false, false);
        const today = !!selectedDate && isToday(day, false, false);
        const disabled = isDisabledDay(date);
        return `<div class="dahc-calendar-day ${selected ? 'dahc-calendar-day-selected' : ''} ${today ? 'dahc-calendar-day-today' : ''} ${disabled ? 'dahc-calendar-day-disabled' : ''}" data-date="${formatDateForInput(date)}" ${disabled ? 'data-disabled="true"' : ''}>
                <span class="dahc-calendar-day-number">${isArabic ? toArabicNumerals(day) : day}</span>
                ${today ? '<span class="dahc-calendar-day-today-dot"></span>' : ''}
              </div>`;
      }).join('')}
            ${leadingDays.map(day => {
        const date = new Date(year, month + 1, day);
        const disabled = isDisabledDay(date);
        return `<div class="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-next ${disabled ? 'dahc-calendar-day-disabled' : ''}" data-date="${formatDateForInput(date)}" ${disabled ? 'data-disabled="true"' : ''}>
                <span class="dahc-calendar-day-number">${isArabic ? toArabicNumerals(day) : day}</span>
              </div>`;
      }).join('')}
          </div>
          ${enableTimePicker ? `
          <div class="dahc-calendar-footer" style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:12px;border-top:1px solid #E5EBF0">
            <select class="dahc-calendar-time-select" data-time-part="hour" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              ${Array.from({ length: 12 }, (_, index) => String(index + 1).padStart(2, '0')).map((hour) => `<option value="${hour}" ${hour === timeParts.hour ? 'selected' : ''}>${hour}</option>`).join('')}
            </select>
            <select class="dahc-calendar-time-select" data-time-part="minute" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              ${['00', '15', '30', '45'].map((minute) => `<option value="${minute}" ${minute === timeParts.minute ? 'selected' : ''}>${minute}</option>`).join('')}
            </select>
            <select class="dahc-calendar-time-select" data-time-part="period" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              <option value="AM" ${timeParts.period === 'AM' ? 'selected' : ''}>AM</option>
              <option value="PM" ${timeParts.period === 'PM' ? 'selected' : ''}>PM</option>
            </select>
            <button type="button" class="btn btn-sm btn-primary dahc-calendar-time-apply" style="margin-left:auto">${isArabic ? 'تطبيق' : 'Apply'}</button>
          </div>
          ` : ''}
        </div>
      `;
    };

    // Update calendar position
    const updateCalendarPosition = (calendarContainer: HTMLElement, trigger: HTMLElement): void => {
      const rect = trigger.getBoundingClientRect();
      const calendar = calendarContainer.querySelector('.dahc-custom-calendar-card') as HTMLElement;
      if (!calendar) return;

      let calendarWidth = calendar.offsetWidth || 350;
      let calendarHeight = calendar.offsetHeight || 400;
      if (calendarWidth === 0 || calendarHeight === 0) {
        calendar.style.display = 'block';
        void calendar.offsetHeight; // Force reflow
        calendarWidth = calendar.offsetWidth || 350;
        calendarHeight = calendar.offsetHeight || 400;
      }

      const gap = 4;
      const padding = 16;
      const viewportHeight = window.innerHeight;
      const viewportWidth = window.innerWidth;

      let top = rect.bottom + gap;
      // Move calendar slightly higher
      const verticalOffset = 10;
      top = top - verticalOffset;
      const topAbove = rect.top - calendarHeight - gap;
      const calendarBottom = top + calendarHeight;
      const maxAllowedBottom = viewportHeight - padding;

      if (calendarBottom > maxAllowedBottom) {
        if (topAbove >= padding) {
          top = rect.top - calendarHeight - gap;
        } else {
          top = viewportHeight - calendarHeight - padding;
        }
      }

      const maxTop = viewportHeight - calendarHeight - padding;
      top = Math.max(padding, Math.min(top, maxTop));

      const calendarBottomFinal = top + calendarHeight;
      if (calendarBottomFinal > rect.top && top < rect.bottom) {
        if (top < rect.top) {
          top = rect.top - calendarHeight - gap;
          top = Math.max(padding, top);
        } else {
          top = rect.bottom + gap;
          top = Math.min(maxTop, top);
        }
      }

      const triggerCenterX = rect.left + (rect.width / 2);
      let left = triggerCenterX - (calendarWidth / 2);

      // Shift calendar a bit to the left to better fit within the modal layout.
      const horizontalOffset = 150;
      left = left - horizontalOffset;
      const maxLeft = viewportWidth - calendarWidth - padding;
      const minLeft = padding;
      left = Math.max(minLeft, Math.min(left, maxLeft));

      calendarContainer.style.top = `${Math.round(top)}px`;
      calendarContainer.style.left = `${Math.round(left)}px`;
    };

    // Show calendar for an input
    const showCalendar = (input: HTMLInputElement): void => {
      if (input.disabled) {
        return;
      }
      // Close all other calendars first
      activeCalendars.forEach((data, otherInput) => {
        if (otherInput !== input && data.isOpen) {
          hideCalendar(otherInput);
        }
      });

      const currentValue = parseInputValue(input.value);
      // Keep empty inputs truly unselected; only use today as the initial visible month.
      const existingState = activeCalendars.get(input);
      const viewDate = existingState?.viewDate || currentValue || new Date();
      const timeParts = currentValue
        ? getTimePartsFromDate(currentValue)
        : {
          hour: existingState?.timeHour || '12',
          minute: existingState?.timeMinute || '00',
          period: existingState?.timePeriod || 'AM'
        };

      // Create or get calendar container
      let calendarContainer = document.getElementById(`calendar-container-${input.name || input.id}`) as HTMLElement;
      if (!calendarContainer) {
        calendarContainer = document.createElement('div');
        calendarContainer.id = `calendar-container-${input.name || input.id}`;
        calendarContainer.className = 'dahc-calendar-container';
        calendarContainer.style.cssText = 'position: fixed; z-index: 10000; pointer-events: none; opacity: 0;';
        document.body.appendChild(calendarContainer);
      }

      const calendarWrapper = document.createElement('div');
      calendarWrapper.className = 'dahc-calendar-wrapper';
      calendarWrapper.style.cssText = `pointer-events: auto; dir: ${isArabic ? 'rtl' : 'ltr'}`;
      calendarWrapper.innerHTML = renderCalendar(viewDate, currentValue, input, timeParts);
      calendarContainer.innerHTML = '';
      calendarContainer.appendChild(calendarWrapper);

      // Prevent clicks inside calendar from closing it
      calendarWrapper.addEventListener('click', (e) => {
        e.stopPropagation();
      });

      // Position calendar
      const trigger = input.parentElement?.querySelector('.date-input-trigger') as HTMLElement || input;
      updateCalendarPosition(calendarContainer, trigger);

      // Make visible
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          updateCalendarPosition(calendarContainer, trigger);
          calendarContainer.style.opacity = '1';
        });
      });

      // Attach event listeners
      const calendarId = `calendar-${input.name || input.id || Date.now()}`;
      const calendarEl = calendarContainer.querySelector(`#${calendarId}`) as HTMLElement;

      const syncCalendarValue = (selectedDate: Date, hour: string, minute: string, period: 'AM' | 'PM'): void => {
        const value = enableTimePicker
          ? combineDateAndTime(selectedDate, hour, minute, period)
          : formatDateForInput(selectedDate);
        input.value = value;
        const displayEl = input.parentElement?.querySelector('.date-input-display') as HTMLElement | null;
        if (displayEl) {
          const parsed = parseInputValue(value);
          if (parsed) {
            displayEl.textContent = enableTimePicker
              ? formatDateTimeForDisplay(parsed)
              : formatDateForDisplay(parsed);
          }
        }
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
      };

      // Month navigation
      calendarEl.querySelectorAll('.dahc-calendar-nav-btn').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const action = (btn as HTMLElement).dataset.action;
          const newViewDate = new Date(viewDate);
          if (action === 'prev') {
            newViewDate.setMonth(newViewDate.getMonth() - 1);
          } else if (action === 'next') {
            newViewDate.setMonth(newViewDate.getMonth() + 1);
          }
          activeCalendars.set(input, {
            calendarContainer,
            isOpen: true,
            viewDate: newViewDate,
            timeHour: timeParts.hour,
            timeMinute: timeParts.minute,
            timePeriod: timeParts.period
          });
          showCalendar(input); // Re-render with new view date
        });
      });

      // Date selection
      calendarEl.querySelectorAll('.dahc-calendar-day').forEach(dayEl => {
        dayEl.addEventListener('click', (e) => {
          e.stopPropagation();
          const isDisabled = (dayEl as HTMLElement).dataset.disabled === 'true' || dayEl.classList.contains('dahc-calendar-day-disabled');
          if (isDisabled) {
            return;
          }
          const dateStr = (dayEl as HTMLElement).dataset.date;
          if (dateStr) {
            const selectedDate = parseInputValue(dateStr);
            if (!selectedDate) return;

            const selectedHour = (calendarEl.querySelector('[data-time-part="hour"]') as HTMLSelectElement | null)?.value || timeParts.hour;
            const selectedMinute = (calendarEl.querySelector('[data-time-part="minute"]') as HTMLSelectElement | null)?.value || timeParts.minute;
            const selectedPeriod = ((calendarEl.querySelector('[data-time-part="period"]') as HTMLSelectElement | null)?.value || timeParts.period) as 'AM' | 'PM';

            activeCalendars.set(input, {
              calendarContainer,
              isOpen: true,
              viewDate: selectedDate,
              timeHour: selectedHour,
              timeMinute: selectedMinute,
              timePeriod: selectedPeriod
            });

            syncCalendarValue(selectedDate, selectedHour, selectedMinute, selectedPeriod);

            if (enableTimePicker) {
              showCalendar(input);
            } else {
              hideCalendar(input);
            }
          }
        });
      });

      if (enableTimePicker) {
        const hourSelect = calendarEl.querySelector('[data-time-part="hour"]') as HTMLSelectElement | null;
        const minuteSelect = calendarEl.querySelector('[data-time-part="minute"]') as HTMLSelectElement | null;
        const periodSelect = calendarEl.querySelector('[data-time-part="period"]') as HTMLSelectElement | null;
        const applyBtn = calendarEl.querySelector('.dahc-calendar-time-apply') as HTMLButtonElement | null;

        const updateTimeState = (): void => {
          const selectedDate = parseInputValue(input.value) || currentValue || viewDate;
          if (!selectedDate) return;
          const selectedHour = hourSelect?.value || timeParts.hour;
          const selectedMinute = minuteSelect?.value || timeParts.minute;
          const selectedPeriod = (periodSelect?.value || timeParts.period) as 'AM' | 'PM';

          activeCalendars.set(input, {
            calendarContainer,
            isOpen: true,
            viewDate: selectedDate,
            timeHour: selectedHour,
            timeMinute: selectedMinute,
            timePeriod: selectedPeriod
          });
          syncCalendarValue(selectedDate, selectedHour, selectedMinute, selectedPeriod);
        };

        hourSelect?.addEventListener('change', updateTimeState);
        minuteSelect?.addEventListener('change', updateTimeState);
        periodSelect?.addEventListener('change', updateTimeState);
        applyBtn?.addEventListener('click', (e) => {
          e.preventDefault();
          e.stopPropagation();
          updateTimeState();
          hideCalendar(input);
        });
      }

      activeCalendars.set(input, {
        calendarContainer,
        isOpen: true,
        viewDate,
        timeHour: timeParts.hour,
        timeMinute: timeParts.minute,
        timePeriod: timeParts.period
      });
    };

    // Initialize each date input
    dateInputs.forEach((input) => {
      // Apply rules before wiring calendar for this input (sets min/max, show/hide, etc.)
      applyBusinessRules();

      // Wrap input with calendar trigger
      if (input.parentElement?.classList.contains('date-input-wrapper')) {
        return; // Already wrapped
      }

      if (enableTimePicker && input.type === 'date') {
        input.type = 'datetime-local';
        input.step = '60';
      }

      const wrapper = document.createElement('div');
      wrapper.className = 'date-input-wrapper';

      const trigger = document.createElement('div');
      trigger.className = 'date-input-trigger';
      trigger.style.cssText = 'cursor: pointer; display: flex; align-items: center;';
      trigger.innerHTML = `
        <svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg" style="pointer-events: none;">
          <path d="M7.16663 2.16669V5.50002" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M13.8334 2.16669V5.50002" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M3 8.83331H18" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
        </svg>
      `;

      input.parentElement?.insertBefore(wrapper, input);
      wrapper.appendChild(input);
      wrapper.appendChild(trigger);

      // Add friendly date display span (shows "dd MMM yyyy" overlaid on the transparent date input)
      const displaySpan = document.createElement('span');
      displaySpan.className = 'date-input-display';
      displaySpan.setAttribute('aria-hidden', 'true');
      // If input already has a value (edit mode), initialize the display span
      if (input.value) {
        const parsed = parseInputValue(input.value);
        if (parsed) {
          displaySpan.textContent = enableTimePicker
            ? formatDateTimeForDisplay(parsed)
            : formatDateForDisplay(parsed);
        }
      }
      wrapper.appendChild(displaySpan);

      // Keep native date UI inert; values are set only through the custom calendar.
      input.readOnly = true;

      // Prevent native date segment focus/selection (blue highlight) before click fires.
      input.addEventListener('mousedown', (e) => {
        e.preventDefault();
      });
      input.addEventListener('pointerdown', (e) => {
        e.preventDefault();
      });
      input.addEventListener('touchstart', (e) => {
        e.preventDefault();
      }, { passive: false });

      // Prevent native date picker from opening
      input.addEventListener('click', (e) => {
        if (input.disabled) {
          e.preventDefault();
          e.stopPropagation();
          return;
        }
        // Don't prevent default if clicking on the trigger area
        const target = e.target as HTMLElement;
        if (target.closest('.date-input-trigger')) {
          return; // Let trigger handle it
        }
        e.preventDefault();
        e.stopPropagation();
        const data = activeCalendars.get(input);
        if (data && data.isOpen) {
          hideCalendar(input);
        } else {
          showCalendar(input);
        }
      });

      input.addEventListener('focus', (e) => {
        e.preventDefault();
        // Blur immediately to suppress the native date picker keyboard popup on mobile.
        // Do NOT call showCalendar here — the 'click' handler opens the calendar.
        // Calling showCalendar on focus then hideCalendar on click (because isOpen=true)
        // is exactly what causes the flash-and-close behaviour on desktop.
        input.blur();
      });

      // Prevent native date picker on keydown
      input.addEventListener('keydown', (e) => {
        if (input.disabled) {
          e.preventDefault();
          return;
        }
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          const data = activeCalendars.get(input);
          if (data && data.isOpen) {
            hideCalendar(input);
          } else {
            showCalendar(input);
          }
        }
      });

      // Add click handler to trigger
      trigger.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (input.disabled) {
          return;
        }
        const data = activeCalendars.get(input);
        if (data && data.isOpen) {
          hideCalendar(input);
        } else {
          applyBusinessRules();
          showCalendar(input);
        }
      });

      // Add global click handler only once
      if (!globalClickHandlerAdded) {
        document.addEventListener('click', handleClickOutside, true);
        globalClickHandlerAdded = true;
      }

      // Add global Escape key handler only once
      if (!globalEscapeHandlerAdded) {
        document.addEventListener('keydown', handleEscapeKey);
        globalEscapeHandlerAdded = true;
      }

      // Wire dependent-field rules only once per container
      if (!(container as any).dataset?.dahcRulesWired) {
        (container as any).dataset.dahcRulesWired = 'true';

        const statusEl = (container.querySelector('[name="Status"], #Status, [name="CaseStatus"], #CaseStatus, [name="Case_x0020_Status"], #Case_x0020_Status') as HTMLInputElement | HTMLSelectElement | null);
        const decisionEl = (container.querySelector('[name="Decision"], #Decision') as HTMLInputElement | HTMLSelectElement | null);
        const receivedOnEl = (container.querySelector('[name="ReceivedOn"], #ReceivedOn') as HTMLInputElement | null);
        const beReadyByEl = (container.querySelector('[name="BeReadyBy"], #BeReadyBy') as HTMLInputElement | null);

        const onRulesChange = (): void => {
          applyBusinessRules();

          // If an open calendar belongs to a field that became constrained or disabled, re-render or close it
          activeCalendars.forEach((data, openInput) => {
            if (data.isOpen) {
              if (openInput.disabled) {
                hideCalendar(openInput);
              } else {
                showCalendar(openInput);
              }
            }
          });

          const formEl = (container.querySelector('#dynamic-crud-modal-form') || container.closest('form') || container) as HTMLFormElement;
          if (formEl && formEl.tagName === 'FORM') {
            this.updateSubmitButtonState(formEl, true);
          }
        };

        if (statusEl) {
          statusEl.addEventListener('change', onRulesChange);
        }
        if (decisionEl) {
          decisionEl.addEventListener('change', onRulesChange);
        }
        if (receivedOnEl) {
          receivedOnEl.addEventListener('change', onRulesChange);
          receivedOnEl.addEventListener('input', onRulesChange);
        }
        if (beReadyByEl) {
          beReadyByEl.addEventListener('change', onRulesChange);
          beReadyByEl.addEventListener('input', onRulesChange);
        }
        const closedOnEl = (container.querySelector('[name="ClosedOn"], #ClosedOn, [name="ClosedDate"], #ClosedDate, [name="Closed_x0020_On"], #Closed_x0020_On') as HTMLInputElement | null);
        const patientReplyEl = (container.querySelector('[name="PatientReply"], #PatientReply') as HTMLElement | null);
        if (closedOnEl) {
          closedOnEl.addEventListener('change', onRulesChange);
          closedOnEl.addEventListener('input', onRulesChange);
        }
        if (patientReplyEl) {
          patientReplyEl.addEventListener('change', onRulesChange);
          patientReplyEl.addEventListener('input', onRulesChange);
        }

        // initial apply
        onRulesChange();
      }
    });

    
  }

  private initializeNumericFieldValidation(container: HTMLElement): void {
    const alreadyWired = (container as any).dataset?.dahcNumericWired === 'true';
    if (alreadyWired) {
      return;
    }
    (container as any).dataset.dahcNumericWired = 'true';

    const isContactField = (el: EventTarget | null): el is HTMLInputElement => {
      if (!el || !(el as any).tagName) {
        return false;
      }
      const input = el as HTMLInputElement;
      if (input.tagName.toLowerCase() !== 'input') {
        return false;
      }

      const id = (input.id || '').toLowerCase();
      const name = (input.name || '').toLowerCase();
      return id === 'patientcontactnumber'
        || name === 'patientcontactnumber'
        || id === 'contactnumber'
        || name === 'contactnumber';
    };

    const ensureNumericAttrs = (input: HTMLInputElement): void => {
      input.setAttribute('inputmode', 'numeric');
      input.setAttribute('pattern', '[0-9]*');
    };

    container.addEventListener('focusin', (e: FocusEvent) => {
      const target = e.target;
      if (isContactField(target)) {
        ensureNumericAttrs(target);
      }
    }, true);

    container.addEventListener('keydown', (e: KeyboardEvent) => {
      const target = e.target;
      if (!isContactField(target)) {
        return;
      }

      ensureNumericAttrs(target);

      const allowedKeys: string[] = [
        'Backspace', 'Delete',
        'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown',
        'Tab', 'Home', 'End',
        'Escape', 'Enter'
      ];

      if (allowedKeys.includes(e.key)) {
        return;
      }

      if ((e.ctrlKey || e.metaKey) && ['a', 'c', 'v', 'x', 'z'].includes(e.key.toLowerCase())) {
        return;
      }

      if (!/^[0-9]$/.test(e.key)) {
        e.preventDefault();
      }
    }, true);

    container.addEventListener('paste', (e: ClipboardEvent) => {
      const target = e.target;
      if (!isContactField(target)) {
        return;
      }

      ensureNumericAttrs(target);

      const pasteData = e.clipboardData?.getData('text') || '';
      if (pasteData && /[^0-9]/.test(pasteData)) {
        e.preventDefault();
      }
    }, true);

    container.addEventListener('input', (e: Event) => {
      const target = e.target;
      if (!isContactField(target)) {
        return;
      }

      ensureNumericAttrs(target);

      const cleaned = target.value.replace(/[^0-9]/g, '');
      if (cleaned !== target.value) {
        target.value = cleaned;
      }
    }, true);
  }
  private initializeLettersOnlyValidation(container: HTMLElement): void {
    const alreadyWired = (container as any).dataset?.dahcLettersWired === 'true';
    if (alreadyWired) {
      return;
    }
    (container as any).dataset.dahcLettersWired = 'true';

    const isLettersOnlyField = (el: EventTarget | null): el is HTMLInputElement => {
      if (!el || !(el as HTMLElement).tagName) {
        return false;
      }
      const input = el as HTMLInputElement;
      if (input.tagName.toLowerCase() !== 'input') {
        return false;
      }
      return input.getAttribute('data-letters-only') === 'true';
    };

    // Allow letters (latin + arabic unicode block), spaces, and common name punctuation only
    const lettersOnlyPattern = /^[A-Za-z\u0600-\u06FF\s\-']+$/;
    const stripInvalidChars = (value: string): string => value.replace(/[^A-Za-z\u0600-\u06FF\s\-']/g, '');

    container.addEventListener('keydown', (e: KeyboardEvent) => {
      const target = e.target;
      if (!isLettersOnlyField(target)) {
        return;
      }

      const allowedKeys: string[] = [
        'Backspace', 'Delete',
        'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown',
        'Tab', 'Home', 'End',
        'Escape', 'Enter', ' '
      ];

      if (allowedKeys.includes(e.key)) {
        return;
      }

      if ((e.ctrlKey || e.metaKey) && ['a', 'c', 'v', 'x', 'z'].includes(e.key.toLowerCase())) {
        return;
      }

      if (!lettersOnlyPattern.test(e.key)) {
        e.preventDefault();
      }
    }, true);

    container.addEventListener('paste', (e: ClipboardEvent) => {
      const target = e.target;
      if (!isLettersOnlyField(target)) {
        return;
      }

      const pasteData = e.clipboardData?.getData('text') || '';
      if (pasteData && !lettersOnlyPattern.test(pasteData)) {
        e.preventDefault();
        // Insert only the valid portion
        const cleaned = stripInvalidChars(pasteData);
        if (cleaned) {
          document.execCommand('insertText', false, cleaned);
        }
      }
    }, true);

    container.addEventListener('input', (e: Event) => {
      const target = e.target;
      if (!isLettersOnlyField(target)) {
        return;
      }

      const cleaned = stripInvalidChars(target.value);
      if (cleaned !== target.value) {
        target.value = cleaned;
        target.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }, true);
  }

  /**
   * Close modal and cleanup TinyMCE instances
   */
  public closeModal(): void {
    // Reset loading state before closing
    this.resetFormLoadingState();
    this.formErrorTextNode = null;
    this.clearImageFieldPreviewUrls();

    // Reset Arabic override so the next modal opens with the correct language
    this.runtimeArabicOverride = null;

    // 1. ✅ Clear Content Cache (Shared with the validation logic)
    this.tinyMCEContentCache.clear();
    

    // 2. ✅ Cleanup RichText Instances
    this.activeRichTextRoots.forEach(({ root }) => {
      root.unmount();
    });
    this.activeRichTextRoots.clear();

    // 3. Cleanup calendar containers
    const calendarContainers = document.querySelectorAll('.dahc-calendar-container');
    calendarContainers.forEach(container => (container as HTMLElement).remove());

    // 4. Close regular modal
    if (this.modalContainer) {
      this.modalContainer.remove();
      this.modalContainer = null;
    }

    // 5. Close delete confirmation modal
    if (this.deleteModalContainer) {
      this.deleteModalContainer.remove();
      this.deleteModalContainer = null;
    }

    // 6. Close preview modal
    if (this.previewModalContainer) {
      this.clearPreviewObjectUrls();
      this.previewModalContainer.remove();
      this.previewModalContainer = null;
    }

    // 7. Cleanup Event Handlers
    if (this.staffIdeasDropdownDocHandler) {
      document.removeEventListener('click', this.staffIdeasDropdownDocHandler, true);
      this.staffIdeasDropdownDocHandler = null;
    }
  }
}