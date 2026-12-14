import { SPFI } from "@pnp/sp";
import "@pnp/sp/lists";
import "@pnp/sp/items";

export interface ICaseLogRecord {
  CaseID: number; // The ID of the tracked item
  Logs: string; // JSON string containing change details
  UpdatedBy: string; // User email or display name
  Status: 'Created' | 'Deleted' | 'Edited' | 'Comments' | 'DocumentUploaded' | 'DocumentRemoved'; // Action type
  Photos?: string; // Optional photo URL or JSON
}

export interface IAttachmentChangeRecord {
  id: number;
  name?: string;
  url?: string;
}

export class HistoryTrackingService {
  private sp: SPFI;
  private historyListName: string;
  private isJobsLog: boolean;

  constructor(sp: SPFI, historyListName: string = 'Case Logs') {
    this.sp = sp;
    this.historyListName = historyListName;
    this.isJobsLog = historyListName === 'Jobs Logs';
  }

  /**
   * Rich text fields should preserve HTML in ChangedValue so logs can render bullets,
   * font styles, and inline formatting.
   */
  private isRichTextField(fieldName: string, value?: any): boolean {
    const name = String(fieldName || '')
      .toLowerCase()
      .replace(/_x[0-9a-f]{4}_/gi, '')
      .replace(/[^a-z0-9]/g, '');
    const richFieldNames = [
      'jobpurpose',
      'arabicjobpurpose',
      'description',
      'body',
      'content',
      'details',
      'notes'
    ];
    const hasRichTextFieldName = richFieldNames.some((entry) => name === entry || name.includes(entry));
    const hasRichTextMarkup = typeof value === 'string' &&
      /<(?:p|ul|ol|li|img|div|span|strong|em|br)\b/i.test(value);
    return hasRichTextFieldName || hasRichTextMarkup;
  }

  /**
   * Get the appropriate ID field name based on whether this is tracking Cases or Jobs
   */
  private getItemIdFieldName(): string {
    return this.isJobsLog ? 'JobID' : 'CaseID';
  }

  /**
   * Check if debug logging is enabled via localStorage
   * Enable by running: localStorage.setItem('HistoryTrackingDebug', 'true')
   */
  private isDebugEnabled(): boolean {
    try {
      return localStorage.getItem('HistoryTrackingDebug') === 'true';
    } catch {
      return false;
    }
  }

  private generateActionId(): string {
    return crypto.randomUUID();
  }

  /**
   * Check if a field exists in a SharePoint list
   */
  private async fieldExists(listName: string, fieldName: string): Promise<boolean> {
    try {
      const fields = await this.sp.web.lists.getByTitle(listName)
        .fields
        .filter(`InternalName eq '${fieldName}' or Title eq '${fieldName}'`)
        .select('InternalName', 'Title')();
      
      return fields.length > 0;
    } catch (err) {
      console.warn(`[HistoryTracking] Error checking if field ${fieldName} exists:`, err);
      return false;
    }
  }

  /**
   * Track Photos field update after image upload
   */
  async trackPhotosUpdate(
    itemId: number,
    listName: string,
    userName: string,
    oldPhotosValue?: any
  ): Promise<void> {
    try {
      // Check if Photos field exists in the list
      const photosFieldExists = await this.fieldExists(listName, 'Photos');
      if (!photosFieldExists) {
        
        return;
      }

      // Get the updated item to check Photos field
      const updatedItem = await this.sp.web.lists.getByTitle(listName)
        .items.getById(itemId)
        .select('Photos', 'Id')();
      
      const newPhotosValue = updatedItem.Photos;
      
      // Use provided oldPhotosValue, or try to get it (though it may already be updated)
      const oldPhotos = oldPhotosValue !== undefined ? oldPhotosValue : null;
      
      // Check if Photos actually changed
      const oldPhotosStr = this.normalizeValue(oldPhotos);
      const newPhotosStr = this.normalizeValue(newPhotosValue);
      
      if (String(oldPhotosStr) === String(newPhotosStr)) {
        
        return;
      }
      
      console.log('[HistoryTracking] Photos field changed, tracking update', { 
        itemId, 
        oldPhotos: oldPhotosStr ? String(oldPhotosStr).substring(0, 100) : 'empty',
        newPhotos: newPhotosStr ? String(newPhotosStr).substring(0, 100) : 'empty'
      });
      
      // Get field internal names
      const fieldMap = await this.getFieldInternalNames();
      
      const titleField = fieldMap['Title'] || 'Title';
      const itemIdFieldName = this.getItemIdFieldName();
      const caseIdField = fieldMap[itemIdFieldName] || fieldMap[itemIdFieldName.replace('ID', ' ID')] || itemIdFieldName;
      const changedFieldField = fieldMap['ChangedField'] || fieldMap['Changed Field'] || 'ChangedField';
      const changedValueField = fieldMap['ChangedValue'] || fieldMap['Changed Value'] || 'ChangedValue';
      const logsField = fieldMap['Logs'] || 'Logs';
      const updatedByField = fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy';
      const statusField = fieldMap['Status'] || 'Status';
      const photosField = fieldMap['Photos'] || 'Photos';
      
      // Build logs JSON
      const logsData = {
        changedField: 'Photos',
        oldValue: oldPhotosStr,
        newValue: newPhotosStr,
        timestamp: new Date().toISOString(),
        listName: listName
      };
      
      const logsJson = JSON.stringify(logsData);
      
      // Format Photos value for display (extract URL if it's JSON)
      let photosDisplayValue = String(newPhotosStr || '');
      try {
        if (photosDisplayValue && photosDisplayValue.startsWith('{')) {
          const photosObj = JSON.parse(photosDisplayValue);
          if (photosObj.serverUrl && photosObj.serverRelativeUrl) {
            photosDisplayValue = `${photosObj.serverUrl}${photosObj.serverRelativeUrl}`;
          } else if (photosObj.Url) {
            photosDisplayValue = photosObj.Url;
          }
        }
      } catch (e) {
        // Keep original value if parsing fails
      }
      
      // Create history record
      const historyRecord: any = {};
      historyRecord[titleField] = String(`Case ${itemId} - Photos Changed`).trim();
      historyRecord[caseIdField] = String(itemId || '0');
      historyRecord[changedFieldField] = String('Photos Changed').trim();
      historyRecord[changedValueField] = String(photosDisplayValue || '').trim();
      historyRecord[logsField] = String(logsJson || '{}');
      historyRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
      historyRecord[statusField] = String('Edited').trim();
      
      // Add Photos field to history record
      if (newPhotosStr) {
        // Store Photos as JSON string if it's an object, otherwise as string
        const photosValue = typeof newPhotosValue === 'object' 
          ? JSON.stringify(newPhotosValue) 
          : String(newPhotosValue);
        historyRecord[photosField] = photosValue;
      }
      
      await this.sp.web.lists.getByTitle(this.historyListName).items.add(historyRecord);
      
    } catch (err) {
      console.error('[HistoryTracking] Error tracking Photos update:', err);
      // Don't throw - history tracking should not break the main flow
    }
  }

  /**
   * Track attachment removal from item lookup field
   */
  async trackAttachmentDeletion(
    itemId: number,
    listName: string,
    userName: string,
    removedAttachments: IAttachmentChangeRecord[],
    userEmail?: string
  ): Promise<void> {
    try {
      if (!Array.isArray(removedAttachments) || removedAttachments.length === 0) {
        return;
      }

      const actionId = this.generateActionId();
      const fieldMap = await this.getFieldInternalNames();

      const titleField = fieldMap['Title'] || 'Title';
      const itemIdFieldName = this.getItemIdFieldName();
      const caseIdField = fieldMap[itemIdFieldName] || fieldMap[itemIdFieldName.replace('ID', ' ID')] || itemIdFieldName;
      const changedFieldField = fieldMap['ChangedField'] || fieldMap['Changed Field'] || 'ChangedField';
      const changedValueField = fieldMap['ChangedValue'] || fieldMap['Changed Value'] || 'ChangedValue';
      const logsField = fieldMap['Logs'] || 'Logs';
      const updatedByField = fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy';
      const emailField = fieldMap['Email'] || fieldMap['E-mail'] || '';
      const statusField = fieldMap['Status'] || 'Status';

      const itemType = this.isJobsLog ? 'Job' : 'Case';
      const removedSummary = removedAttachments
        .map((a) => String(a?.name || `Attachment #${a?.id || 0}`).trim())
        .filter(Boolean)
        .join(', ');
      const removedIds = removedAttachments.map((a) => Number(a?.id)).filter((id) => Number.isFinite(id) && id > 0);

      const logsData = {
        actionId,
        changedField: 'Document Removed',
        eventType: 'AttachmentRemoved',
        updatedBy: userName,
        userEmail: userEmail || '',
        oldValue: removedAttachments,
        newValue: [],
        removedAttachmentIds: removedIds,
        removedAttachmentNames: removedAttachments.map((a) => String(a?.name || '').trim()).filter(Boolean),
        timestamp: new Date().toISOString(),
        listName: listName
      };

      const historyRecord: any = {};
      historyRecord[titleField] = String(`${itemType} ${itemId} - Document Removed`).trim();
      historyRecord[caseIdField] = String(itemId || '0');
      historyRecord[changedFieldField] = String('Document Removed').trim();
      historyRecord[changedValueField] = String(removedSummary || `${removedAttachments.length} attachment(s)`).trim();
      historyRecord[logsField] = String(JSON.stringify(logsData) || '{}');
      historyRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
      if (userEmail && emailField) { historyRecord[emailField] = String(userEmail).trim(); }
      historyRecord[statusField] = String('DocumentRemoved').trim();

      await this.sp.web.lists.getByTitle(this.historyListName).items.add(historyRecord);
      console.log('[HistoryTracking] Attachment deletion tracked', {
        itemId,
        listName,
        removedCount: removedAttachments.length
      });
    } catch (err) {
      console.error('[HistoryTracking] Error tracking attachment deletion:', err);
      // Don't throw - history tracking should not break the main flow
    }
  }

  /**
   * Get field internal names from SharePoint list
   */
  private async getFieldInternalNames(): Promise<Record<string, string>> {
    try {
      const fields = await this.sp.web.lists.getByTitle(this.historyListName)
        .fields.select('InternalName', 'Title', 'TypeAsString')();
      
      const fieldMap: Record<string, string> = {};
      fields.forEach((field: any) => {
        fieldMap[field.Title] = field.InternalName;
        // Also map common variations
        if (field.Title === 'Case ID') {
          fieldMap['CaseID'] = field.InternalName;
          fieldMap['CaseId'] = field.InternalName;
        }
        if (field.Title === 'Updated By') {
          fieldMap['UpdatedBy'] = field.InternalName;
          fieldMap['UpdatedBy'] = field.InternalName;
        }
      });
      
      
      return fieldMap;
    } catch (err) {
      console.warn('[HistoryTracking] Could not fetch field names, using defaults', err);
      // Return default mappings - try common SharePoint internal name patterns
      return {
        'Case ID': 'CaseID',
        'CaseID': 'CaseID',
        'Logs': 'Logs',
        'Updated By': 'UpdatedBy',
        'UpdatedBy': 'UpdatedBy',
        'Status': 'Status',
        'Photos': 'Photos'
      };
    }
  }

  /**
   * Track item creation
   */
  async trackCreation(
    itemId: number,
    newValues: Record<string, any>,
    listName: string,
    userName: string,
    userEmail?: string
  ): Promise<void> {
    try {
      const changedFields = Object.keys(newValues).filter(key => 
        !key.startsWith('_') && 
        !['Id', 'ID', 'Created', 'Modified', 'Author', 'Editor'].includes(key)
      );

      if (changedFields.length === 0) return;

      // Shared actionId so UI can group all created fields into one timeline item.
      const actionId = this.generateActionId();

      // Get field internal names
      const fieldMap = await this.getFieldInternalNames();

      // Use internal field names
      const titleField = fieldMap['Title'] || 'Title';
      const itemIdFieldName = this.getItemIdFieldName();
      const caseIdField = fieldMap[itemIdFieldName] || fieldMap[itemIdFieldName.replace('ID', ' ID')] || itemIdFieldName;
      const changedFieldField = fieldMap['ChangedField'] || fieldMap['Changed Field'] || 'ChangedField';
      const changedValueField = fieldMap['ChangedValue'] || fieldMap['Changed Value'] || 'ChangedValue';
      const logsField = fieldMap['Logs'] || 'Logs';
      const updatedByField = fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy';
      const emailField = fieldMap['Email'] || 'Email';
      const statusField = fieldMap['Status'] || 'Status';

      // Fetch the created item with expanded lookups to get actual values
      let expandedValues: Record<string, any> = {};
      try {
        const lookupCandidates = changedFields.filter(f => f.endsWith('Id') && f.length > 2);
        const lookupFieldsToExpand = lookupCandidates.map(f => f.substring(0, f.length - 2));

        if (lookupFieldsToExpand.length > 0) {
          const selectFields: string[] = ['*'];
          for (const lf of lookupFieldsToExpand) {
            selectFields.push(`${lf}/Id`, `${lf}/Title`);
          }

          try {
            const item = await this.sp.web.lists.getByTitle(listName)
              .items.getById(itemId)
              .select(...selectFields)
              .expand(...lookupFieldsToExpand)();
            expandedValues = item;
          } catch (expandErr) {
            console.warn('[HistoryTracking] Expand failed, using submitted values', expandErr);
            expandedValues = newValues;
          }
        } else {
          expandedValues = newValues;
        }
      } catch (fetchErr) {
        console.warn('[HistoryTracking] Could not fetch item, using submitted values', fetchErr);
        expandedValues = newValues;
      }

      const logPromises: Promise<void>[] = [];
      for (const fieldName of changedFields) {
        // Try to resolve lookup value from expanded object
        let valueToLog = expandedValues[fieldName] ?? newValues[fieldName];
        if (fieldName.endsWith('Id') && fieldName.length > 2) {
          const lookupBase = fieldName.substring(0, fieldName.length - 2);
          const lookupObj = expandedValues[lookupBase];
          if (lookupObj && typeof lookupObj === 'object' && lookupObj.Title) {
            valueToLog = lookupObj;
          }
        }
        const newVal = (this.isVacancyDate(listName, fieldName) ? this.toVacancyDate(valueToLog) : null)
          ?? this.normalizeValue(valueToLog);

        const logsData = {
          actionId,
          changedField: fieldName,
          oldValue: null,
          newValue: newVal,
          allChangedFields: changedFields,
          timestamp: new Date().toISOString(),
          listName: listName
        };

        // Strip 'Id' suffix from field name for display
        const displayFieldBase = fieldName.endsWith('Id') && fieldName.length > 2
          ? fieldName.substring(0, fieldName.length - 2)
          : fieldName;
        const changedFieldDisplayName = displayFieldBase.replace(/([A-Z])/g, ' $1').replace(/^./, (str: string) => str.toUpperCase()).trim() + ' Added';
        let changedValueDisplay = String(newVal ?? '');

        if (this.isRichTextField(fieldName, newVal)) {
          // Keep the complete rich HTML so the creation history renders the saved formatting.
        } else {
          if (changedValueDisplay.length > 500) {
            changedValueDisplay = changedValueDisplay.substring(0, 500) + '...';
          }

          // Keep non-rich fields as plain readable text.
          if (changedValueDisplay.includes('<') && changedValueDisplay.includes('>')) {
            changedValueDisplay = changedValueDisplay.replace(/<[^>]*>/g, '');
            changedValueDisplay = changedValueDisplay.replace(/\s+/g, ' ').trim();
            if (changedValueDisplay.length > 200) {
              changedValueDisplay = changedValueDisplay.substring(0, 200) + '...';
            }
          }
        }

        const historyRecord: any = {};
        historyRecord[titleField] = String(`Case ${itemId} - ${changedFieldDisplayName}`).trim();
        historyRecord[caseIdField] = String(itemId || '0');
        historyRecord[changedFieldField] = String(changedFieldDisplayName || '').trim();
        historyRecord[changedValueField] = String(changedValueDisplay || '').trim();
        historyRecord[logsField] = String(JSON.stringify(logsData) || '{}');
        historyRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
        if (userEmail) {
          historyRecord[emailField] = String(userEmail).trim();
        }
        historyRecord[statusField] = String('Created').trim();

        const p = (async () => {
          try {
            await this.sp.web.lists.getByTitle(this.historyListName).items.add(historyRecord);
          } catch (addError: any) {
            console.error('[HistoryTracking] Error adding creation log entry for field:', {
              fieldName,
              error: addError,
              errorMessage: addError?.message,
              errorDetails: addError?.data,
              record: historyRecord
            });
          }
        })();
        logPromises.push(p);
      }

      await Promise.all(logPromises);
      

      // Create a summary entry for "Job Created" or "Case Created"
      try {
        const itemType = this.isJobsLog ? 'Job' : 'Case';

        const extractText = (value: any): string => {
          if (value === null || value === undefined) return '';
          const normalized = this.normalizeValue(value);
          let text = String(normalized ?? '').trim();
          if (text.includes('<') && text.includes('>')) {
            text = text.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
          }
          return text;
        };

        const jobTitle = this.isJobsLog
          ? (
              extractText(expandedValues?.JobTitle?.Title) ||
              extractText(expandedValues?.JobTitle?.lookupValue) ||
              extractText(expandedValues?.JobTitle?.Label) ||
              extractText(expandedValues?.JobTitle?.Value) ||
              extractText(expandedValues?.JobTitle) ||
              extractText(expandedValues?.Title) ||
              extractText(newValues?.JobTitle?.Title) ||
              extractText(newValues?.JobTitle?.lookupValue) ||
              extractText(newValues?.JobTitle?.Label) ||
              extractText(newValues?.JobTitle?.Value) ||
              extractText(newValues?.JobTitle) ||
              extractText(newValues?.Title)
            )
          : '';

        const summaryChangedValueRaw = this.isJobsLog
          ? (jobTitle ? `${jobTitle} has been added` : `${itemType} #${itemId} was created`)
          : `${itemType} #${itemId} was created`;
        const summaryChangedValue = String(summaryChangedValueRaw || '').trim() || `${itemType} #${itemId} was created`;

        const summaryLogsData = {
          actionId,
          changedField: `${itemType} Created`,
          oldValue: null,
          newValue: summaryChangedValue,
          allChangedFields: changedFields,
          timestamp: new Date().toISOString(),
          listName: listName
        };

        const summaryRecord: any = {};
        summaryRecord[titleField] = String(`${itemType} ${itemId} - Created`).trim();
        summaryRecord[caseIdField] = String(itemId || '0');
        summaryRecord[changedFieldField] = String(`${itemType} Created`).trim();
        summaryRecord[changedValueField] = String(summaryChangedValue).trim();
        summaryRecord[logsField] = String(JSON.stringify(summaryLogsData) || '{}');
        summaryRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
        if (userEmail) {
          summaryRecord[emailField] = String(userEmail).trim();
        }
        summaryRecord[statusField] = String('Created').trim();

        await this.sp.web.lists.getByTitle(this.historyListName).items.add(summaryRecord);
        
      } catch (summaryErr) {
        console.error('[HistoryTracking] Error creating summary entry:', summaryErr);
        // Don't fail if summary creation fails
      }
    } catch (err) {
      console.error('[HistoryTracking] Error tracking creation:', err);
      // Don't throw - history tracking should not break the main flow
    }
  }

  /**
   * Track item update - compares old vs new values
   */
  async trackUpdate(
    itemId: number,
    oldValues: Record<string, any>,
    newValues: Record<string, any>,
    listName: string,
    userName: string,
    userEmail?: string
  ): Promise<void> {
    try {
      const actionId = this.generateActionId();
      // Find changed fields
      const changedFields: string[] = [];
      const oldChanged: Record<string, any> = {};
      const newChanged: Record<string, any> = {};

      // Filter out OData metadata, SharePoint internal fields, and null-only changes
      const excludedFields = [
        'Id', 'ID', 'Created', 'Modified', 'Author', 'Editor', 'Attachments',
        'odata.metadata', 'odata.type', 'odata.id', 'odata.etag', 'odata.editLink',
        'FileSystemObjectType', 'ServerRedirectedEmbedUrl', 'ContentTypeId',
        'AuthorId', 'EditorId', 'OData__UIVersionString', 'GUID',
        '__metadata', '_ModerationStatus', '_HasCopyDestinations', '_CopySource',
        'owshiddenversion', 'WorkflowVersion', 'WorkflowInstanceID'
      ];
      
      const excludedPrefixes = ['_', 'odata.', 'OData_', '__'];

      // Compare all fields
      const allFields = new Set([...Object.keys(oldValues), ...Object.keys(newValues)]);
      
      // Convert Set to Array for compatibility
      const allFieldsArray = Array.from(allFields);
      
      const debug = this.isDebugEnabled();
      if (debug) {
        
        
      }

      const toLocalDateOnly = (v: unknown): string | null => {
        if (v === null || v === undefined) return null;
        if (typeof v === 'string') {
          const s = v.trim();
          if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
          if (/^\d{4}-\d{2}-\d{2}T/.test(s)) {
            const d = new Date(s);
            if (isNaN(d.getTime())) return null;
            const yyyy = d.getFullYear();
            const mm = String(d.getMonth() + 1).padStart(2, '0');
            const dd = String(d.getDate()).padStart(2, '0');
            return `${yyyy}-${mm}-${dd}`;
          }
          return null;
        }
        if (v instanceof Date) {
          if (isNaN(v.getTime())) return null;
          const yyyy = v.getFullYear();
          const mm = String(v.getMonth() + 1).padStart(2, '0');
          const dd = String(v.getDate()).padStart(2, '0');
          return `${yyyy}-${mm}-${dd}`;
        }
        return null;
      };

      const diffDays = (a: string, b: string): number | null => {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(a) || !/^\d{4}-\d{2}-\d{2}$/.test(b)) return null;
        const da = new Date(`${a}T00:00:00Z`);
        const db = new Date(`${b}T00:00:00Z`);
        if (isNaN(da.getTime()) || isNaN(db.getTime())) return null;
        return Math.round((db.getTime() - da.getTime()) / 86400000);
      };

      const isArabicBooleanField = (fieldName: string): boolean => {
        const normalized = String(fieldName || '').toLowerCase().replace(/[\s_]+/g, '');
        return normalized === 'isarabic';
      };

      const isFalsyBooleanLike = (value: any): boolean => {
        const normalized = String(value ?? '').trim().toLowerCase();
        return normalized === 'false' || normalized === '0' || normalized === 'no' || normalized === 'n';
      };

      const isTruthyBooleanLike = (value: any): boolean => {
        const normalized = String(value ?? '').trim().toLowerCase();
        return normalized === 'true' || normalized === '1' || normalized === 'yes' || normalized === 'y';
      };

      const toYesNo = (value: any): string => {
        if (isTruthyBooleanLike(value)) return 'Yes';
        if (isFalsyBooleanLike(value)) return 'No';
        return String(this.normalizeValue(value) ?? '').trim();
      };

      for (const field of allFieldsArray) {
        // Skip excluded fields
        if (excludedFields.includes(field)) {
          continue;
        }
        
        // Skip fields with excluded prefixes
        if (excludedPrefixes.some(prefix => field.startsWith(prefix))) {
          continue;
        }

        const rawOld = oldValues[field];
        const rawNew = newValues[field];
        const oldVal = this.normalizeValue(rawOld);
        const newVal = this.normalizeValue(rawNew);

        // Skip if both values are null/undefined/empty
        if ((oldVal === null || oldVal === undefined || oldVal === '') &&
            (newVal === null || newVal === undefined || newVal === '')) {
          continue;
        }

        // Skip if new value is null (this happens when SharePoint returns null for unchanged fields)
        if (newVal === null || newVal === undefined) {
          continue;
        }

        const isVacancyDate = this.isVacancyDate(listName, field);
        const normalizeDate = (value: unknown): string | null =>
          isVacancyDate ? this.toVacancyDate(value) : toLocalDateOnly(value);
        const rawOldDateOnly = normalizeDate(rawOld);
        const rawNewDateOnly = normalizeDate(rawNew);
        const oldDateOnly = rawOldDateOnly || normalizeDate(oldVal);
        const newDateOnly = rawNewDateOnly || normalizeDate(newVal);

        const shouldCompareAsDateOnly =
          (rawOldDateOnly !== null || rawNewDateOnly !== null) &&
          oldDateOnly !== null &&
          newDateOnly !== null;

        const oldStr = shouldCompareAsDateOnly ? String(oldDateOnly) : String(oldVal);
        const newStr = shouldCompareAsDateOnly ? String(newDateOnly) : String(newVal);

        // Normalize HTML/rich-text values before comparing.
        // For rich text we compare visible text plus image src signatures so image-only edits
        // are detected while avoiding noise from wrapper markup changes.
        const extractTextFromHtml = (s: string): string => {
          const raw = String(s || '').trim();
          if (!raw) return '';
          // Fast path: no HTML tags present — just normalize whitespace.
          if (!raw.includes('<') && !raw.includes('&')) {
            return raw.replace(/\s+/g, ' ').trim();
          }
          try {
            const tmp = document.createElement('div');
            tmp.innerHTML = raw;
            // textContent strips all tags and decodes all entities natively.
            return (tmp.textContent || tmp.innerText || '')
              .replace(/\u00A0/g, ' ')   // non-breaking spaces
              .replace(/\s+/g, ' ')
              .trim();
          } catch {
            // DOM unavailable (e.g. Node.js test env) — fall back to regex.
            return raw
              .replace(/<[^>]*>/g, ' ')
              .replace(/&nbsp;/gi, ' ').replace(/&#160;/gi, ' ')
              .replace(/&amp;/gi, '&').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
              .replace(/&quot;/gi, '"').replace(/&#39;/gi, "'")
              .replace(/\u00A0/g, ' ')
              .replace(/\s+/g, ' ')
              .trim();
          }
        };

        const extractImageSignature = (s: string): string => {
          const raw = String(s || '').trim();
          if (!raw) return '';
          try {
            const tmp = document.createElement('div');
            tmp.innerHTML = raw;
            const srcs = Array.from(tmp.querySelectorAll('img'))
              .map((img) => String(img.getAttribute('src') || img.getAttribute('data-src') || '').trim())
              .filter(Boolean)
              .map((src) => src.replace(/\s+/g, ' '));
            srcs.sort();
            return srcs.join('|');
          } catch {
            const srcs: string[] = [];
            const re = /<img[^>]*\ssrc=["']?([^"'>\s]+)[^>]*>/gi;
            let m: RegExpExecArray | null;
            while ((m = re.exec(raw)) !== null) {
              const src = String(m[1] || '').trim();
              if (src) srcs.push(src);
            }
            srcs.sort();
            return srcs.join('|');
          }
        };

        const normalizeForCompare = (s: string, fieldName: string): string => {
          const textSig = extractTextFromHtml(s);
          if (!this.isRichTextField(fieldName)) {
            return textSig;
          }
          const imageSig = extractImageSignature(s);
          return `text:${textSig}::images:${imageSig}`;
        };

        let isChanged = normalizeForCompare(oldStr, field) !== normalizeForCompare(newStr, field);
        if (isChanged && shouldCompareAsDateOnly && !isVacancyDate) {
          // SharePoint date-only fields are often stored as UTC with a timezone shift
          // (e.g. local 2026-01-14 stored as 2026-01-13T20:00:00Z). In some environments,
          // that can appear as an off-by-one-day mismatch.
          const d = diffDays(oldStr, newStr);
          const oldLooksIso = typeof rawOld === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(rawOld.trim());
          const newLooksIso = typeof rawNew === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(rawNew.trim());
          const oneSideIso = (oldLooksIso && !newLooksIso) || (!oldLooksIso && newLooksIso);
          if (oneSideIso && d !== null && Math.abs(d) === 1) {
            isChanged = false;
          }
        }

        // Legacy items may not have IsArabic set at all.
        // Treat null/empty -> false as unchanged to avoid noisy logs when editing other fields.
        if (
          isChanged &&
          isArabicBooleanField(field) &&
          (rawOld === null || rawOld === undefined || String(rawOld).trim() === '') &&
          isFalsyBooleanLike(rawNew)
        ) {
          isChanged = false;
        }

        if (debug) {
          
          
          
          
          
          
        }

        // Check if value changed
        if (isChanged) {
          changedFields.push(field);
          oldChanged[field] = shouldCompareAsDateOnly ? oldDateOnly : oldVal;
          newChanged[field] = shouldCompareAsDateOnly ? newDateOnly : newVal;
        }
      }

      if (debug) {
        
        
      }

      if (changedFields.length === 0) {
        
        return;
      }

      // Fetch the updated item with expanded lookups to get actual values
      const isArabicChanged = changedFields.some((f) => isArabicBooleanField(f));
      let expandedNewValues: Record<string, any> = {};
      try {
        const lookupCandidates = Array.from(new Set(changedFields))
          .filter(f => f.endsWith('Id') && f.length > 2);
        const lookupFieldsToExpand = lookupCandidates.map(f => f.substring(0, f.length - 2));

        if (lookupFieldsToExpand.length > 0) {
          const selectFields: string[] = ['*'];
          for (const lf of lookupFieldsToExpand) {
            selectFields.push(`${lf}/Id`, `${lf}/Title`);
          }

          try {
            const item = await this.sp.web.lists.getByTitle(listName)
              .items.getById(itemId)
              .select(...selectFields)
              .expand(...lookupFieldsToExpand)();
            expandedNewValues = item;
          } catch (expandErr) {
            console.warn('[HistoryTracking] Expand failed for update, using submitted values', expandErr);
            expandedNewValues = newValues;
          }
        } else {
          expandedNewValues = newValues;
        }
      } catch (fetchErr) {
        console.warn('[HistoryTracking] Could not fetch item for update, using submitted values', fetchErr);
        expandedNewValues = newValues;
      }

      // Get field internal names
      const fieldMap = await this.getFieldInternalNames();
      
      // Use internal field names
      const titleField = fieldMap['Title'] || 'Title';
      const itemIdFieldName = this.getItemIdFieldName();
      const caseIdField = fieldMap[itemIdFieldName] || fieldMap[itemIdFieldName.replace('ID', ' ID')] || itemIdFieldName;
      const changedFieldField = fieldMap['ChangedField'] || fieldMap['Changed Field'] || 'ChangedField';
      const changedValueField = fieldMap['ChangedValue'] || fieldMap['Changed Value'] || 'ChangedValue';
      const logsField = fieldMap['Logs'] || 'Logs';
      const updatedByField = fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy';
      const emailField = fieldMap['Email'] || 'Email';
      const statusField = fieldMap['Status'] || 'Status';

      // When IsArabic changes, log only dropdown fields whose visible label actually changes
      // between EN and AR for the same selected lookup item.
      const syntheticOldByField: Record<string, string> = {};
      const syntheticNewByField: Record<string, string> = {};
      const syntheticDropdownFields: string[] = [];
      if (isArabicChanged) {
        const arabicCandidates = ['TitleAr', 'TitleAR', 'Title_Ar', 'ArabicTitle', 'Arabic_x0020_Title', 'TitleArabic'];
        const excludedLookupIdFields = new Set(['AuthorId', 'EditorId']);
        const lookupListArabicFieldCache: Record<string, string | null> = {};

        const isPositiveInt = (v: any): boolean => Number.isFinite(Number(v)) && Number(v) > 0;
        const getLookupFieldBase = (fieldName: string): string => fieldName.substring(0, fieldName.length - 2);

        const resolveLookupArabicField = async (lookupListId: string): Promise<string | null> => {
          const key = String(lookupListId || '').trim();
          if (!key) return null;
          if (Object.prototype.hasOwnProperty.call(lookupListArabicFieldCache, key)) {
            return lookupListArabicFieldCache[key];
          }
          try {
            const lookupFields = await this.sp.web.lists.getById(key).fields.select('InternalName', 'Title')();
            const match = (lookupFields || []).find((f: any) => {
              const internal = String(f?.InternalName || '').trim().toLowerCase();
              const title = String(f?.Title || '').trim().toLowerCase();
              return arabicCandidates.some((c) => c.toLowerCase() === internal || c.toLowerCase() === title);
            });
            const resolved = match ? String(match.InternalName || '').trim() : '';
            lookupListArabicFieldCache[key] = resolved || null;
            return lookupListArabicFieldCache[key];
          } catch {
            lookupListArabicFieldCache[key] = null;
            return null;
          }
        };

        const toDisplayLabel = async (lookupFieldBase: string, lookupId: number, preferArabic: boolean): Promise<string> => {
          if (!lookupFieldBase || !isPositiveInt(lookupId)) return '';
          try {
            const fieldDef: any = await this.sp.web.lists.getByTitle(listName)
              .fields.getByInternalNameOrTitle(lookupFieldBase)
              .select('LookupList', 'InternalName')();
            const lookupListId = String(fieldDef?.LookupList || '').trim();
            if (!lookupListId) return '';

            const arabicField = await resolveLookupArabicField(lookupListId);
            const selectFields = ['Title'];
            if (arabicField) selectFields.push(arabicField);

            const lookupItem: any = await this.sp.web.lists.getById(lookupListId)
              .items.getById(lookupId)
              .select(...selectFields)();

            const en = String(lookupItem?.Title || '').trim();
            const ar = arabicField ? String(lookupItem?.[arabicField] || '').trim() : '';
            if (preferArabic) return ar || en;
            return en || ar;
          } catch {
            return '';
          }
        };

        const isArabicField = changedFields.find((f) => isArabicBooleanField(f));
        const rawArabicNew = isArabicField
          ? (newChanged[isArabicField] ?? newValues[isArabicField] ?? expandedNewValues[isArabicField])
          : ((newValues as any).IsArabic ?? expandedNewValues.IsArabic);
        const toggledToArabic = isTruthyBooleanLike(rawArabicNew);

        const allLookupIdFields = Array.from(new Set(
          Object.keys(oldValues)
            .concat(Object.keys(newValues))
            .concat(Object.keys(expandedNewValues))
            .filter((k) => k.endsWith('Id') && k.length > 2)
        ));

        for (const lookupIdField of allLookupIdFields) {
          if (excludedLookupIdFields.has(lookupIdField)) continue;
          if (changedFields.includes(lookupIdField)) continue;

          const oldIdRaw = oldValues[lookupIdField] ?? oldChanged[lookupIdField];
          const newIdRaw = expandedNewValues[lookupIdField] ?? newValues[lookupIdField] ?? newChanged[lookupIdField];
          if (!isPositiveInt(oldIdRaw) || !isPositiveInt(newIdRaw)) continue;

          const oldId = Number(oldIdRaw);
          const newId = Number(newIdRaw);
          if (oldId !== newId) continue;

          const lookupFieldBase = getLookupFieldBase(lookupIdField);
          const oldDisplay = await toDisplayLabel(lookupFieldBase, newId, !toggledToArabic);
          const newDisplay = await toDisplayLabel(lookupFieldBase, newId, toggledToArabic);
          if (!oldDisplay || !newDisplay || oldDisplay === newDisplay) continue;

          syntheticOldByField[lookupIdField] = oldDisplay;
          syntheticNewByField[lookupIdField] = newDisplay;
          syntheticDropdownFields.push(lookupIdField);
        }
      }

      // Filter out any remaining unwanted fields for display
      let meaningfulFields = changedFields.filter(f => 
        !f.startsWith('_') && 
        !f.startsWith('odata.') &&
        !excludedFields.includes(f)
      );

      // Add synthetic dropdown fields that changed only by language display (EN <-> AR).
      if (syntheticDropdownFields.length > 0) {
        for (const fieldName of syntheticDropdownFields) {
          if (!meaningfulFields.includes(fieldName)) {
            meaningfulFields.push(fieldName);
          }
        }
      }

      // Explicit requirement: do not log Title during Arabic toggle updates.
      if (isArabicChanged) {
        meaningfulFields = meaningfulFields.filter((f) => f !== 'Title');
      }

      // Create a separate log entry for EACH changed field
      const logPromises: Promise<void>[] = [];
      
      for (const fieldName of meaningfulFields) {
        const oldVal = syntheticOldByField[fieldName] ?? oldChanged[fieldName] ?? oldValues[fieldName];
        // Try to resolve lookup value from expanded object
        let valueToLog = syntheticNewByField[fieldName] ?? expandedNewValues[fieldName] ?? newChanged[fieldName] ?? newValues[fieldName];
        if (!syntheticNewByField[fieldName] && fieldName.endsWith('Id') && fieldName.length > 2) {
          const lookupBase = fieldName.substring(0, fieldName.length - 2);
          const lookupObj = expandedNewValues[lookupBase];
          if (lookupObj && typeof lookupObj === 'object' && lookupObj.Title) {
            valueToLog = lookupObj;
          }
        }
        const newVal = (this.isVacancyDate(listName, fieldName) ? this.toVacancyDate(valueToLog) : null)
          ?? this.normalizeValue(valueToLog);
        
        // Build logs JSON with change details for this specific field
        const logsData = {
          actionId,
          changedField: fieldName,
          oldValue: isArabicBooleanField(fieldName) ? toYesNo(oldVal) : this.normalizeValue(oldVal),
          newValue: isArabicBooleanField(fieldName) ? toYesNo(newVal) : this.normalizeValue(newVal),
          allChangedFields: changedFields, // Keep reference to all changes
          timestamp: new Date().toISOString(),
          listName: listName
        };

        // Create human-readable title for ChangedField
        let changedFieldDisplayName = '';
        if (fieldName === 'Status') {
          changedFieldDisplayName = 'Case Status Changed';
        } else if (fieldName === 'FinalDecision') {
          changedFieldDisplayName = 'Final Decision Made';
        } else if (fieldName === 'Decision') {
          changedFieldDisplayName = 'Decision Made';
        } else if (fieldName === 'Description') {
          changedFieldDisplayName = 'Description Changed';
        } else {
          // Convert camelCase to Title Case, strip 'Id' suffix
          const displayFieldBase = fieldName.endsWith('Id') && fieldName.length > 2
            ? fieldName.substring(0, fieldName.length - 2)
            : fieldName;
          changedFieldDisplayName = displayFieldBase.replace(/([A-Z])/g, ' $1').replace(/^./, (str: string) => str.toUpperCase()).trim() + ' Changed';
        }

        // Format the changed value for display
        let changedValueDisplay = isArabicBooleanField(fieldName)
          ? toYesNo(newVal)
          : String(newVal ?? '');

        if (this.isRichTextField(fieldName, newVal)) {
          // Preserve the complete rich HTML for rich-text fields in history.
        } else {
          // Truncate very long values (like HTML descriptions)
          if (changedValueDisplay.length > 500) {
            changedValueDisplay = changedValueDisplay.substring(0, 500) + '...';
          }
          // Strip HTML tags for display if it's HTML content (simple regex approach)
          if (changedValueDisplay.includes('<') && changedValueDisplay.includes('>')) {
            // Remove HTML tags using regex
            changedValueDisplay = changedValueDisplay.replace(/<[^>]*>/g, '');
            // Clean up multiple spaces and newlines
            changedValueDisplay = changedValueDisplay.replace(/\s+/g, ' ').trim();
            // Truncate if still too long
            if (changedValueDisplay.length > 200) {
              changedValueDisplay = changedValueDisplay.substring(0, 200) + '...';
            }
          }
        }

        // Safely stringify - handle any serialization issues
        let logsJson: string;
        try {
          logsJson = JSON.stringify(logsData);
          if (!logsJson || logsJson === 'null' || logsJson === 'undefined' || logsJson.length === 0) {
            console.warn('[HistoryTracking] Invalid logs data, using safe fallback');
            logsJson = JSON.stringify({
              changedField: fieldName,
              oldValue: String(oldVal ?? ''),
              newValue: String(newVal ?? ''),
              timestamp: new Date().toISOString(),
              listName: String(listName || '')
            });
          }
        } catch (stringifyError) {
          console.error('[HistoryTracking] Error stringifying logs data:', stringifyError);
          logsJson = JSON.stringify({
            changedField: fieldName,
            oldValue: String(oldVal ?? ''),
            newValue: String(newVal ?? ''),
            timestamp: new Date().toISOString(),
            listName: String(listName || ''),
            error: 'Serialization failed'
          });
        }

        // Create history record for this field
        const historyRecord: any = {};
        historyRecord[titleField] = String(`Case ${itemId} - ${changedFieldDisplayName}`).trim();
        historyRecord[caseIdField] = String(itemId || '0'); // ✅ STRING, not Number!
        historyRecord[changedFieldField] = String(changedFieldDisplayName || '').trim();
        historyRecord[changedValueField] = String(changedValueDisplay || '').trim();
        historyRecord[logsField] = String(logsJson || '{}');
        historyRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
        if (userEmail) {
          historyRecord[emailField] = String(userEmail).trim();
        }
        historyRecord[statusField] = String('Edited').trim();

        // Final validation - ensure all fields are strings
        Object.keys(historyRecord).forEach(key => {
          // All fields must be non-empty strings
          const value = historyRecord[key];
          if (value === null || value === undefined || value === '') {
            console.warn(`[HistoryTracking] Field ${key} is null/undefined/empty, setting default`);
            if (key === titleField) {
              historyRecord[key] = `Case ${itemId} - ${changedFieldDisplayName}`;
            } else if (key === caseIdField) {
              historyRecord[key] = String(itemId || '0');
            } else if (key === statusField) {
              historyRecord[key] = 'Edited';
            } else if (key === updatedByField) {
              historyRecord[key] = 'Unknown';
            } else {
              historyRecord[key] = '{}';
            }
          } else if (typeof value !== 'string') {
            console.warn(`[HistoryTracking] Field ${key} is not a string (${typeof value}), converting`);
            historyRecord[key] = String(value);
          }
        });

        // Create promise for this log entry
        const logPromise = (async () => {
          try {
            await this.sp.web.lists.getByTitle(this.historyListName).items.add(historyRecord);
            console.log('[HistoryTracking] Field change tracked successfully', { 
              itemId, 
              fieldName, 
              changedFieldDisplayName,
              changedValueDisplay: changedValueDisplay.substring(0, 50) + '...'
            });
          } catch (addError: any) {
            console.error('[HistoryTracking] Error adding log entry for field:', {
              fieldName,
              error: addError,
              errorMessage: addError?.message,
              errorDetails: addError?.data,
              record: historyRecord
            });
            // Don't throw - continue with other fields
          }
        })();
        
        logPromises.push(logPromise);
      }

      // Wait for all log entries to be created
      await Promise.all(logPromises);
      console.log('[HistoryTracking] All field changes tracked', { 
        itemId, 
        listName, 
        totalFieldsChanged: meaningfulFields.length,
        changedFields: meaningfulFields
      });
    } catch (err) {
      console.error('[HistoryTracking] Error tracking update:', err);
      // Don't throw - history tracking should not break the main flow
    }
  }

  /**
   * Track item deletion
   */
  async trackDeletion(
    itemId: number,
    deletedValues: Record<string, any>,
    listName: string,
    userName: string
  ): Promise<void> {
    try {
      // Build logs JSON with deleted item data
      const logsData = {
        changedFields: Object.keys(deletedValues),
        oldValues: Object.keys(deletedValues).reduce((acc, field) => {
          acc[field] = this.normalizeValue(deletedValues[field]);
          return acc;
        }, {} as Record<string, any>),
        newValues: {},
        timestamp: new Date().toISOString(),
        listName: listName
      };

      // Get field internal names
      const fieldMap = await this.getFieldInternalNames();

      // Ensure all values are properly formatted and use correct field names
      const historyRecord: any = {};
      
      // Use internal field names
      const titleField = fieldMap['Title'] || 'Title';
      const itemIdFieldName = this.getItemIdFieldName();
      const caseIdField = fieldMap[itemIdFieldName] || fieldMap[itemIdFieldName.replace('ID', ' ID')] || itemIdFieldName;
      const changedFieldField = fieldMap['ChangedField'] || fieldMap['Changed Field'] || 'ChangedField';
      const changedValueField = fieldMap['ChangedValue'] || fieldMap['Changed Value'] || 'ChangedValue';
      const logsField = fieldMap['Logs'] || 'Logs';
      const updatedByField = fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy';
      const statusField = fieldMap['Status'] || 'Status';

      historyRecord[titleField] = String(`Case ${itemId} - Deleted`).trim();
      historyRecord[caseIdField] = String(itemId || '0'); // ✅ STRING
      historyRecord[changedFieldField] = String('Case Deleted').trim();
      historyRecord[changedValueField] = String('This case has been deleted').trim();
      historyRecord[logsField] = String(JSON.stringify(logsData) || '{}');
      historyRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
      historyRecord[statusField] = String('Deleted').trim();

      await this.sp.web.lists.getByTitle(this.historyListName).items.add(historyRecord);
      
    } catch (err) {
      console.error('[HistoryTracking] Error tracking deletion:', err);
    }
  }

  /**
   * Track comment addition
   */
  async trackComment(
    caseId: number,
    commentData: Record<string, any>,
    listName: string,
    userName: string
  ): Promise<void> {
    try {
      const resolveCommentBy = (): string => {
        const candidates = ['CommentBy', 'Comment By', 'commentBy', 'comment_by', 'CreatedBy', 'Created By', 'UpdatedBy', 'Updated By'];
        for (const k of candidates) {
          const v = (commentData as any)?.[k];
          if (v !== null && v !== undefined && String(v).trim()) {
            return String(v).trim();
          }
        }
        return String(userName || 'Unknown').trim() || 'Unknown';
      };

      const resolveCommentTime = (): string | null => {
        const candidates = ['CommentTime', 'Comment Time', 'commentTime', 'comment_time', 'Time', 'Date', 'Created', 'Timestamp'];
        for (const k of candidates) {
          const v = (commentData as any)?.[k];
          if (v !== null && v !== undefined && String(v).trim()) {
            return String(v).trim();
          }
        }
        return null;
      };

      const commentByValue = resolveCommentBy();
      const commentTimeValue = resolveCommentTime();
      const now = new Date();

      const resolveCommentTimestamp = (): string => {
        if (!commentTimeValue) {
          return now.toISOString();
        }

        const s = String(commentTimeValue).trim();

        // If user selected only a date, keep that date and apply current local time.
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
          const [y, m, d] = s.split('-').map((n) => parseInt(n, 10));
          const composed = new Date(
            y,
            (m || 1) - 1,
            d || 1,
            now.getHours(),
            now.getMinutes(),
            now.getSeconds(),
            now.getMilliseconds()
          );
          return composed.toISOString();
        }

        const parsed = new Date(s);
        if (!isNaN(parsed.getTime())) {
          return parsed.toISOString();
        }

        return s;
      };

      const resolvedCommentTimestamp = resolveCommentTimestamp();

      const logsData = {
        changedFields: ['Comment'],
        oldValues: {},
        newValues: commentData,
        timestamp: resolvedCommentTimestamp,
        listName: listName
      };

      // Get field internal names
      const fieldMap = await this.getFieldInternalNames();

      // Ensure all values are properly formatted and use correct field names
      const historyRecord: any = {};
      
      // Use internal field names
      const titleField = fieldMap['Title'] || 'Title';
      const itemIdFieldName = this.getItemIdFieldName();
      const caseIdField = fieldMap[itemIdFieldName] || fieldMap[itemIdFieldName.replace('ID', ' ID')] || itemIdFieldName;
      const changedFieldField = fieldMap['ChangedField'] || fieldMap['Changed Field'] || 'ChangedField';
      const changedValueField = fieldMap['ChangedValue'] || fieldMap['Changed Value'] || 'ChangedValue';
      const logsField = fieldMap['Logs'] || 'Logs';
      const updatedByField = fieldMap['UpdatedBy'] || fieldMap['Updated By'] || 'UpdatedBy';
      const statusField = fieldMap['Status'] || 'Status';

      // Try to find comment text in common fields
      const commentFields = ['CommentBody', 'Comment', 'Comments', 'Note', 'Notes', 'Description', 'Message', 'Text', 'Body'];
      let commentText = '';
      for (const field of commentFields) {
        if (commentData[field]) {
          commentText = String(commentData[field]);
          break;
        }
      }
      if (!commentText && Object.keys(commentData).length > 0) {
        commentText = String(Object.values(commentData)[0] || '');
      }

      // Build the comment-log BODY as a list of the three entered values
      // (Comment By, Comment Date, Comment Body). The log footer is handled
      // separately and always reflects the actual submitter + submission time.
      const escapeHtml = (s: any): string => String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');

      const formatCommentDateDisplay = (raw: string | null): string => {
        if (!raw) return '';
        const s = String(raw).trim();
        let d: Date | null = null;
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
          const [y, m, dd] = s.split('-').map((n) => parseInt(n, 10));
          d = new Date(y, (m || 1) - 1, dd || 1);
        } else {
          const parsed = new Date(s);
          if (!isNaN(parsed.getTime())) d = parsed;
        }
        if (!d || isNaN(d.getTime())) return s;
        const monthsShortEN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const dd2 = String(d.getDate()).padStart(2, '0');
        return `${dd2} ${monthsShortEN[d.getMonth()]} ${d.getFullYear()}`;
      };

      const commentDateDisplay = formatCommentDateDisplay(commentTimeValue);
      const isCommentBodyHtml = !!commentText && commentText.includes('<') && commentText.includes('>');
      const commentBodyHtml = isCommentBodyHtml ? commentText : escapeHtml(commentText);

      const changedValueHtml = [
        '<ul class="comment-log-details">',
        `<li class="comment-log-detail"><span class="comment-log-label">Comment By:</span> <span class="comment-log-value">${escapeHtml(commentByValue)}</span></li>`,
        `<li class="comment-log-detail"><span class="comment-log-label">Comment Date:</span> <span class="comment-log-value">${escapeHtml(commentDateDisplay)}</span></li>`,
        `<li class="comment-log-detail"><span class="comment-log-label">Comment Body:</span> <span class="comment-log-value">${commentBodyHtml}</span></li>`,
        '</ul>'
      ].join('');

      historyRecord[titleField] = String(`Case ${caseId} - Comment Added`).trim();
      historyRecord[caseIdField] = String(caseId || '0'); // ✅ STRING
      historyRecord[changedFieldField] = String('Comment Added').trim();
      // BODY: list of the three entered values
      historyRecord[changedValueField] = changedValueHtml;
      historyRecord[logsField] = String(JSON.stringify(logsData) || '{}');
      // FOOTER: always the actual current user who submitted the comment
      historyRecord[updatedByField] = String(userName || 'Unknown').trim() || 'Unknown';
      historyRecord[statusField] = String('Comments').trim();

      // NOTE: We intentionally do NOT write the entered CommentTime onto the history
      // record. The footer date must reflect the actual submission time, which the
      // listing derives from the log item's Created date when CommentTime is absent.
      // The entered "Comment By" / "Comment Date" remain visible inside the body list above.

      await this.sp.web.lists.getByTitle(this.historyListName).items.add(historyRecord);
      
    } catch (err) {
      console.error('[HistoryTracking] Error tracking comment:', err);
    }
  }

  private isVacancyDate(listName: string, fieldName: string): boolean {
    return listName.trim().toLowerCase() === 'vacancies' && /^(start|closing)date$/i.test(fieldName);
  }

  private toVacancyDate(value: unknown): string | null {
    if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value.trim())) return value.trim();
    if (!(value instanceof Date) &&
      (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}T.*(?:Z|[+-]\d{2}:?\d{2})$/i.test(value))) return null;
    const date = value instanceof Date ? value : new Date(value as string);
    if (isNaN(date.getTime())) return null;
    const parts = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Asia/Dubai', year: 'numeric', month: '2-digit', day: '2-digit'
    }).formatToParts(date);
    return ['year', 'month', 'day'].map(type => parts.find(part => part.type === type)?.value).join('-');
  }

  /**
   * Normalize values for comparison (handle dates, objects, etc.)
   */
  private normalizeValue(value: any): any {
    if (value === null || value === undefined) return null;

    const toDateOnly = (iso: string): string | null => {
      // If the original value looks like a date-only stored as midnight, keep only YYYY-MM-DD.
      // We purposely use the original string prefix to avoid timezone shifts during parsing.
      // Examples: 2026-01-21T00:00:00Z, 2026-01-21T00:00:00.000Z
      const m = /^\d{4}-\d{2}-\d{2}T(\d{2}):(\d{2})/.exec(iso);
      if (!m) return null;
      const hh = Number(m[1]);
      const mm = Number(m[2]);
      if (hh === 0 && mm === 0) {
        return iso.substring(0, 10);
      }
      return null;
    };

    const roundIsoToMinute = (iso: string): string => {
      const asDateOnly = toDateOnly(iso);
      if (asDateOnly) return asDateOnly;
      const d = new Date(iso);
      if (isNaN(d.getTime())) return iso;
      d.setSeconds(0, 0);
      return d.toISOString();
    };
    
    // Handle Date objects
    if (value instanceof Date) {
      const d = new Date(value.getTime());
      // If it's a date-only style value (midnight), normalize to YYYY-MM-DD
      if (d.getHours() === 0 && d.getMinutes() === 0) {
        return d.toISOString().substring(0, 10);
      }
      d.setSeconds(0, 0);
      return d.toISOString();
    }
    
    // Handle SharePoint date strings
    if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(value)) {
      return roundIsoToMinute(value);
    }
    
    // Handle lookup objects
    if (typeof value === 'object' && !Array.isArray(value)) {
      if (value.lookupValue || value.Title) {
        return value.lookupValue || value.Title;
      }
      if (value.Id || value.ID) {
        return value.Id || value.ID;
      }
      return JSON.stringify(value);
    }
    
    // Handle arrays
    if (Array.isArray(value)) {
      return value.map(v => this.normalizeValue(v));
    }
    
    return value;
  }

  /**
   * Get old item values before update
   */
  async getOldItemValues(listName: string, itemId: number): Promise<Record<string, any>> {
    try {
      const item = await this.sp.web.lists.getByTitle(listName)
        .items.getById(itemId)
        .select('*')();
      
      return item as Record<string, any>;
    } catch (err) {
      console.error('[HistoryTracking] Error fetching old values:', err);
      return {};
    }
  }
}
