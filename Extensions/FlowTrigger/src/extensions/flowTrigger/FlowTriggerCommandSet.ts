import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import {
  BaseListViewCommandSet,
  IListViewCommandSetListViewUpdatedParameters,
  IListViewCommandSetExecuteEventParameters
} from '@microsoft/sp-listview-extensibility';

const LOG_SOURCE: string = 'FlowTriggerCommandSet';

export interface IFlowTriggerCommandSetProperties {
  targetListId?: string;
  targetListTitle?: string;
  processStatusFieldName?: string;
}

interface ISharePointFieldInfo {
  InternalName?: string;
  Title?: string;
  StaticName?: string;
  EntityPropertyName?: string;
  TypeAsString?: string;
  ValidationFormula?: string;
  ValidationMessage?: string;
  Choices?: {
    results?: string[];
  };
}

interface IResolvedProcessStatusField {
  internalName: string;
  title?: string;
  typeAsString?: string;
  choices: string[];
  validationFormula?: string;
  validationMessage?: string;
}

interface IListValidationInfo {
  validationFormula?: string;
  validationMessage?: string;
}

interface IUpdateItemResult {
  itemId: number;
  outcome: 'updated' | 'skipped' | 'failed';
  detail?: string;
}

export default class FlowTriggerCommandSet extends BaseListViewCommandSet<IFlowTriggerCommandSetProperties> {

  /** Cache for permission levels and group IDs to avoid redundant REST calls. */
  private _permissionCache: Map<string, string> = new Map();

  @override
  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized FlowTriggerCommandSet');
    this._ensureButtonStyles();
    return Promise.resolve();
  }

  @override
  public onListViewUpdated(event: IListViewCommandSetListViewUpdatedParameters): void {
    const approveCommand = this.tryGetCommand('APPROVE_ITEMS');
    const rejectCommand  = this.tryGetCommand('REJECT_ITEMS');

    // Hide immediately while the async check runs (prevents a brief flash).
    if (approveCommand) approveCommand.visible = false;
    if (rejectCommand)  rejectCommand.visible  = false;

    const hasSelection = event.selectedRows.length > 0;
    if (!hasSelection) return;

    const listMatchesTargeting = this._matchesTargetList();
    if (!listMatchesTargeting) return;

    this._resolveCommandVisibility()
      .then((allowed) => {
        if (approveCommand) approveCommand.visible = allowed;
        if (rejectCommand)  rejectCommand.visible  = allowed;

        if (allowed) {
          setTimeout(() => this._applyButtonStyles(), 100);
        }
      })
      .catch((err) => {
        Log.error(LOG_SOURCE, new Error(`Permission check failed: ${err}`));
      });
  }

  @override
  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    switch (event.itemId) {
      case 'APPROVE_ITEMS':
        this._setProcessStatus(event, 'Approved');
        break;
      case 'REJECT_ITEMS':
        this._setProcessStatus(event, 'Rejected');
        break;
      default:
        throw new Error('Unknown command');
    }
  }

  // ---------------------------------------------------------------------------
  // Visibility helpers
  // ---------------------------------------------------------------------------

  private _matchesTargetList(): boolean {
    if (!this.properties.targetListId && !this.properties.targetListTitle) {
      return true;
    }

    const currentListId    = this.context.pageContext.list?.id?.toString();
    const currentListTitle = this.context.pageContext.list?.title;

    if (this.properties.targetListId) {
      const ids = this.properties.targetListId.split(',').map(s => s.trim().toLowerCase());
      if (currentListId && ids.includes(currentListId.toLowerCase())) return true;
    }

    if (this.properties.targetListTitle) {
      const titles = this.properties.targetListTitle.split(',').map(s => s.trim().toLowerCase());
      if (currentListTitle && titles.includes(currentListTitle.toLowerCase())) return true;
    }

    return false;
  }

  /**
   * Shows buttons only if the current user has the "Approvers" permission
   * level on the current list, determined via RoleAssignments.
   */
  private async _resolveCommandVisibility(): Promise<boolean> {
    const currentListId = this.context.pageContext.list?.id?.toString();
    if (!currentListId) return false;

    const isSiteAdmin = await this._isCurrentUserSiteAdmin();
    if (isSiteAdmin) {
      console.log('ℹ️ FlowTrigger - User is site admin, commands are always visible.');
      return true;
    }

    const permissionLevels = await this._getUserPermissionLevelsOnList(currentListId);
    console.log(`ℹ️ FlowTrigger - User permission levels on list "${this.context.pageContext.list?.title}": [${permissionLevels.join(', ')}]`);

    // Allow command visibility for Approvers and common admin-level role names.
    const allowedLevels = new Set(['Approvers', 'Full Control', 'Design', 'Manage Hierarchy']);
    return permissionLevels.some((level) => allowedLevels.has(level));
  }

  /**
   * Determines whether current user is a site collection admin.
   * Uses page context first, then REST as a fallback. Cached for page lifetime.
   */
  private async _isCurrentUserSiteAdmin(): Promise<boolean> {
    const cacheKey = 'currentuser:issiteadmin';
    const cached = this._permissionCache.get(cacheKey);
    if (cached !== undefined) return cached === 'true';

    const legacyIsSiteAdmin = (this.context.pageContext as any)?.legacyPageContext?.isSiteAdmin;
    if (typeof legacyIsSiteAdmin === 'boolean') {
      this._permissionCache.set(cacheKey, legacyIsSiteAdmin ? 'true' : 'false');
      return legacyIsSiteAdmin;
    }

    const webUrl = this.context.pageContext.web.absoluteUrl;
    try {
      const response = await fetch(
        `${webUrl}/_api/web/currentuser?$select=IsSiteAdmin`,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      if (!response.ok) {
        console.warn(`⚠️ FlowTrigger - Could not fetch IsSiteAdmin: ${response.statusText}`);
        this._permissionCache.set(cacheKey, 'false');
        return false;
      }

      const data = await response.json();
      const isAdmin = !!data?.IsSiteAdmin;
      this._permissionCache.set(cacheKey, isAdmin ? 'true' : 'false');
      return isAdmin;
    } catch (error) {
      console.warn(`⚠️ FlowTrigger - Error fetching IsSiteAdmin: ${error}`);
      this._permissionCache.set(cacheKey, 'false');
      return false;
    }
  }

  /**
   * Fetches the current user's effective permission levels on the given list
   * by inspecting RoleAssignments for both direct user membership and
   * SharePoint group membership.
   */
  private async _getUserPermissionLevelsOnList(listId: string): Promise<string[]> {
    const cacheKey = `permissions:${listId}`;
    const cached   = this._permissionCache.get(cacheKey);
    if (cached) return JSON.parse(cached);

    const webUrl = this.context.pageContext.web.absoluteUrl;

    try {
      const userId      = (this.context.pageContext as any).legacyPageContext?.userId as number;
      const userGroupIds = await this._getCurrentUserGroupIds();

      const response = await fetch(
        `${webUrl}/_api/web/lists(guid'${listId}')/RoleAssignments?$expand=Member,RoleDefinitionBindings`,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      if (!response.ok) {
        console.warn(`⚠️ FlowTrigger - Could not fetch RoleAssignments: ${response.statusText}`);
        return [];
      }

      const data = await response.json();
      const permissionLevels: string[] = [];

      for (const assignment of data.value) {
        const member = assignment.Member;
        const roles  = assignment.RoleDefinitionBindings;

        const isDirectUser = member.PrincipalType === 1 && member.Id === userId;
        const isUserGroup  = member.PrincipalType === 8 && userGroupIds.includes(member.Id);

        if (isDirectUser || isUserGroup) {
          for (const role of roles) {
            permissionLevels.push(role.Name);
          }
        }
      }

      const unique = Array.from(new Set(permissionLevels));
      this._permissionCache.set(cacheKey, JSON.stringify(unique));
      return unique;

    } catch (error) {
      console.warn(`⚠️ FlowTrigger - Error fetching RoleAssignments: ${error}`);
      return [];
    }
  }

  /**
   * Fetches the IDs of all SharePoint groups the current user belongs to.
   * Cached for the lifetime of the page.
   */
  private async _getCurrentUserGroupIds(): Promise<number[]> {
    const cacheKey = 'currentuser:groupids';
    const cached   = this._permissionCache.get(cacheKey);
    if (cached) return JSON.parse(cached);

    const webUrl = this.context.pageContext.web.absoluteUrl;

    try {
      const response = await fetch(
        `${webUrl}/_api/web/currentuser/groups?$select=Id`,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      if (!response.ok) {
        console.warn(`⚠️ FlowTrigger - Could not fetch user groups: ${response.statusText}`);
        return [];
      }

      const data = await response.json();
      const ids: number[] = (data?.value || []).map((g: { Id: number }) => g.Id);
      this._permissionCache.set(cacheKey, JSON.stringify(ids));
      return ids;

    } catch (error) {
      console.warn(`⚠️ FlowTrigger - Error fetching user group IDs: ${error}`);
      return [];
    }
  }

  // ---------------------------------------------------------------------------
  // Everything below is unchanged
  // ---------------------------------------------------------------------------

  private async _setProcessStatus(event: IListViewCommandSetExecuteEventParameters, status: string): Promise<void> {
    try {
      const selectedRows = event.selectedRows;
      if (!selectedRows || selectedRows.length === 0) {
        console.error('❌ FlowTrigger - Please select at least one item.');
        return;
      }

      console.log(`🔄 FlowTrigger - Setting ProcessStatus to "${status}" for ${selectedRows.length} items...`);

      const results: IUpdateItemResult[] = await Promise.all(
        selectedRows.map((row: any) => {
          const itemId = Number(row.getValueByName('ID'));
          return this._updateItemProcessStatus(itemId, status);
        })
      );

      const updated = results.filter((r) => r.outcome === 'updated');
      const skipped = results.filter((r) => r.outcome === 'skipped');
      const failed  = results.filter((r) => r.outcome === 'failed');

      console.log(`✅ FlowTrigger - Completed processing ${selectedRows.length} items`);
      console.log(`   Updated: ${updated.length}, Skipped: ${skipped.length}, Failed: ${failed.length}`);

      if (failed.length > 0) {
        this._showStatusPopup(status, updated.length, skipped.length, failed);
      }

      if (updated.length > 0) {
        window.location.reload();
      }
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : String(error);
      Log.error(LOG_SOURCE, new Error(`Error setting ProcessStatus: ${errorMessage}`));
      console.error(`❌ FlowTrigger - Error: ${errorMessage}`);
    }
  }

  private async _updateItemProcessStatus(itemId: number, status: string): Promise<IUpdateItemResult> {
    const webUrl        = this.context.pageContext.web.absoluteUrl;
    const currentListId = this.context.pageContext.list?.id?.toString();

    if (!currentListId) throw new Error('Unable to determine list ID');

    const requestedFieldName = this.properties.processStatusFieldName || 'ProcessStatus';

    try {
      const digestResponse = await fetch(`${webUrl}/_api/contextinfo`, {
        method: 'POST',
        headers: { 'Accept': 'application/json;odata=verbose' }
      });
      const digestData      = await digestResponse.json();
      const formDigestValue = digestData.d.GetContextWebInformation.FormDigestValue;

      let entityTypeName = 'SP.Data.NewsListItem';
      try {
        const listInfoResponse = await fetch(
          `${webUrl}/_api/web/lists(guid'${currentListId}')?$select=ListItemEntityTypeFullName`,
          { headers: { 'Accept': 'application/json;odata=verbose' } }
        );
        if (listInfoResponse.ok) {
          const listInfo = await listInfoResponse.json();
          entityTypeName = listInfo.d.ListItemEntityTypeFullName;
          console.log(`📋 FlowTrigger - Using entity type: ${entityTypeName}`);
        }
      } catch (err) {
        console.warn(`⚠️ FlowTrigger - Could not fetch entity type, using fallback: ${entityTypeName}`);
      }

      const field          = await this._resolveProcessStatusField(currentListId, requestedFieldName);
      const fieldName      = field.internalName;
      const statusToApply  = this._normalizeStatusForField(status, field);
      const listValidation = await this._getListValidationInfo(currentListId);

      const getItemResponse = await fetch(
        `${webUrl}/_api/web/lists(guid'${currentListId}')/items(${itemId})?$select=ID,${fieldName}`,
        { headers: { 'Accept': 'application/json;odata=verbose' } }
      );

      if (!getItemResponse.ok) {
        const errorText = await getItemResponse.text();
        throw new Error(`Failed to get item: ${getItemResponse.statusText} - ${errorText}`);
      }

      const itemData      = await getItemResponse.json();
      const currentValue  = itemData.d[fieldName] || null;
      const currentStatus = currentValue ? String(currentValue).trim() : '';

      if (currentStatus.toLowerCase() === statusToApply.toLowerCase()) {
        console.log(`⏭️ FlowTrigger - Item ${itemId} already has status "${statusToApply}", skipping`);
        return { itemId, outcome: 'skipped', detail: `Already ${statusToApply}` };
      }

      const updateResponse = await fetch(
        `${webUrl}/_api/web/lists(guid'${currentListId}')/items(${itemId})`,
        {
          method: 'POST',
          headers: {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose',
            'X-RequestDigest': formDigestValue,
            'X-HTTP-Method': 'MERGE',
            'IF-MATCH': '*'
          },
          body: JSON.stringify({
            __metadata: { type: entityTypeName },
            [fieldName]: statusToApply
          })
        }
      );

      if (!updateResponse.ok) {
        const errorText            = await updateResponse.text();
        const validateUpdateErrors = await this._probeValidationErrors(currentListId, itemId, fieldName, statusToApply, formDigestValue);
        const diagnosticSuffix     = this._buildValidationDiagnostic(field, listValidation, statusToApply, validateUpdateErrors);
        const errorMessage         = `Failed to update item: ${updateResponse.statusText} - ${errorText}${diagnosticSuffix}`;
        Log.error(LOG_SOURCE, new Error(`Error setting ProcessStatus for item ${itemId}: ${errorMessage}`));
        console.error(`❌ FlowTrigger - Error setting ProcessStatus for item ${itemId}: ${errorMessage}`);
        return { itemId, outcome: 'failed', detail: errorMessage };
      }

      console.log(`✅ FlowTrigger - Item ${itemId} ${fieldName} updated from "${currentStatus}" to "${statusToApply}"`);
      return { itemId, outcome: 'updated', detail: `Updated to ${statusToApply}` };

    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : String(error);
      Log.error(LOG_SOURCE, new Error(`Error setting ProcessStatus for item ${itemId}: ${errorMessage}`));
      console.error(`❌ FlowTrigger - Error setting ProcessStatus for item ${itemId}: ${errorMessage}`);
      return { itemId, outcome: 'failed', detail: errorMessage };
    }
  }

  private async _resolveProcessStatusField(currentListId: string, requestedFieldName: string): Promise<IResolvedProcessStatusField> {
    const webUrl               = this.context.pageContext.web.absoluteUrl;
    const normalizedCandidates = this._buildFieldCandidates(requestedFieldName);
    const fieldsUrl            = `${webUrl}/_api/web/lists(guid'${currentListId}')/fields?$select=InternalName,Title,StaticName,EntityPropertyName,TypeAsString,ValidationFormula,ValidationMessage,Choices`;

    try {
      const response = await fetch(fieldsUrl, { headers: { 'Accept': 'application/json;odata=verbose' } });

      if (!response.ok) {
        const errorText = await response.text();
        console.warn(`⚠️ FlowTrigger - Could not inspect list fields, using "${requestedFieldName}": ${errorText}`);
        return { internalName: requestedFieldName, choices: [] };
      }

      const data   = await response.json();
      const fields: ISharePointFieldInfo[] = data?.d?.results || [];
      const matchedField = fields.find((f) => {
        const vals = [f.InternalName, f.Title, f.StaticName, f.EntityPropertyName]
          .filter((v): v is string => !!v)
          .map((v) => v.trim().toLowerCase());
        return normalizedCandidates.some((c) => vals.includes(c));
      });

      if (matchedField?.InternalName) {
        if (matchedField.InternalName !== requestedFieldName) {
          console.log(`ℹ️ FlowTrigger - Resolved "${requestedFieldName}" → "${matchedField.InternalName}"`);
        }
        return {
          internalName:      matchedField.InternalName,
          title:             matchedField.Title,
          typeAsString:      matchedField.TypeAsString,
          choices:           matchedField.Choices?.results || [],
          validationFormula: matchedField.ValidationFormula,
          validationMessage: matchedField.ValidationMessage
        };
      }

      throw new Error(`Configured field "${requestedFieldName}" was not found in the list schema.`);
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : String(error);
      throw new Error(`${errorMessage} Available fix: update processStatusFieldName for this list.`);
    }
  }

  private _normalizeStatusForField(status: string, field: IResolvedProcessStatusField): string {
    if (!field.choices.length) return status;

    const exactMatch = field.choices.find((c) => c.toLowerCase() === status.toLowerCase());
    if (exactMatch) return exactMatch;

    const aliases: Record<string, string[]> = {
      approved: ['approve', 'approved'],
      rejected: ['reject',  'rejected'],
      approve:  ['approve', 'approved'],
      reject:   ['reject',  'rejected']
    };

    const aliasList  = aliases[status.toLowerCase()];
    if (!aliasList) return status;

    const aliasMatch = field.choices.find((c) => aliasList.includes(c.toLowerCase()));
    if (aliasMatch && aliasMatch.toLowerCase() !== status.toLowerCase()) {
      console.log(`ℹ️ FlowTrigger - Mapped "${status}" → "${aliasMatch}" for field "${field.internalName}"`);
      return aliasMatch;
    }

    return status;
  }

  private async _getListValidationInfo(currentListId: string): Promise<IListValidationInfo> {
    const webUrl = this.context.pageContext.web.absoluteUrl;
    try {
      const response = await fetch(
        `${webUrl}/_api/web/lists(guid'${currentListId}')?$select=ValidationFormula,ValidationMessage`,
        { headers: { 'Accept': 'application/json;odata=verbose' } }
      );
      if (!response.ok) return {};
      const data = await response.json();
      return { validationFormula: data?.d?.ValidationFormula, validationMessage: data?.d?.ValidationMessage };
    } catch {
      return {};
    }
  }

  private async _probeValidationErrors(currentListId: string, itemId: number, fieldName: string, attemptedValue: string, formDigestValue: string): Promise<string[]> {
    const webUrl = this.context.pageContext.web.absoluteUrl;
    try {
      const response = await fetch(
        `${webUrl}/_api/web/lists(guid'${currentListId}')/items(${itemId})/ValidateUpdateListItem`,
        {
          method: 'POST',
          headers: {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose',
            'X-RequestDigest': formDigestValue
          },
          body: JSON.stringify({ formValues: [{ FieldName: fieldName, FieldValue: attemptedValue }], bNewDocumentUpdate: false })
        }
      );
      if (!response.ok) return [];
      const data    = await response.json();
      const results = data?.d?.ValidateUpdateListItem?.results || data?.d?.results || [];
      return (results as Array<any>)
        .filter((e) => !!e?.HasException || !!e?.ErrorMessage)
        .map((e) => `${e?.FieldName || fieldName}: ${e?.ErrorMessage || 'Validation failed'}`)
        .filter((m) => !!m && m.trim().length > 0);
    } catch {
      return [];
    }
  }

  private _buildValidationDiagnostic(field: IResolvedProcessStatusField, listValidation: IListValidationInfo, attemptedValue: string, validateUpdateErrors: string[]): string {
    const d: string[] = [];
    if (field.typeAsString)               d.push(` fieldType=${field.typeAsString}`);
    if (field.choices.length)             d.push(` allowedChoices=[${field.choices.join(', ')}]`);
    if (field.validationFormula)          d.push(` fieldValidationFormula=${field.validationFormula}`);
    if (field.validationMessage)          d.push(` fieldValidationMessage=${field.validationMessage}`);
    if (listValidation.validationFormula) d.push(` listValidationFormula=${listValidation.validationFormula}`);
    if (listValidation.validationMessage) d.push(` listValidationMessage=${listValidation.validationMessage}`);
    if (validateUpdateErrors.length)      d.push(` validateUpdateErrors=[${validateUpdateErrors.join(' | ')}]`);
    return d.length ? ` Diagnostics for "${attemptedValue}":${d.join(';')}` : '';
  }

  private _buildFieldCandidates(fieldName: string): string[] {
    const trimmed    = fieldName.trim();
    const candidates = new Set<string>();
    const add        = (v?: string) => { const n = v?.trim().toLowerCase(); if (n) candidates.add(n); };

    add(trimmed);
    add(trimmed.replace(/_x0020_/gi, ' '));

    if (trimmed.toLowerCase() === 'processstatus') {
      add('Process Status');
      add('Process_x0020_Status');
    }

    if (trimmed.toLowerCase() === 'process_x0020_status') {
      add('Process Status');
      add('ProcessStatus');
    }

    return Array.from(candidates);
  }

  private _showStatusPopup(status: string, updatedCount: number, skippedCount: number, failed: IUpdateItemResult[]): void {
    this._ensurePopupStyles();

    const existingOverlay = document.getElementById('flowtrigger-status-overlay');
    if (existingOverlay) existingOverlay.remove();

    const overlay = document.createElement('div');
    overlay.id    = 'flowtrigger-status-overlay';
    overlay.className = 'flowtrigger-overlay';

    const popup   = document.createElement('div');
    popup.className = 'flowtrigger-popup';

    const title   = document.createElement('h3');
    title.textContent = `${status} results`;

    const summary = document.createElement('p');
    summary.className = 'flowtrigger-summary';
    summary.textContent = `Updated: ${updatedCount} | Skipped: ${skippedCount} | Failed: ${failed.length}`;

    const intro   = document.createElement('p');
    intro.className = 'flowtrigger-intro';
    intro.textContent = 'Some selected items could not be updated.';

    const list    = document.createElement('ul');
    list.className = 'flowtrigger-list';

    const maxItemsToShow = 6;
    failed.slice(0, maxItemsToShow).forEach((result) => {
      const item = document.createElement('li');
      item.textContent = `Item ${result.itemId}: ${this._toFriendlyFailureMessage(result.detail)}`;
      list.appendChild(item);
    });

    if (failed.length > maxItemsToShow) {
      const more = document.createElement('li');
      more.textContent = `...and ${failed.length - maxItemsToShow} more item(s).`;
      list.appendChild(more);
    }

    const tip     = document.createElement('p');
    tip.className = 'flowtrigger-tip';
    tip.textContent = 'Tip: open failed items and ensure validation requirements are satisfied before approving or rejecting.';

    const buttonWrap = document.createElement('div');
    buttonWrap.className = 'flowtrigger-actions';

    const closeBtn  = document.createElement('button');
    closeBtn.type   = 'button';
    closeBtn.className = 'flowtrigger-close-btn';
    closeBtn.textContent = 'Close';
    closeBtn.onclick = () => overlay.remove();

    buttonWrap.appendChild(closeBtn);
    popup.appendChild(title);
    popup.appendChild(summary);
    popup.appendChild(intro);
    popup.appendChild(list);
    popup.appendChild(tip);
    popup.appendChild(buttonWrap);
    overlay.appendChild(popup);

    overlay.addEventListener('click', (e: MouseEvent) => { if (e.target === overlay) overlay.remove(); });
    document.body.appendChild(overlay);
  }

  private _toFriendlyFailureMessage(detail?: string): string {
    if (!detail) return 'This item failed validation. Please review required fields and rules.';

    const normalized = detail.toLowerCase();

    const validateErrorsMatch = detail.match(/validateUpdateErrors=\[(.*?)\]/i);
    if (validateErrorsMatch?.[1]) {
      const concise = validateErrorsMatch[1].split('|')[0].trim();
      if (concise.length > 0) return concise;
    }

    const listValidationMsg = detail.match(/listValidationMessage=([^;]+)/i);
    if (listValidationMsg?.[1]) return listValidationMsg[1].trim();

    if (normalized.includes('splistdatavalidationexception') || normalized.includes('list data validation failed')) {
      return 'This item does not meet list validation rules (e.g. date or required-field conditions).';
    }

    if (normalized.includes('field was not found')) {
      return 'The configured status field could not be found for this list.';
    }

    return 'Could not update due to list validation or item constraints. Please open the item and check required values.';
  }

  private _ensureButtonStyles(): void {
    if (document.getElementById('flowtrigger-button-style')) return;

    const style = document.createElement('style');
    style.id    = 'flowtrigger-button-style';
    style.textContent = `
      button.flowtrigger-command-approve {
        background-color: #28a745 !important;
        color: #ffffff !important;
      }
      button.flowtrigger-command-approve:hover {
        background-color: #218838 !important;
      }
      button.flowtrigger-command-reject {
        background-color: #dc3545 !important;
        color: #ffffff !important;
      }
      button.flowtrigger-command-reject:hover {
        background-color: #c82333 !important;
      }
    `;
    document.head.appendChild(style);
  }

  private _applyButtonStyles(): void {
    document.querySelectorAll('button.flowtrigger-command-approve, button.flowtrigger-command-reject')
      .forEach((b) => b.classList.remove('flowtrigger-command-approve', 'flowtrigger-command-reject'));

    document.querySelectorAll('button').forEach((button) => {
      const role      = (button.getAttribute('role') || '').toLowerCase();
      const isViewTab = role === 'tab' || button.hasAttribute('data-view-id') || button.getAttribute('data-automationid') === 'currentViewTab';
      if (isViewTab) return;

      const ariaLabel  = button.getAttribute('aria-label') || '';
      const title      = button.getAttribute('title') || '';
      const buttonText = button.textContent || '';
      const candidates = [ariaLabel, title, buttonText]
        .map((v) => v.trim().toLowerCase())
        .filter((v) => !!v);

      if (candidates.some((v) => v === 'approve' || v.startsWith('approve '))) {
        button.classList.add('flowtrigger-command-approve');
      } else if (candidates.some((v) => v === 'reject' || v.startsWith('reject '))) {
        button.classList.add('flowtrigger-command-reject');
      }
    });
  }

  private _ensurePopupStyles(): void {
    if (document.getElementById('flowtrigger-popup-style')) return;

    const style = document.createElement('style');
    style.id    = 'flowtrigger-popup-style';
    style.textContent = `
      .flowtrigger-overlay {
        position: fixed; inset: 0; background: rgba(0,0,0,0.35);
        display: flex; align-items: center; justify-content: center;
        z-index: 2147483647; padding: 16px;
      }
      .flowtrigger-popup {
        width: min(680px, 100%); max-height: 80vh; overflow: auto;
        background: #ffffff; border-radius: 10px;
        box-shadow: 0 18px 48px rgba(0,0,0,0.25); padding: 20px;
        color: #1f2937; font-family: Segoe UI, Tahoma, Arial, sans-serif;
      }
      .flowtrigger-popup h3 { margin: 0 0 10px; font-size: 20px; }
      .flowtrigger-summary, .flowtrigger-intro, .flowtrigger-tip { margin: 0 0 10px; line-height: 1.4; }
      .flowtrigger-list { margin: 0 0 12px; padding-left: 20px; }
      .flowtrigger-list li { margin-bottom: 6px; }
      .flowtrigger-actions { display: flex; justify-content: flex-end; }
      .flowtrigger-close-btn {
        border: 0; border-radius: 6px; padding: 8px 16px;
        background: #0b5cab; color: #ffffff; cursor: pointer;
      }
      .flowtrigger-close-btn:hover { background: #08498a; }
    `;
    document.head.appendChild(style);
  }
}