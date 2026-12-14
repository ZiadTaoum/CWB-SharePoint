import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption,
  PropertyPaneToggle,
  PropertyPaneCheckbox,
  PropertyPaneButton,
  PropertyPaneButtonType
} from '@microsoft/sp-property-pane';
import { getSP } from "./pnpjsConfig";
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'DynamicCrudWebPartStrings';
import DynamicCrud from './components/DynamicCrud';
import { IDynamicCrudProps } from './components/IDynamicCrudProps';

export interface IDynamicCrudWebPartProps {
  description: string;
  formOnly?: boolean;
  workflowFormTemplate?: string;
  workflowFormConditions?: string;
  workflowReadLists?: string[];
  workflowWriteLists?: string[];
  workflowMappingJson?: string;
  itemsList?: string;
  siteRoot?: string;
  orderByField?: string;
  orderByAsc?: string;
  tabsList?: string;
  tabsField?: string;
  lookupField?: string;

  // Custom Tabs Configuration (alternative to field-based tabs)
  customTabsJson?: string;
  customTabsFilterField?: string;
  webPartTitle?: string;
  webPartSubTitle?: string;
  itemsPerPage?: string;
  enablePagination?: boolean;
  tableHeaderTemplate?: string;
  tableBodyTemplate?: string;
  mobileTemplate?: string;
  enableCreate?: boolean;
  enableEdit?: boolean;
  enableDelete?: boolean;
  enableExport?: boolean;
  AllowSearch?: boolean;
  enablePreview?: boolean;
  createFormTitle?: string;
  editFormTitle?: string;
  createFormTemplate?: string;
  editFormTemplate?: string;
  createFormConditions?: string;
  editFormConditions?: string;
  // Related Lists Configuration
  commentList?: string;
  commentFormTemplate?: string;
  commentFormConditions?: string;
  // Rich Text Configuration
  enableRichText?: string;
  richTextFields?: string[];
  // Document Library Configuration
  documentLibraryName?: string;
  attachmentsFieldName?: string;
  caseAttachmentsLookupField?: string;
  customCss?: string;
  customJs?: string;
  customHeader?: boolean;
  headerTemplate?: string;
  headerDynamicListName?: string;
  headerDynamicUrlParam?: string;
  headerDynamicTokenPrefix?: string;
  beforeSubmit?: string;
  noItemsHtml?: string;
  AnnouncementTestEmail?: string;
  // Delete Permission Configuration
  enableDateFilter?: boolean;
  enableTimePicker?: boolean;
  dateFilterField?: string;
  deletePermissionGroup?: string;
  isAnnouncementForm?: string;
  isAnnouncementArchive?: string;
  allowRefreshBTNForm?: string;

  // Current User Filtering (Lookup-based)
  filterCurrentUserLookupField?: string;
  filterCurrentUserLookupList?: string;
  filterCurrentUserLookupEmailField?: string;
  filterCurrentUserLookupActiveField?: string;

  // Vacancies derived from assignments (when Vacancies doesn't have HiringManager)
  deriveVacanciesFromEmployeeJob?: boolean;
  deriveVacanciesEmployeeJobList?: string;
  deriveVacanciesEmployeeJobJobLookupField?: string;
  deriveVacanciesEmployeeJobAssigneeField?: string;

  // Closed rows UI
  closedRowHideSelectors?: string;
}

export default class DynamicCrudWebPart extends BaseClientSideWebPart<IDynamicCrudWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _root: Root | null = null;
  private _environmentMessage: string = '';
  private _listsDropdown: IPropertyPaneDropdownOption[] = [];
  private _tabsListDropdown: IPropertyPaneDropdownOption[] = [];
  private _tabsFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _lookupFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _lookupListFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _lookupListYesNoFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _employeeJobLookupFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _orderByFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _richTextFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _documentLibrariesDropdown: IPropertyPaneDropdownOption[] = [];
  private _caseAttachmentsLookupFieldsDropdown: IPropertyPaneDropdownOption[] = [];

  public render(): void {
    const element: React.ReactElement<IDynamicCrudProps> = React.createElement(
      DynamicCrud,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        formOnly: this.properties.formOnly,
        workflowFormTemplate: this.properties.workflowFormTemplate,
        workflowFormConditions: this.properties.workflowFormConditions,
        workflowReadLists: this.properties.workflowReadLists,
        workflowWriteLists: this.properties.workflowWriteLists,
        workflowMappingJson: this.properties.workflowMappingJson,
        itemsList: this.properties.itemsList,
        siteRoot: this.properties.siteRoot,
        orderByField: this.properties.orderByField,
        orderByAsc: this.properties.orderByAsc,
        tabsList: this.properties.tabsList,
        tabsField: this.properties.tabsField,
        lookupField: this.properties.lookupField,
        customTabsJson: this.properties.customTabsJson,
        customTabsFilterField: this.properties.customTabsFilterField,
        itemsPerPage: this.properties.itemsPerPage,
        enablePagination: this.properties.enablePagination,
        tableHeaderTemplate: this.properties.tableHeaderTemplate,
        tableBodyTemplate: this.properties.tableBodyTemplate,
        mobileTemplate: this.properties.mobileTemplate,
        enableCreate: this.properties.enableCreate,
        enableEdit: this.properties.enableEdit,
        enableDelete: this.properties.enableDelete,
        enableExport: this.properties.enableExport,
        AllowSearch: this.properties.AllowSearch,
        enablePreview: this.properties.enablePreview,
        createFormTitle: this.properties.createFormTitle,
        editFormTitle: this.properties.editFormTitle,
        customCss: this.properties.customCss,
        customJs: this.properties.customJs,
        beforeSubmit: this.properties.beforeSubmit,
        customHeader: this.properties.customHeader,
        headerTemplate: this.properties.headerTemplate,
        headerDynamicListName: this.properties.headerDynamicListName,
        headerDynamicUrlParam: this.properties.headerDynamicUrlParam,
        headerDynamicTokenPrefix: this.properties.headerDynamicTokenPrefix,
        createFormTemplate: this.properties.createFormTemplate,
        editFormTemplate: this.properties.editFormTemplate,
        createFormConditions: this.properties.createFormConditions,
        editFormConditions: this.properties.editFormConditions,
        commentList: this.properties.commentList,
        commentFormTemplate: this.properties.commentFormTemplate,
        commentFormConditions: this.properties.commentFormConditions,
        enableRichText: this.properties.enableRichText,
        richTextFields: this.properties.richTextFields,
        documentLibraryName: this.properties.documentLibraryName,
        attachmentsFieldName: this.properties.attachmentsFieldName,
        caseAttachmentsLookupField: this.properties.caseAttachmentsLookupField,
        noItemsHtml: this.properties.noItemsHtml,
        deletePermissionGroup: this.properties.deletePermissionGroup,
        AnnouncementTestEmail: this.properties.AnnouncementTestEmail,
        isAnnouncementForm: this.properties.isAnnouncementForm,
        isAnnouncementArchive: this.properties.isAnnouncementArchive,
        allowRefreshBTNForm: this.properties.allowRefreshBTNForm,
        enableDateFilter: this.properties.enableDateFilter,
        enableTimePicker: this.properties.enableTimePicker,
        dateFilterField: this.properties.dateFilterField,

        filterCurrentUserLookupField: this.properties.filterCurrentUserLookupField,
        filterCurrentUserLookupList: this.properties.filterCurrentUserLookupList,
        filterCurrentUserLookupEmailField: this.properties.filterCurrentUserLookupEmailField,
        filterCurrentUserLookupActiveField: this.properties.filterCurrentUserLookupActiveField,

        deriveVacanciesFromEmployeeJob: this.properties.deriveVacanciesFromEmployeeJob,
        deriveVacanciesEmployeeJobList: this.properties.deriveVacanciesEmployeeJobList,
        deriveVacanciesEmployeeJobJobLookupField: this.properties.deriveVacanciesEmployeeJobJobLookupField,
        deriveVacanciesEmployeeJobAssigneeField: this.properties.deriveVacanciesEmployeeJobAssigneeField,
        closedRowHideSelectors: this.properties.closedRowHideSelectors,
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
  }

  private async loadLookupListFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("Title", "InternalName", "TypeAsString", "FieldTypeKind")();

      const cleaned = (fields || []).filter((f: any) => !String(f.InternalName || '').startsWith('_'));
      this._lookupListFieldsDropdown = cleaned.map((f: any) => ({
        key: f.InternalName,
        text: `${f.Title} (${f.InternalName})`
      }));

      this._lookupListYesNoFieldsDropdown = cleaned
        .filter((f: any) => f.TypeAsString === 'Boolean' || f.FieldTypeKind === 8)
        .map((f: any) => ({ key: f.InternalName, text: `${f.Title} (${f.InternalName})` }));
    } catch (err: any) {
      console.error("Error loading lookup list fields:", err);
      this._lookupListFieldsDropdown = [];
      this._lookupListYesNoFieldsDropdown = [];
    }
  }

  private async loadEmployeeJobLookupFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("Title", "InternalName", "TypeAsString", "FieldTypeKind")();

      this._employeeJobLookupFieldsDropdown = (fields || [])
        .filter((f: any) => !String(f.InternalName || '').startsWith('_'))
        .filter((f: any) => f.TypeAsString === 'Lookup' || f.TypeAsString === 'LookupMulti' || f.FieldTypeKind === 6)
        .map((f: any) => ({
          key: f.InternalName,
          text: `${f.Title} (${f.InternalName})${f.TypeAsString === 'LookupMulti' ? ' [Multi]' : ''}`
        }));
    } catch (err: any) {
      console.error("Error loading employee job lookup fields:", err);
      this._employeeJobLookupFieldsDropdown = [];
    }
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    const message = await this._getEnvironmentMessage();
    this._environmentMessage = message;
  }

  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    await this.loadLists();
    await this.loadDocumentLibraries();
    if (this.properties.itemsList) {
      await this.loadLookupFields(this.properties.itemsList);
      await this.loadOrderByFields(this.properties.itemsList);
      await this.loadRichTextFields(this.properties.itemsList);
      await this.loadCaseAttachmentsLookupFields(this.properties.itemsList);
      // If tabsList is not set or same as itemsList, load tabs fields from itemsList
      const tabsListToUse = (!this.properties.tabsList || this.properties.tabsList.trim() === "" || this.properties.tabsList === this.properties.itemsList)
        ? this.properties.itemsList
        : this.properties.tabsList;
      if (tabsListToUse) {
        await this.loadTabsFields(tabsListToUse);
      }
    }

    if (this.properties.filterCurrentUserLookupList) {
      await this.loadLookupListFields(this.properties.filterCurrentUserLookupList);
    }

    if (this.properties.deriveVacanciesEmployeeJobList) {
      await this.loadEmployeeJobLookupFields(this.properties.deriveVacanciesEmployeeJobList);
    }
    this.context.propertyPane.refresh();
  }

  private async loadOrderByFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("InternalName,Title,TypeAsString,ReadOnlyField")();

      this._orderByFieldsDropdown = fields
        .filter((f: any) => {
          if (["Note", "MultiChoice", "LookupMulti"].includes(f.TypeAsString)) {
            return false;
          }
          // Always allow common read-only system fields used for sorting
          if (f.ReadOnlyField && ["Modified", "Created", "ID"].includes(f.InternalName)) {
            return true;
          }
          return !f.ReadOnlyField;
        })
        .filter((f: any) => !String(f.InternalName || '').startsWith('_'))
        .map((f: any) => ({ key: f.InternalName, text: `${f.Title} (${f.InternalName})` }));
    } catch (err: any) {
      console.error("Error loading order by fields:", err);
      this._orderByFieldsDropdown = [];
    }
  }

  /** Generate checkbox fields for rich text fields */
  private getRichTextCheckboxFields(): any[] {
    if (!this.properties.enableRichText || this.properties.enableRichText !== "true") {
      return [];
    }

    return this._richTextFieldsDropdown.map(field => {
      const isChecked = this.properties.richTextFields?.includes(String(field.key)) || false;
      return PropertyPaneCheckbox(`richTextField_${field.key}`, {
        text: field.text,
        checked: isChecked
      });
    });
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if ((propertyPath.startsWith('workflowReadList_') || propertyPath.startsWith('workflowWriteList_')) && newValue !== oldValue) {
      const isRead = propertyPath.startsWith('workflowReadList_');
      const prefix = isRead ? 'workflowReadList_' : 'workflowWriteList_';
      const listName = propertyPath.replace(prefix, '');
      const current = isRead ? (this.properties.workflowReadLists || []) : (this.properties.workflowWriteLists || []);

      let next: string[];
      if (newValue) {
        next = current.includes(listName) ? current : [...current, listName];
      } else {
        next = current.filter(l => l !== listName);
      }

      if (isRead) {
        this.properties.workflowReadLists = next;
      } else {
        this.properties.workflowWriteLists = next;
      }

      this.context.propertyPane.refresh();
      return;
    }

    // Handle individual rich text field checkbox changes
    if (propertyPath.startsWith("richTextField_") && newValue !== oldValue) {
      const fieldKey = propertyPath.replace("richTextField_", "");
      const currentFields = this.properties.richTextFields || [];

      if (newValue) {
        // Add field if checked and not already in array
        if (!currentFields.includes(fieldKey)) {
          this.properties.richTextFields = [...currentFields, fieldKey];
        }
      } else {
        // Remove field if unchecked
        this.properties.richTextFields = currentFields.filter(f => f !== fieldKey);
      }
      this.context.propertyPane.refresh();
      return;
    }

    if (propertyPath === "enableRichText" && newValue !== oldValue) {
      this.properties.enableRichText = newValue;
      // Clear rich text fields when disabling rich text
      if (newValue === "false") {
        this.properties.richTextFields = [];
      }
      // When enabling, load available rich text fields so checkboxes appear
      if (newValue === "true" && this.properties.itemsList) {
        void (async () => {
          await this.loadRichTextFields(this.properties.itemsList as string);
          this.context.propertyPane.refresh();
        })();
      }
      // Refresh property pane to show/hide rich text fields checkboxes
      this.context.propertyPane.refresh();
      return;
    }

    // Reload fields when itemsList or tabsList changes
    if (propertyPath === 'itemsList' && newValue) {
      void this.loadLookupFields(newValue);
      void this.loadOrderByFields(newValue);
      void this.loadRichTextFields(newValue);
      void this.loadCaseAttachmentsLookupFields(newValue);
      // If tabsList is empty or same as itemsList, also load tabs fields from itemsList
      const tabsListToUse = (!this.properties.tabsList || this.properties.tabsList.trim() === "" || this.properties.tabsList === newValue)
        ? newValue
        : this.properties.tabsList;
      if (tabsListToUse) {
        void this.loadTabsFields(tabsListToUse);
      }
    }

    if (propertyPath === 'filterCurrentUserLookupList') {
      const list = String(newValue || '').trim();
      if (list) {
        void this.loadLookupListFields(list);
      } else {
        this._lookupListFieldsDropdown = [];
        this._lookupListYesNoFieldsDropdown = [];
      }
    }

    if (propertyPath === 'deriveVacanciesEmployeeJobList') {
      const list = String(newValue || '').trim();
      if (list) {
        void this.loadEmployeeJobLookupFields(list);
      } else {
        this._employeeJobLookupFieldsDropdown = [];
      }
    }

    if (propertyPath === 'tabsList' && newValue) {
      // If tabsList is set to a different list, load its fields
      if (newValue !== this.properties.itemsList) {
        void this.loadTabsFields(newValue);
      } else {
        // If set to same as itemsList, load from itemsList
        if (this.properties.itemsList) {
          void this.loadTabsFields(this.properties.itemsList);
        }
      }
    }

    // Refresh property pane to update dropdowns
    this.context.propertyPane.refresh();
  }

  private async loadLists(): Promise<void> {
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const lists = await sp.web.lists.filter("Hidden eq false").select("Title")();
      this._listsDropdown = lists.map((l: { Title: string }) => ({
        key: l.Title,
        text: l.Title
      }));
      this._tabsListDropdown = [...this._listsDropdown];
    } catch (err: any) {
      console.error("Error loading lists:", err);
      this._listsDropdown = [{ key: "Error", text: "Error loading lists" }];
      this._tabsListDropdown = [{ key: "Error", text: "Error loading lists" }];
    }
  }


  private async loadTabsFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("Title", "InternalName")();

      this._tabsFieldsDropdown = fields
        .filter((f: any) => !f.InternalName.startsWith("_"))
        .map((f: any) => ({
          key: f.InternalName,
          text: `${f.Title} (${f.InternalName})`
        }));
    } catch (err: any) {
      console.error("Error loading tabs fields:", err);
      this._tabsFieldsDropdown = [];
    }
  }

  /** Load rich text fields (Description fields only) for items list */
  private async loadRichTextFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title,TypeAsString")();

      // Multi-line text fields (Note). Include all user fields (not just Description) so users can pick Body/ArabicBody/etc.
      this._richTextFieldsDropdown = fields
        .filter((f: any) => f.TypeAsString === "Note" && !String(f.InternalName || '').startsWith('_'))
        .map((f: any) => ({ key: f.InternalName, text: `${f.Title} (${f.InternalName})` }));
    } catch (err: any) {
      console.error("Error loading rich text fields:", err);
      this._richTextFieldsDropdown = [];
    }
  }

  private async loadLookupFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and TypeAsString eq 'Lookup'")
        .select("Title", "InternalName")();

      this._lookupFieldsDropdown = fields.map((f: any) => ({
        key: f.InternalName,
        text: `${f.Title} (${f.InternalName})`
      }));
    } catch (err: any) {
      console.error("Error loading lookup fields:", err);
      this._lookupFieldsDropdown = [];
    }
  }

  /**
   * Load document libraries for dropdown
   */
  private async loadDocumentLibraries(): Promise<void> {
    try {
      
      const sp = getSP(this.context, this.properties.siteRoot);
      const lists = await sp.web.lists
        .filter("BaseTemplate eq 101 and Hidden eq false")
        .select("Title", "Id")();

      
      this._documentLibrariesDropdown = lists.map((l: { Title: string }) => ({
        key: l.Title,
        text: l.Title
      }));

      if (this._documentLibrariesDropdown.length === 0) {
        this._documentLibrariesDropdown = [{ key: "", text: "No document libraries found" }];
      }
    } catch (err: any) {
      console.error("[DynamicCrudWebPart] Error loading document libraries:", err);
      this._documentLibrariesDropdown = [{ key: "Error", text: "Error loading document libraries" }];
    }
  }

  /**
   * Load lookup fields from Items List for CaseAttachmentsLookupField dropdown
   * Includes both single lookup (Lookup) and multi-lookup (LookupMulti) fields
   */
  private async loadCaseAttachmentsLookupFields(listName: string): Promise<void> {
    if (!listName) {
      this._caseAttachmentsLookupFieldsDropdown = [];
      return;
    }
    try {
      
      const sp = getSP(this.context, this.properties.siteRoot);

      // Get all lookup fields (both single and multi-lookup)
      // SharePoint doesn't support OR in filter, so we get all fields and filter in code
      const allFields = await sp.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("Title", "InternalName", "TypeAsString", "LookupList", "LookupField")();

      // Filter for lookup fields (both Lookup and LookupMulti)
      const lookupFields = allFields.filter((f: any) =>
        f.TypeAsString === 'Lookup' || f.TypeAsString === 'LookupMulti'
      );

      console.log('[DynamicCrudWebPart] Found lookup fields:', lookupFields.length, {
        single: lookupFields.filter((f: any) => f.TypeAsString === 'Lookup').length,
        multi: lookupFields.filter((f: any) => f.TypeAsString === 'LookupMulti').length
      });

      this._caseAttachmentsLookupFieldsDropdown = lookupFields.map((f: any) => ({
        key: f.InternalName,
        text: `${f.Title} (${f.InternalName})${f.TypeAsString === 'LookupMulti' ? ' [Multi]' : ''}`
      }));

      if (this._caseAttachmentsLookupFieldsDropdown.length === 0) {
        this._caseAttachmentsLookupFieldsDropdown = [{ key: "", text: "No lookup fields found" }];
      }
    } catch (err: any) {
      console.error("[DynamicCrudWebPart] Error loading case attachments lookup fields:", err);
      this._caseAttachmentsLookupFieldsDropdown = [];
    }
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = null;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const isFormOnly = this.properties.formOnly === true;
    const deriveEnabled = this.properties.deriveVacanciesFromEmployeeJob === true;
    const previewEnabledByDefault = String(window.location.pathname || '').toLowerCase().includes('/admin/managecareer');

    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: "Basic Settings",
              groupFields: [
                PropertyPaneToggle('formOnly', {
                  label: 'Form Only Mode (Hide Table) ',
                  checked: this.properties.formOnly || false,
                  onText: 'Form only',
                  offText: 'Table'
                }),
                PropertyPaneToggle('customHeader', {
                  label: 'Use Custom Header',
                  checked: this.properties.customHeader || false
                }),
                PropertyPaneTextField('headerTemplate', {
                  label: 'Header Template (HTML)',
                  description: 'Custom HTML template for header (only used if Custom Header is enabled)',
                  multiline: true,
                  rows: 4,
                  value: this.properties.headerTemplate,
                  disabled: !this.properties.customHeader
                }),
                PropertyPaneDropdown('headerDynamicListName', {
                  label: 'Header Dynamic List (Optional)',
                  options: [{ key: '', text: '-- None --' }, ...this._listsDropdown],
                  selectedKey: this.properties.headerDynamicListName || '',
                  disabled: !this.properties.customHeader || this._listsDropdown.length === 0
                }),
                PropertyPaneTextField('headerDynamicUrlParam', {
                  label: 'Header URL Parameter (Optional)',
                  description: 'Query string parameter name for item id (default: JobID). Example: JobID',
                  value: this.properties.headerDynamicUrlParam || 'JobID',
                  disabled: !this.properties.customHeader
                }),
                PropertyPaneTextField('headerDynamicTokenPrefix', {
                  label: 'Header Token Prefix (Optional)',
                  description: 'Token prefix used in headerTemplate (default: Vacancy). Example: Vacancy or Header',
                  value: this.properties.headerDynamicTokenPrefix || 'Vacancy',
                  disabled: !this.properties.customHeader
                }),
                PropertyPaneDropdown('itemsList', {
                  label: isFormOnly ? 'Source List (Read)' : 'Items List',
                  options: this._listsDropdown,
                  selectedKey: this.properties.itemsList,
                  disabled: this._listsDropdown.length === 0
                }),
                PropertyPaneTextField('siteRoot', {
                  label: 'Site Root',
                  description: 'Site root path (e.g., "/English" or leave empty for current site)',
                  value: this.properties.siteRoot || ''
                }),

                ...(deriveEnabled ? [] : [
                  PropertyPaneDropdown('filterCurrentUserLookupField', {
                    label: 'Filter: Items Lookup Field',
                    options: [{ key: '', text: '-- None --' }, ...this._lookupFieldsDropdown],
                    selectedKey: this.properties.filterCurrentUserLookupField || '',
                    disabled: !this.properties.itemsList || this._lookupFieldsDropdown.length === 0
                  })
                ]),

                PropertyPaneDropdown('filterCurrentUserLookupList', {
                  label: deriveEnabled ? 'User Lookup List' : 'Filter: Lookup List',
                  options: [{ key: '', text: '-- Select List --' }, ...this._listsDropdown],
                  selectedKey: this.properties.filterCurrentUserLookupList || '',
                  disabled: this._listsDropdown.length === 0
                }),
                PropertyPaneDropdown('filterCurrentUserLookupEmailField', {
                  label: deriveEnabled ? 'User Email Field (in User Lookup List)' : 'Filter: Lookup List Email Field',
                  options: [{ key: '', text: '-- Select Field --' }, ...this._lookupListFieldsDropdown],
                  selectedKey: this.properties.filterCurrentUserLookupEmailField || '',
                  disabled: !this.properties.filterCurrentUserLookupList || this._lookupListFieldsDropdown.length === 0
                }),
                PropertyPaneDropdown('filterCurrentUserLookupActiveField', {
                  label: deriveEnabled ? 'User Active Field (Optional)' : 'Filter: Lookup List Active Field (Optional)',
                  options: [{ key: '', text: '-- None --' }, ...this._lookupListYesNoFieldsDropdown],
                  selectedKey: this.properties.filterCurrentUserLookupActiveField || '',
                  disabled: !this.properties.filterCurrentUserLookupList || this._lookupListYesNoFieldsDropdown.length === 0
                })
              ]
            },
            {
              groupName: 'Assigned Items (Derived)',
              groupFields: [
                PropertyPaneToggle('deriveVacanciesFromEmployeeJob', {
                  label: 'Show only items assigned to me (derive from assignments list)',
                  checked: this.properties.deriveVacanciesFromEmployeeJob || false,
                  onText: 'Enabled',
                  offText: 'Disabled'
                }),
                ...(deriveEnabled ? [
                  PropertyPaneDropdown('deriveVacanciesEmployeeJobList', {
                    label: 'Assignments List',
                    options: [{ key: '', text: '-- Select List --' }, ...this._listsDropdown],
                    selectedKey: this.properties.deriveVacanciesEmployeeJobList || 'Employee Job',
                    disabled: this._listsDropdown.length === 0
                  }),
                  PropertyPaneDropdown('deriveVacanciesEmployeeJobAssigneeField', {
                    label: 'Assignments: Assignee Field (Lookup)',
                    options: [{ key: '', text: '-- Select Lookup Field --' }, ...this._employeeJobLookupFieldsDropdown],
                    selectedKey: this.properties.deriveVacanciesEmployeeJobAssigneeField || 'HiringManager',
                    disabled: !this.properties.deriveVacanciesEmployeeJobList || this._employeeJobLookupFieldsDropdown.length === 0
                  }),
                  PropertyPaneDropdown('deriveVacanciesEmployeeJobJobLookupField', {
                    label: 'Assignments: Target Item Lookup Field',
                    options: [{ key: '', text: '-- Select Lookup Field --' }, ...this._employeeJobLookupFieldsDropdown],
                    selectedKey: this.properties.deriveVacanciesEmployeeJobJobLookupField || 'JobID',
                    disabled: !this.properties.deriveVacanciesEmployeeJobList || this._employeeJobLookupFieldsDropdown.length === 0
                  }),
                  PropertyPaneTextField('closedRowHideSelectors', {
                    label: 'Closed Items: Hide Selectors (Optional)',
                    description: 'Comma-separated CSS selectors to hide for closed items. Standard edit/delete are always handled.',
                    multiline: true,
                    rows: 3,
                    value: this.properties.closedRowHideSelectors || ''
                  })
                ] : [])
              ]
            },
            ...(isFormOnly ? [
              {
                groupName: 'Form Flow Configuration',
                groupFields: [
                  PropertyPaneTextField('workflowFormTemplate', {
                    label: 'Form Template',
                    description: 'HTML template for the workflow form. Use name="FieldInternalName" for inputs. You will later be able to reference read data from selected lists via mapping. Use headerTemplate to place a button with class "element-create" to open this form.',
                    multiline: true,
                    rows: 14,
                    value: this.properties.workflowFormTemplate || ''
                  }),
                  PropertyPaneTextField('workflowFormConditions', {
                    label: 'Form Conditions',
                    description: 'Define conditions for the workflow form. One condition per line. Same syntax as create/edit conditions.',
                    multiline: true,
                    rows: 6,
                    value: this.properties.workflowFormConditions || ''
                  }),
                  PropertyPaneTextField('workflowMappingJson', {
                    label: 'Form Flow Mapping (JSON)',
                    description: 'JSON describing how to read from selected lists and where to create/update on submit. This will drive multi-list orchestration. Keep it valid JSON.',
                    multiline: true,
                    rows: 12,
                    value: this.properties.workflowMappingJson || ''
                  }),
                  ...(this._listsDropdown.length > 0 ? [] : [])
                ]
              }
            ] : [
              {
                groupName: "Tabs Configuration",
                groupFields: [
                  PropertyPaneTextField('customTabsJson', {
                    label: 'Custom Tabs (JSON)',
                    description: 'Define custom tabs without relying on list fields. Format: [{"title":"Pending","titleAr":"قيد الانتظار","filterField":"Status","filterValue":"Pending","filterOperator":"eq"}]. Leave empty to use field-based tabs below.',
                    multiline: true,
                    rows: 6,
                    value: this.properties.customTabsJson || ''
                  }),
                  PropertyPaneTextField('customTabsFilterField', {
                    label: 'Custom Tabs: Default Filter Field',
                    description: 'Default field to filter items by (can be overridden per tab in JSON). Example: Status',
                    value: this.properties.customTabsFilterField || '',
                    disabled: !this.properties.customTabsJson || this.properties.customTabsJson.trim() === ''
                  }),
                  PropertyPaneDropdown('tabsList', {
                    label: 'Tabs List (Field-Based)',
                    options: [
                      { key: '', text: 'Same as Items List' },
                      ...this._tabsListDropdown
                    ],
                    selectedKey: this.properties.tabsList || '',
                    disabled: this._tabsListDropdown.length === 0 || (!!this.properties.customTabsJson && this.properties.customTabsJson.trim() !== '')
                  }),
                  PropertyPaneDropdown('tabsField', {
                    label: (!this.properties.tabsList || this.properties.tabsList.trim() === "" || this.properties.tabsList === this.properties.itemsList)
                      ? 'Tab Title Field (from Items List)'
                      : 'Tab Title Field (from Tabs List)',
                    options: this._tabsFieldsDropdown,
                    selectedKey: this.properties.tabsField || 'Title',
                    disabled: (!this.properties.itemsList && !this.properties.tabsList) || this._tabsFieldsDropdown.length === 0 || (!!this.properties.customTabsJson && this.properties.customTabsJson.trim() !== '')
                  }),
                  PropertyPaneDropdown('lookupField', {
                    label: 'Lookup Field (Field-Based)',
                    options: this._lookupFieldsDropdown,
                    selectedKey: this.properties.lookupField,
                    disabled: !this.properties.itemsList || this._lookupFieldsDropdown.length === 0 || (!!this.properties.customTabsJson && this.properties.customTabsJson.trim() !== '')
                  }),
                  PropertyPaneButton('clearTabsConfiguration', {
                    text: 'Clear All Tabs Configuration',
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: () => {
                      // Reset tabs configuration back to defaults
                      this.properties.tabsList = '';
                      this.properties.tabsField = '';
                      this.properties.lookupField = '';
                      this.properties.customTabsJson = '';
                      this.properties.customTabsFilterField = '';
                      this.context.propertyPane.refresh();
                      this.render();
                    }
                  })
                ]
              },
              {
                groupName: "Table Configuration",
                groupFields: [
                  PropertyPaneTextField('tableHeaderTemplate', {
                    label: 'Table Header Template',
                    description: 'HTML template for table header. Use {{FieldName}} for field placeholders. Add data-sortable="FieldName" to make columns sortable.',
                    multiline: true,
                    rows: 6,
                    value: this.properties.tableHeaderTemplate || '<th>{{Title}}</th><th>{{Status}}</th><th>Actions</th>'
                  }),
                  PropertyPaneTextField('tableBodyTemplate', {
                    label: 'Table Body Template',
                    description: 'HTML template for each table row. Use {{FieldName}} for field placeholders. Use {{Id}} for item ID in action buttons.',
                    multiline: true,
                    rows: 8,
                    value: this.properties.tableBodyTemplate || '<td>{{Title}}</td><td><span class="status-badge">{{Status}}</span></td><td><button class="element-edit" data-item-id="{{Id}}">Edit</button></td>'
                  }),
                  PropertyPaneTextField('mobileTemplate', {
                    label: 'Mobile / Tablet Card Template',
                    description: 'HTML template used for tablet and mobile card layout. Leave empty to keep table view.',
                    multiline: true,
                    rows: 12,
                    value: this.properties.mobileTemplate || ''
                  }),
                  PropertyPaneTextField('noItemsHtml', {
                    label: 'No Items HTML',
                    description: 'HTML to display when no items are found',
                    multiline: true,
                    rows: 3,
                    value: this.properties.noItemsHtml
                  })
                ]
              },
              {
                groupName: "Sorting",
                groupFields: [
                  PropertyPaneDropdown('orderByField', {
                    label: 'Order By Field',
                    options: this._orderByFieldsDropdown,
                    selectedKey: this.properties.orderByField || 'Created',
                    disabled: !this.properties.itemsList || this._orderByFieldsDropdown.length === 0
                  }),
                  PropertyPaneDropdown('orderByAsc', {
                    label: 'Sort Direction',
                    options: [
                      { key: 'true', text: 'Ascending' },
                      { key: 'false', text: 'Descending' }
                    ],
                    selectedKey: this.properties.orderByAsc || 'false'
                  })
                ]
              },
              {
                groupName: "Modal Configuration",
                groupFields: [
                  PropertyPaneToggle('enablePreview', {
                    label: 'Preview Before Submit (default follows existing behavior)',
                    checked: this.properties.enablePreview !== undefined
                      ? this.properties.enablePreview
                      : previewEnabledByDefault,
                    onText: 'Enabled',
                    offText: 'Disabled'
                  }),
                  PropertyPaneTextField('createFormTitle', {
                    label: 'Create Form Title',
                    description: 'Optional title shown at the top of the create form. Leave blank to use the existing default.',
                    value: this.properties.createFormTitle || ''
                  }),
                  PropertyPaneTextField('editFormTitle', {
                    label: 'Edit Form Title',
                    description: 'Optional title shown at the top of the edit form. Leave blank to use the existing default.',
                    value: this.properties.editFormTitle || ''
                  }),
                  PropertyPaneTextField('createFormTemplate', {
                    label: 'Create Form Template',
                    description: 'HTML template for the create form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field\'s internal name (not display name). Check list settings to find internal names. Dynamic placeholders: {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "open-create-modal" to any button to trigger this modal. ',
                    multiline: true,
                    rows: 12,
                    value: this.properties.createFormTemplate || '<div class="mb-3"><label>Title</label><input type="text" name="Title" class="form-control" required /></div>'
                  }),
                  PropertyPaneTextField('editFormTemplate', {
                    label: 'Edit Form Template',
                    description: 'HTML template for the edit form modal. IMPORTANT: Use <input name="FieldInternalName"> where FieldInternalName is the SharePoint field\'s internal name (not display name). Field values will be automatically populated from the item being edited. Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Use <select name="FieldInternalName">, <textarea name="FieldInternalName"> for other fields. Add class "element-modal-edit" with data-item-id="{{Id}}" to buttons to trigger this modal.',
                    multiline: true,
                    rows: 12,
                    value: this.properties.editFormTemplate || '<div class="mb-3"><label>Title</label><input type="text" name="Title" class="form-control" required /></div>'
                  }),
                  PropertyPaneTextField('createFormConditions', {
                    label: 'Create Form Conditions',
                    description: 'Define field conditions for the create form. One condition per line. Examples:\n- "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value)\n- "BeReadyBy > ReceivedDate" (date field must be greater than another date field)\n- "FieldName required when OtherField=Value" (make field required conditionally)\n- "ClosedOn show when Status=Closed" (show field when condition is met)\n- "ReceivedOn maxDate today" (limit date field to today and earlier)\nFormat: FieldName [action] [condition]',
                    multiline: true,
                    rows: 6,
                    value: this.properties.createFormConditions || ''
                  }),
                  PropertyPaneTextField('editFormConditions', {
                    label: 'Edit Form Conditions',
                    description: 'Define field conditions for the edit form. One condition per line. Examples:\n- "ImplementationStatus disabled until Decision=Approved" (disable field until another field equals value)\n- "BeReadyBy > ReceivedDate" (date field must be greater than another date field)\n- "FieldName required when OtherField=Value" (make field required conditionally)\n- "ClosedOn show when Status=Closed" (show field when condition is met)\n- "ReceivedOn maxDate today" (limit date field to today and earlier)\nFormat: FieldName [action] [condition]',
                    multiline: true,
                    rows: 6,
                    value: this.properties.editFormConditions || ''
                  })
                ]
              },
              {
                groupName: "Related Lists Configuration",
                groupFields: [
                  PropertyPaneDropdown('commentList', {
                    label: 'Comment List',
                    options: this._listsDropdown,
                    selectedKey: this.properties.commentList,
                    disabled: this._listsDropdown.length === 0
                  }),
                  PropertyPaneTextField('commentFormTemplate', {
                    label: 'Comment Form Template',
                    description: 'HTML template for the comment form modal. IMPORTANT: Use name="FieldInternalName" where FieldInternalName is the SharePoint field\'s internal name (not display name). Dynamic placeholders: {{ItemId}} (current item ID), {{Editor.email}} (current user email), {{Date.now}} (current date/time ISO). Example: <textarea name="Comment0"></textarea><input type="hidden" name="CommentBy" value="{{Editor.email}}" /><input type="hidden" name="CommentDate" value="{{Date.now}}" />. Add class "open-comment-modal" or "element-comment" to buttons to trigger this modal.',
                    multiline: true,
                    rows: 8,
                    value: this.properties.commentFormTemplate || ''
                  }),
                  PropertyPaneTextField('commentFormConditions', {
                    label: 'Comment Form Conditions',
                    description: 'Define conditions for the comment form. One condition per line. Example: "CommentTime maxDate today"',
                    multiline: true,
                    rows: 6,
                    value: this.properties.commentFormConditions || ''
                  })
                ]
              }
            ]),
            {
              groupName: "Display Settings",
              groupFields: [
                PropertyPaneToggle('AllowSearch', {
                  label: 'Enable Search',
                  checked: this.properties.AllowSearch !== false,
                  onText: 'Enabled',
                  offText: 'Disabled'
                }),
                PropertyPaneToggle('enablePagination', {
                  label: 'Enable Pagination',
                  checked: this.properties.enablePagination !== false,
                  onText: 'Enabled',
                  offText: 'Disabled'
                })
              ]
            },
            {
              groupName: "Rich Text Configuration",
              groupFields: [
                PropertyPaneDropdown('enableRichText', {
                  label: 'Enable Rich Text',
                  options: [
                    { key: "false", text: "No (Default - Strip HTML)" },
                    { key: "true", text: "Yes (Preserve HTML formatting + CKEditor)" }
                  ],
                  selectedKey: this.properties.enableRichText || "false"
                }),
                ...(this.properties.enableRichText === "true" ? [
                  ...this.getRichTextCheckboxFields()
                ] : [])
              ]
            },
            {
              groupName: "Document Library Configuration",
              groupFields: [
                PropertyPaneDropdown('documentLibraryName', {
                  label: 'Document Library Name (e.g., "Case Attachments" or "Job Description Attachments")',
                  options: [
                    { key: '', text: '-- None --' },
                    ...this._documentLibrariesDropdown
                  ],
                  selectedKey: this.properties.documentLibraryName || '',
                  disabled: this._documentLibrariesDropdown.length === 0
                }),
                PropertyPaneTextField('attachmentsFieldName', {
                  label: 'Attachments Field Name',
                  description: 'Field name used in form templates for file uploads (default: "Attachments")',
                  value: this.properties.attachmentsFieldName || 'Attachments'
                }),
                PropertyPaneDropdown('caseAttachmentsLookupField', {
                  label: 'Attachments Lookup Field (e.g., "CaseAttachments" or "JobAttachments")',
                  options: [
                    { key: '', text: '-- Select Lookup Field --' },
                    ...this._caseAttachmentsLookupFieldsDropdown
                  ],
                  selectedKey: this.properties.caseAttachmentsLookupField || '',
                  disabled: !this.properties.itemsList || this._caseAttachmentsLookupFieldsDropdown.length === 0
                })
              ]
            },
            {
              groupName: "Advanced",
              groupFields: [
                PropertyPaneTextField('customCss', {
                  label: 'Custom CSS',
                  description: 'Custom CSS styles (optional)',
                  multiline: true,
                  rows: 4,
                  value: this.properties.customCss
                }),
                PropertyPaneTextField('customJs', {
                  label: 'Custom JavaScript',
                  description: 'Custom JavaScript code to run after component renders. Use for custom email sending, external integrations, etc. Functions defined here are available globally.',
                  multiline: true,
                  rows: 10,
                  value: this.properties.customJs
                }),
                PropertyPaneDropdown('isAnnouncementForm', {
                  label: 'is Announcement Form?',
                  options: [
                    { key: "false", text: "No" },
                    { key: "true", text: "Yes" }
                  ],
                  selectedKey: this.properties.isAnnouncementForm || "false"

                }),
                PropertyPaneDropdown('isAnnouncementArchive', {
                  label: 'is Announcement Archive?',
                  options: [
                    { key: "false", text: "No" },
                    { key: "true", text: "Yes" }
                  ],
                  selectedKey: this.properties.isAnnouncementArchive || "false"

                }),
                PropertyPaneDropdown('allowRefreshBTNForm', {
                  label: 'Allow Refresh Form Button?',
                  options: [
                    { key: "false", text: "No" },
                    { key: "true", text: "Yes" }
                  ],
                  selectedKey: this.properties.allowRefreshBTNForm || "false"

                }),
                PropertyPaneDropdown("beforeSubmit", {
                  label: "Before Submission Event",
                  options: [
                    { key: "false", text: "No" },
                    { key: "true", text: "Yes" }
                  ],
                  selectedKey: this.properties.beforeSubmit || "false"
                }),
                PropertyPaneDropdown("AnnouncementTestEmail", {
                  label: "Announcement Test Email?",
                  options: [
                    { key: "false", text: "No" },
                    { key: "true", text: "Yes" }
                  ],
                  selectedKey: this.properties.AnnouncementTestEmail || "false"
                }),
                PropertyPaneTextField('deletePermissionGroup', {
                  label: 'Delete Permission Group',
                  description: 'Optional: SharePoint group name. Site Owners can ALWAYS delete. If specified, members of this group can also delete. Leave empty to allow only Owners to delete.',
                  value: this.properties.deletePermissionGroup || ''
                })
              ]
            },
            {
              groupName: "Filter Settings",
              groupFields: [
                PropertyPaneToggle('enableDateFilter', {
                  label: 'Enable Date Filter',
                  checked: this.properties.enableDateFilter || false
                }),
                PropertyPaneToggle('enableTimePicker', {
                  label: 'Enable Time Picker in Calendar',
                  checked: this.properties.enableTimePicker || false,
                  onText: 'On',
                  offText: 'Off'
                }),
                PropertyPaneTextField('dateFilterField', {
                  label: 'Date Field Internal Name',
                  description: 'Internal name of the field to filter (e.g., Created, Modified)',
                  value: this.properties.dateFilterField || 'Created',
                  disabled: !this.properties.enableDateFilter
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
