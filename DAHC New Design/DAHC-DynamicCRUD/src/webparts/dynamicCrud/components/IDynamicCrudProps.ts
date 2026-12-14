import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IDynamicCrudProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;

  // Mode
  formOnly?: boolean;

  // Workflow (formOnly) Configuration
  workflowFormTemplate?: string;
  workflowFormConditions?: string;
  workflowReadLists?: string[];
  workflowWriteLists?: string[];
  workflowMappingJson?: string;

  // List Configuration
  itemsList?: string;
  siteRoot?: string;

  // Tabs Configuration
  tabsList?: string;
  tabsField?: string;
  lookupField?: string;
  
  // Custom Tabs Configuration (alternative to field-based tabs)
  customTabsJson?: string; // JSON array of custom tabs: [{"title": "Pending", "titleAr": "قيد الانتظار", "filterField": "Status", "filterValue": "Pending"}]
  customTabsFilterField?: string; // Default filter field for custom tabs (can be overridden per tab)

  // Display Configuration
  webPartTitle?: string;
  webPartSubTitle?: string;
  customHeader?: boolean;
  headerTemplate?: string;
  headerDynamicListName?: string;
  headerDynamicUrlParam?: string;
  headerDynamicTokenPrefix?: string;
  itemsPerPage?: string;
  enablePagination?: boolean;

  // Table Configuration
  tableHeaderTemplate?: string; // HTML template for table header (thead)
  tableBodyTemplate?: string; // HTML template for table body rows (tbody)
  mobileTemplate?: string; // HTML template for mobile/tablet card layout (fallback to table when empty)

  // CRUD Configuration
  enableCreate?: boolean;
  enableEdit?: boolean;
  enableDelete?: boolean;
  enableExport?: boolean;

  // Search
  AllowSearch?: boolean;

  // Sorting
  orderByField?: string;
  orderByAsc?: string;

  // Modal Configuration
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

  // Document Library Configuration for File Uploads
  documentLibraryName?: string; // Name of document library (e.g., "Case Attachments" or "Job Description Attachments")
  attachmentsFieldName?: string; // Field name in form template (default: "Attachments")
  caseAttachmentsLookupField?: string; // Lookup field name (e.g., "CaseAttachments" or "JobAttachments")

  // Custom CSS
  customCss?: string;

  // Custom JavaScript
  customJs?: string;
  enableDateFilter?: boolean;
  enableTimePicker?: boolean;
  dateFilterField?: string;
  // No Items Message
  noItemsHtml?: string;
  beforeSubmit?: string;
  AnnouncementTestEmail?: string;
  // Delete Permission Configuration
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
