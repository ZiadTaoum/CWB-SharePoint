import * as React from 'react';
import styles from './DahcStatictics.module.scss';
import type { IDahcStaticticsProps } from './IDahcStaticticsProps';
import CustomDropdown from './CustomDropdown';
import { SPHttpClient, ISPHttpClientOptions, SPHttpClientResponse } from '@microsoft/sp-http';
// import { SPPermission } from '@microsoft/sp-page-context';
import { WebPartContext } from '@microsoft/sp-webpart-base';
// import * as ReactDOM from 'react-dom';
import * as ReactDOM from 'react-dom';
// import Swal from 'sweetalert2';
import { FilePicker } from '@pnp/spfx-controls-react';
import ReactQuill from 'react-quill';
import { ImageUploadService } from "./ImageUploadService";
import { SPPermission } from '@microsoft/sp-page-context';
import SurveyCreation from './SurveyCreation';
import type { ISurveyCreationProps } from './ISurveyCreationProps';
import { SurveyService } from '../../../services/SurveyService';

const Loader = ({ isArabic }: { isArabic?: boolean }): React.ReactElement => (
  <div className={styles.loaderContainer}>
    <div className={styles.loader}></div>
    <div style={{ marginTop: '8px', color: '#666' }}>
      {isArabic ? 'جاري تحميل العناصر...' : 'Loading items...'}
    </div>
  </div>
);

export const baseUrlStg = 'https://apim-intranetsp-stag.dahc.ae/sharepoint';
export const baseUrlDev = 'https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint';
export const tokenDev = 'https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/oauth';
export const tokenStg = 'https://apim-intranetsp-stag.dahc.ae/oauth';
export const tokenLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/oauth';
export const baseURLLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/sharepoint';

type StatusFilter = 0 | 1 | 2 | 3;
type TypeFilter = 'All' | string;
type SortableColumn = 'Title' | 'ArabicTitle' | 'ProcessStatus' | 'createdBy' | 'ProcessApprovedBy';
type SortDirection = 'asc' | 'desc';

interface IStatisticsCounts {
  approved: number;
  pending: number;
  rejected: number;
}

interface IStatisticsItem {
  id: string;
  title: string;
  status: string;
  type: string;
  link?: string | null;
  linkUrl?: string | null;
  modifiedDate?: string;
  modifiedBy?: string;
  authorId?: string;
  editorId?: string;
  createdBy?: string;
  approvedBy?: string;
  source?: string;
  titleAR?: string;
  processStatus: string;
  isHasWorkflow: boolean;
}

interface IStatisticsResponse {
  result: {
    counts?: IStatisticsCounts;
    [key: string]: IStatisticsItem[] | IStatisticsCounts | undefined;
  };
  isSuccess: boolean;
  isSystemError: boolean;
  errorMessageEn: string;
  errorMessageAr: string;
  code: number;
}

interface IStatisticsItemWithCategory extends IStatisticsItem {
  category: string;
  categoryLabel: string;
}

interface IDAHCStatisticsState {

  loading: boolean;
  loading2: boolean;
  error: string | null;
  token: string;
  isArabic: boolean;
  tokenUrl: string;
  baseUrl: string;
  client_secret: string;
  client_id: string;
  ocp: string;
  selectedStatus: StatusFilter;
  selectedType: TypeFilter;
  c1: number;
  c2: number;
  c3: number;
  c4: number;
  categoryData: Record<string, IStatisticsItem[]>;
  accessibleLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }>;
  accessibleAdditionalLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; }>;
  avaialbeLists: Array<{ ListId: string; ListTitle: string; Permission: string[] }>;
  displayingLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }>;
  fullAvailableListsUnified: Array<{ ListId: string; ListTitle: string; Permission: string[] }>;
  fullAvailableListsIT: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }>;
  availableResource: string;
  accessibleHRWorkSpaceLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ValidationFormula?: string; ValidationMessage?: string }>;
  accessibleHRWorkSpaceAdditionalLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; }>;

  accessibleITWorkSpaceLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ValidationFormula?: string; ValidationMessage?: string }>;
  accessibleITWorkSpaceAdditionalLists: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; }>;
  sortColumn: SortableColumn;
  sortDirection: SortDirection;
  currentPage: number;
  itemsPerPage: number;
  selectedTab: number;
  accessEditLists: Array<string>;
  ApprovePermissionLists: Array<string>;
  approvePermissionListsNames: Array<string>;
  onDeleteConfirmed?: (itemId: number) => void | Promise<void>;
  ArrListsFields: Array<listFieldsOBJ>;
  showCalendar: boolean;
  searchValue: string;
  // Rich Text Configuration
  enableRichText?: string;
  richTextFields?: string[];
  advancedSearchFields: Array<{ fieldInternalName: string; enableSearch: boolean; DisaplyedName: string; }>;
}

interface listFieldsOBJ {
  listName: string;
  listFields: Array<IFormField>;
  listSource: string;
}

interface IFormField {
  internalName: string;
  title: string;
  type: string;

  required: boolean;
  readOnly: boolean;
  hidden: boolean;

  defaultValue: any;

  // Choice
  choices?: string[];

  // Lookup
  isLookup?: boolean;
  lookupListId?: string;
  lookupListTitle?: string;
  lookupWebId?: string;
  lookupField?: string;
  allowMultipleValues?: boolean;
  relationshipDeleteBehavior?: string;
  lookupItems?: ILookupItem[];

  // Number / Currency
  min?: number;
  max?: number;

  maxLength: number | null;
  isRichText: boolean;

  schemaXml?: string;
  displayFormat: number;
  NumberOfLines: number;
  ValidationFormula: string;
  ValidationMessage: string;
}

interface ILookupItem {
  id: number;
  text: string;
}

interface IUserPickerPerson {
  key: string;
  displayName: string;
  title: string;
  email: string;
}

interface ISelectedUserPickerPerson extends IUserPickerPerson {
  id: number;
}

interface IThumbnail {
  fieldInternalName: string;
  file: any | null;
}

interface DetailsLinkObj {
  listname: string;
  link: string;
}

interface IDashboardSite {
  Id: number;
  Title: string;
  SiteNameCode: string;
  sitePath: string;
  Show: boolean;
  Order: number;
}

interface IDashboardList {
  Id: number;
  ListTitle: string;
  ListsInternalName: string;
  DisplayingNameOnDashboard: string;
  RelatedSiteId: number;
  IsExtrernal: Boolean;
  Show: Boolean;
  AllowEditAndAdd: Boolean;
  AllowApproveAndReject: Boolean;
  ExternalURL: string;
  Order: number;
}

interface ISharePointListItem {
  Id: string;
  Title: string;
  Hidden: boolean;
  DefaultViewUrl?: string;
  ValidationFormula?: string;
  ValidationMessage?: string;
}

interface ISharePointListResponse {
  value: ISharePointListItem[];
}

export default class DahcStatictics extends React.Component<IDahcStaticticsProps, IDAHCStatisticsState> {

  private readonly statusOptions: Array<{ value: StatusFilter; labelEn: string; labelAr: string }> = [
    { value: 0, labelEn: 'All Status', labelAr: 'كل الحالات' },
    { value: 1, labelEn: 'Pending', labelAr: 'قيد الانتظار' },
    { value: 2, labelEn: 'Approved', labelAr: 'معتمد' },
    { value: 3, labelEn: 'Rejected', labelAr: 'مرفوض' }
  ];

  private readonly listInternalNameByType: Record<string, string> = {
    announcements: 'announcements',
    events: 'events',
    // latestsurvey: 'latest Survey',
    news: 'news',
    offers: 'offers',
    quicklinks: 'quick Links',
    quoteoftheday: 'quoteOfTheDay',
    shareyourthoughts: 'ShareYourThoughtsSubmit'
  };

  private ListsAndPermission: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }> = [];
  private ListsAndPermissionAdditionalUnified: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }> = [];
  private ListsAndPermissionHR: Array<{ ListId: string; ListTitle: string; Permission: string[]; ValidationFormula?: string; ValidationMessage?: string }> = [];
  private ListsAndPermissionHRAdditional: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; }> = [];

  private ListsAndPermissionIT: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }> = [];
  private ListsAndPermissionITAdditional: Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }> = [];

  private deleteModalContainer: HTMLElement | null = null;
  private tinyMCEContentCache: Map<string, string> = new Map();
  private activeRichTextRoots: Map<string, HTMLElement> = new Map();
  private modalContainer: HTMLElement | null = null;
  private surveyCreationMount: HTMLElement | null = null;
  private previewModalContainer: HTMLElement | null = null;
  private staffIdeasDropdownDocHandler: ((e: MouseEvent) => void) | null = null;
  private previewObjectUrls: string[] = [];
  private staffIdeasDropdownScopeEl: HTMLElement | null = null;
  private selectedThumbnail: IThumbnail[] = [];
  private dashboardClickHandler: ((event: MouseEvent) => void) | null = null;
  private static userGroupIdsCache: Map<string, Promise<number[]>> = new Map();
  private t = (en: string, ar: string): string => this.state.isArabic ? ar : en;
  private urlCheckInterval: any = null;
  private initialUrl = window.location.href;
  private errorCreateAndEdit = "";
  // private isFirstTime = true;
  private searchDebounceTimer: any = null;
  private _controller: AbortController | null = null;
  private dashboardSites: Array<IDashboardSite> = [];
  private dashboardLists: Array<IDashboardList> = [];
  // private readonly searchDebounceDelay = 400;

  private viewDetailsLinks: DetailsLinkObj[] = [
    { listname: "News", link: "SitePages/NewsPreviewDetails.aspx?CustomID=" },
    { listname: "Events", link: "SitePages/EventPreviewDetails.aspx?CustomID=" },
    { listname: "Announcements", link: "SitePages/AnnouncementPreviewDetails.aspx?CustomID=" },
    { listname: "Offers", link: "SitePages/OfferPreviewDetails.aspx?CustomID=" },
    { listname: "Upcoming Events", link: "SitePages/UpcomingEventPreviewDetails.aspx?CustomID=" },
  ];

  constructor(props: IDahcStaticticsProps) {
    const currentUrl = window.location.href.toLowerCase();
    const isArabic = currentUrl.indexOf('/ar/') !== -1 || currentUrl.indexOf('/arabic/') !== -1;
    super(props);
    this.state = {
      loading: true,
      loading2: true,
      error: null,
      token: '',
      isArabic,
      tokenUrl: '',
      baseUrl: '',
      client_id: '',
      client_secret: '',
      ocp: '',
      selectedStatus: 0,
      selectedType: 'All',
      c1: 0,
      c2: 0,
      c3: 0,
      c4: 0,
      categoryData: {},
      accessibleLists: [],
      accessibleHRWorkSpaceLists: [],
      accessibleHRWorkSpaceAdditionalLists: [],
      accessibleAdditionalLists: [],
      accessibleITWorkSpaceLists: [],
      accessibleITWorkSpaceAdditionalLists: [],
      accessEditLists: [],
      ApprovePermissionLists: [],
      approvePermissionListsNames: [],
      sortColumn: 'Title',
      sortDirection: 'desc',
      currentPage: 1,
      itemsPerPage: 10,
      selectedTab: 1,
      ArrListsFields: [],
      showCalendar: false,
      searchValue: "",
      advancedSearchFields: [],
      avaialbeLists: [],
      displayingLists: [],
      availableResource: "",
      fullAvailableListsUnified: [],
      fullAvailableListsIT: []

    };

    this.ensureRichTextStyles();

  }

  private formatCategoryLabel = (category: string): string => {
    if (!category) {
      return '';
    }

    return category
      .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
      .replace(/[_-]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/\b\w/g, (char) => char.toUpperCase());
  };

  private mapItemsWithCategory = (items: IStatisticsItem[], category: string): IStatisticsItemWithCategory[] => {
    return items.map((item) => ({
      ...item,
      category,
      categoryLabel: this.formatCategoryLabel(category)
    }));
  };

  private getTypeOptions = (): Array<{ value: TypeFilter; label: string }> => {
    // const arrItems = this.getAllItems();
    // const allItemsUpdated: IStatisticsItemWithCategory[] = arrItems.map(t => {
    //   if (t.type === "StayConnected")
    //     t.type = "Stay Connected";
    //   if (t.type === "PlanYourLeaves")
    //     t.type = "Plan Your Leaves";

    //   return t;
    // });
    const unique = [...new Set(this.state.avaialbeLists.map(item => `${item.ListTitle}`))];
    return [
      { value: 'All', label: this.t('All Component', 'كل القوائم') },
      ...unique.map((category) => ({
        value: category,
        label: category
      }))
    ];
  };

  private getAllItems = (): IStatisticsItemWithCategory[] => {
    return Object.keys(this.state.categoryData).reduce<IStatisticsItemWithCategory[]>((acc, category) => {
      const items = this.state.categoryData[category] || [];
      acc.push(...this.mapItemsWithCategory(items, category));
      return acc;
    }, []);
  };

  private normalizeTypeKey = (value: string): string => {
    return (value || '').toLowerCase().replace(/[\s_-]+/g, '').trim();
  };

  private getItemLink = (item: IStatisticsItemWithCategory): string => {
    // if (item.createdBy === "SharePoint App") {
    //     return '';
    // }
    // else {
    if (!item?.id) {
      return '';
    }

    const candidates = [item.type, item.category].filter((value): value is string => Boolean(value && value.trim().length > 0));
    const matchedList = candidates
      .map((value) => this.listInternalNameByType[this.normalizeTypeKey(value)])
      .find((listName) => Boolean(listName));

    if (!matchedList) {
      return '';
    }

    return `${this.baseSiteUrl}/English/Lists/${encodeURIComponent(matchedList)}/EditForm.aspx?ID=${encodeURIComponent(item.id)}&Source=${encodeURIComponent(window.location.href)}`;
    // }
  };

  private getDisplayType = (item: IStatisticsItemWithCategory): string => {
    const normalizedType = (item.type || '').trim();
    return normalizedType || item.categoryLabel;
  };

  private handleSort = (column: SortableColumn): void => {
    this.setState((prevState) => ({
      loading2: true,
      sortColumn: column,
      sortDirection: prevState.sortColumn === column && prevState.sortDirection === 'asc' ? 'desc' : 'asc',
      currentPage: 1
    }), () => {
      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
    });
  };

  // private getSortableValue = (item: IStatisticsItemWithCategory, column: SortableColumn): string | number => {
  //   switch (column) {
  //     case 'Title':
  //       return (item.title || '').trim().toLowerCase();
  //     case 'ArabicTitle':
  //       return (item.titleAR || '').trim().toLowerCase();
  //     case 'type':
  //       return this.getDisplayType(item).trim().toLowerCase();
  //     case 'source':
  //       return (item.source || '').trim().toLowerCase();
  //     case 'status':
  //       return (item.processStatus || '').trim().toLowerCase();
  //     case 'createdBy':
  //       return (item.createdBy || '').trim().toLowerCase();
  //     case 'approvedBy':
  //       return (item.approvedBy || '').trim().toLowerCase();
  //     default:
  //       return '';
  //   }
  // };

  // private getSortedItems = (items: IStatisticsItemWithCategory[]): IStatisticsItemWithCategory[] => {
  //   const { sortColumn, sortDirection } = this.state;
  //   const sortedItems = [...items];

  //   sortedItems.sort((a, b) => {
  //     const valueA = this.getSortableValue(a, sortColumn);
  //     const valueB = this.getSortableValue(b, sortColumn);

  //     if (typeof valueA === 'number' && typeof valueB === 'number') {
  //       return sortDirection === 'asc' ? valueA - valueB : valueB - valueA;
  //     }

  //     const comparison = String(valueA).localeCompare(String(valueB), undefined, {
  //       numeric: true,
  //       sensitivity: 'base'
  //     });

  //     return sortDirection === 'asc' ? comparison : -comparison;
  //   });

  //   return sortedItems;
  // };

  private renderSortIcon = (column: SortableColumn): React.ReactElement => {
    const { sortColumn, sortDirection } = this.state;
    const isActiveColumn = sortColumn === column;
    const upOpacity = isActiveColumn && sortDirection === 'asc' ? 1 : 0.5;
    const downOpacity = isActiveColumn && sortDirection === 'desc' ? 1 : 0.5;
    const upStroke = isActiveColumn && sortDirection === 'asc' ? '#1B4778' : '#99ADC2';
    const downStroke = isActiveColumn && sortDirection === 'desc' ? '#1B4778' : '#99ADC2';

    return (
      <svg width="17" height="14" viewBox="0 0 17 14" fill="none" xmlns="http://www.w3.org/2000/svg" style={{ display: 'inline-block' }}>
        <path d="M1 4.33333L4.33333 1M4.33333 1L7.66667 4.33333M4.33333 1V12.6667" stroke={upStroke} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" opacity={upOpacity} />
        <path d="M16 9.33333L12.6667 12.6667M12.6667 12.6667L9.33333 9.33333M12.6667 12.6667V1" stroke={downStroke} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" opacity={downOpacity} />
      </svg>
    );
  };

  private renderSortableHeader = (label: string, column: SortableColumn): React.ReactElement => {
    return (
      <button
        type="button"
        onClick={() => this.handleSort(column)}
        style={{
          display: 'inline-flex',
          alignItems: 'center',
          gap: '8px',
          position: 'relative',
          background: 'transparent',
          border: 'none',
          padding: 0,
          margin: 0,
          color: '#002F70',
          fontWeight: 600,
          cursor: 'pointer'
        }}
      >
        <span>{label}</span>
        {this.renderSortIcon(column)}
      </button>
    );
  };

  private renderStatisticsCard = (item: IStatisticsItemWithCategory, approveFilterItems: IStatisticsItemWithCategory[]): React.ReactElement => {
    const itemLink = this.getItemLink(item);
    const itemApprovedBy = item.approvedBy ? item.approvedBy : item.createdBy === "SharePoint App" ? "External System" : item.processStatus === "Approved" ? "External System" : "-";


    const ifItemShouldBeApprove = approveFilterItems.find(t => t.id === item.id && t.source === item.source);

    //var approveFilterItems = this.state.ApprovePermissionLists.length === 0 ? [] : filteredItems.filter(item => item.processStatus === "Pending" && this.state.ApprovePermissionLists.indexOf(item.type) >= 0).map(i => i.id);

    return (
      <div key={`${item.category}-${item.id}`} className={styles.caseCard}>
        <div className={styles.caseCardTop}>
          <span className={styles.caseStatus} style={this.getStatusStyle(item.processStatus)}>
            {item.processStatus || '-'}
          </span>
          <div className={styles.caseCardActions}>
            {itemLink && this.state.accessEditLists.indexOf(item.type) >= 0 ? (
              // <a href={itemLink} target="_blank" rel="noopener noreferrer" className="btn" title={this.t('View', 'عرض')}>
              //     <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')};/Assets/DubaiHealth/images/Action.svg" style={{ width: '40px', height: '40px' }} alt="View" />
              // </a>


              <div className="dynamic-crud-actions-wrapper" data-actions-wrapper="true">
                <button type="button" className="dynamic-crud-actions-trigger btn" data-item-id={item.id} aria-haspopup="menu" aria-expanded="false" data-actions-trigger="true">
                  <img className='ActionImageForStatistcs' src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Action.svg`} alt="Actions" />
                </button>

                <div className="dynamic-crud-actions-menu" role="menu" data-actions-dropdown="true">
                  <a href={itemLink} className="dynamic-crud-actions-item element-modal-edit"  >
                    Edit
                  </a>
                  {ifItemShouldBeApprove ? (
                    <button className="dynamic-crud-actions-item element-ApproveReject" data-item-id={item.id} data-item-type={item.type}>
                      Approve \ Reject
                    </button>
                  ) : ""}

                </div>
              </div>

            ) : (

              <span className="tooltip-wrapper">
                <button
                  className={styles.caseCardActionBtn}
                  disabled
                  aria-describedby="edit-tooltip"
                >
                  <img
                    className='ActionImageForStatistcs'
                    src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Action.svg`}
                    alt="Send"
                  />
                </button>

                <span className="tooltip" role="tooltip" id="edit-tooltip">
                  You can't edit this item
                  <span className="tooltip-arrow"></span>
                </span>
              </span>


            )}

            {/* {itemLink ? (
                            <a
                                href={itemLink}
                                target="_blank"
                                rel="noopener noreferrer"
                                className={styles.caseCardActionBtn}
                                title={this.t('View', 'عرض')}
                            >
                                <img src="/sites/Dev-DubaiHealth/Assets/DubaiHealth/images/Action.svg" alt="View" />
                            </a>
                        ) : (
                            <button className={styles.caseCardActionBtn} type="button" disabled>
                                <img src="/sites/Dev-DubaiHealth/Assets/DubaiHealth/images/Action.svg" alt="Action" />
                            </button>
                        )} */}
          </div>
        </div>

        <div className={styles.caseCardBody}>
          <div className={styles.caseCardRow}>
            <span className={styles.caseCardLabel}>{this.t('ID', 'المعرف')} : </span>
            <span className={styles.caseCardValue}>{item.id}</span>
          </div>
          <div className={styles.caseCardRow}>
            <span className={styles.caseCardLabel}>{this.t('Type', 'النوع')} : </span>
            <span className={styles.caseCardValue}>{this.getDisplayType(item)}</span>
          </div>
          <div className={styles.caseCardRow}>
            <span className={styles.caseCardLabel}>{this.t('Title', 'العنوان')} : </span>
            <span className={styles.caseCardValue}>
              {itemLink ? (
                <a href={itemLink} target="_blank" rel="noopener noreferrer" className={styles.caseTitleLink}>
                  {item.title}
                </a>
              ) : (
                item.title
              )}
            </span>
          </div>
          {/* <div className={styles.caseCardRow}>
                        <span className={styles.caseCardLabel}>{this.t('Modified Date', 'تاريخ التعديل')} : </span>
                        <span className={styles.caseCardValue}>{item.modifiedDate ? new Date(item.modifiedDate).toLocaleDateString(
                            'en-GB', {
                            day: '2-digit',
                            month: 'short',
                            year: 'numeric'
                        }
                        ) : '-'}</span>
                    </div> */}
          {/* <div className={styles.caseCardRow}>
                        <span className={styles.caseCardLabel}>{this.t('Modified By', 'عدلها')} : </span>
                        <span className={styles.caseCardValue}>{item.modifiedBy || '-'}</span>
                    </div> */}
          <div className={styles.caseCardRow}>
            <span className={styles.caseCardLabel}>{this.t('Created By', 'أنشاها')} : </span>
            <span className={styles.caseCardValue}>{item.createdBy || '-'}</span>
          </div>
          <div className={styles.caseCardRow}>
            <span className={styles.caseCardLabel}>{this.t('Approved  By', 'وافق عليها')} : </span>
            <span className={styles.caseCardValue}>{itemApprovedBy}</span>
          </div>
        </div>
      </div>
    );
  };

  private getVisiblePages = (totalPages: number, currentPage: number): Array<number | 'ellipsis'> => {
    if (totalPages <= 7) {
      return Array.from({ length: totalPages }, (_: unknown, index: number) => index + 1);
    }

    const pages = new Set<number>();
    pages.add(1);
    pages.add(2);
    pages.add(3);
    pages.add(totalPages - 2);
    pages.add(totalPages - 1);
    pages.add(totalPages);
    pages.add(currentPage - 1);
    pages.add(currentPage);
    pages.add(currentPage + 1);

    const sortedPages = Array.from(pages)
      .filter((page) => page >= 1 && page <= totalPages)
      .sort((a, b) => a - b);

    const visiblePages: Array<number | 'ellipsis'> = [];

    sortedPages.forEach((page, index) => {
      if (index > 0 && page - sortedPages[index - 1] > 1) {
        visiblePages.push('ellipsis');
      }
      visiblePages.push(page);
    });

    return visiblePages;
  };

  private getStatusStyle = (status: string): React.CSSProperties => {
    const normalizedStatus = (status || '').trim();

    if (normalizedStatus === 'Approved' || normalizedStatus === 'Approve') {
      return {
        width: '100%',
        display: 'inline-flex',
        alignItems: 'center',
        justifyContent: 'center',
        background: '#A5FFBC26',
        borderRadius: '42px',
        border: '1px solid #A5FFBC',
        padding: '4px 12px',
        fontWeight: 400,
        fontSize: '16px',
        lineHeight: '20px',
        color: 'rgba(59, 79, 99, 1)',
        fontFamily: 'Dubai'
      };
    }

    if (normalizedStatus === 'Pending') {
      return {
        width: '100%',
        display: 'inline-flex',
        alignItems: 'center',
        justifyContent: 'center',
        background: 'rgba(244, 205, 30, 0.15)',
        borderRadius: '42px',
        border: '1px solid rgba(246, 171, 39, 1)',
        padding: '4px 12px',
        fontWeight: 400,
        fontSize: '16px',
        lineHeight: '20px',
        color: 'rgba(59, 79, 99, 1)',
        fontFamily: 'Dubai'
      };
    }

    if (normalizedStatus === 'Rejected') {
      return {
        width: '100%',
        display: 'inline-flex',
        alignItems: 'center',
        justifyContent: 'center',
        background: 'rgba(255, 233, 232, 1)',
        borderRadius: '42px',
        border: '1px solid rgba(255, 165, 161, 1)',
        padding: '4px 12px',
        fontWeight: 400,
        fontSize: '16px',
        lineHeight: '20px',
        color: 'rgba(59, 79, 99, 1)',
        fontFamily: 'Dubai'
      };
    }

    return {
      width: '95%',
      margin: '0 auto',
      fontStyle: 'Regular',
      fontSize: '16px',
      color: '#3B4F63',
      border: '0.5px solid #32AFFC',
      lineHeight: '20px',
      background: '#32AFFC59',
      textAlign: 'center',
      borderRadius: '25px',
      padding: '0.5rem 1rem',
      fontWeight: 400,
      display: 'inline-block'
    };
  };

  private getSelectedLists = (): string[] => {
    if (this.state.selectedType !== 'All') {
      return this.state.avaialbeLists.filter((list) => list.ListTitle === this.state.selectedType).map((list) => `${this.state.availableResource}.${list.ListTitle === "Stay Connected" ? "StayConnected" : list.ListTitle}`);
    }
    return this.state.avaialbeLists.map((list) => `${this.state.availableResource}.${list.ListTitle === "Stay Connected" ? "StayConnected" : list.ListTitle}`);
  };

  private handlePageChange = (page: number): void => {
    this.setState({ currentPage: page }, () => {
      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
      // this.addEventListeners();
    });
  };

  private handleItemsPerPageChange = (e: React.ChangeEvent<HTMLSelectElement>): void => {
    const value = parseInt(e.target.value, 10);
    this.setState({ loading2: true, itemsPerPage: value, currentPage: 1 }, () => {
      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
      // this.addEventListeners();
    });
  };

  private submitError = async (err: unknown): Promise<void> => {
    console.error('Statistics WebPart Error:', err);
  };

  private async getToken(): Promise<string> {
    try {
      const url = `${this.state.tokenUrl}/connect/token`;
      const body = new URLSearchParams();
      body.append('grant_type', 'client_credentials');
      body.append('client_id', this.state.client_id);
      body.append('client_secret', this.state.client_secret);
      body.append('scope', 'sharepoint_api sharepoint:read sharepoint:write');

      const res = await fetch(url, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
          'Ocp-Apim-Subscription-Key': this.state.ocp
        },
        body: body.toString()
      });

      if (!res.ok) {
        throw new Error(await res.text());
      }

      const data = await res.json();
      const token = data.access_token;

      if (!token) {
        throw new Error('Token missing from response');
      }

      return `Bearer ${token}`;
    } catch (err) {
      console.log("Error from getToken")
      await this.submitError(err);
      throw err;
    }
  }

  private async fetchStatisticsData(token: string, status: StatusFilter, selectedLists: string[]): Promise<void> {
    try {
      // this.setState({ loading: true });
      var allObjectsOfFilters: { field: string; value: string }[] = [];
      if (this.state.searchValue && this.state.searchValue.trim() !== "") {
        var allcheckBoxsChecked = document.querySelectorAll('.advanced-search-checkbox:checked');
        if (allcheckBoxsChecked.length === 0) {
          var allSearchCheckBoxs = document.querySelectorAll('.advanced-search-checkbox');
          allSearchCheckBoxs.forEach((checkbox) => {
            allObjectsOfFilters.push({ field: checkbox.id.replace("Search", ""), value: this.state.searchValue })
          });

        }
        else {
          allcheckBoxsChecked.forEach((checkbox) => {
            allObjectsOfFilters.push({ field: checkbox.id.replace("Search", ""), value: this.state.searchValue })
          })
        }
      }


      // my submitted requests
      if (this.state.selectedTab === 2) {
        allObjectsOfFilters.push({ field: "createdBy", value: `${this.props.context.pageContext.legacyPageContext.userDisplayName}` });
      }

      // modified by me
      if (this.state.selectedTab === 3) {
        allObjectsOfFilters.push({ field: "modifiedBy", value: `${this.props.context.pageContext.legacyPageContext.userDisplayName}` });
      }


      const apiUrl = `${this.state.baseUrl}/api/v1/sharepoint/itemsbystatus`;
      const requestBody = {
        status: status,
        targetList: selectedLists,
        orderBy: this.state.sortDirection === "asc" ? this.state.sortColumn : `-${this.state.sortColumn}`,
        pageIndex: this.state.currentPage,
        pageSize: this.state.itemsPerPage,
        filters: allObjectsOfFilters
      };

      //{ field: "Title", value: "test" }

      if (this._controller) {
        this._controller.abort();
      }

      this._controller = new AbortController();

      const res = await fetch(apiUrl, {
        method: 'POST',
        headers: {
          Authorization: token,
          'Ocp-Apim-Subscription-Key': this.state.ocp,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(requestBody),
        signal: this._controller.signal
      });

      if (!res.ok) {
        throw new Error('Failed to fetch statistics data');
      }

      const data: IStatisticsResponse = await res.json();

      if (data.isSuccess && data.result) {

        const counts = data.result.counts || { approved: 0, pending: 0, rejected: 0 };
        const categoryData = Object.keys(data.result).reduce<Record<string, IStatisticsItem[]>>((acc, key) => {
          if (key !== 'counts' && key !== 'offers' && key !== 'quoteOfTheDay' && Array.isArray(data.result[key])) {
            acc[key] = data.result[key] as IStatisticsItem[];
          }

          return acc;
        }, {});

        const totalCount = counts.pending + counts.approved + counts.rejected;

        this.setState({
          categoryData,
          c1: counts.pending,
          c2: counts.approved,
          c3: counts.rejected,
          c4: totalCount,
          loading: false,
          loading2: false,
          error: null
        }, () => {
          this.addEventListeners();
        });
      } else {
        throw new Error(data.errorMessageEn || 'API returned error');
      }
    } catch (err) {
      if ((err as Error).name === 'AbortError') {
        return;
      }
      console.log("error from fetchStatisticsData")
      await this.submitError(err);
      this.setState({ loading: false, loading2: false, error: (err as Error).message });
    }
  }

  public async componentDidMount(): Promise<void> {
    try {
      await this.checkEnvironment();

      const [dashboardSites, dashboardLists, checkUserPermission, token] = await Promise.all([
        this.getAllDashBoardSites(),
        this.getAllDashBoardLists(),
        this.getUserPermissionLevel(this.props.context.pageContext.web.absoluteUrl),
        this.getToken()
      ]);
      this.dashboardSites = dashboardSites;
      //console.log("dashboardSites", this.dashboardSites);

      this.dashboardLists = dashboardLists;
      //console.log("dashboardLists", this.dashboardLists);

      var allUnifiedListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.Title === "Unified Homepage")?.Id && list.AllowEditAndAdd).map(list => list.ListTitle);

      const [arr, additionalLists] = await Promise.all([
        this.checkUserPermissionsOnLists(this.props.context),
        this.checkUserPermissionsOnAdditionalLists(this.props.context)
      ]);


      const additionalUnifiedLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? additionalLists : additionalLists.filter(list =>
        list.Permission.indexOf('Full Control') >= 0 ||
        list.Permission.indexOf('Edit') >= 0 ||
        list.Permission.indexOf('Contribute') >= 0
      );


      const accessibleArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? arr.filter(li => allUnifiedListsForAddEdit.indexOf(li.ListTitle) >= 0) : arr.filter(list =>
        (list.Permission.indexOf('Full Control') >= 0 ||
          list.Permission.indexOf('Edit') >= 0 ||
          list.Permission.indexOf('Contribute') >= 0)
        && allUnifiedListsForAddEdit.indexOf(list.ListTitle) >= 0
      );

      //li.ListTitle !== "Share Your Thoughts"
      const accessEditListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? arr.filter(li => allUnifiedListsForAddEdit.indexOf(li.ListTitle) >= 0).map(i => i.ListTitle) : arr.filter(list =>
        (list.Permission.indexOf('Full Control') >= 0 ||
          list.Permission.indexOf('Edit') >= 0 ||
          list.Permission.indexOf('Contribute') >= 0)
        && allUnifiedListsForAddEdit.indexOf(list.ListTitle) >= 0
      ).map(i => i.ListTitle);


      const ApprovePermissionListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? arr.map(i => i.ListTitle) : arr.filter(list =>
        list.Permission.indexOf('Approvers') >= 0 ||
        list.Permission.indexOf('Full Control') >= 0
      ).map(i => i.ListTitle);


      var fullAvailableLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? arr : arr.filter(list =>
        (list.Permission.indexOf('Full Control') >= 0 ||
          list.Permission.indexOf('Edit') >= 0 ||
          list.Permission.indexOf('Contribute') >= 0) ||
        list.Permission.indexOf('Approvers') >= 0
      );
      var selectedLists = fullAvailableLists.map(i => "Unified." + i.ListTitle);
      this.setState({ token });
      await this.fetchStatisticsData(token, 0, selectedLists);


      // const mainLists = Array.from(new Set(accessEditListsArr.concat(ApprovePermissionListsArr)));



      // Enhancememt Here
      // const listsFields: listFieldsOBJ[] = await Promise.all(
      //   mainLists.map(async (list) => {
      //     const fieldsOfList: IFormField[] =
      //       await this.getListFormFields(list, '/');

      //     return {
      //       listName: list,
      //       listFields: fieldsOfList ?? [],
      //       listSource: "/"
      //     };
      //   })
      // );
      const listsFields: listFieldsOBJ[] = [];


      // const arr2 = [
      //   { ListTitle: "Announcements", Permission: ["Full Control"], datasource: "/HR" },
      //   { ListTitle: "Events", Permission: ["Full Control"], datasource: "/HR" },
      //   { ListTitle: "Quick Links", Permission: ["Full Control"], datasource: "/HR" },
      //   { ListTitle: "Stay Connected", Permission: ["Full Control"], datasource: "/HR" },
      //   { ListTitle: "Plan Your Leaves", Permission: ["Full Control"], datasource: "/HR" },
      //   { ListTitle: "Announcements", Permission: ["Full Control"], datasource: "/IT" },
      //   { ListTitle: "Events", Permission: ["Full Control"], datasource: "/IT" },
      //   { ListTitle: "Quick Links", Permission: ["Full Control"], datasource: "/IT" },
      //   { ListTitle: "Stay Connected", Permission: ["Full Control"], datasource: "/IT" },
      //   { ListTitle: "Services", Permission: ["Full Control"], datasource: "/IT" },
      // ];

      // const workspaceListsFields: listFieldsOBJ[] = await Promise.all(
      //   arr2.map(async (list) => {
      //     const fieldsOfList: IFormField[] = await this.getListFormFields(list.ListTitle, list.datasource);
      //     return {
      //       listName: list.ListTitle,
      //       listFields: fieldsOfList ?? [],
      //       listSource: list.datasource
      //     };
      //   })
      // );
      const workspaceListsFields: listFieldsOBJ[] = [];

      const finalListsFields = Array.from(new Set(listsFields.concat(workspaceListsFields)));


      // accessEditListsArr.push("Stay Connected");
      // accessEditListsArr.push("Plan Your Leaves");
      // accessEditListsArr.push("Services");





      this.setState(
        {
          advancedSearchFields:
            [{ fieldInternalName: "summary", enableSearch: false, DisaplyedName: "Summary" },
            { fieldInternalName: "summaryAR", enableSearch: false, DisaplyedName: "Arabic Summary" },
            { fieldInternalName: "title", enableSearch: true, DisaplyedName: "Title" },
            { fieldInternalName: "titleAR", enableSearch: true, DisaplyedName: "Arabic Title" },
            { fieldInternalName: "description", enableSearch: false, DisaplyedName: "Description" },
            { fieldInternalName: "descriptionAR", enableSearch: false, DisaplyedName: "Arabic Description" }],
          ArrListsFields: finalListsFields,
          accessibleHRWorkSpaceLists: [],
          accessibleITWorkSpaceLists: [],
          fullAvailableListsUnified: fullAvailableLists,
          accessibleAdditionalLists: additionalUnifiedLists,
          accessibleLists: accessibleArr,
          displayingLists: accessibleArr,
          avaialbeLists: fullAvailableLists,
          availableResource: "Unified",
          accessEditLists: accessEditListsArr,
          ApprovePermissionLists: ApprovePermissionListsArr,
          loading: false,
          loading2: false
        },
        () => {
          this.addEventListeners();
        }
      );
    } catch (err) {
      console.log("error from componentDidMount")
      await this.submitError(err);
      this.setState({ loading: false, loading2: false, error: (err as Error).message });
    }
  }

  public componentWillUnmount(): void {
    if (this.searchDebounceTimer) {
      clearTimeout(this.searchDebounceTimer);
      this.searchDebounceTimer = null;
    }
    if (this._controller) {
      this._controller.abort();
      this._controller = null;
    }
    if (this.dashboardClickHandler) {
      document.removeEventListener('click', this.dashboardClickHandler);
      this.dashboardClickHandler = null;
    }
  }

  private checkEnvironment(): Promise<void> {
    const url = window.location.href.toLowerCase();
    const isDev = url.indexOf('dev-') !== -1;
    const isUAT = url.indexOf("uat-") !== -1;
    const bb = isDev ? baseUrlDev : isUAT ? baseUrlStg : baseURLLive;
    const tu = isDev ? tokenDev : isUAT ? tokenStg : tokenLive;
    const ocpT = isDev ? '63a246b5c8b9414e8f24061386423831' : isUAT ? '2d1bd39f7be84baeb653d59f18d77c93' : '0deea9464ef5478a88e2464eafd54939';
    const clientIt = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' : isUAT ? 'ad23a147-5efb-4ecd-9c04-b4b7144719d3' : '1488b525-e132-410e-883a-0d02cb63fa09';
    const clientS = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' : isUAT ? 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y' : 's5eXPF82/ddtEqh8WYliS0Ek5+dhSSuMUrIe4H1LCNI=';

    return new Promise((resolve) => {
      this.setState({ baseUrl: bb, tokenUrl: tu, client_id: clientIt, client_secret: clientS, ocp: ocpT }, resolve);
    });
  }


  // private getUserPermissionLevel(): string {

  //   const perms = this.props.context.pageContext.web.permissions;
  //   // console.log(perms);
  //   // console.log(perms.hasAnyPermissions());
  //   if (perms.hasPermission(SPPermission.fullMask)) {
  //     return "Full Control";
  //   }



  //   if (perms.hasPermission(SPPermission.manageWeb)) {
  //     return "Site Owner";
  //   }

  //   if (perms.hasPermission(SPPermission.editListItems)) {
  //     return "Edit";
  //   }

  //   if (perms.hasPermission(SPPermission.viewListItems)) {
  //     return "Read";
  //   }

  //   return "No Access";
  // }


  private async getUserPermissionLevel(webUrl: string): Promise<string> {
    const response = await this.props.context.spHttpClient.get(
      `${webUrl}/_api/web/effectiveBasePermissions`,
      SPHttpClient.configurations.v1
    );

    const data = await response.json();




    const perms = new SPPermission(data);

    if (perms.hasPermission(SPPermission.fullMask)) {
      return "Full Control";
    }

    if (perms.hasPermission(SPPermission.manageWeb)) {
      return "Site Owner";
    }

    if (perms.hasPermission(SPPermission.editListItems)) {
      return "Edit";
    }

    if (perms.hasPermission(SPPermission.viewListItems)) {
      return "Read";
    }

    return "No Access";
  }

  private get baseSiteUrl(): string {
    const pageContext = this.props.context.pageContext as unknown as {
      site?: { absoluteUrl?: string };
      web?: { absoluteUrl?: string };
    };
    const currentUrl =
      pageContext.site?.absoluteUrl ||
      pageContext.web?.absoluteUrl ||
      window.location.origin;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);

      // Find index of first occurrence of "english" or "arabic"
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      // If found, take only path segments before that index; otherwise take all
      const baseSegments = (langIndex !== -1)
        ? pathSegments.slice(0, langIndex)
        : pathSegments;

      // Build the pathname from baseSegments
      const basePath = baseSegments.length > 0
        ? `/${baseSegments.join('/')}`
        : '';
      // Return origin + basePath
      return `${url.origin}${basePath}`;
    } catch (error) {
      console.error('[baseSiteUrl] Error parsing URL:', error);

      // Fallback: manually strip /English or /Arabic and everything after
      // We use regex to strip case-insensitive
      return currentUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
    }
  }

  public render(): React.ReactElement<IDahcStaticticsProps> {

    const {
      loading, loading2, selectedStatus, selectedType, currentPage, itemsPerPage, error,
      selectedTab, accessEditLists, ApprovePermissionLists, c1, c2, c3, c4,
      avaialbeLists, availableResource, displayingLists
    } = this.state;
    const allItems = this.getAllItems();
    const allItemsUpdated: IStatisticsItemWithCategory[] = allItems.map(t => {
      if (t.processStatus === 'Approved' && t.approvedBy === null)
        t.approvedBy = "External System";
      if (t.type === "StayConnected")
        t.type = "Stay Connected";
      if (t.type === "PlanYourLeaves")
        t.type = "Plan Your Leaves";

      return t;
    });
    const typeOptions = this.getTypeOptions();




    // if (loading) {
    //   return <Loader isArabic={this.state.isArabic} />;
    // }

    let filteredItems = (avaialbeLists.length === 0) ? [] : allItemsUpdated;

    // if (selectedType !== 'All') {
    //   filteredItems = allItemsUpdated.filter((item) => {
    //     const normalizedType = (item.type || '').trim().toLowerCase();
    //     const normalizedSource = (item.source || '').trim().toLowerCase();
    //     // const normalizedCategory = item.category.trim().toLowerCase();
    //     const selectedTypeFromDropDown = selectedType.split(" (")[0].trim().toLowerCase();
    //     const selectedSourceFromDropDown = selectedType.split(" (")[1].replace("(", "").replace(")", "").trim().toLowerCase();
    //     //const normalizedSelectedType = selectedType.toLowerCase();
    //     return normalizedType === selectedTypeFromDropDown && normalizedSource === selectedSourceFromDropDown;
    //     //return normalizedCategory === normalizedSelectedType || normalizedType === normalizedSelectedType;
    //   });
    // }

    // if (searchValue && searchValue.trim() !== "") {
    //   var selectedFields = this.state.advancedSearchFields.filter(f => f.enableSearch).map(f => f.fieldInternalName);

    //   filteredItems = filteredItems.filter(item => selectedFields.some(field => (item as any)[field]?.toLowerCase().includes(searchValue.toLowerCase())));
    // }

    // if (selectedStatus === 0) {
    //   filteredItems = filteredItems;
    // }
    // else if (selectedStatus === 1) {
    //   filteredItems = filteredItems.filter(item => item.processStatus === 'Pending');
    // }
    // else if (selectedStatus === 2) {
    //   filteredItems = filteredItems.filter(item => item.processStatus === 'Approved' || item.processStatus === 'Approve');
    // }
    // else {
    //   filteredItems = filteredItems.filter(item => item.processStatus === 'Rejected');
    // }

    // const userId: number = this.props.context.pageContext.legacyPageContext.userId;
    // const isSiteAdmin = this.props.context.pageContext.legacyPageContext.isSiteAdmin;


    // filteredItems = this.getSortedItems(filteredItems);
    // filteredItems = (isSiteAdmin) ? filteredItems : ApprovePermissionLists.length > 0 ? filteredItems.filter(item => item.authorId === userId.toString() || item.editorId === userId.toString() || (item.processStatus === "Pending" && ApprovePermissionLists.indexOf(item.type) >= 0)) : filteredItems.filter(item => item.authorId === userId.toString() || item.editorId === userId.toString());

    // if (selectedTab === 1) {
    //   filteredItems = filteredItems;
    // }
    // else if (selectedTab === 2) {
    //   filteredItems = filteredItems.filter(item => item.authorId === userId.toString());

    // }
    // else if (selectedTab === 3) {
    //   filteredItems = filteredItems.filter(item => item.editorId === userId.toString());

    // }
    // else {
    //   filteredItems = ApprovePermissionLists.length === 0 ? [] : filteredItems.filter(item => item.processStatus === "Pending" && ApprovePermissionLists.indexOf(item.type) >= 0);
    // }

    //.map(i => i.id);

    var allListsForApproveAndReject = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.SiteNameCode === availableResource)?.Id && list.AllowApproveAndReject).map(list => list.ListTitle);

    var approveFilterItems = ApprovePermissionLists.length === 0 ? [] : filteredItems.filter(item => item.processStatus === "Pending" && ApprovePermissionLists.indexOf(item.type) >= 0 && allListsForApproveAndReject.indexOf(item.type) >= 0);




    // var totalItems = filteredItems.length;
    // var totalPending = filteredItems.filter(item => item.processStatus === 'Pending').length;
    // var totalApproved = filteredItems.filter(item => item.processStatus === 'Approved' || item.processStatus === 'Approve').length;
    // var totalRejected = filteredItems.filter(item => item.processStatus === 'Rejected').length;

    const totalPages = itemsPerPage === -1 ? 1 : Math.ceil(((avaialbeLists.length === 0) ? 0 : c4) / itemsPerPage);
    const startIndex = itemsPerPage === -1 ? 0 : (currentPage - 1) * itemsPerPage;
    const paginatedItems = filteredItems;
    const displayFrom = filteredItems.length === 0 ? 0 : itemsPerPage === -1 ? 1 : startIndex + 1;
    const displayTo = filteredItems.length === 0 ? 0 : itemsPerPage === -1 ? filteredItems.length : startIndex + filteredItems.length;



    var sorteddisplayingLists = displayingLists.sort((a, b) => a.Order - b.Order);
    var displayedDashboardSites = this.dashboardSites.filter(site => site.Show === true)?.sort((a, b) => a.Order - b.Order);




    // <div id="ivanti_data2" >
    //             <div className="row">
    //                 {accessibleLists.map(list => (
    //                     <div key={list.ListId} className="col-md-6 col-lg-3 mt-3 col-12">
    //                         <a href={`${this.baseSiteUrl}/English/_layouts/15/ListForm.aspx?PageType=8&ListId=${list.ListId}&Source=/sites/Dev-DubaiHealth/English/SitePages/Dashboard.aspx`} className="contact-us-card  d-flex align-items-center">
    //                             <div className="d-flex flex-column custom-manage-card">
    //                                 <div className="contact-us-card-title">
    //                                     Add {list.ListTitle}
    //                                 </div>
    //                             </div>
    //                         </a>
    //                     </div>
    //                 ))}
    //             </div>
    //         </div>
    // {accessibleLists.map(list => (
    //                     <div key={list.ListId} className="all-quick-link">
    //                         <a href={`${this.baseSiteUrl}/English/_layouts/15/ListForm.aspx?PageType=8&ListId=${list.ListId}&Source=/sites/Dev-DubaiHealth/English/SitePages/Dashboard.aspx`}
    //                             className="all-quick-link-text hide-ar"
    //                             target="_blank"
    //                             rel="noopener noreferrer"
    //                             style={{ color: "rgb(0, 51, 102)" }}>Add {list.ListTitle}</a>

    //                         <span className="quick-link-fav">
    //                             <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
    //                         </span>
    //                     </div>
    //                 ))}
    //  {itemLink ? (
    //                                                             <a href={itemLink} target="_blank" rel="noopener noreferrer" style={{ color: '#002F70', textDecoration: 'none' }}>
    //                                                                 {item.title}
    //                                                             </a>
    //                                                         ) : (
    //                                                             item.title
    //)}

    return (
      <section className={styles.dahcStatictics} >
        {this.props.customCss && <style dangerouslySetInnerHTML={{ __html: this.props.customCss }} />}

        < section className="my-tasks-with-agenda-container custom-row-items-Agenda" >
          <div className="MyTasks-Agenda-container">
            <div className="mytasks-header">
              <div className="mytasks-header-content d-flex align-items-center justify-content-between ">
                <button type="button" data-dl-carousel-action="prev" disabled id="gallery-prevbutton" className="event-gallery-arrow event-gallery-arrow--left">
                  <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#99ADC2" fill="white"></rect>
                    <path d="M20 11.5L14 17.5L20 23.5" stroke="#99ADC2" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
                  </svg>
                </button>
                <div className="d-flex align-items-center">
                  {displayedDashboardSites.map(site => (
                    <button className={`tab-button ${site.SiteNameCode === availableResource ? 'active' : ''}`} disabled={site.SiteNameCode === availableResource} data-tab={site.SiteNameCode}>{site.Title}</button>
                  ))}
                  {/* <button className={`tab-button ${availableResource === 'Unified' ? 'active' : ''}`} disabled={availableResource === 'Unified'} data-tab="unified">Unified Homepage</button>
                  <button className={`tab-button ${availableResource === 'HR' ? 'active' : ''}`} disabled={availableResource === 'HR'} data-tab="hr">HR Workspace</button>
                  <button className={`tab-button ${availableResource === 'IT' ? 'active' : ''}`} disabled={availableResource === 'IT'} data-tab="it">Digital & AI Workspace</button> */}
                </div>
                <button type="button" data-dl-carousel-action="next" disabled id="gallery-nextbutton" className="event-gallery-arrow event-gallery-arrow--right">
                  <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#1B4778" fill="white"></rect>
                    <path d="M14 11.5L20 17.5L14 23.5" stroke="#1B4778" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
                  </svg>

                </button>
              </div>
            </div>
            <div className="tab-content-container quick-links-section custom-row-items-QuickLinks first-design">
              {loading ? (<Loader isArabic={this.state.isArabic} />) :
                sorteddisplayingLists.length === 0 ?
                  (
                    availableResource === 'Unified' && this.state.accessibleAdditionalLists.length > 0 ?
                      <div className='quick-links-grid' >
                        {this.state.accessibleAdditionalLists.map(list => (
                          <><div className="all-quick-link">
                            <a type='button' URL-href={`${list.ListURL}`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                              {list.ListTitle}

                              <span className="quick-link-fav">
                                <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                              </span>
                            </a>
                          </div>
                          </>))}
                      </div >

                      :
                      availableResource === 'HR' && this.state.accessibleHRWorkSpaceAdditionalLists.length > 0 ?
                        <div className='quick-links-grid' >
                          {this.state.accessibleHRWorkSpaceAdditionalLists.map(list => (
                            <><div className="all-quick-link">
                              <a type='button' URL-href={`${list.ListURL}`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                                {list.ListTitle}

                                <span className="quick-link-fav">
                                  <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                                </span>
                              </a>
                            </div>
                            </>
                          ))}
                        </div>
                        :
                        availableResource === 'IT' && this.state.accessibleITWorkSpaceAdditionalLists.length > 0 ?
                          <div className='quick-links-grid' >
                            {this.state.accessibleITWorkSpaceAdditionalLists.map(list => (
                              <><div className="all-quick-link">
                                <a type='button' URL-href={`${list.ListURL}`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                                  {list.ListTitle}

                                  <span className="quick-link-fav">
                                    <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                                  </span>
                                </a>
                              </div>
                              </>
                            ))}
                          </div>
                          : (
                            <div className="no-courses-found d-flex flex-column align-items-center justify-content-center h-100" style={{ minHeight: '300px' }}>
                              <div className="no-item-container d-flex flex-column align-items-center justify-content-center h-100">
                                <img src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Information.svg`} alt="" className="not-item-icon" />
                                <div className="agenda-title hide-ar" style={{ fontSize: '2rem', fontWeight: 700, color: '#002F70' }}>You don't have access</div>
                                <div className="agenda-title hide-en" style={{ fontSize: '2rem', fontWeight: 700, color: '#002F70' }}>لا تملك صلاحية</div>
                                <div className="no-item-txt hide-ar" style={{ color: '#3B4F63', textAlign: 'center' }}>
                                  <span>Try exploring other categories above, or</span><br />
                                  <span>Check back soon, we&apos;re always adding new experiences.</span>
                                </div>
                                <div className="no-item-txt hide-en" style={{ color: '#3B4F63', textAlign: 'center' }}>
                                  <span>حاول استكشاف الفئات الأخرى أعلاه، أو</span><br />
                                  <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
                                </div>
                              </div>
                            </div>
                          )
                  )
                  : (
                    <div className='quick-links-grid' >
                      {/*  {(availableResource === 'Unified' ? '' : availableResource === 'IT' ? : availableRes)} */}
                      {sorteddisplayingLists.map(list => (
                        // list.ListTitle !== "Share Your Thoughts" ?
                        <div key={list.ListId} className="all-quick-link">
                          <button type='button' className="all-quick-link-text hide-ar quickActionBTN" list-Name={list.ListTitle} data-source={`/${availableResource === 'Unified' ? '' : availableResource}`}>
                            Add {list.ListDisplayingName}

                            <span className="quick-link-fav">
                              <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                            </span>
                          </button>
                        </div>
                      ))}

                      {availableResource === 'Unified' && this.state.accessibleAdditionalLists.length > 0 ? this.state.accessibleAdditionalLists.map(list => (
                        <><div className="all-quick-link">
                          <a type='button' URL-href={`${list.ListURL}`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                            {list.ListTitle}

                            <span className="quick-link-fav">
                              <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                            </span>
                          </a>
                        </div>
                        </>
                      ))
                        :
                        availableResource === 'HR' && this.state.accessibleHRWorkSpaceAdditionalLists.length > 0 ? this.state.accessibleHRWorkSpaceAdditionalLists.map(list => (
                          <><div className="all-quick-link">
                            <a type='button' URL-href={`${list.ListURL}`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                              {list.ListTitle}

                              <span className="quick-link-fav">
                                <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                              </span>
                            </a>
                          </div>
                          </>
                        ))
                          // ? (
                          //     <>
                          //       <div className="all-quick-link">
                          //         <a type='button' URL-href={`${this.baseSiteUrl}/English/Hr/Lists/WhatNext/AllItems.aspx`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                          //           HR On Boarding

                          //           <span className="quick-link-fav">
                          //             <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                          //           </span>
                          //         </a>
                          //       </div></>

                          //   ) 
                          : availableResource === 'IT' && this.state.accessibleITWorkSpaceAdditionalLists.map(list => (
                            <><div className="all-quick-link">
                              <a type='button' URL-href={`${list.ListURL}`} className="all-quick-link-text hide-ar quickActionBTNNewTab">
                                {list.ListTitle}

                                <span className="quick-link-fav">
                                  <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                                </span>
                              </a>
                            </div>
                            </>
                          ))}


                    </div>


                  )
              }
            </div>
          </div>
        </section>

        {/* <div className="section-title w-100" style={{ marginTop: '0px !important' }}>
          <div className="main-title">
            <h1 className="hide-ar">Quick Actions</h1>
            <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
              <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C"></rect>
            </svg>
          </div>
        </div>



        <div className="section-title w-100 mt-5">
          <div className="main-title">
            <h1 className="hide-ar">Quick WorkSpaces Actions</h1>
            <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
              <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C"></rect>
            </svg>
          </div>
        </div>
        <div className='quick-links-grid' >

          <div className="all-quick-link">
            <a href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/Hr/Lists/WhatNext/AllItems.aspx" target="_blank" className="all-quick-link-text hide-ar quickActionBTN">
              HR On Boarding

              <span className="quick-link-fav">
                <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
              </span>
            </a>
          </div>

          {accessibleWorkSpacesLists.map(list => (
            <div className="all-quick-link">
              <button type='button' className="all-quick-link-text hide-ar quickActionBTN" list-Name={list.ListTitle} data-source={list.datasource}>
                Add {list.datasource.replace('/', '')} {list.ListTitle}

                <span className="quick-link-fav">
                  <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
                </span>
              </button>
            </div>
          ))}



          <div className="all-quick-link">
            <a href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/It/Lists/WhatNext/AllItems.aspx" target="_blank" className="all-quick-link-text hide-ar quickActionBTN">
              IT On Boarding

              <span className="quick-link-fav">
                <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/openNewWindow.svg`} />
              </span>
            </a>
          </div>

        </div> */}

        < div className="section-title w-100 Activities-Title" >
          <div className="main-title">
            <h1 className="hide-ar">Activities</h1>
            <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
              <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C"></rect>
            </svg>
          </div>
        </div >
        <div id="ivanti_data">
          <div className={styles['stats-header']}>
            <div className={`${styles['stat-box']} ${styles['total-box']}`}>
              <div className={styles['stat-icon']}>
                <svg width="36" height="36" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M4 36C2.9 36 1.958 35.6087 1.174 34.826C0.391333 34.042 0 33.1 0 32V4C0 2.9 0.391333 1.958 1.174 1.174C1.958 0.391333 2.9 0 4 0H26L36 10V32C36 33.1 35.6087 34.042 34.826 34.826C34.042 35.6087 33.1 36 32 36H4ZM8 28H28V24H8V28ZM8 20H28V16H8V20ZM24 12H32L24 4V12ZM8 12H18V8H8V12Z" fill="#fff" />
                </svg>
              </div>
              <div className={styles['stat-number']}>{(avaialbeLists.length === 0) ? 0 : c4}</div>
              <div className={styles['stat-label']}>{this.t('Total', 'الإجمالي')}</div>
            </div>
            <div className={`${styles['stat-box']} ${styles['approved-box']}`}>
              <div className={styles['stat-icon']}>
                <svg width="36" height="36" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M4 36C2.9 36 1.958 35.6087 1.174 34.826C0.391333 34.042 0 33.1 0 32V4C0 2.9 0.391333 1.958 1.174 1.174C1.958 0.391333 2.9 0 4 0H26L36 10V32C36 33.1 35.6087 34.042 34.826 34.826C34.042 35.6087 33.1 36 32 36H4ZM8 28H28V24H8V28ZM8 20H28V16H8V20ZM24 12H32L24 4V12ZM8 12H18V8H8V12Z" fill="#002F70" />
                </svg>
              </div>
              <div className={styles['stat-number']}>{(avaialbeLists.length === 0) ? 0 : c2}</div>
              <div className={styles['stat-label']}>{this.t('Approved', 'معتمد')}</div>
            </div>
            <div className={`${styles['stat-box']} ${styles['pending-box']}`}>
              <div className={styles['stat-icon']}>
                <svg width="36" height="36" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M4 36C2.9 36 1.958 35.6087 1.174 34.826C0.391333 34.042 0 33.1 0 32V4C0 2.9 0.391333 1.958 1.174 1.174C1.958 0.391333 2.9 0 4 0H26L36 10V32C36 33.1 35.6087 34.042 34.826 34.826C34.042 35.6087 33.1 36 32 36H4ZM8 28H28V24H8V28ZM8 20H28V16H8V20ZM24 12H32L24 4V12ZM8 12H18V8H8V12Z" fill="#002F70" />
                </svg>
              </div>
              <div className={styles['stat-number']}>{(avaialbeLists.length === 0) ? 0 : c1}</div>
              <div className={styles['stat-label']}>{this.t('Pending', 'قيد الانتظار')}</div>
            </div>
            <div className={`${styles['stat-box']} ${styles['rejected-box']}`}>
              <div className={styles['stat-icon']}>
                <svg width="36" height="36" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M4 36C2.9 36 1.958 35.6087 1.174 34.826C0.391333 34.042 0 33.1 0 32V4C0 2.9 0.391333 1.958 1.174 1.174C1.958 0.391333 2.9 0 4 0H26L36 10V32C36 33.1 35.6087 34.042 34.826 34.826C34.042 35.6087 33.1 36 32 36H4ZM8 28H28V24H8V28ZM8 20H28V16H8V20ZM24 12H32L24 4V12ZM8 12H18V8H8V12Z" fill="#002F70" />
                </svg>
              </div>
              <div className={styles['stat-number']}>{(avaialbeLists.length === 0) ? 0 : c3}</div>
              <div className={styles['stat-label']}>{this.t('Rejected', 'مرفوض')}</div>
            </div>
          </div>
        </div>
        <div className='TabsContainer'>
          <div className="news-tabs">
            <button className={`news-tab ${selectedTab === 1 ? 'active' : ''}`}
              onClick={(e: React.MouseEvent<HTMLButtonElement>) => {
                // var selectedActiveTab: HTMLButtonElement | null = document.querySelector(".news-tab.active");
                // if (selectedActiveTab)
                //   selectedActiveTab.classList.remove("active");
                // e.currentTarget.classList.add('active');

                var isSelectedTab = this.state.selectedTab === 1 ? true : false;
                this.setState({ loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1 }, () => {
                  if (!isSelectedTab)
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                })
              }}>All</button>
            <button className={`news-tab ${selectedTab === 2 ? 'active' : ''}`}
              onClick={(e: React.MouseEvent<HTMLButtonElement>) => {
                // var selectedActiveTab: HTMLButtonElement | null = document.querySelector(".news-tab.active");
                // if (selectedActiveTab)
                //   selectedActiveTab.classList.remove("active");
                // e.currentTarget.classList.add('active');
                var isSelectedTab = this.state.selectedTab === 2 ? true : false;

                this.setState({ loading2: true, selectedTab: 2, selectedStatus: 0, currentPage: 1 }, () => {
                  if (!isSelectedTab)
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                })
              }}>My Submitted Requests</button>
            <button className={`news-tab ${selectedTab === 3 ? 'active' : ''}`}
              onClick={(e: React.MouseEvent<HTMLButtonElement>) => {
                // var selectedActiveTab: HTMLButtonElement | null = document.querySelector(".news-tab.active");
                // if (selectedActiveTab)
                //   selectedActiveTab.classList.remove("active");
                // e.currentTarget.classList.add('active');
                var isSelectedTab = this.state.selectedTab === 3 ? true : false;
                this.setState({ loading2: true, selectedTab: 3, selectedStatus: 0, currentPage: 1 }, () => {
                  if (!isSelectedTab)
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                })
              }}>My Modified Requests</button>
            <button className={`news-tab ${selectedTab === 4 ? 'active' : ''}`}
              onClick={(e: React.MouseEvent<HTMLButtonElement>) => {
                // var selectedActiveTab: HTMLButtonElement | null = document.querySelector(".news-tab.active");
                // if (selectedActiveTab)
                //   selectedActiveTab.classList.remove("active");
                // e.currentTarget.classList.add('active');
                var isSelectedTab = this.state.selectedTab === 4 ? true : false;
                this.setState({ loading2: true, selectedTab: 4, selectedStatus: 1, currentPage: 1 }, () => {
                  if (!isSelectedTab)
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                })
              }}>Action Needed</button>
          </div>
          <div className="d-flex position-relative" role="search">

            <button className="btn search-Dashboard-btn" role="button" type="button">
              <img src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/search.svg`} alt="" />
            </button>
            <input className="searchDashboardInputBoxEn" type="text" id="searchBox" placeholder="Search by Title and Arabic Title..."
              aria-label="Search Title, Arabic Title..." value={this.state.searchValue ? this.state.searchValue : ""}
              onInput={(e) => {
                this.setState({ searchValue: (e.target as HTMLInputElement).value, currentPage: 1 });
              }} />
            <button className="btn advancedsearch-Dashboard-btn" id="advancedsearch-Dashboard-btn" role="button" type="button">
              <img src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/AdvancedSearch.svg`} alt="" />
            </button>
            <button className="btn advancedsearch-Dashboard-btnClear" role="button" type="button"
              onClick={() => {
                this.setState({ loading2: true, searchValue: "", currentPage: 1 }, () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                });

              }}>
              Clear
            </button>
            <button className="btn advancedsearch-Dashboard-btnAction" role="button" type="button"
              onClick={() => {
                this.setState({ loading2: true, currentPage: 1 }, () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                });
                // const val = (document.getElementById("searchBox") as HTMLInputElement).value;
                // this.setState({ searchValue: val, currentPage: 1 }, () => {

                // });
                // if (this.searchDebounceTimer) {
                //   clearTimeout(this.searchDebounceTimer);
                // }
                // this.searchDebounceTimer = window.setTimeout(() => {

                // }, this.searchDebounceDelay);
              }}>
              Search
            </button>


            <div className="dynamic-advanced-search-menu" role="menu" data-actions-dropdown="true">
              <div style={{ display: "flex", marginBottom: "1rem" }}>
                <input id="TitleSearch" className="advanced-search-checkbox" display-FieldName="Title" internal-FieldName="title"
                  type="checkbox" style={{ width: "18px", height: "18px", cursor: "pointer", marginRight: "10px" }}
                  onChange={(e) => {
                    const fieldName = e.currentTarget.getAttribute("internal-FieldName");
                    const isChecked = e.currentTarget.checked;
                    this.setState((loading) => {
                      return {
                        advancedSearchFields: this.state.advancedSearchFields.map((f) => {
                          if (f.fieldInternalName === fieldName) {
                            return { ...f, enableSearch: isChecked };
                          }
                          return f;
                        })
                        , loading2: true
                      };
                    }, () => {
                      var allChecked = this.state.advancedSearchFields.filter((f) => f.enableSearch === true);
                      if (allChecked.length > 0) {
                        var stringPP = allChecked.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP;
                      }
                      else {
                        var stringPP = this.state.advancedSearchFields.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP
                      }
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                  }}
                  checked={this.state.advancedSearchFields.find((f) => f.fieldInternalName === "title" && f.enableSearch === true) ? true : false} />
                <label className="contact-label" htmlFor="TitleSearch">Title</label>
              </div>

              <div style={{ display: "flex", marginBottom: "1rem" }}>
                <input id="ArabicTitleSearch" className="advanced-search-checkbox" display-FieldName="Arabic Title"
                  internal-FieldName="titleAR" type="checkbox" style={{ width: "18px", height: "18px", cursor: "pointer", marginRight: "10px" }}
                  onChange={(e) => {
                    const fieldName = e.currentTarget.getAttribute("internal-FieldName");
                    const isChecked = e.currentTarget.checked;
                    this.setState(() => {
                      return {
                        advancedSearchFields: this.state.advancedSearchFields.map((f) => {
                          if (f.fieldInternalName === fieldName) {
                            return { ...f, enableSearch: isChecked };
                          }
                          return f;
                        }), loading2: true
                      };
                    }, () => {
                      var allChecked = this.state.advancedSearchFields.filter((f) => f.enableSearch === true);
                      if (allChecked.length > 0) {
                        var stringPP = allChecked.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP;
                      }
                      else {
                        var stringPP = this.state.advancedSearchFields.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP
                      }
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                  }}
                  checked={this.state.advancedSearchFields.find((f) => f.fieldInternalName === "titleAR" && f.enableSearch === true) ? true : false} />
                <label className="contact-label" htmlFor="ArabicTitleSearch">Arabic Title</label>
              </div>


              <div style={{ display: "flex", marginBottom: "1rem" }}>
                <input id="DescriptionSearch" className="advanced-search-checkbox" display-FieldName="Description"
                  internal-FieldName="description"
                  type="checkbox" style={{ width: "18px", height: "18px", cursor: "pointer", marginRight: "10px" }}
                  onChange={(e) => {
                    const fieldName = e.currentTarget.getAttribute("internal-FieldName");
                    const isChecked = e.currentTarget.checked;
                    this.setState(() => {
                      return {
                        advancedSearchFields: this.state.advancedSearchFields.map((f) => {
                          if (f.fieldInternalName === fieldName) {
                            return { ...f, enableSearch: isChecked };
                          }
                          return f;
                        }), loading2: true
                      };
                    }, () => {
                      var allChecked = this.state.advancedSearchFields.filter((f) => f.enableSearch === true);
                      if (allChecked.length > 0) {
                        var stringPP = allChecked.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP;
                      }
                      else {
                        var stringPP = this.state.advancedSearchFields.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP
                      }
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                  }}
                  checked={this.state.advancedSearchFields.find((f) => f.fieldInternalName === "description" && f.enableSearch === true) ? true : false} />
                <label className="contact-label" htmlFor="DescriptionSearch">Description</label>
              </div>

              <div style={{ display: "flex", marginBottom: "1rem" }}>
                <input id="ArabicDescriptionSearch" className="advanced-search-checkbox"
                  display-FieldName="Arabic Description" internal-FieldName="descriptionAR"
                  type="checkbox" style={{ width: "18px", height: "18px", cursor: "pointer", marginRight: "10px" }}
                  onChange={(e) => {
                    const fieldName = e.currentTarget.getAttribute("internal-FieldName");
                    const isChecked = e.currentTarget.checked;
                    this.setState(() => {
                      return {
                        advancedSearchFields: this.state.advancedSearchFields.map((f) => {
                          if (f.fieldInternalName === fieldName) {
                            return { ...f, enableSearch: isChecked };
                          }
                          return f;
                        }), loading2: true
                      };
                    }, () => {
                      var allChecked = this.state.advancedSearchFields.filter((f) => f.enableSearch === true);
                      if (allChecked.length > 0) {
                        var stringPP = allChecked.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP;
                      }
                      else {
                        var stringPP = this.state.advancedSearchFields.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP
                      }
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                  }}
                  checked={this.state.advancedSearchFields.find((f) => f.fieldInternalName === "descriptionAR" && f.enableSearch === true) ? true : false} />
                <label className="contact-label" htmlFor="ArabicDescriptionSearch">Arabic Description</label>
              </div>

              <div style={{ display: "flex", marginBottom: "1rem" }}>
                <input id="SummarySearch" className="advanced-search-checkbox" display-FieldName="Summary"
                  internal-FieldName="summary"
                  type="checkbox" style={{ width: "18px", height: "18px", cursor: "pointer", marginRight: "10px" }}
                  onChange={(e) => {
                    const fieldName = e.currentTarget.getAttribute("internal-FieldName");
                    const isChecked = e.currentTarget.checked;
                    this.setState(() => {
                      return {
                        advancedSearchFields: this.state.advancedSearchFields.map((f) => {
                          if (f.fieldInternalName === fieldName) {
                            return { ...f, enableSearch: isChecked };
                          }
                          return f;
                        }), loading2: true
                      };
                    }, () => {
                      var allChecked = this.state.advancedSearchFields.filter((f) => f.enableSearch === true);
                      if (allChecked.length > 0) {
                        var stringPP = allChecked.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP;
                      }
                      else {
                        var stringPP = this.state.advancedSearchFields.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP
                      }
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                  }}
                  checked={this.state.advancedSearchFields.find((f) => f.fieldInternalName === "summary" && f.enableSearch === true) ? true : false} />
                <label className="contact-label" htmlFor="SummarySearch">Summary</label>
              </div>

              <div style={{ display: "flex", marginBottom: "1rem" }}>
                <input id="ArabicSummarySearch" className="advanced-search-checkbox" display-FieldName="Arabic Summary" internal-FieldName="summaryAR"
                  type="checkbox" style={{ width: "18px", height: "18px", cursor: "pointer", marginRight: "10px" }}
                  onChange={(e) => {
                    const fieldName = e.currentTarget.getAttribute("internal-FieldName");
                    const isChecked = e.currentTarget.checked;
                    this.setState(() => {
                      return {
                        advancedSearchFields: this.state.advancedSearchFields.map((f) => {
                          if (f.fieldInternalName === fieldName) {
                            return { ...f, enableSearch: isChecked };
                          }
                          return f;
                        }), loading2: true
                      };
                    }, () => {
                      var allChecked = this.state.advancedSearchFields.filter((f) => f.enableSearch === true);
                      if (allChecked.length > 0) {
                        var stringPP = allChecked.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP;
                      }
                      else {
                        var stringPP = this.state.advancedSearchFields.map((f) => f.DisaplyedName).join(", ");
                        const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement;
                        searchBoxInput.placeholder = "Search by " + stringPP
                      }
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                  }}
                  checked={this.state.advancedSearchFields.find((f) => f.fieldInternalName === "summaryAR" && f.enableSearch === true) ? true : false} />
                <label className="contact-label" htmlFor="ArabicSummarySearch">Arabic Summary</label>
              </div>

            </div>
            {/* 
            <div className="search-close" data-dhc-bound="true">
              <img src="/sites/Dev-DubaiHealth/assets/DubaiHealth/images/search-close.svg" alt="close" />
            </div>
            <input className="form-control me-2 hide-ar" type="search" id="search-box-en" placeholder="Search by Title..." aria-label="Search by Title..." style={{ maxHeight: "30px !important" }} onChange={(e) => this.setState({ searchValue: e.target.value, currentPage: 1 }, () => {
              this.addEventListeners();
            })} />
            <button className="btn search-btn" role="button" type="button">
              <img src="/sites/Dev-DubaiHealth/assets/DubaiHealth/images/search.svg" alt="" />
            </button> */}
          </div>
        </div>
        <div className="statistics-panel">
          <div className="row g-4">
            {/* {error && this._controller ? (
              <div style={{ color: '#b42318', padding: '1rem' }}>{error}</div>
            ) : (
              <> */}
            <div className="table-panel p-0">
              <div className="table-entries-info d-flex justify-content-between dahc-table-entries-info p-4  gap-md-4">
                <div className="d-flex align-items-center gap-3 flex-wrap">
                  <span style={{ fontSize: '16px', padding: 0 }}>
                    {this.t('Showing', 'عرض')} {displayFrom} {this.t('to', 'إلى')} {displayTo} {this.t('of', 'من')} {(avaialbeLists.length === 0) ? 0 : c4} {this.t('entries', 'عنصر')}
                  </span>
                  <span id="available-resource-span">
                    {availableResource === "HR" ? "HR WorkSpace" : availableResource === "IT" ? "IT WorkSpace" : "Unified Homepage"}
                  </span>
                </div>
                <div className="d-flex gap-4  gap-md-4">

                  {/* <input className="form-control me-2 hide-ar" type="search" id="search-box-en" placeholder="Search..." aria-label="Search..." style={{ maxHeight: '30px !important' }} ></input> */}
                  <CustomDropdown
                    options={typeOptions}
                    disable={false}
                    value={selectedType}
                    onChange={(value) => this.setState({ loading2: true, selectedType: value, currentPage: 1 }, () => {
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    })}
                    className={styles.tableHeaderDropdown}
                  />
                  <CustomDropdown
                    options={this.statusOptions.map((opt) => ({ value: opt.value, label: this.t(opt.labelEn, opt.labelAr) }))}
                    value={selectedStatus}
                    disable={this.state.selectedTab === 4}
                    onChange={async (value) => {
                      this.setState({ loading2: true, selectedStatus: value, currentPage: 1 }, () => {
                        this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                      });
                      // if (this.state.token) {
                      //     await this.fetchStatisticsData(this.state.token, value);
                      // }
                    }}
                    className={styles.tableHeaderDropdown}
                  />
                </div>
                <div className={styles.tableRowsPerPage}>
                  <label className={styles.tableRowsPerPageLabel}>{this.t('Rows per page:', 'عدد الصفوف:')}</label>
                  <select
                    name="itemsPerPage"
                    className={styles.tableRowsPerPageSelect}
                    value={itemsPerPage}
                    onChange={this.handleItemsPerPageChange}
                  >
                    <option value={10}>10</option>
                    <option value={25}>25</option>
                    <option value={50}>50</option>
                    <option value={100}>100</option>
                    <option value={c4}>{this.t('All', 'الكل')}</option>
                  </select>
                </div>
              </div>

              <div className={styles.statisticsCards}>
                {paginatedItems.map((item) => this.renderStatisticsCard(item, approveFilterItems))}
              </div>

              <div className={`table-responsive ${styles.statisticsTableWrapper}`}>
                {/* {filteredItems.length === 0 ? (
                                            <div className="no-courses-found d-flex flex-column align-items-center justify-content-center h-100" style={{ minHeight: '300px' }}>
                                                <div className="no-item-container d-flex flex-column align-items-center justify-content-center h-100">
                                                    <img src="/sites/dev-dubaihealth/Assets/DubaiHealth/images/Information.svg" alt="" className="not-item-icon" />
                                                    <div className="agenda-title hide-ar" style={{ fontSize: '2rem', fontWeight: 700, color: '#002F70' }}>No items found</div>
                                                    <div className="agenda-title hide-en" style={{ fontSize: '2rem', fontWeight: 700, color: '#002F70' }}>لا توجد عناصر</div>
                                                    <div className="no-item-txt hide-ar" style={{ color: '#3B4F63', textAlign: 'center' }}>
                                                        <span>Try exploring other categories above, or</span><br />
                                                        <span>Check back soon, we&apos;re always adding new experiences.</span>
                                                    </div>
                                                    <div className="no-item-txt hide-en" style={{ color: '#3B4F63', textAlign: 'center' }}>
                                                        <span>حاول استكشاف الفئات الأخرى أعلاه، أو</span><br />
                                                        <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
                                                    </div>
                                                </div>
                                            </div>
                                        ) : ( */}

                <table className="table" style={{ minWidth: '800px' }}>
                  <thead>
                    <tr>
                      {/* this.renderSortableHeader('#', 'id') */}
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.t('#', '#')}</th>
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.renderSortableHeader(this.t('Title', 'العنوان'), 'Title')}</th>
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.renderSortableHeader(this.t('Arabic Title', 'العنوان العربي'), 'ArabicTitle')}</th>
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.t('Component', 'النوع')}</th>
                      {/* <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.renderSortableHeader(this.t('Source', 'المصدر'), 'source')}</th> */}
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.renderSortableHeader(this.t('Status', 'الحالة'), 'ProcessStatus')}</th>
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.renderSortableHeader(this.t('Created By', 'أنشأها'), 'createdBy')}</th>
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.renderSortableHeader(this.t('Approved By', 'وافق عليها'), 'ProcessApprovedBy')}</th>
                      <th style={{ background: '#fff', color: '#002f70', padding: '12px 16px', textAlign: 'center' }}>{this.t('Action', 'الإجراء')}</th>
                    </tr>
                  </thead>
                  <tbody>

                    {error && this._controller ? (
                      <div style={{ color: '#b42318', padding: '1rem' }}>{error}</div>)
                      : loading2 ? (<Loader isArabic={this.state.isArabic} />) : filteredItems.length === 0 ? (
                        <tr><td colSpan={100} className='notFoundItemsTable'>No items found</td></tr>
                      ) : (paginatedItems.map((item: IStatisticsItemWithCategory, index: number) => {
                        //const itemLink = this.getItemLink(item);
                        const itemApprovedBy = item.approvedBy ? item.approvedBy : item.createdBy === "SharePoint App" ? "External System" : item.processStatus === "Approved" ? "External System" : "-";
                        const ifItemShouldBeApprove = approveFilterItems.find(t => t.id === item.id && t.source === item.source && item.processStatus === "Pending");
                        //const itemApprovedBy = item.approvedBy ? this.getUserDisplayNameByEmail(this.props.context, item.approvedBy) : null;

                        return (
                          <tr key={`${item.category}-${item.id}`} style={{ background: index % 2 === 0 ? '#f8f9fa' : '#ffffff' }}>
                            <td data-lable="ID" className="case-title-link" >{startIndex + index + 1}</td>
                            <td data-lable="Title" className="case-title-link" >
                              {
                                item.title
                              }
                            </td>
                            <td data-lable="TitleAR">
                              {
                                item.titleAR ?? "-"
                              }
                            </td>
                            <td data-lable="Component" >
                              <span style={{
                                fontFamily: 'Dubai',
                                fontStyle: 'Regular',
                                fontSize: '16px',
                                color: '#3B4F63',
                                border: '0.5px solid #32AFFC',
                                lineHeight: '20px',
                                background: '#32AFFC59',
                                textAlign: 'center',
                                borderRadius: '25px',
                                padding: '0.5rem 1rem',
                                fontWeight: 400,
                                display: 'inline-block'
                              }}>
                                {this.getDisplayType(item)}
                              </span>
                            </td>
                            {/* <td data-lable="Source" >
                                {
                                  item.source
                                }
                              </td> */}
                            <td data-lable="Status" >
                              <span style={this.getStatusStyle(item.processStatus)}>
                                {item.processStatus}
                              </span>
                            </td>
                            {/* <td data-lable="ModifiedDate" >
                                                                {item.modifiedDate ? new Date(item.modifiedDate).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '-'}
                                                            </td> */}
                            <td data-lable="CreatedBy" >
                              {item.createdBy || '-'}
                            </td>
                            {/* <td data-lable="ModifiedBy">
                                                                {item.modifiedBy || '-'}
                                                            </td> */}
                            <td data-lable="ApprovedBy">
                              {itemApprovedBy}
                            </td>
                            <td data-lable="Actions">
                              {accessEditLists.indexOf(item.type) >= 0 ? (
                                //itemLink &&
                                // <a href={itemLink} target="_blank" rel="noopener noreferrer" className="btn" title={this.t('View', 'عرض')}>
                                //     <img src="/sites/Dev-DubaiHealth/Assets/DubaiHealth/images/Action.svg" style={{ width: '40px', height: '40px' }} alt="View" />
                                // </a>


                                <div className="dynamic-crud-actions-wrapper" data-actions-wrapper="true">
                                  <button type="button" className="dynamic-crud-actions-trigger btn " data-item-id={item.id} data-item-type={item.type} aria-haspopup="menu" aria-expanded="false" data-actions-trigger="true">
                                    <img className='ActionImageForStatistcs' src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Action.svg`} alt="Actions" />
                                  </button>
                                  {/* href={itemLink} */}
                                  <div className="dynamic-crud-actions-menu" role="menu" data-actions-dropdown="true">
                                    <button type='button' className="dynamic-crud-actions-item element-modal-PreviewItem previewItemBTN"
                                      is-has-WF={String(item.isHasWorkflow)} data-item-id={item.id} data-item-type={item.type} data-item-source={item.source === "IT Workspace" ? "/It" : item.source === "HR Workspace" ? "/Hr" : "/"}>
                                      Preview
                                    </button>

                                    <button type='button' className="dynamic-crud-actions-item element-modal-edit editBTN"
                                      is-has-WF={String(item.isHasWorkflow)} data-item-id={item.id} data-item-type={item.type} data-item-source={item.source === "IT Workspace" ? "/It" : item.source === "HR Workspace" ? "/Hr" : "/"}>
                                      Edit
                                    </button>
                                    {ifItemShouldBeApprove && ApprovePermissionLists.indexOf(item.type) >= 0 && allListsForApproveAndReject.indexOf(item.type) >= 0 ? (
                                      <button className="dynamic-crud-actions-item element-ApproveReject" data-item-id={item.id} data-item-type={item.type} data-item-source={item.source === "IT Workspace" ? "/It" : item.source === "HR Workspace" ? "/Hr" : "/"}>
                                        Approve \ Reject
                                      </button>
                                    ) : ""}

                                  </div>
                                </div>

                              ) : (ifItemShouldBeApprove && ApprovePermissionLists.indexOf(item.type) >= 0 && allListsForApproveAndReject.indexOf(item.type) >= 0 ? (
                                <div className="dynamic-crud-actions-wrapper" data-actions-wrapper="true">
                                  <button type="button" className="dynamic-crud-actions-trigger btn" data-item-id={item.id} aria-haspopup="menu" aria-expanded="false" data-actions-trigger="true">
                                    <img className='ActionImageForStatistcs' src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Action.svg`} alt="Actions" />
                                  </button>


                                  <div className="dynamic-crud-actions-menu" role="menu" data-actions-dropdown="true">
                                    <button type='button' className="dynamic-crud-actions-item element-modal-PreviewItem previewItemBTN"
                                      is-has-WF={String(item.isHasWorkflow)} data-item-id={item.id} data-item-type={item.type} data-item-source={item.source === "IT Workspace" ? "/It" : item.source === "HR Workspace" ? "/Hr" : "/"}>
                                      Preview
                                    </button>
                                    {ifItemShouldBeApprove ? (
                                      <button className="dynamic-crud-actions-item element-ApproveReject" data-item-id={item.id} data-item-type={item.type} data-item-source={item.source === "IT Workspace" ? "/It" : item.source === "HR Workspace" ? "/Hr" : "/"}>
                                        Approve \ Reject
                                      </button>
                                    ) : ""}

                                  </div>
                                </div>
                              ) : (
                                <div className="dynamic-crud-actions-wrapper" data-actions-wrapper="true">
                                  <button type="button" className="dynamic-crud-actions-trigger btn" data-item-id={item.id} aria-haspopup="menu" aria-expanded="false" data-actions-trigger="true">
                                    <img className='ActionImageForStatistcs' src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Action.svg`} alt="Actions" />
                                  </button>


                                  <div className="dynamic-crud-actions-menu" role="menu" data-actions-dropdown="true">
                                    <button type='button' className="dynamic-crud-actions-item element-modal-PreviewItem previewItemBTN"
                                      is-has-WF={String(item.isHasWorkflow)} data-item-id={item.id} data-item-type={item.type} data-item-source={item.source === "IT Workspace" ? "/It" : item.source === "HR Workspace" ? "/Hr" : "/"}>
                                      Preview
                                    </button>
                                  </div>
                                </div>

                                // <span className="tooltip-wrapper">
                                //   <button
                                //     className="btn element-modal-clone"
                                //     disabled
                                //     aria-describedby="edit-tooltip"
                                //   >
                                //     <img
                                //       className='ActionImageForStatistcs'
                                //       src={`${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/Action.svg`}
                                //       alt="Send"
                                //     />
                                //   </button>

                                //   <span className="tooltip" role="tooltip" id="edit-tooltip">
                                //     You can't edit this item
                                //     <span className="tooltip-arrow"></span>
                                //   </span>
                                // </span>

                              )


                              )}
                            </td>
                          </tr>
                        );
                      }))}
                  </tbody>
                </table>
                {/* )} */}
              </div>
            </div>


            {totalPages > 1 && !loading2 && (
              <div className="pagination-controls d-flex justify-content-between" style={{ marginTop: '3rem', paddingTop: '2rem' }}>
                <button className="btn mx-1" disabled={currentPage === 1} onClick={() => this.handlePageChange(currentPage - 1)}>
                  <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                    <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                    </svg>
                    السابق
                  </div>
                  <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                    <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                    </svg>
                    Previous
                  </div>
                </button>

                <div className="d-flex align-items-center">
                  {this.getVisiblePages(totalPages, currentPage).map((page, index) => (
                    page === 'ellipsis' ? (
                      <span
                        key={`ellipsis-${index}`}
                        style={{
                          minWidth: '40px',
                          minHeight: '40px',
                          display: 'inline-flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          color: '#002F70',
                          fontWeight: 700
                        }}
                      >
                        ...
                      </span>
                    ) : (
                      <button
                        key={page}
                        className={`btn mx-1 ${currentPage === page ? 'default-active' : 'btn-outline-primary'}`}
                        onClick={() => this.handlePageChange(page)}
                        style={{
                          borderColor: '#002F70',
                          color: currentPage === page ? '#fff' : '#002F70',
                          background: currentPage === page ? '#002F70' : 'transparent',
                          minWidth: '40px',
                          borderRadius: '50%',
                          minHeight: '40px'
                        }}
                      >
                        {page}
                      </button>
                    )
                  ))}
                </div>

                <button className="btn mx-1" disabled={currentPage === totalPages} onClick={() => this.handlePageChange(currentPage + 1)}>
                  <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                    Next
                    <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                    </svg>
                  </div>
                  <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                    التالي
                    <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                    </svg>
                  </div>
                </button>
              </div>
            )}
            {/* </>
            )} */}
          </div>
        </div>
      </section >
    );
  }

  private async getAllDashBoardSites(): Promise<Array<IDashboardSite>> {

    try {
      const res = await fetch(
        `${this.baseSiteUrl}/English/_api/web/lists/getByTitle('Dashboard Sites')/items?$filter=Show eq 1`,
        {
          method: "GET",
          headers: { "Accept": "application/json;odata=nometadata" },
          credentials: "same-origin"
        }
      );
      let results = await res.json();
      var resultsObj = results.value.map((item: any) => {
        return {
          Id: item.Id,
          Title: item.Title,
          Show: item.Show,
          SiteNameCode: item.SiteNameCode,
          sitePath: item.sitePath,
          Order: item.Order0 ?? 0
        };
      });


      return resultsObj;
    }
    catch (error) {
      console.log("From Get Dashboard Sites Data Function", error);
      return [];
    }

  }


  private async getAllDashBoardLists(): Promise<Array<IDashboardList>> {

    try {
      const res = await fetch(
        `${this.baseSiteUrl}/English/_api/web/lists/getByTitle('Dashboard Lists')/items?$filter=Show eq 1&$top=5000`,
        {
          method: "GET",
          headers: { "Accept": "application/json;odata=nometadata" },
          credentials: "same-origin"
        }
      );

      let results = await res.json();
      var resultsObj = results.value.map((item: any) => {
        return {
          Id: item.Id,
          ListTitle: item.Title,
          ListsInternalName: item.ListsInternalName,
          DisplayingNameOnDashboard: item.DisplayingNameOnDashboard,
          RelatedSiteId: item.RelatedSiteId,
          IsExtrernal: item.IsExtrernal,
          Show: item.Show,
          AllowEditAndAdd: item.AllowEditAndAdd,
          AllowApproveAndReject: item.AllowApproveAndReject,
          ExternalURL: item.ExternalURL?.Url ?? "",
          Order: item.Order0 ?? 0
        };
      });
      //resultsObj = resultsObj.sort((a: IDashboardList, b: IDashboardList) => a.Order - b.Order);

      return resultsObj;
    }
    catch (error) {
      console.log("From Get Dashboard Sites Data Function", error);
      return [];
    }

  }

  private async checkUserPermissionsOnLists(context: any): Promise<Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }>> {

    var selectedUnifiedSite = this.dashboardSites.find((l) => l.Show === true && l.Title === "Unified Homepage");
    var selectedUnifiedLists: IDashboardList[] = [];
    if (selectedUnifiedSite) {
      selectedUnifiedLists = this.dashboardLists.filter((l) => l.Show === true && l.IsExtrernal === false && l.RelatedSiteId === selectedUnifiedSite?.Id);
    }
    else {
      return [];
    }

    if (selectedUnifiedLists.length === 0) {
      return [];
    }


    //or Title eq 'Latest Survey'or Title eq 'Offers'or Title eq 'Quote Of The Day'  or Title eq 'Events'
    //let listsFilter = `Title eq 'Announcements' or Title eq 'News' or Title eq 'Quick Links' or Title eq 'Share Your Thoughts' or Title eq 'Upcoming Events'`;
    let listsFilter = selectedUnifiedLists.map(l => `Title eq '${l.ListTitle}'`).join(' or ');
    const listsResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/_api/web/lists?$filter=${listsFilter}&$select=Id,Title,Hidden,ValidationFormula,ValidationMessage`,
      SPHttpClient.configurations.v1
    );

    const listsData: ISharePointListResponse = await listsResponse.json();

    const permissions = await Promise.all(listsData.value
      .filter(list => !list.Hidden)
      .map(async list => {
        const levels = await this.getUserPermissionLevelsOnList(context, list.Id);
        return {
          ListId: list.Id,
          ListTitle: list.Title,
          Permission: this.resolveHighestPermissionLevel(levels),
          ListDisplayingName: selectedUnifiedLists.find(l => l.ListTitle === list.Title)?.DisplayingNameOnDashboard ?? list.Title,
          Order: selectedUnifiedLists.find(l => l.ListTitle === list.Title)?.Order ?? 0,
          ValidationFormula: list.ValidationFormula,
          ValidationMessage: list.ValidationMessage
        };
      }));
    this.ListsAndPermission.push(...permissions);
    return this.ListsAndPermission;
  }

  private async checkUserPermissionsOnAdditionalLists(context: any): Promise<Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; Order: number; }>> {

    var selectedUnifiedSite = this.dashboardSites.find((l) => l.Show === true && l.Title === "Unified Homepage");
    var selectedUnifiedLists: IDashboardList[] = [];
    if (selectedUnifiedSite) {
      selectedUnifiedLists = this.dashboardLists.filter((l) => l.Show === true && l.IsExtrernal === true && l.RelatedSiteId === selectedUnifiedSite?.Id);
    }
    else {
      return [];
    }

    if (selectedUnifiedLists.length === 0) {
      return [];
    }

    //or Title eq 'Latest Survey'or Title eq 'Offers'or Title eq 'Quote Of The Day'
    //let listsFilter = `Title eq 'Latest Survey' or Title eq 'Notifications' or Title eq 'Banner' or Title eq 'Event Galleries' or Title eq 'Upcoming Leaves'  or Title eq 'User Stories' or Title eq 'Cancer Donation' or Title eq 'FAQs'`;
    let listsFilter = selectedUnifiedLists.map(l => `Title eq '${l.ListTitle}'`).join(' or ');

    const listsResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/_api/web/lists?$filter=${listsFilter}&$select=Id,Title,Hidden,DefaultViewUrl`,
      SPHttpClient.configurations.v1
    );

    const listsData: ISharePointListResponse = await listsResponse.json();

    const permissions = await Promise.all(listsData.value
      .filter(list => !list.Hidden)
      .map(async list => {
        const levels = await this.getUserPermissionLevelsOnList(context, list.Id);
        const configuredList = selectedUnifiedLists.find(l => l.ListTitle === list.Title);
        return {
          ListId: list.Id,
          ListTitle: configuredList?.DisplayingNameOnDashboard || list.Title,
          Permission: this.resolveHighestPermissionLevel(levels),
          ListURL: configuredList?.ExternalURL || list.DefaultViewUrl || '',
          Order: configuredList?.Order ?? 0
        };
      }));
    this.ListsAndPermissionAdditionalUnified.push(...permissions);
    return this.ListsAndPermissionAdditionalUnified;
  }

  private async getUserPermissionLevelsOnList(
    context: WebPartContext,
    listId: string
  ): Promise<string[]> {

    try {
      const userId = context.pageContext.legacyPageContext.userId;

      const userGroupIds = await this.getCurrentUserGroupIds(context);

      const response = await context.spHttpClient.get(
        `${context.pageContext.web.absoluteUrl}` +
        `/_api/web/lists(guid'${listId}')/RoleAssignments` +
        `?$expand=Member,RoleDefinitionBindings`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();

      const permissionLevels: string[] = [];

      for (const assignment of data.value) {

        const member = assignment.Member;
        const roles = assignment.RoleDefinitionBindings;

        const isDirectUser =
          member.PrincipalType === 1 && member.Id === userId;

        const isUserGroup =
          member.PrincipalType === 8 && userGroupIds.indexOf(member.Id) !== -1;

        if (isDirectUser || isUserGroup) {
          for (const role of roles) {
            permissionLevels.push(role.Name);
          }
        }

      }

      return Array.from(new Set(permissionLevels));
    }
    catch (error) {
      return [];
    }
  }

  private getUserGroupIdsForWeb(context: WebPartContext, webUrl: string): Promise<number[]> {
    const requestUrl = `${webUrl.replace(/\/+$/, '')}/_api/web/currentuser/groups?$select=Id`;
    const cacheKey = `${context.pageContext.legacyPageContext.userId}:${requestUrl}`;
    const cachedRequest = DahcStatictics.userGroupIdsCache.get(cacheKey);
    if (cachedRequest) {
      return cachedRequest;
    }

    const request = context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1)
      .then(response => response.json())
      .then((data: { value: Array<{ Id: number }> }) => data.value.map(group => group.Id));

    DahcStatictics.userGroupIdsCache.set(cacheKey, request);
    void request.catch(() => {
      DahcStatictics.userGroupIdsCache.delete(cacheKey);
    });
    return request;
  }

  private async checkUserPermissionsOnHRWorkSpaceLists(context: any, listsFilters: string): Promise<Array<{ ListId: string; ListTitle: string; Permission: string[]; }>> {

    //or Title eq 'Latest Survey'or Title eq 'Offers'or Title eq 'Quote Of The Day'
    // let listsFilter = `Title eq 'Announcements' or Title eq 'Events'  or Title eq 'News'  
    // or Title eq 'Quick Links' or Title eq 'Share Your Thoughts'`;
    const listsResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/Hr/_api/web/lists?$filter=${listsFilters}&$select=Id,Title,Hidden,ValidationFormula,ValidationMessage`,
      SPHttpClient.configurations.v1
    );

    const listsData2: ISharePointListResponse = await listsResponse.json();

    const permissions = await Promise.all(listsData2.value
      .filter(list => !list.Hidden)
      .map(async list => {
        const levels = await this.getUserPermissionLevelsOnHRList(context, list.Id);
        return {
          ListId: list.Id,
          ListTitle: list.Title,
          Permission: this.resolveHighestPermissionLevel(levels),
          ValidationFormula: list.ValidationFormula,
          ValidationMessage: list.ValidationMessage
        };
      }));
    this.ListsAndPermissionHR.push(...permissions);
    return this.ListsAndPermissionHR;
  }

  private async checkUserPermissionsOnHRWorkSpaceAdditionalLists(context: any): Promise<Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; }>> {

    //or Title eq 'Latest Survey'or Title eq 'Offers'or Title eq 'Quote Of The Day'
    let listsFilter = `Title eq 'WhatNext'`;
    const listsResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/Hr/_api/web/lists?$filter=${listsFilter}&$select=Id,Title,Hidden,DefaultViewUrl`,
      SPHttpClient.configurations.v1
    );

    const listsData2: ISharePointListResponse = await listsResponse.json();

    const permissions = await Promise.all(listsData2.value
      .filter(list => !list.Hidden)
      .map(async list => {
        const levels = await this.getUserPermissionLevelsOnHRList(context, list.Id);
        return {
          ListId: list.Id,
          ListTitle: list.Title,
          Permission: this.resolveHighestPermissionLevel(levels),
          ListURL: list.DefaultViewUrl || ''
        };
      }));
    this.ListsAndPermissionHRAdditional.push(...permissions);
    return this.ListsAndPermissionHRAdditional;
  }

  private async getUserPermissionLevelsOnHRList(
    context: WebPartContext,
    listId: string
  ): Promise<string[]> {

    try {
      const userId = context.pageContext.legacyPageContext.userId;

      const userGroupIds = await this.getCurrentUserGroupIdsOnHR(context);

      const response = await context.spHttpClient.get(
        `${context.pageContext.web.absoluteUrl}` +
        `/Hr/_api/web/lists(guid'${listId}')/RoleAssignments` +
        `?$expand=Member,RoleDefinitionBindings`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();

      const permissionLevels: string[] = [];

      for (const assignment of data.value) {

        const member = assignment.Member;
        const roles = assignment.RoleDefinitionBindings;

        const isDirectUser =
          member.PrincipalType === 1 && member.Id === userId;

        const isUserGroup =
          member.PrincipalType === 8 && userGroupIds.indexOf(member.Id) !== -1;

        if (isDirectUser || isUserGroup) {
          for (const role of roles) {
            permissionLevels.push(role.Name);
          }
        }
      }

      return Array.from(new Set(permissionLevels));
    }
    catch (error) {
      return [];
    }
  }

  private async getCurrentUserGroupIdsOnHR(
    context: WebPartContext
  ): Promise<number[]> {
    return this.getUserGroupIdsForWeb(context, `${context.pageContext.web.absoluteUrl}/Hr`);
  }

  private async checkUserPermissionsOnITWorkSpaceLists(context: any, listsFilters: string): Promise<Array<{ ListId: string; ListTitle: string; Permission: string[]; ListDisplayingName: string; Order: number; ValidationFormula?: string; ValidationMessage?: string; }>> {

    var selectedITLists = this.dashboardLists.filter((l) => l.Show === true && l.IsExtrernal === false && l.RelatedSiteId === this.dashboardSites.find(site => site.SiteNameCode === "IT")?.Id);

    //or Title eq 'Latest Survey'or Title eq 'Offers'or Title eq 'Quote Of The Day'
    // let listsFilter = `Title eq 'Announcements' or Title eq 'Events'  or Title eq 'News'  
    // or Title eq 'Quick Links' or Title eq 'Share Your Thoughts'`;
    const listsResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/It/_api/web/lists?$filter=${listsFilters}&$select=Id,Title,Hidden,ValidationFormula,ValidationMessage`,
      SPHttpClient.configurations.v1
    );

    const listsData3: ISharePointListResponse = await listsResponse.json();

    const permissions = await Promise.all(listsData3.value
      .filter(list => !list.Hidden)
      .map(async list => {
        const levels = await this.getUserPermissionLevelsOnITList(context, list.Id);
        return {
          ListId: list.Id,
          ListTitle: list.Title,
          Permission: this.resolveHighestPermissionLevel(levels),
          ListDisplayingName: selectedITLists.find(l => l.ListTitle === list.Title)?.DisplayingNameOnDashboard ?? list.Title,
          Order: selectedITLists.find(l => l.ListTitle === list.Title)?.Order ?? 0,
          ValidationFormula: list.ValidationFormula,
          ValidationMessage: list.ValidationMessage,

        };
      }));
    this.ListsAndPermissionIT.push(...permissions);
    return this.ListsAndPermissionIT;
  }

  private async checkUserPermissionsOnITWorkSpaceAdditionalLists(context: any): Promise<Array<{ ListId: string; ListTitle: string; Permission: string[]; ListURL: string; Order: number; }>> {

    var selectedITSite = this.dashboardSites.find((l) => l.Show === true && l.SiteNameCode === "IT");
    var selectedITLists: IDashboardList[] = [];
    if (selectedITSite) {
      selectedITLists = this.dashboardLists.filter((l) => l.Show === true && l.IsExtrernal === true && l.RelatedSiteId === selectedITSite?.Id);
    }
    else {
      return [];
    }

    if (selectedITLists.length === 0) {
      return [];
    }

    let listsFilter = selectedITLists.map(l => `Title eq '${l.ListTitle}'`).join(' or ');

    //or Title eq 'Latest Survey'or Title eq 'Offers'or Title eq 'Quote Of The Day'
    //let listsFilter = `Title eq 'What Next' or Title eq 'Banner' or Title eq 'My Information' or Title eq 'Daily Dose'`;
    const listsResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/It/_api/web/lists?$filter=${listsFilter}&$select=Id,Title,Hidden,DefaultViewUrl`,
      SPHttpClient.configurations.v1
    );

    const listsData3: ISharePointListResponse = await listsResponse.json();

    const permissions = await Promise.all(listsData3.value
      .filter(list => !list.Hidden)
      .map(async list => {
        const levels = await this.getUserPermissionLevelsOnITList(context, list.Id);
        const configuredList = selectedITLists.find(l => l.ListTitle === list.Title);
        return {
          ListId: list.Id,
          ListTitle: configuredList?.DisplayingNameOnDashboard || list.Title,
          Permission: this.resolveHighestPermissionLevel(levels),
          ListURL: configuredList?.ExternalURL || list.DefaultViewUrl || '',
          Order: configuredList?.Order ?? 0
        };
      }));
    this.ListsAndPermissionITAdditional.push(...permissions);
    return this.ListsAndPermissionITAdditional;
  }

  private async getUserPermissionLevelsOnITList(
    context: WebPartContext,
    listId: string
  ): Promise<string[]> {

    try {
      const userId = context.pageContext.legacyPageContext.userId;

      const userGroupIds = await this.getCurrentUserGroupIdsOnIT(context);

      const response = await context.spHttpClient.get(
        `${context.pageContext.web.absoluteUrl}` +
        `/It/_api/web/lists(guid'${listId}')/RoleAssignments` +
        `?$expand=Member,RoleDefinitionBindings`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();

      const permissionLevels: string[] = [];

      for (const assignment of data.value) {

        const member = assignment.Member;
        const roles = assignment.RoleDefinitionBindings;

        const isDirectUser =
          member.PrincipalType === 1 && member.Id === userId;

        const isUserGroup =
          member.PrincipalType === 8 && userGroupIds.indexOf(member.Id) !== -1;

        if (isDirectUser || isUserGroup) {
          for (const role of roles) {
            permissionLevels.push(role.Name);
          }
        }
      }

      return Array.from(new Set(permissionLevels));
    }
    catch (error) {
      return [];
    }
  }

  private async getCurrentUserGroupIdsOnIT(
    context: WebPartContext
  ): Promise<number[]> {
    return this.getUserGroupIdsForWeb(context, `${context.pageContext.web.absoluteUrl}/It`);
  }

  private async getCurrentUserGroupIds(
    context: WebPartContext
  ): Promise<number[]> {
    return this.getUserGroupIdsForWeb(context, context.pageContext.web.absoluteUrl);
  }

  private resolveHighestPermissionLevel(
    permissionLevels: string[]
  ): string[] {

    if (permissionLevels === undefined || permissionLevels === null) {
      return [];
    }
    else if (!permissionLevels || permissionLevels.length === 0) {
      return [];
    }

    return permissionLevels;
  }

  private addEventListeners(): void {

    // if (this.isFirstTime) {
    //   let selectedTitleSearch = document.getElementById('TitleSearch') as HTMLInputElement | null;
    //   let selectedArabicTitleSearch = document.getElementById('ArabicTitleSearch') as HTMLInputElement | null;

    //   if (selectedTitleSearch) {
    //     selectedTitleSearch.checked = this.state.advancedSearchFields.find(f => f.fieldInternalName === "title")?.enableSearch ?? false;
    //   }
    //   if (selectedArabicTitleSearch) {
    //     selectedArabicTitleSearch.checked = this.state.advancedSearchFields.find(f => f.fieldInternalName === "titleAR")?.enableSearch ?? false;
    //   }

    //   this.isFirstTime = false;
    // }


    var allActionBtns = document.querySelectorAll('.dynamic-crud-actions-trigger');

    let currentOpenMenu: HTMLElement | null = null;
    allActionBtns.forEach(ele => {
      ele.addEventListener('click', (e) => {

        e.preventDefault();
        e.stopImmediatePropagation();

        //remove current opened menu
        const MenuAction = ele.nextElementSibling as HTMLElement | null;
        currentOpenMenu = MenuAction;
        if (MenuAction) {
          if (MenuAction.classList.contains('is-open'))
            MenuAction.classList.remove('is-open');
          else {
            var OpenedMenu = document.querySelector('.dynamic-crud-actions-menu.is-open');
            OpenedMenu?.classList.remove('is-open');
            MenuAction.classList.add('is-open');
          }

        }
        // var selectedItemId: number = parseInt(ele.getAttribute('data-item-id') ?? "0") ;
        // this.openDeleteConfirmationModal(selectedItemId);
      });
    });

    var allApproveReject = document.querySelectorAll('.element-ApproveReject');
    allApproveReject.forEach(ele => {
      ele.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();
        var selectedItemId = ele.getAttribute("data-item-id") ?? "0";
        var selectedItemtype = ele.getAttribute("data-item-type") ?? null;
        var selectedItemSource = ele.getAttribute("data-item-source") ?? "";
        if (selectedItemtype === "Latest Survey") {
          this.openSurveyApprovalModal(selectedItemId, selectedItemtype, selectedItemSource);

        }
        else {
          this.openApprovalModal(selectedItemId, selectedItemtype, selectedItemSource);
        }
      });
    });


    var allPreview = document.querySelectorAll('.previewItemBTN');
    allPreview.forEach(ele => {
      ele.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();
        var selectedItemId = ele.getAttribute("data-item-id") ?? "0";
        var selectedItemtype = ele.getAttribute("data-item-type") ?? null;
        var selectedItemSource = ele.getAttribute("data-item-source") ?? "";
        if (selectedItemtype === "Latest Survey") {
          this.openSurveyApprovalModal(selectedItemId, selectedItemtype, selectedItemSource, true);
        }
        else {
          this.openPreviewModal(selectedItemId, selectedItemtype, selectedItemSource);
        }
      });
    });

    var allEditBTNs = document.querySelectorAll('.editBTN');
    allEditBTNs.forEach(ele => {
      ele.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();
        var selectedItemId = ele.getAttribute("data-item-id") ?? "0";
        var selectedItemtype = ele.getAttribute("data-item-type") ?? "";
        var selectedItemSource = ele.getAttribute("data-item-source") ?? "";
        var isHasWorkflow = ele.getAttribute("is-has-WF") ?? "false";

        if (selectedItemtype === "Latest Survey") {
          this.openSurveyEditModal(selectedItemId, selectedItemSource);
        }
        else {
          this.openEditModal(selectedItemId, selectedItemtype, selectedItemSource, isHasWorkflow);
        }
      });
    });

    var quickActionBTN = document.querySelectorAll('.quickActionBTN');
    quickActionBTN.forEach(ele => {
      ele.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();
        var currentList = ele.getAttribute('list-Name');
        var currentSource = ele.getAttribute('data-source') ?? "";
        if (currentList === "Latest Survey") {
          this.openSurveyCreation();
        }
        else {
          this.openCreateNewModal(currentList, currentSource);
        }
      });
    })

    var advancedsearchBTN = document.getElementById('advancedsearch-Dashboard-btn');
    advancedsearchBTN?.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopImmediatePropagation();
      var advancedSearchMenu = document.querySelector('.dynamic-advanced-search-menu') as HTMLElement | null;
      if (advancedSearchMenu) {
        if (advancedSearchMenu.classList.contains('is-open'))
          advancedSearchMenu.classList.remove('is-open');
        else {
          var OpenedMenu = document.querySelector('.dynamic-advanced-search-menu.is-open');
          OpenedMenu?.classList.remove('is-open');
          advancedSearchMenu.classList.add('is-open');
        }
      }
    });


    // var allAdvancedSearchOptions = document.querySelectorAll('.advanced-search-checkbox');
    // allAdvancedSearchOptions.forEach(ele => {
    //   ele.addEventListener('change', (e) => {
    //     e.preventDefault();
    //     e.stopImmediatePropagation();
    //     var internalFieldName = ele.getAttribute('internal-FieldName') ?? "";
    //     var isChecked = (ele as HTMLInputElement).checked;

    //     if (isChecked) {
    //       const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement | null;
    //       if (searchBoxInput) {
    //         const placeholderWithoutCurrentField = `${searchBoxInput.placeholder.replace('...', '')} and ${ele.getAttribute('display-FieldName')}...`;
    //         searchBoxInput.placeholder = placeholderWithoutCurrentField;
    //       }
    //     }
    //     else {
    //       const searchBoxInput = document.getElementById('searchBox') as HTMLInputElement | null;
    //       if (searchBoxInput) {
    //         const placeholderWithoutCurrentField = searchBoxInput.placeholder.replace(` and ${ele.getAttribute('display-FieldName')}...`, '').replace(`${ele.getAttribute('display-FieldName')} and `, '').replace(`${ele.getAttribute('display-FieldName')}...`, '');
    //         searchBoxInput.placeholder = placeholderWithoutCurrentField;
    //       }
    //     }

    //     let arr: any[] = this.state.advancedSearchFields.map(f => {
    //       if (f.fieldInternalName === internalFieldName) {
    //         f.enableSearch = isChecked;
    //       }
    //       return f;
    //     });

    //     this.setState({ advancedSearchFields: arr }, () => {
    //       console.log("this.state.advancedSearchFields", this.state.advancedSearchFields);
    //       if (this.state.searchValue && this.state.searchValue.length > 0) {
    //         this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
    //       }
    //     });

    //   });
    // });

    if (this.dashboardClickHandler) {
      document.removeEventListener('click', this.dashboardClickHandler);
    }
    this.dashboardClickHandler = (e: MouseEvent) => {
      if (currentOpenMenu) {
        // If click is NOT inside the button or menu → close it
        if (!currentOpenMenu.contains(e.target as Node)) {
          currentOpenMenu.classList.remove('is-open');
        }
      }

      var advancedSearchMenu = document.querySelector('.dynamic-advanced-search-menu') as HTMLElement | null;
      if (advancedSearchMenu) {
        if (!advancedSearchMenu.contains(e.target as Node)) {
          advancedSearchMenu.classList.remove('is-open');
        }
      }
    };
    document.addEventListener('click', this.dashboardClickHandler);


    var alltabBTNs = document.querySelectorAll('.tab-button');
    alltabBTNs.forEach(ele => {
      ele.removeEventListener('click', async () => { });
      ele.addEventListener('click', async (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();

        const btn = e.currentTarget as HTMLButtonElement;
        if (btn.disabled) return;
        btn.disabled = true;

        // var selectedactiveTab = document.querySelector('.tab-button.active') as HTMLElement | null;
        // selectedactiveTab?.classList.remove('active');
        // ele.classList.add('active');

        var selectedDataTab = ele.getAttribute('data-tab') ?? "";
        // console.log(this.state.avaialbeLists);
        this.setState({
          avaialbeLists: [], displayingLists: [], loading: true, loading2: true,
          c1: 0,
          c2: 0,
          c3: 0,
          c4: 0
        });
        // console.log("selectedDataTab", selectedDataTab);

        try {
          if (selectedDataTab.toLocaleLowerCase() === "unified") {
            var allUnifiedListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.Title === "Unified Homepage")?.Id && list.Show === true && list.IsExtrernal === false && list.AllowEditAndAdd).map(list => list.ListTitle);
            var allUnifiedAdditionalListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.Title === "Unified Homepage")?.Id && list.Show === true && list.IsExtrernal === true && list.AllowEditAndAdd).map(list => list.ListTitle);

            if (this.state.accessibleLists.length > 0) {
              var checkUserPermission = await this.getUserPermissionLevel(this.props.context.pageContext.web.absoluteUrl + "");


              //li.ListTitle !== "Share Your Thoughts"
              const accessEditListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? this.state.accessibleLists.filter(li => allUnifiedListsForAddEdit.indexOf(li.ListTitle) >= 0).map(i => i.ListTitle) : this.state.accessibleLists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allUnifiedListsForAddEdit.indexOf(list.ListTitle) >= 0
              ).map(i => i.ListTitle);

              const ApprovePermissionListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? this.state.accessibleLists.map(i => i.ListTitle) : this.state.accessibleLists.filter(list =>
                list.Permission.indexOf('Approvers') >= 0 ||
                list.Permission.indexOf('Full Control') >= 0
              ).map(i => i.ListTitle);


              var displayingLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? this.state.accessibleLists : this.state.accessibleLists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allUnifiedListsForAddEdit.indexOf(list.ListTitle) >= 0
              );
              // var unifiedAdditionalLists = await this.checkUserPermissionsOnAdditionalLists(this.props.context);
              // unifiedAdditionalLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? unifiedAdditionalLists : unifiedAdditionalLists.filter(list =>
              //   (list.Permission.indexOf('Full Control') >= 0 ||
              //     list.Permission.indexOf('Edit') >= 0 ||
              //     list.Permission.indexOf('Contribute') >= 0)
              //   && list.ListTitle !== "Share Your Thoughts"
              // );

              this.setState(
                {
                  avaialbeLists: this.state.fullAvailableListsUnified,
                  availableResource: "Unified",
                  accessEditLists: accessEditListsArr,
                  ApprovePermissionLists: ApprovePermissionListsArr,
                  accessibleAdditionalLists: this.state.accessibleAdditionalLists,
                  selectedType: "All",
                  displayingLists: displayingLists,
                  itemsPerPage: 10,
                  currentPage: 1,
                  searchValue: "",
                  selectedStatus: 0
                },
                () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                }
              );

            }
            else {
              const [checkUserPermission, unifiedLists, unifiedAdditionalListsResponse] = await Promise.all([
                this.getUserPermissionLevel(this.props.context.pageContext.web.absoluteUrl),
                this.checkUserPermissionsOnLists(this.props.context),
                this.checkUserPermissionsOnAdditionalLists(this.props.context)
              ]);
              //var allUnifiedListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.Title === "Unified Homepage")?.Id && list.AllowEditAndAdd).map(list => list.ListTitle);

              var Unifiedlists = unifiedLists;
              // console.log("lists", HRlists);
              Unifiedlists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? Unifiedlists : Unifiedlists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0) ||
                list.Permission.indexOf('Approvers') >= 0
              );

              var displayingLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? Unifiedlists : Unifiedlists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allUnifiedListsForAddEdit.indexOf(list.ListTitle) >= 0
              );

              var unifiedAdditionalLists = unifiedAdditionalListsResponse;
              unifiedAdditionalLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? unifiedAdditionalLists : unifiedAdditionalLists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allUnifiedAdditionalListsForAddEdit.indexOf(list.ListTitle) >= 0
              );

              const ApprovePermissionListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? Unifiedlists.map(i => i.ListTitle) : Unifiedlists.filter(list =>
                list.Permission.indexOf('Approvers') >= 0 ||
                list.Permission.indexOf('Full Control') >= 0
              ).map(i => i.ListTitle);

              const accessEditListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? Unifiedlists.filter(li => li.ListTitle !== "Share Your Thoughts").map(i => i.ListTitle) : Unifiedlists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allUnifiedListsForAddEdit.indexOf(list.ListTitle) >= 0
              ).map(i => i.ListTitle);
              this.setState(
                {
                  accessibleLists: displayingLists,
                  avaialbeLists: Unifiedlists,
                  availableResource: "Unified",
                  selectedType: "All",
                  accessEditLists: accessEditListsArr,
                  ApprovePermissionLists: ApprovePermissionListsArr,
                  accessibleAdditionalLists: unifiedAdditionalLists,
                  displayingLists: displayingLists,
                  itemsPerPage: 10,
                  currentPage: 1,
                  searchValue: "",
                  selectedStatus: 0,
                  fullAvailableListsUnified: Unifiedlists

                },
                () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                }
              );
            }

          }
          else if (selectedDataTab.toLocaleLowerCase() === "hr") {
            if (this.state.accessibleHRWorkSpaceLists.length === 0) {
              const [checkUserPermission, hrLists, hrAdditionalLists] = await Promise.all([
                this.getUserPermissionLevel(`${this.props.context.pageContext.web.absoluteUrl}/Hr`),
                this.checkUserPermissionsOnHRWorkSpaceLists(this.props.context, `Title eq 'Announcements' or Title eq 'Events'  or Title eq 'Quick Links' or Title eq 'Stay Connected' or Title eq 'Plan Your Leaves'`),
                this.checkUserPermissionsOnHRWorkSpaceAdditionalLists(this.props.context)
              ]);
              var HRlists = hrLists;
              // console.log("lists", HRlists);
              HRlists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? HRlists : HRlists.filter(l => l.Permission.length > 0);

              var HRAdditionalLists = hrAdditionalLists;
              HRAdditionalLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? HRAdditionalLists : HRAdditionalLists.filter(l => l.Permission.length > 0);

              this.setState(
                {
                  accessibleHRWorkSpaceLists: HRlists,
                  avaialbeLists: HRlists,
                  availableResource: "HR",
                  accessibleHRWorkSpaceAdditionalLists: HRAdditionalLists,
                  selectedType: "All",
                },
                () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                }
              );

              //console.log("this.state.accessibleHRWorkSpaceLists", this.state.accessibleHRWorkSpaceLists);
              //console.log("this.state.avaialbeLists", this.state.avaialbeLists);
            }
            else {
              this.setState(
                {
                  avaialbeLists: this.state.accessibleHRWorkSpaceLists,
                  availableResource: "HR",
                  selectedType: "All"
                },
                () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                }
              );
            }

          }
          else if (selectedDataTab.toLocaleLowerCase() === "it") {
            var selectedITLists = this.dashboardLists.filter((l) => l.Show === true && l.IsExtrernal === false && l.RelatedSiteId === this.dashboardSites.find(site => site.SiteNameCode === "IT")?.Id);
            //var allITListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.SiteNameCode === "IT")?.Id && list.AllowEditAndAdd).map(list => list.ListTitle);
            var allITListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.SiteNameCode === "IT")?.Id && list.Show === true && list.IsExtrernal === false && list.AllowEditAndAdd).map(list => list.ListTitle);
            var allITAdditionalListsForAddEdit = this.dashboardLists.filter(list => list.RelatedSiteId === this.dashboardSites.find(site => site.SiteNameCode === "Unified Homepage")?.Id && list.Show === true && list.IsExtrernal === true && list.AllowEditAndAdd).map(list => list.ListTitle);


            if (this.state.accessibleITWorkSpaceLists.length === 0) {
              let listsFilter = selectedITLists.map(l => `Title eq '${l.ListTitle}'`).join(' or ');

              const [checkUserPermission, listsITResponse, additionalITListsResponse] = await Promise.all([
                this.getUserPermissionLevel(`${this.props.context.pageContext.web.absoluteUrl}/It`),
                this.checkUserPermissionsOnITWorkSpaceLists(this.props.context, listsFilter),
                this.checkUserPermissionsOnITWorkSpaceAdditionalLists(this.props.context)
              ]);
              var listsIT = listsITResponse;
              // listsIT = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? listsIT : listsIT.filter(l => l.Permission.length > 0);
              listsIT = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? listsIT : listsIT.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0) ||
                list.Permission.indexOf('Approvers') >= 0
              );

              var additionalITLists = additionalITListsResponse;
              //additionalITLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? additionalITLists : additionalITLists.filter(l => l.Permission.length > 0);
              additionalITLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? additionalITLists : additionalITLists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allITAdditionalListsForAddEdit.indexOf(list.ListTitle) >= 0
              );



              const accessEditListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? listsIT.filter(li => allITListsForAddEdit.indexOf(li.ListTitle) >= 0).map(i => i.ListTitle) : listsIT.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allITListsForAddEdit.indexOf(list.ListTitle) >= 0

              ).map(i => i.ListTitle);

              const ApprovePermissionListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? listsIT.map(i => i.ListTitle) : listsIT.filter(list =>
                list.Permission.indexOf('Approvers') >= 0 ||
                list.Permission.indexOf('Full Control') >= 0
              ).map(i => i.ListTitle);


              var displayingLists = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? listsIT.filter(list => allITListsForAddEdit.indexOf(list.ListTitle) >= 0) : listsIT.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allITListsForAddEdit.indexOf(list.ListTitle) >= 0
              );

              this.setState(
                {
                  accessibleITWorkSpaceLists: listsIT,
                  avaialbeLists: listsIT,
                  displayingLists: displayingLists,
                  availableResource: "IT",
                  accessEditLists: accessEditListsArr,
                  ApprovePermissionLists: ApprovePermissionListsArr,
                  accessibleITWorkSpaceAdditionalLists: additionalITLists,
                  selectedType: "All",
                  fullAvailableListsIT: displayingLists,
                  itemsPerPage: 10,
                  currentPage: 1,
                  searchValue: "",
                  selectedStatus: 0
                },
                () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                }
              );
            }
            else {
              var checkUserPermission = await this.getUserPermissionLevel(this.props.context.pageContext.web.absoluteUrl + "/It");

              const accessEditListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? this.state.accessibleITWorkSpaceLists.filter(li => allITListsForAddEdit.indexOf(li.ListTitle) >= 0).map(i => i.ListTitle) : this.state.accessibleITWorkSpaceLists.filter(list =>
                (list.Permission.indexOf('Full Control') >= 0 ||
                  list.Permission.indexOf('Edit') >= 0 ||
                  list.Permission.indexOf('Contribute') >= 0)
                && allITListsForAddEdit.indexOf(list.ListTitle) >= 0
              ).map(i => i.ListTitle);

              const ApprovePermissionListsArr = (this.props.context.pageContext.legacyPageContext.isSiteAdmin || checkUserPermission === "Site Owner") ? this.state.accessibleITWorkSpaceLists.map(i => i.ListTitle) : this.state.accessibleITWorkSpaceLists.filter(list =>
                list.Permission.indexOf('Approvers') >= 0 ||
                list.Permission.indexOf('Full Control') >= 0
              ).map(i => i.ListTitle);


              this.setState(
                {
                  avaialbeLists: this.state.accessibleITWorkSpaceLists,
                  displayingLists: this.state.fullAvailableListsIT,
                  availableResource: "IT",
                  selectedType: "All",
                  accessEditLists: accessEditListsArr,
                  ApprovePermissionLists: ApprovePermissionListsArr,
                  itemsPerPage: 10,
                  currentPage: 1,
                  searchValue: "",
                  selectedStatus: 0
                },
                () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                }
              );
            }
          }
          btn.disabled = false;
        }
        catch (error) {
          btn.disabled = false;
        }


      });
    });

    var quickActionBTNNewTab = document.querySelectorAll('.quickActionBTNNewTab');
    quickActionBTNNewTab.forEach(ele => {
      ele.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();

        var URL = ele.getAttribute('URL-href') ?? "";
        // console.log("URL", URL);
        if (URL && URL.length > 0) {
          window.open(URL, '_blank');
        }

      });
    })

  }

  private async openEditModal(itemId: string, list: string, itemSource: string, isHasWorkflow: string): Promise<void> {

    let selectedListWithFields = this.state.ArrListsFields.find(l => l.listName === list &&
      l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListWithFields && selectedListWithFields.listFields.length > 0) {

    }
    else {

      const fieldsOfList: IFormField[] =
        await this.getListFormFields(list ?? "", itemSource ?? "");

      this.state.ArrListsFields.push({
        listName: list ?? "",
        listFields: fieldsOfList ?? [],
        listSource: itemSource ?? ""
      });

    }

    let arrItemContentTypeFields = await this.getItemContentTypeFields(list ?? "", itemSource);
    let arrHiddenFields = arrItemContentTypeFields.filter(el => el.Hidden === true);
    // Remove existing modal if any
    this.closeModal();

    var selectedItem = await this.getItemData(itemId, list, itemSource);

    var selectedListFields: listFieldsOBJ | undefined = this.state.ArrListsFields.find(l => l.listName === list && l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListFields?.listFields) {
      const orderMap = new Map<string, number>();
      arrItemContentTypeFields.forEach((f: any) => {
        orderMap.set(f.InternalName, f.order);
      });

      selectedListFields.listFields = selectedListFields?.listFields
        .map((field) => ({
          ...field,
          order: orderMap.get(field.internalName)
        }))
        .filter((f: any) => f.order !== undefined)
        .sort((a: any, b: any) => a.order - b.order);

      selectedListFields.listFields = selectedListFields?.listFields.filter(f => !arrHiddenFields.some(hf => hf.InternalName === f.internalName));
    }


    //data-staff-ideas-dropdown="true"
    let arrOfTextInputFields: string[] = [];
    let arrRichText: string[] = [];

    var htmlFields = ``;
    if (selectedListFields?.listFields) {
      selectedListFields?.listFields.forEach(field => {
        switch (field.type) {
          case 'Choice':
            let ChoicesHTML = field.choices?.map(c => `<option value="${c}" ${selectedItem && selectedItem[field.internalName] === c ? 'selected' : ''}>${c}</option>`).join('') ?? '';
            htmlFields += `
                        <div class="mb-3 select-item">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <select name="${field.internalName}" id="${field.internalName}" class="form-control" required="" tabindex="-1" aria-hidden="true" style="position: absolute; left: -9999px; width: 1px; height: 1px; opacity: 0; pointer-events: none;">
                                <option value="">-- Select ${field.title} --</option>
                                ${ChoicesHTML}
                            </select>
                           <div class="dynamic-error">Please select an item in the ${field.title} list.</div>
                        </div>
                        `;
            break;

          case 'Lookup':
            let LookupHTMLs = field.lookupItems?.map(c => `<option value="${c.id}" ${selectedItem && selectedItem[field.internalName + "Id"] === c.id ? 'selected' : ''}>${c.text}</option>`).join('') ?? '';
            htmlFields += `
                        <div class="mb-3 select-item">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <select name="${field.internalName}" id="${field.internalName}" class="form-control" required="" tabindex="-1" aria-hidden="true" style="position: absolute; left: -9999px; width: 1px; height: 1px; opacity: 0; pointer-events: none;">
                                <option value="">-- Select ${field.title} --</option>
                                ${LookupHTMLs}
                            </select>
                           <div class="dynamic-error">Please select an item in the ${field.title} list.</div>

                        </div>
                        `;
            break;

          case 'LookupMulti':
            let LookupHTML = field.lookupItems?.map(c => `<option value="${c.id}" ${selectedItem && selectedItem[field.internalName + "Id"] && selectedItem[field.internalName + "Id"][0] === c.id ? 'selected' : ''}>${c.text}</option>`).join('') ?? '';
            htmlFields += `
                        <div class="mb-3 select-item">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <select name="${field.internalName}" id="${field.internalName}" class="form-control" required="" tabindex="-1" aria-hidden="true" style="position: absolute; left: -9999px; width: 1px; height: 1px; opacity: 0; pointer-events: none;">
                                <option value="">-- Select ${field.title} --</option>
                                ${LookupHTML}
                            </select>
                           <div class="dynamic-error">Please select an item in the ${field.title} list.</div>

                        </div>
                        `;
            break;

          case 'DateTime':
            var date, localValueDate, localValueDateAndTime;

            if (selectedItem && selectedItem[field.internalName]) {


              date = new Date(selectedItem[field.internalName]);
              const parts = new Intl.DateTimeFormat("en-CA", {
                timeZone: "Asia/Dubai",
                year: "numeric",
                month: "2-digit",
                day: "2-digit",
                hour: "2-digit",
                minute: "2-digit",
                hour12: false
              }).formatToParts(date);

              const getPart = (type: string): string | undefined => parts.find(p => p.type === type)?.value;

              localValueDate =
                `${getPart("year")}-${getPart("month")}-${getPart("day")}`;

              localValueDateAndTime =
                `${getPart("year")}-${getPart("month")}-${getPart("day")}T${getPart("hour")}:${getPart("minute")}`;
            }


            if (field.displayFormat === 0) {
              htmlFields += `                        
                        <div class="mb-3">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <input type="date" name="${field.internalName}" id="${field.internalName}" class="form-control" readonly="" value="${selectedItem && selectedItem[field.internalName] ? localValueDate : ''}">
                            <div class="dynamic-error">${list === "Announcements" && field.internalName === "Date" ? "Please Enter a Valid " + field.title + " (less than Expiry Date)." : list === "Announcements" && field.internalName === "ExpiryDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : list === "Upcoming Events" && field.internalName === "StartDate" ? "Please Enter a Valid " + field.title + " (less than End Date)." : list === "Upcoming Events" && field.internalName === "EndDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : "Please Enter a Valid " + field.title + "."}</div>
                        </div>
                        `;
            } else {
              htmlFields += `                        
                        <div class="mb-3">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <input type="datetime-local" name="${field.internalName}" id="${field.internalName}" class="form-control" readonly="" value="${selectedItem && selectedItem[field.internalName] ? localValueDateAndTime : ''}">
                            <div class="dynamic-error">${list === "Announcements" && field.internalName === "Date" ? "Please Enter a Valid " + field.title + " (less than Expiry Date)." : list === "Announcements" && field.internalName === "ExpiryDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : list === "Upcoming Events" && field.internalName === "StartDate" ? "Please Enter a Valid " + field.title + " (less than End Date)." : list === "Upcoming Events" && field.internalName === "EndDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : "Please Enter a Valid " + field.title + "."}</div>
                        </div>
                        `;
            }

            // htmlFields += `                        
            //             <div class="mb-3">
            //                 <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
            //                 <input type="date" name="${field.internalName}" id="${field.internalName}" class="form-control" readonly="" value="${selectedItem && selectedItem[field.internalName] ? new Date(selectedItem[field.internalName]).toISOString().split('T')[0] : ''}">
            //             </div>
            //             `;
            break;

          case 'Note':
            const maxlengthoftextcontent = (field.NumberOfLines === 1) ? 156 : (field.NumberOfLines === 2) ? 159 : (field.NumberOfLines === 3) ? 337 : (field.NumberOfLines === 4) ? 825 : 63999;
            htmlFields += `
                        <div class="mb-3">
                         ${(field.isRichText) ? `
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            ` : `
                            <label for="${field.internalName}" class="form-label" style="display:flex; justify-content: space-between;">
                                <div>${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</div>
                                <div><span id="maxLengthFor${field.internalName}">${selectedItem && selectedItem[field.internalName] ? selectedItem[field.internalName].length : '0'}</span> / ${maxlengthoftextcontent} Characters</div>
                            </label>
                            `}
                            <textarea ${field.internalName.toLowerCase().includes("arabic") ? `style="direction: rtl;" placeholder="ادخل نص ..."` : `placeholder="Enter ${field.title}..."`} name="${field.internalName}" id="${field.internalName}" class="form-control" rows="4" ${field.isRichText ? "" : `maxlength="${maxlengthoftextcontent}"`}>${selectedItem && selectedItem[field.internalName] ? selectedItem[field.internalName] : ''}</textarea>
                            <div class="dynamic-error">Please Enter a Valid value for ${field.title}.</div>
                        
                            </div>
                        `;
            if (field.isRichText) {
              arrRichText.push(field.internalName);
            }
            else {
              arrOfTextInputFields.push(field.internalName);
            }
            break;

          case 'Boolean':
            htmlFields += `
                        <div class="mb-3" style="display: flex;">
                            <input id="${field.internalName}" type="checkbox" style="width: 18px; height: 18px; cursor: pointer; margin-right: 10px;" ${selectedItem && selectedItem[field.internalName] ? 'checked' : ''}>
                            <label class="contact-label" for="${field.internalName}">${field.title}</label>
                            <div class="dynamic-error">Please check the ${field.title} checkbox.</div>
                        
                            </div>`;
            break;

          case 'Number':
            htmlFields += ` 
                            <div class="mb-3">
                                <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                                <input type="number" name="${field.internalName}" id="${field.internalName}" class="form-control" required="${field.required}" value="${selectedItem ? selectedItem[field.internalName] ?? "" : ''}">
                                <div class="dynamic-error">Please enter a valid number in the ${field.title} field.</div>
                            
                            </div>
                        `;
            break;

          case 'URL':
            htmlFields += ` 
                            <div class="mb-3">
                                <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                                <input type="url" name="${field.internalName}" id="${field.internalName}" class="form-control" required="${field.required}" value="${selectedItem ? selectedItem[field.internalName]?.Url ?? "" : ''}">
                                <div class="dynamic-error">Please enter a valid URL in the ${field.title} field.</div>
                            
                                </div>
                        `;
            break;

          case 'Thumbnail':
            const fileItemObj = (selectedItem[field.internalName]) ? JSON.parse(selectedItem[field.internalName]) : null;
            const fileObj = fileItemObj ? {
              type: 'thumbnail',
              fileName: fileItemObj.fileName,
              serverUrl: fileItemObj.serverUrl ? fileItemObj.serverUrl : this.props.context.pageContext.web.absoluteUrl,
              serverRelativeUrl: fileItemObj.serverRelativeUrl ? fileItemObj.serverRelativeUrl : `${this.props.context.pageContext.web.absoluteUrl}${itemSource !== "/" ? itemSource : ""}/Lists/${list?.replace(/%20|\s/g, '')}/Attachments/${itemId}/${fileItemObj.fileName}`
            } : null;
            this.selectedThumbnail.push({
              fieldInternalName: field.internalName,
              file: fileObj
            });
            htmlFields += ` 
                        <div class="mb-3 attachement-container" id="${field.internalName}">
                            <label class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <label class="upload-box" id="uploadBox" for="Attachments" data-dynamic-crud-dnd="true">
                                <div class="upload-content">
                                    <div class="upload-icon">
                                        <img src="${this.baseSiteUrl}/Assets/DubaiHealth/images/FileUploadIcon.svg"alt="">
                                    </div>
                                    <p class="upload-text">
                                        <strong>Browse an image</strong>
                                    </p>
                                    <p class="upload-hint">
                                        GIF, JPG, JPEG, BMP, DIB, TIF, TIFF, ICO, PNG, JXR, SVG, WEBP
                                    </p>
                                </div>
                            </label>
                            <div id="fileList" class="file-list">
                                <div class="dynamic-crud-selected-files">
                                    <div style="font-weight: bold; margin-bottom: 8px;">Selected Files:</div>
                                    <div style="opacity: 0.7;display: ${fileObj ? "none" : "block"};" id="selectedImage">No image selected</div>
                                    <div class="cv-current cv-selected" id="cvCurrentWrap-selected" style="display: ${fileObj ? "block" : "none"};">
  <div class=" subContainer">
    <div class="cv-selected-left d-flex gap-3 align-items-center">
      <div class="cv-icon">
        <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165"
            stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
          <path
            d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z"
            stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
        </svg>
      </div>
      <div class="d-flex flex-column gap-2">
        <div class="cv-filename" id="selectedFileName">${fileObj ? fileObj.fileName : ""}</div>
      </div>
    </div>
    <div class="justify-content-end align-items-center d-flex gap-2">
      <a class="cv-tile selectedFileHrefBTN" id="selectedFileHref" type="button"  imageFileHref="${fileObj?.serverRelativeUrl ? fileObj?.serverRelativeUrl : `${this.props.context.pageContext.web.absoluteUrl}${itemSource !== "/" ? itemSource : ""}/Lists/${list?.replace(/%20|\s/g, '')}/Attachments/${itemId}/${fileObj?.fileName}`}">
        <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z"
            fill="#002F70"></path>
        </svg>
      </a>
      <button type="button" class="cv-selected-clear" aria-label="Remove file" id="cancelFile" internalNameField="${field.internalName}">
        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z"
            stroke="#002F70" stroke-width="1.5"></path>
          <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round"
            stroke-linejoin="round"></path>
        </svg>
      </button>
    </div>
  </div>
</div>
                                </div>
                            </div>
                            <div class="dynamic-filepicker-host" internalname="${field.internalName}"></div>
                            <div class="dynamic-error">Please select an image in ${field.title} field.</div>

                        </div>
                        `;
            break;

          case 'UserMulti':
            htmlFields += `
                        <div class="mb-3 dynamic-user-multi-field">
                            <label for="${field.internalName}-picker-input" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <div class="dynamic-user-picker" data-user-multi-picker>
                                <div class="dynamic-user-picker__control">
                                    <div class="dynamic-user-picker__chips" aria-live="polite"></div>
                                    <input type="text" id="${field.internalName}-picker-input" class="dynamic-user-picker__input" placeholder="Enter a name or email address" autocomplete="off" role="combobox" aria-autocomplete="list" aria-expanded="false">
                                </div>
                                <div class="dynamic-user-picker__dropdown" role="listbox" hidden>
                                    <div class="dynamic-user-picker__results"></div>
                                    <button type="button" class="dynamic-user-picker__directory">Search Directory</button>
                                </div>
                                <input type="hidden" id="${field.internalName}" name="${field.internalName}" value="">
                            </div>
                            <div class="dynamic-error">Please select a user for ${field.title}.</div>
                        </div>
                        `;
            break;

          default:
            htmlFields += ` 
                            <div class="mb-3">
                                <label for="${field.internalName}" class="form-label" style="display:flex; justify-content: space-between;">
                                    <div>${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</div>
                                    <div><span id="maxLengthFor${field.internalName}">${selectedItem && selectedItem[field.internalName] ? selectedItem[field.internalName].length : '0'}</span> / ${field.maxLength} Characters</div>
                                </label>
                                <input type="text" ${field.internalName.toLowerCase().includes("arabic") ? `style="direction: rtl;"` : ``} name="${field.internalName}" id="${field.internalName}" class="form-control" ${field.maxLength ? `maxlength="${field.maxLength}"` : ""} required="${field.required}" value="${selectedItem && selectedItem[field.internalName] ? selectedItem[field.internalName].replace(/"/g, "'") : ''}">
                                <div class="dynamic-error">Please enter a valid value in the ${field.title} field.</div>
                            
                            </div>
                        `;
            arrOfTextInputFields.push(field.internalName);
            break;
        }
      });
    }

    var selectedListItemfromDashboardLists = this.dashboardLists?.find(item => item.ListTitle === list && item.RelatedSiteId === this.dashboardSites?.find(i => i.SiteNameCode === (itemSource === "/" ? "Unified" : "IT"))?.Id);


    // const isArabic = this.state.isArabic || false;

    // Create modal container
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-modal-container';
    modalContainer.setAttribute("data-dahc-numeric-wired", "true");
    modalContainer.setAttribute("data-dahc-letters-wired", "true");






    let selectedLink = this.viewDetailsLinks.find(link => link.listname === list);
    let isHasPreviews = selectedLink ? true : false;



    modalContainer.innerHTML = `
  <div class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-main-modal"
  style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
  data-modal-action="backdrop"></div>
<div class="modal fade show dynamiccrud-modal dynamiccrud-main-modal" id="dynamicCrudModal"
  style="display: block; position: fixed; top: 0; left: 0; width: 100%; height: 100%; z-index: 1050; overflow: auto;"
  tabindex="-1" role="dialog" aria-modal="true">
  <div class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
    style="max-width: 100% !important; margin: 0;min-height: 100% !important;" data-modal-action="dialog">
    <div class="modal-content dynamiccrud-modal__content"
      style="background: #fff; border-radius: 8px; border: none; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1); position: relative;height: stretch;">



       <div id="Popup-Successfully-Creation" class="Popup-Successfully" >
        <div class="p-5 popup-scroll-inner">
          <div class="dialog-container">
            <div class="d-flex w-100 justify-content-end px-3 pt-3">
              <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
            </div>

            <div class="dialog-content">
              <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                <g opacity="0.3">
                  <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <g opacity="0.1">
                  <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <path d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z" stroke="#32AFFC" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
              </svg>

              <div id="dialogTitle" class="my-2 success-title">Item Updated successfully</div>
              <p id="dialogMessage" class="success-subtitle"></p>

              <button type="button" class="btn-done actionBTNSuccess">Done</button>
            </div>
          </div>
        </div>

      </div>



      <div class="scDeleteModalOverlay" aria-modal="true" role="dialog" id="ErrorPopup">
          <div class="scDeleteModal">
              <div style="width: 100%; display: flex; justify-content: flex-end;">
                  <button type="button" class="btn-close" id="CloseBTNFaildPopup"
                      style="background: none; border-width: medium; border-style: none; border-color: currentcolor; border-image: initial; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0px; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">×</button>
              </div>
              <div class="scDeleteModalIcon">
                  <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <g opacity="0.3">
                          <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#ff0d00"
                              stroke-width="2">
                          </rect>
                      </g>
                      <g opacity="0.1">
                          <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#fd0d00" stroke-width="2">
                          </rect>
                      </g>
                      <path
                          d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
                          fill="#fc0d00">
                      </path>
                      <path
                          d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
                          stroke="#f70c00" stroke-width="1.5"></path>
                  </svg>
              </div>
              <div class="scDeleteModalMessage">
                  <span class="scDeleteConfirmTitle">Error!</span>
                  <br>
                  <span class="scDeleteConfirmDescription">Error message goes here</span>
              </div>
              <div class="scDeleteModalButtons">
                  <button type="button" class="scDeleteModalCancelBtn">OK</button>
              </div>
          </div>
      </div>




       
        ${isHasPreviews ? `
            <div class="modal-header dynamiccrud-modal__header" id="headerOfForm" style="display: flex;
            justify-content: space-between;border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
  <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Edit ${itemSource !== "/" ? itemSource.replace("/", "") === "It" ? "Digital & AI" : itemSource.replace("/", "") : ""} ${selectedListItemfromDashboardLists ? selectedListItemfromDashboardLists.DisplayingNameOnDashboard : list}</h5>
  <div style="display: flex; gap: 15px;">
    <a type="button" id="PreviewBTN">
      <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/PreviewIcon.svg" />
    </a>
     <a type="button" class="PreviewBTNClass" id="MinimizeAndMaximizeBTN" popupDisplayStatus="Maximize">
            <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MinimizeIcon2.svg" />
    </a>
    <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
      style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
      ×
    </button>
  </div>
</div>
            ` : `
            <div class="modal-header dynamiccrud-modal__header" id="headerOfForm" style="display: flex;
            justify-content: space-between;border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
  <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Edit ${selectedListItemfromDashboardLists ? selectedListItemfromDashboardLists.DisplayingNameOnDashboard : list}</h5>
  <div style="display: flex; gap: 15px;">
     <a type="button" class="PreviewBTNClass" id="MinimizeAndMaximizeBTN" popupDisplayStatus="Maximize">
            <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MinimizeIcon2.svg" />
    </a>
    <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
      style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
      ×
    </button>
  </div>
</div>
   `}
        

        <div class="modal-body dynamiccrud-modal__body"
        style="position: relative; padding: 1.5rem; max-height: 100%; overflow-y: auto;">
         <button type="button" id="scrollToTopBtn" class="btn-close" style="display: none;background: none;border: none;font-size: 1.5rem;font-weight: bold;cursor: pointer;padding: 0;width: 30px;height: 30px;line-height: 1;opacity: 0.5;position: fixed;right: 30px;bottom: 65px;z-index: 1000000000000;">
          <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/upArrow.svg" style="margin-bottom: 5px;" />
        </button>
        <div id="dynamic-crud-modal-body" style="position: relative; z-index: 1; visibility: visible;">
          <div class="dynamic-form-container">
            <!-- Form fields will be dynamically inserted here -->
            ${htmlFields}
          </div>
        </div>
      </div>

      <div class="modal-footer dynamiccrud-modal__footer"
        style="border-top: 1px solid #dee2e6; padding: 1rem 1.5rem; display: flex; justify-content: flex-end; gap: 0.5rem;">
        <button type="button"
          class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
          data-modal-action="close">
          Cancel
        </button>
        <button type="button"
          class="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit btn-danger btn-outline-primary"
          id="dynamic-crud-modal-submit" title="Save" aria-label="Form contains errors">
          <span class="btn-text">Save</span>
        </button>
      </div>
    </div>
  </div>
</div>
        `;

    document.body.appendChild(modalContainer);
    this.deleteModalContainer = modalContainer;
    await this.initializeUserMultiPickers(modalContainer, itemSource, selectedItem);

    const backdropEl = modalContainer.querySelectorAll('[data-modal-action="close"]');
    const confirmButton = modalContainer.querySelector('#dynamic-crud-modal-submit') as HTMLButtonElement | null;
    const PreviewBTN = modalContainer.querySelector("#PreviewBTN") as HTMLAnchorElement;

    var selectedAllHrefImageBTNs = modalContainer.querySelectorAll(".selectedFileHrefBTN");
    var selectedClearBTNs = modalContainer.querySelectorAll(".cv-selected-clear");

    if (selectedAllHrefImageBTNs) {
      selectedAllHrefImageBTNs.forEach(btn => {
        btn.addEventListener('click', () => {
          const href = btn.getAttribute("imageFileHref") ?? "";
          window.open(href, '_blank');
        })
      })
    }

    if (selectedClearBTNs) {
      selectedClearBTNs.forEach(btn => {
        btn.addEventListener("click", () => {
          const internalNameField = btn.getAttribute("internalNameField") ?? "";
          this.selectedThumbnail.forEach(element => {
            if (element.fieldInternalName === internalNameField) {
              element.file = null;
            }
          });
          var selectedMainContainer = btn.parentElement?.parentElement?.parentElement;
          if (selectedMainContainer) {
            selectedMainContainer.style.display = "none";
            let t = selectedMainContainer.parentElement?.querySelector("#selectedImage") as HTMLElement;
            if (t)
              t.style.display = "block";
          }

        })
      })
    }



    const scrollToTopBtn = modalContainer.querySelector('#scrollToTopBtn') as HTMLButtonElement | null;
    if (scrollToTopBtn) {
      scrollToTopBtn.addEventListener('click', () => {
        (modalContainer.querySelector('#headerOfForm') as HTMLElement).scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
      });
    }

    const dynamicCrudModal = modalContainer.querySelector('#dynamicCrudModal') as HTMLElement | null;
    if (dynamicCrudModal) {
      dynamicCrudModal.addEventListener('scroll', () => {
        if (dynamicCrudModal.scrollTop > 100) {
          scrollToTopBtn!.style.display = "block";
        }
        else {
          scrollToTopBtn!.style.display = "none";
        }
      });
    }



    //const cancelEl = modalContainer.querySelector('[data-delete-modal-action="cancel"]') as HTMLButtonElement | null;
    //const dialogEl = modalContainer.querySelector('[data-delete-modal-action="dialog"]') as HTMLElement | null;
    // const rejectButton = modalContainer.querySelector('#dynamic-crud-Reject-btn') as HTMLButtonElement | null;

    // if (dialogEl) {
    //     dialogEl.addEventListener('click', (e) => e.stopPropagation());
    // }

    if (backdropEl.length > 0) {
      backdropEl.forEach(el => {
        {
          el.addEventListener('click', (e) => {
            e.preventDefault();
            e.stopImmediatePropagation();
            this.closeModal();
          });
        }
      });
    }


    this.convertSelectsToStaffIdeasDropdowns(modalContainer);
    this.initializeDateCalendars(modalContainer);
    if (arrRichText.length > 0) {
      await this.initializeRichText(modalContainer, arrRichText);
    }


    if (confirmButton) {
      confirmButton.addEventListener('click', async (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();

        const validationRule = this.getListValidationRule(list ?? "", itemSource);
        var isValid = this.checkValidation(
          selectedListFields,
          list ?? "",
          validationRule?.ValidationFormula,
          validationRule?.ValidationMessage,
          modalContainer
        );
        if (isValid) {
          var isCreated = await this.updateItem(itemId, selectedListFields, itemSource, isHasWorkflow);
          if (isCreated) {

            const popupSuccess = modalContainer.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
            if (popupSuccess) {
              popupSuccess.style.display = "flex";
              const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
              actionBTNSuccess.forEach(btnSuccess => {
                btnSuccess.addEventListener('click', () => {
                  popupSuccess.style.display = "none";
                  this.closeModal();
                  this.setState({
                    loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
                    c2: 0,
                    c3: 0,
                    c4: 0
                  }, () => {
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                  });
                  // window.location.reload();
                });
              });
            }


            const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
            if (modalheader) {
              modalheader.style.display = "none";
            }

            const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
            if (modalbody) {
              modalbody.style.display = "none";
            }

            const modalactions = modalContainer.querySelector('.dynamiccrud-modal__footer') as HTMLElement | null;
            if (modalactions) {
              modalactions.style.display = "none";
            }
            // Swal.fire({
            //   title: 'Success!',
            //   text: 'Item Updated successfully',
            //   icon: 'success',
            //   confirmButtonText: 'OK'
            // }).then(() => {
            //   this.closeModal();
            //   window.location.reload();
            // });
          }
          else {
            const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
            if (errorPopup) {
              const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
              if (errorDescription) {
                errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
              }
              errorPopup.style.display = "flex";

              const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
              const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

              [cancelBtn, closeBtn].forEach(btn => {
                btn?.addEventListener('click', () => {
                  errorPopup.style.display = "none";
                });
              });
            }


            // Swal.fire({
            //   title: 'Error!',
            //   text: `Please fix the errors above ${this.errorCreateAndEdit}`,
            //   icon: 'error',
            //   confirmButtonText: 'OK'
            // });
          }
        }
        else {
        }
        // await this.updateStatusOfRecord(itemId, itemType, "Approved");
        // this.closeModal();
        // if (this.state.onDeleteConfirmed) {
        //     try {
        //         await this.state.onDeleteConfirmed(itemId);
        //         this.closeModal();
        //     } catch (err: any) {
        //         console.error('[DynamicModalService] Error in delete callback:', err);
        //         // Removed alert - use console logging instead
        //     }
        // } else {
        //     this.closeModal();
        // }
      });
    }

    selectedListFields?.listFields.forEach(field => {
      var selectedInput = modalContainer.querySelector(`#${field.internalName}`) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null;
      if (selectedInput) {
        selectedInput.addEventListener('change', () => {
          this.checkValidationOnChange(field, selectedInput, list ?? "");
        }
        );
      }
    });

    if (arrOfTextInputFields.length > 0) {
      arrOfTextInputFields.forEach(input => {
        const selectedinput = document.getElementById(`${input}`);
        selectedinput?.addEventListener('input', (e: Event) => {
          const eT = e.target as HTMLInputElement | HTMLTextAreaElement;
          const selectedSpan = document.getElementById(`maxLengthFor${input}`);
          if (selectedSpan) {
            selectedSpan.innerHTML = String(eT.value.length === 0 ? 0 : eT.value.length);
          }
        })
      })
    }

    if (PreviewBTN) {
      PreviewBTN.addEventListener('click', () => {
        window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSource === "/It" ? itemSource + "/" : itemSource}${selectedLink?.link}${itemId}`, '_blank');
      });
    }

    const filePickerHost = modalContainer.querySelectorAll('.dynamic-filepicker-host') as NodeListOf<HTMLElement> | null;
    if (filePickerHost) {
      filePickerHost.forEach(host => {
        const initializeFilePicker = (): void => {
          ReactDOM.render(
            <FilePicker
              context={this.props.context}
              buttonLabel="Select Image"
              accepts={[".gif", ".jpg", ".jpeg", ".bmp", ".dib", ".tif", ".tiff", ".ico", ".png", ".jxr", ".svg", ".webp"]}
              hideStockImages
              hideWebSearchTab
              hideOneDriveTab
              hideLinkUploadTab
              //hideLocalUploadTab
              hideLocalMultipleUploadTab
              hideOrganisationalAssetTab
              hideRecentTab
              onSave={async (files) => {
                const file = files[0];
                const selectedImage = host.parentElement?.querySelector("#selectedImage") as HTMLElement | null;
                var selectedFieldInternalName = host.getAttribute('internalname') ?? '';
                if (!file) {
                  if (selectedImage) {
                    selectedImage.textContent = "No image selected";

                    selectedImage.style.display = "block";

                    const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                    selectedFileNameField.innerHTML = "";

                    const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                    selectedFileHrefField.href = "";

                    const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                    selectedMainContainer.style.display = "none";
                  }
                  this.selectedThumbnail.forEach(element => {
                    if (element.fieldInternalName === selectedFieldInternalName) {
                      element.file = null;
                    }
                  });
                  return;
                }
                else {
                  if (file.fileAbsoluteUrl === null && file.previewDataUrl) {

                    const dataUrl = file.previewDataUrl;

                    // split metadata and base64
                    const arr = dataUrl?.split(',');
                    const mime = arr[0].match(/:(.*?);/)![1]; // "image/jpeg"
                    const base64 = arr[1];

                    // convert to blob
                    const blob = this.base64ToBlob(base64, mime);

                    const uploadFile = async () => {
                      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/getfolderbyserverrelativeurl('${this.props.context.pageContext.web.serverRelativeUrl}/ImageLibrary/${list}')/files/add(url='${file.fileName}',overwrite=true)`;

                      const response = await this.props.context.spHttpClient.post(
                        url,
                        SPHttpClient.configurations.v1,
                        {
                          headers: {
                            'Accept': 'application/json;odata=nometadata'
                          },
                          body: blob
                        }
                      );

                      return await response.json();

                    };

                    const finalResultUpload = await uploadFile();
                    if (finalResultUpload) {

                      this.selectedThumbnail.forEach(element => {
                        if (element.fieldInternalName === selectedFieldInternalName) {
                          element.file = {
                            type: 'thumbnail',
                            fileName: finalResultUpload.Name,
                            serverUrl: window.location.origin,
                            serverRelativeUrl: finalResultUpload.ServerRelativeUrl
                          };
                        }
                      });

                      if (selectedImage) {
                        selectedImage.style.display = "none";

                        const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                        selectedFileNameField.innerHTML = finalResultUpload.Name;

                        const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                        // selectedFileHrefField.href = file.fileAbsoluteUrl;
                        const eventOpen = () => {

                          window.open(finalResultUpload.ServerRelativeUrl, '_blank');
                        };
                        selectedFileHrefField.removeEventListener('click', eventOpen);
                        selectedFileHrefField.addEventListener('click', eventOpen);

                        const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                        selectedMainContainer.style.display = "block";

                        const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                        selectedCancelBTN.addEventListener("click", () => {
                          this.selectedThumbnail.forEach(element => {
                            if (element.fieldInternalName === selectedFieldInternalName) {
                              element.file = null;
                            }
                          });
                          selectedMainContainer.style.display = "none";
                          selectedImage.style.display = "block";
                          selectedFileHrefField.removeEventListener('click', eventOpen);
                        });

                      }

                    }

                    // this.selectedThumbnail.forEach(element => {
                    //   if (element.fieldInternalName === selectedFieldInternalName) {
                    //     element.file = {
                    //       type: 'thumbnail',
                    //       fileName: file.fileName,
                    //       serverUrl: window.location.origin,
                    //       serverRelativeUrl: file.fileAbsoluteUrl
                    //     };
                    //   }
                    // });


                    // if (selectedImage) {
                    //   selectedImage.style.display = "none";

                    //   const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                    //   selectedFileNameField.innerHTML = file.fileName;

                    //   const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                    //   // selectedFileHrefField.href = file.fileAbsoluteUrl;
                    //   selectedFileHrefField.addEventListener('click', () => {
                    //     window.open(file.fileAbsoluteUrl, '_blank');
                    //   })

                    //   const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                    //   selectedMainContainer.style.display = "block";

                    //   const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                    //   selectedCancelBTN.addEventListener("click", () => {
                    //     this.selectedThumbnail.forEach(element => {
                    //       if (element.fieldInternalName === selectedFieldInternalName) {
                    //         element.file = null;
                    //       }
                    //     });
                    //     selectedMainContainer.style.display = "none";
                    //     selectedImage.style.display = "block";
                    //   });

                    // }

                  }
                  else {
                    this.selectedThumbnail.forEach(element => {
                      if (element.fieldInternalName === selectedFieldInternalName) {
                        element.file = {
                          type: 'thumbnail',
                          fileName: file.fileName,
                          serverUrl: window.location.origin,
                          serverRelativeUrl: file.fileAbsoluteUrl
                        };
                      }
                    });


                    if (selectedImage) {
                      selectedImage.style.display = "none";

                      const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                      selectedFileNameField.innerHTML = file.fileName;

                      const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                      selectedFileHrefField.setAttribute("imagefilehref", file.fileAbsoluteUrl);
                      const eventOpen = () => {

                        window.open(file.fileAbsoluteUrl, '_blank');
                      };
                      selectedFileHrefField.removeEventListener('click', eventOpen);
                      selectedFileHrefField.addEventListener('click', eventOpen)

                      const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                      selectedMainContainer.style.display = "block";

                      const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                      selectedCancelBTN.addEventListener("click", () => {
                        this.selectedThumbnail.forEach(element => {
                          if (element.fieldInternalName === selectedFieldInternalName) {
                            element.file = null;
                          }
                        });
                        selectedMainContainer.style.display = "none";
                        selectedImage.style.display = "block";
                        selectedFileHrefField.removeEventListener('click', eventOpen);
                      });

                    }


                  }
                }


                // this.selectedThumbnail.forEach(element => {
                //   if (element.fieldInternalName === selectedFieldInternalName) {
                //     element.file = {
                //       type: 'thumbnail',
                //       fileName: file.fileName,
                //       serverUrl: window.location.origin,
                //       serverRelativeUrl: file.fileAbsoluteUrl
                //     };
                //   }
                // });


                // if (selectedImage) {
                //   selectedImage.style.display = "none";

                //   const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                //   selectedFileNameField.innerHTML = file.fileName;

                //   const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                //   selectedFileHrefField.setAttribute("imagefilehref", file.fileAbsoluteUrl);
                //   // selectedFileHrefField.href = file.fileAbsoluteUrl;
                //   selectedFileHrefField.addEventListener('click', () => {

                //     window.open(file.fileAbsoluteUrl, '_blank');
                //   });

                //   const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                //   selectedMainContainer.style.display = "block";

                //   const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                //   selectedCancelBTN.addEventListener("click", () => {
                //     this.selectedThumbnail.forEach(element => {
                //       if (element.fieldInternalName === selectedFieldInternalName) {
                //         element.file = null;
                //       }
                //     });
                //     selectedMainContainer.style.display = "none";
                //     selectedImage.style.display = "block";
                //   });

                // }
              }}
            />,
            host
          );

          const selectedbuttonofFilePicker = host.querySelectorAll('.pnp__file-picker__button') as NodeListOf<HTMLElement>;
          if (selectedbuttonofFilePicker.length > 0) {
            selectedbuttonofFilePicker.forEach(btns => {
              btns.addEventListener('click', () => {

                const intervalId = setInterval(() => {
                  var selectedFolders = document.querySelectorAll('.filePickerFolderCardTile_e94588a3');

                  if (selectedFolders.length > 0) {
                    clearInterval(intervalId);

                    const imageLibraryFolder = Array.from(selectedFolders).find(card => {
                      const titleEl = card.querySelector(
                        '.filePickerFolderCardTitle_e94588a3'
                      ) as HTMLElement | null;

                      return titleEl?.textContent?.trim() === 'Content Image Library';
                    });

                    if (imageLibraryFolder) {
                      (imageLibraryFolder as HTMLElement).click();

                      const tt = setInterval(() => {
                        const getAllSubFolders = document.querySelectorAll(".link_81856115") as NodeListOf<HTMLElement>;

                        if (getAllSubFolders.length > 0)
                          clearInterval(tt);
                        getAllSubFolders.forEach(folder => {
                          if (folder.textContent?.includes(list ?? "")) {
                            folder.click();

                            let times = 20;
                            var intervalemptyFolderAndImage = setInterval(() => {
                              const emptyFolderImage_f1a66f2f = document.querySelector('.emptyFolderImage_f1a66f2f') as HTMLElement | null;
                              if (emptyFolderImage_f1a66f2f) {
                                clearInterval(intervalemptyFolderAndImage);
                                emptyFolderImage_f1a66f2f.style.height = "auto";
                                const emptyFolderImageTag_f1a66f2f = document.querySelector('.emptyFolderImageTag_f1a66f2f') as HTMLImageElement | null;
                                if (emptyFolderImageTag_f1a66f2f) {
                                  emptyFolderImageTag_f1a66f2f.src = `../../Assets/DubaiHealth/images/Information.svg`;
                                  emptyFolderImageTag_f1a66f2f.style.height = "auto";
                                }
                              }
                              else {
                                times--;
                                if (times === 0) {
                                  clearInterval(intervalemptyFolderAndImage);
                                }
                              }
                            }, 20);

                            const tt2 = setInterval(() => {
                              var selectedAllBreadcrumbBTNs = document.querySelectorAll('button.ms-Breadcrumb-itemLink') as NodeListOf<HTMLElement>;
                              if (selectedAllBreadcrumbBTNs.length > 0) {
                                clearInterval(tt2);
                                selectedAllBreadcrumbBTNs.forEach(btn => {
                                  btn.style.pointerEvents = 'none';
                                  btn.style.cursor = 'default';
                                  btn.setAttribute('aria-disabled', 'true');
                                })
                              }

                            })

                          }
                        });
                      }, 0);




                    } else {
                      console.log('Content Image Library folder not found');
                    }

                  }

                }, 100);


                const mainInterval = setInterval(() => {
                  const selectedOpenSiteFilePickerBTN = document.querySelector('[href="#globe"]') as HTMLAnchorElement | null;

                  if (selectedOpenSiteFilePickerBTN) {
                    clearInterval(mainInterval);
                    selectedOpenSiteFilePickerBTN.addEventListener('click', (e) => {

                      const intervalId2 = setInterval(() => {
                        var selectedFolders = document.querySelectorAll('.filePickerFolderCardTile_e94588a3');

                        if (selectedFolders.length > 0) {
                          clearInterval(intervalId2);

                          const imageLibraryFolder = Array.from(selectedFolders).find(card => {
                            const titleEl = card.querySelector(
                              '.filePickerFolderCardTitle_e94588a3'
                            ) as HTMLElement | null;

                            return titleEl?.textContent?.trim() === 'Content Image Library';
                          });

                          if (imageLibraryFolder) {
                            (imageLibraryFolder as HTMLElement).click();

                            const tt = setInterval(() => {
                              const getAllSubFolders = document.querySelectorAll(".link_81856115") as NodeListOf<HTMLElement>;

                              if (getAllSubFolders.length > 0)
                                clearInterval(tt);
                              getAllSubFolders.forEach(folder => {
                                if (folder.textContent?.includes(list ?? "")) {
                                  folder.click();
                                  const tt2 = setInterval(() => {
                                    var selectedAllBreadcrumbBTNs = document.querySelectorAll('button.ms-Breadcrumb-itemLink') as NodeListOf<HTMLElement>;
                                    if (selectedAllBreadcrumbBTNs.length > 0) {
                                      clearInterval(tt2);
                                      selectedAllBreadcrumbBTNs.forEach(btn => {
                                        btn.style.pointerEvents = 'none';
                                        btn.style.cursor = 'default';
                                        btn.setAttribute('aria-disabled', 'true');
                                      })
                                    }

                                  })

                                }
                              });
                            }, 0);




                          } else {
                            console.log('Content Image Library folder not found');
                          }

                        }

                      }, 100);
                    });
                  }

                }, 50);


                const filesPreviewBTN = setInterval(() => {
                  const selectedBTN = document.querySelector('[title="Open the view options menu"]') as HTMLButtonElement | null;
                  // console.log(selectedBTN);
                  if (selectedBTN) {
                    selectedBTN.click();
                    const selectedTitlesView = document.querySelector('[title="View items with tile previews"].ms-ContextualMenu-link') as HTMLButtonElement | null;
                    if (selectedTitlesView) {
                      selectedTitlesView.click();
                      clearInterval(filesPreviewBTN);
                    }
                  }

                }, 50);

              })
            });

          }

          const selectedOpenFileBTN = host.parentElement?.querySelectorAll('.upload-box') as NodeListOf<HTMLElement> | null;
          if (selectedOpenFileBTN) {
            selectedOpenFileBTN.forEach(btn => {
              btn.addEventListener('click', (e) => {
                e.preventDefault();
                e.stopImmediatePropagation();
                const filePickerButton = host.querySelector('.pnp__file-picker__button') as HTMLElement | null;
                if (filePickerButton) {
                  filePickerButton.click();
                }
              });
            });


          }
        };

        const uploadButtons = host.parentElement?.querySelectorAll('.upload-box') as NodeListOf<HTMLElement> | null;
        let isPickerInitialized = false;
        const handlePickerRequest = (event: MouseEvent): void => {
          event.preventDefault();
          event.stopImmediatePropagation();
          if (!isPickerInitialized) {
            uploadButtons?.forEach(button => button.removeEventListener('click', handlePickerRequest));
            initializeFilePicker();
            isPickerInitialized = true;
          }
          host.querySelector<HTMLElement>('.pnp__file-picker__button')?.click();
        };
        uploadButtons?.forEach(button => button.addEventListener('click', handlePickerRequest));

        var times2 = 20;
        var intervalCheckRegardingGlobalButton = setInterval(() => {
          const selectedOpenSiteFilePickerBTN = document.querySelector('[href="#globe"]') as HTMLAnchorElement | null;
          if (selectedOpenSiteFilePickerBTN) {
            clearInterval(intervalCheckRegardingGlobalButton);
            selectedOpenSiteFilePickerBTN.addEventListener('click', (e) => {

              let times = 20;
              var intervalemptyFolderAndImage = setInterval(() => {
                const emptyFolderImage_f1a66f2f = document.querySelector('.emptyFolderImage_f1a66f2f') as HTMLElement | null;
                if (emptyFolderImage_f1a66f2f) {
                  clearInterval(intervalemptyFolderAndImage);
                  emptyFolderImage_f1a66f2f.style.height = "auto";
                  const emptyFolderImageTag_f1a66f2f = document.querySelector('.emptyFolderImageTag_f1a66f2f') as HTMLImageElement | null;
                  if (emptyFolderImageTag_f1a66f2f) {
                    emptyFolderImageTag_f1a66f2f.src = `../../Assets/DubaiHealth/images/Information.svg`;
                    emptyFolderImageTag_f1a66f2f.style.height = "auto";
                  }
                }
                else {
                  times--;
                  if (times === 0) {
                    clearInterval(intervalemptyFolderAndImage);
                  }
                }
              }, 20);
            });
          }
          else {
            times2--;
            if (times2 === 0) {
              clearInterval(intervalCheckRegardingGlobalButton);
            }
          }
        }, 20);
      });

    }
    // if (confirmButton) {
    //     confirmButton.addEventListener('click', async () => {
    //         await this.updateStatusOfRecord(itemId, itemType, "Approved");
    //         this.closeModal();
    //         // if (this.state.onDeleteConfirmed) {
    //         //     try {
    //         //         await this.state.onDeleteConfirmed(itemId);
    //         //         this.closeModal();
    //         //     } catch (err: any) {
    //         //         console.error('[DynamicModalService] Error in delete callback:', err);
    //         //         // Removed alert - use console logging instead
    //         //     }
    //         // } else {
    //         //     this.closeModal();
    //         // }
    //     });
    // }


    // if (rejectButton) {
    //     rejectButton.addEventListener('click', async () => {
    //         await this.updateStatusOfRecord(itemId, itemType, "Rejected");
    //         this.closeModal();
    //     });
    // }



    // Close on backdrop click
    // const backdrop = modalContainer.querySelector('.modal-backdrop');
    // if (backdrop) {
    //     backdrop.addEventListener('click', () => {
    //         this.closeModal();
    //     });
    // }
    const MinimizeAndMaximizeBTN = modalContainer.querySelector("#MinimizeAndMaximizeBTN") as HTMLAnchorElement | null;
    if (MinimizeAndMaximizeBTN) {
      MinimizeAndMaximizeBTN.addEventListener('click', () => {
        if (MinimizeAndMaximizeBTN.getAttribute("popupDisplayStatus") === "Maximize") {
          MinimizeAndMaximizeBTN?.setAttribute("popupDisplayStatus", "Minimize");
          (MinimizeAndMaximizeBTN.children[0] as HTMLImageElement).src = `${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MaximizeIcon3.svg`;
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.maxHeight = " 65vh";
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.minHeight = "420px";
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.overflowY = "auto";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.overflow = "hidden";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.height = "auto";

          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.margin = "1.75rem auto";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.setProperty("max-width", "65%", "important");
          // (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.maxWidth = "65% !important";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.minHeight = "calc(100% - var(--bs-modal-margin) * 2)";

          if (dynamicCrudModal) {
            dynamicCrudModal.removeEventListener('scroll', () => { });
          }
          scrollToTopBtn!.style.display = "none";
        }
        else {
          MinimizeAndMaximizeBTN?.setAttribute("popupDisplayStatus", "Maximize");
          (MinimizeAndMaximizeBTN.children[0] as HTMLImageElement).src = `${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MinimizeIcon2.svg`;
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.maxHeight = " 100%";
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.minHeight = "auto";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.overflow = "auto";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.height = "stretch";

          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.margin = "0";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.setProperty("max-width", "100%", "important");
          // (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.maxWidth = "100% !important";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.minHeight = "100%";



          if (dynamicCrudModal) {
            dynamicCrudModal.addEventListener('scroll', () => {
              if (dynamicCrudModal.scrollTop > 100) {
                scrollToTopBtn!.style.display = "block";
              }
              else {
                scrollToTopBtn!.style.display = "none";
              }
            });
          }
        }
      })
    }


    this.initialUrl = window.location.href;
    // window.addEventListener('hashchange', this.closeModal);
    this.urlCheckInterval = setInterval(() => {
      if (window.location.href !== this.initialUrl && window.location.href.indexOf("#upload") < 0 && window.location.href.indexOf("#globe") < 0) {
        this.closeModal();
      }
    }, 0);

  }

  private async openSurveyEditModal(itemId: string, itemSource: string): Promise<void> {
    try {
      const surveyService = new SurveyService(this.props.context.pageContext, this.props.context.spHttpClient);
      const survey = await surveyService.getSurveyForEdit(itemId, itemSource);
      const hasSurveyResponses = !survey.isExternal &&
        await surveyService.hasSurveyResponses(survey.surveyListId, itemSource);
      const surveyProps: ISurveyCreationProps = {
        showOnHomepage: survey.visibility,
        surveyName: survey.surveyName,
        surveyDescription: survey.surveyDescription,
        quickLaunchEnabled: true,
        isDarkTheme: this.props.isDarkTheme,
        environmentMessage: this.props.environmentMessage,
        hasTeamsContext: this.props.hasTeamsContext,
        userDisplayName: this.props.userDisplayName,
        spHttpClient: this.props.context.spHttpClient,
        pageContext: this.props.context.pageContext,
        surveyPoints: survey.surveyPoints,
        surveyShownOnHomepage: survey.visibility,
        isExternal: survey.isExternal,
        surveyOrder: survey.surveyOrder,
        externalLink: survey.externalLink,
        customSurveyPageLink: this.props.customSurveyPageLink || '',
        arabicSurveyTitle: survey.arabicSurveyTitle,
        surveyExpiryDate: survey.surveyExpiryDate,
        context: this.props.context,
        onSaveSuccess: this.refreshStatisticsAfterSurveySave,
        isEditMode: true,
        latestSurveyItemId: itemId,
        surveyListId: survey.surveyListId,
        surveyQuestions: survey.surveyQuestions,
        itemSource,
        surveyDisplayLink: survey.surveyDisplayLink,
        hasSurveyResponses
      };
      this.openSurveyFormModal(surveyProps);
    } catch (error) {
      const message = `Could not load this survey for editing: ${error instanceof Error ? error.message : String(error)}`;
      console.error(message, error);
      window.alert(message);
    }
  }

  // modal for add new item
  private async openCreateNewModal(list: string | null, itemSource: string): Promise<void> {


    // Enhancement: check if the list with Fields or not >> if not we will call the API to get the 
    // fields and Unpdate the state with the new list and fields

    // console.log("try the Enhancement");
    // console.log("Updated State ArrListsFields:", this.state.ArrListsFields);
    let selectedListWithFields = this.state.ArrListsFields.find(l => l.listName === list &&
      l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListWithFields && selectedListWithFields.listFields.length > 0) {

    }
    else {

      const fieldsOfList: IFormField[] =
        await this.getListFormFields(list ?? "", itemSource ?? "");



      this.state.ArrListsFields.push({
        listName: list ?? "",
        listFields: fieldsOfList ?? [],
        listSource: itemSource ?? ""
      });

    }

    let arrItemContentTypeFields = await this.getItemContentTypeFields(list ?? "", itemSource ?? "");
    let arrHiddenFields = arrItemContentTypeFields.filter(el => el.Hidden === true);
    // Remove existing modal if any
    this.closeModal();

    var selectedListFields: listFieldsOBJ | undefined = this.state.ArrListsFields.find(l => l.listName === list &&
      l.listSource.toLowerCase() === itemSource.toLowerCase());
    //data-staff-ideas-dropdown="true"

    let arrRichText: string[] = [];

    if (selectedListFields?.listFields) {
      const orderMap = new Map<string, number>();
      arrItemContentTypeFields.forEach((f: any) => {
        orderMap.set(f.InternalName, f.order);
      });

      selectedListFields.listFields = selectedListFields?.listFields
        .map((field) => ({
          ...field,
          order: orderMap.get(field.internalName)
        }))
        .filter((f: any) => f.order !== undefined)
        .sort((a: any, b: any) => a.order - b.order);

      selectedListFields.listFields = selectedListFields?.listFields.filter(f => !arrHiddenFields.some(hf =>
        hf.InternalName === f.internalName));
    }

    let arrOfTextInputFields: string[] = [];

    let htmlFields: String = ``;
    if (selectedListFields?.listFields) {
      selectedListFields?.listFields.forEach(field => {
        switch (field.type) {
          case 'Choice':
            let ChoicesHTML = field.choices?.map(c => `<option value="${c}">${c}</option>`).join('') ?? '';
            htmlFields += `
                        <div class="mb-3 select-item">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <select name="${field.internalName}" id="${field.internalName}" class="form-control" required="" tabindex="-1" aria-hidden="true" style="position: absolute; left: -9999px; width: 1px; height: 1px; opacity: 0; pointer-events: none;">
                                <option value="">-- Select ${field.title} --</option>
                                ${ChoicesHTML}
                            </select>
                           <div class="dynamic-error">Please select an item in the ${field.title} list.</div>
                        </div>
                        `;
            break;

          case 'Lookup':
          case 'LookupMulti':
            let LookupHTML = field.lookupItems?.map(c => `<option value="${c.id}">${c.text}</option>`).join('') ?? '';
            htmlFields += `
                        <div class="mb-3 select-item">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <select name="${field.internalName}" id="${field.internalName}" class="form-control" required="" tabindex="-1" aria-hidden="true" style="position: absolute; left: -9999px; width: 1px; height: 1px; opacity: 0; pointer-events: none;">
                                <option value="">-- Select ${field.title} --</option>
                                ${LookupHTML}
                            </select>

                           <div class="dynamic-error">Please select an item in the ${field.title} list.</div>
                        </div>
                        `;
            break;

          case 'DateTime':
            var date, localValueDate, localValueDateAndTime;

            date = new Date();
            const parts = new Intl.DateTimeFormat("en-CA", {
              timeZone: "Asia/Dubai",
              year: "numeric",
              month: "2-digit",
              day: "2-digit",
              hour: "2-digit",
              minute: "2-digit",
              hour12: false
            }).formatToParts(date);

            const getPart = (type: string): string | undefined => parts.find(p => p.type === type)?.value;

            localValueDate =
              `${getPart("year")}-${getPart("month")}-${getPart("day")}`;

            localValueDateAndTime =
              `${getPart("year")}-${getPart("month")}-${getPart("day")}T${getPart("hour")}:${getPart("minute")}`;

            if (field.displayFormat === 0) {
              htmlFields += `                        
                        <div class="mb-3">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <input type="date" name="${field.internalName}" id="${field.internalName}" class="form-control" readonly="" value="${localValueDate}">
                            <div class="dynamic-error">${list === "Announcements" && field.internalName === "Date" ? "Please Enter a Valid " + field.title + " (less than Expiry Date)." : list === "Announcements" && field.internalName === "ExpiryDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : list === "Upcoming Events" && field.internalName === "StartDate" ? "Please Enter a Valid " + field.title + " (less than End Date)." : list === "Upcoming Events" && field.internalName === "EndDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : "Please Enter a Valid " + field.title + "."}</div>
                        </div>
                        `;
            } else {
              htmlFields += `                        
                        <div class="mb-3">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <input type="datetime-local" name="${field.internalName}" id="${field.internalName}" class="form-control" readonly="" value="${localValueDateAndTime}">
                            <div class="dynamic-error">${list === "Announcements" && field.internalName === "Date" ? "Please Enter a Valid " + field.title + " (less than Expiry Date)." : list === "Announcements" && field.internalName === "ExpiryDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : list === "Upcoming Events" && field.internalName === "StartDate" ? "Please Enter a Valid " + field.title + " (less than End Date)." : list === "Upcoming Events" && field.internalName === "EndDate" ? "Please Enter a Valid " + field.title + " (more than Start Date)." : "Please Enter a Valid " + field.title + "."}</div>
                        </div>
                        `;
            }

            break;

          case 'Note':


            const maxlengthoftextcontent = (field.NumberOfLines === 1) ? 156 : (field.NumberOfLines === 2) ? 159 : (field.NumberOfLines === 3) ? 337 : (field.NumberOfLines === 4) ? 825 : 63999;
            htmlFields += `
                        <div class="mb-3">
                        ${(field.isRichText === true) ? `
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            ` : `
                            <label for="${field.internalName}" class="form-label" style="display:flex; justify-content: space-between;">
                                <div>${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</div>
                                <div><span id="maxLengthFor${field.internalName}">0</span> / ${maxlengthoftextcontent} Characters</div>
                            </label>
                            `}
                            
                            <textarea ${field.internalName.toLowerCase().includes("arabic") ? `style="direction: rtl;" placeholder="ادخل نص ..."` : `placeholder="Enter ${field.title}..."`} name="${field.internalName}" id="${field.internalName}" class="form-control" rows="4" ${field.isRichText === true ? "" : `maxlength="${maxlengthoftextcontent}"`}></textarea>
                            <div class="dynamic-error">Please Enter a valid value for ${field.title}.</div>
                        </div>
                        `;
            if (field.isRichText === true) {
              arrRichText.push(field.internalName);
            }
            else {
              arrOfTextInputFields.push(field.internalName);
            }


            break;

          case 'Boolean':
            htmlFields += `
                        <div class="mb-3" style="display: flex;">
                            <input id="${field.internalName}" type="checkbox" style="width: 18px; height: 18px; cursor: pointer; margin-right: 10px;">
                            <label class="contact-label" for="${field.internalName}">${field.title}</label>
                            <div class="dynamic-error">Please check the ${field.title} checkbox.</div>
                        </div>`;
            break;

          case 'Number':
            htmlFields += ` 
                            <div class="mb-3">
                                <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                                <input type="number" name="${field.internalName}" id="${field.internalName}" class="form-control" required="${field.required}" min="0" value="0">
                                <div class="dynamic-error">Please enter a valid number in the ${field.title} field.</div>
                            </div>
                        `;
            break;

          case 'URL':
            htmlFields += ` 
                            <div class="mb-3">
                                <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                                <input type="url" name="${field.internalName}" id="${field.internalName}" class="form-control" required="${field.required}">
                                <div class="dynamic-error">Please enter a valid URL in the ${field.title} field.</div>
                            </div>
                        `;
            break;

          case 'Thumbnail':
            htmlFields += ` 
                        <div class="mb-3 attachement-container" id="${field.internalName}">
                            <label class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <label class="upload-box" id="uploadBox" for="Attachments" data-dynamic-crud-dnd="true">
                                <div class="upload-content">
                                    <div class="upload-icon">
                                        <img src="${this.baseSiteUrl}/Assets/DubaiHealth/images/FileUploadIcon.svg"alt="">
                                    </div>
                                    <p class="upload-text">
                                        <strong>Browse an image</strong>
                                    </p>
                                    <p class="upload-hint">
                                        GIF, JPG, JPEG, BMP, DIB, TIF, TIFF, ICO, PNG, JXR, SVG, WEBP
                                    </p>
                                </div>
                            </label>
                            <div id="fileList" class="file-list">
                                <div class="dynamic-crud-selected-files">
                                    <div style="font-weight: bold; margin-bottom: 8px;">Selected Files:</div>
                                    <div style="opacity: 0.7;" id="selectedImage">No image selected</div>
                                    <div class="cv-current cv-selected" id="cvCurrentWrap-selected" style="display: none;">
  <div class=" subContainer">
    <div class="cv-selected-left d-flex gap-3 align-items-center">
      <div class="cv-icon">
        <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165"
            stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
          <path
            d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z"
            stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
        </svg>
      </div>
      <div class="d-flex flex-column gap-2">
        <div class="cv-filename" id="selectedFileName"></div>
      </div>
    </div>
    <div class="justify-content-end align-items-center d-flex gap-2">
      <a class="cv-tile" id="selectedFileHref" type="button">
        <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z"
            fill="#002F70"></path>
        </svg>
      </a>
      <button type="button" class="cv-selected-clear" aria-label="Remove file" id="cancelFile">
        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path
            d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z"
            stroke="#002F70" stroke-width="1.5"></path>
          <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round"
            stroke-linejoin="round"></path>
        </svg>
      </button>
    </div>
  </div>
</div>
                                </div>
                            </div>
                            <div class="dynamic-filepicker-host" internalname="${field.internalName}"></div>

                            <div class="dynamic-error">Please select an image in ${field.title} field.</div>
                        </div>
                        `;
            this.selectedThumbnail.push({
              fieldInternalName: field.internalName,
              file: null
            });
            break;

          case 'UserMulti':
            htmlFields += `
                        <div class="mb-3 dynamic-user-multi-field">
                            <label for="${field.internalName}" class="form-label">${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</label>
                            <div class="dynamic-user-picker" data-user-multi-picker>
                                <div class="dynamic-user-picker__control form-control">
                                    <div class="dynamic-user-picker__chips ${field.internalName}-Picker-Chips" aria-live="polite"></div>
                                    <input type="text" id="${field.internalName}" class="dynamic-user-picker__input" placeholder="Enter a name or email address" autocomplete="off" role="combobox" aria-autocomplete="list" aria-expanded="false">
                                </div>
                                <div class="dynamic-user-picker__dropdown" role="listbox" hidden>
                                    <div class="dynamic-user-picker__results"></div>
                                    <button type="button" class="dynamic-user-picker__directory">Search Directory</button>
                                </div>
                                <input type="hidden" id="${field.internalName}" name="${field.internalName}" value="">
                            </div>
                            <div class="dynamic-error">Please select a user for ${field.title}.</div>
                        </div>
                        `;
            break;

          default:
            htmlFields += ` 
                            <div class="mb-3">
                                <label for="${field.internalName}" class="form-label" style="display:flex; justify-content: space-between;">
                                    <div>${field.title} ${field.required ? '<span style="color: red;">*</span>' : ''}</div>
                                    <div><span id="maxLengthFor${field.internalName}">0</span> / ${field.maxLength} Characters</div>
                                </label>
                                <input type="text" ${field.internalName.toLowerCase().includes("arabic") ? `style="direction: rtl;"` : ``} name="${field.internalName}" id="${field.internalName}" class="form-control" required="${field.required}" ${field.maxLength ? `maxlength="${field.maxLength}"` : ""}>
                                <div class="dynamic-error">Please enter a valid value in ${field.title} field.</div>
                            </div>
                        `;
            arrOfTextInputFields.push(field.internalName);
            break;
        }
      });
    }

    var selectedListItemfromDashboardLists = this.dashboardLists?.find(item => item.ListTitle === list && item.RelatedSiteId === this.dashboardSites?.find(i => i.SiteNameCode === (itemSource === "/" ? "Unified" : "IT"))?.Id);

    // Create modal container
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-modal-container';
    modalContainer.setAttribute("data-dahc-numeric-wired", "true");
    modalContainer.setAttribute("data-dahc-letters-wired", "true");




    modalContainer.innerHTML = `
  <div class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-main-modal"
  style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
  data-modal-action="backdrop"></div>
<div class="modal fade show dynamiccrud-modal dynamiccrud-main-modal" id="dynamicCrudModal"
  style="display: block; position: fixed; top: 0; left: 0; width: 100%; height: 100%; z-index: 1050; overflow: auto;"
  tabindex="-1" role="dialog" aria-modal="true">
  <div class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
    style="max-width: 100% !important; margin: 0;min-height: 100% !important;" data-modal-action="dialog">
    <div class="modal-content dynamiccrud-modal__content"
      style="background: #fff; border-radius: 8px; border: none; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1); position: relative;height: stretch;">

      <div id="Popup-Successfully-Creation" class="Popup-Successfully" >
        <div class="p-5 popup-scroll-inner">
          <div class="dialog-container">
            <div class="d-flex w-100 justify-content-end px-3 pt-3">
              <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
            </div>

            <div class="dialog-content">
              <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                <g opacity="0.3">
                  <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <g opacity="0.1">
                  <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <path d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z" stroke="#32AFFC" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
              </svg>

              <div id="dialogTitle" class="my-2 success-title">Item created successfully</div>
              <p id="dialogMessage" class="success-subtitle"></p>

              <button type="button" class="btn-done actionBTNSuccess">Done</button>
            </div>
          </div>
        </div>

      </div>



      <div class="scDeleteModalOverlay" aria-modal="true" role="dialog" id="ErrorPopup">
          <div class="scDeleteModal">
              <div style="width: 100%; display: flex; justify-content: flex-end;">
                  <button type="button" class="btn-close" id="CloseBTNFaildPopup"
                      style="background: none; border-width: medium; border-style: none; border-color: currentcolor; border-image: initial; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0px; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">×</button>
              </div>
              <div class="scDeleteModalIcon">
                  <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <g opacity="0.3">
                          <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#ff0d00"
                              stroke-width="2">
                          </rect>
                      </g>
                      <g opacity="0.1">
                          <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#fd0d00" stroke-width="2">
                          </rect>
                      </g>
                      <path
                          d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
                          fill="#fc0d00">
                      </path>
                      <path
                          d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
                          stroke="#f70c00" stroke-width="1.5"></path>
                  </svg>
              </div>
              <div class="scDeleteModalMessage">
                  <span class="scDeleteConfirmTitle">Error!</span>
                  <br>
                  <span class="scDeleteConfirmDescription">Error message goes here</span>
              </div>
              <div class="scDeleteModalButtons">
                  <button type="button" class="scDeleteModalCancelBtn">OK</button>
              </div>
          </div>
      </div>





      


      <div class="modal-header dynamiccrud-modal__header" id="headerOfForm" style="display: flex;
            justify-content: space-between;border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
        <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Add ${itemSource !== "/" ?
        itemSource.replace("/", "") === "IT" ? "Digital & AI" : itemSource.replace("/", "") : ""} ${selectedListItemfromDashboardLists ? selectedListItemfromDashboardLists.DisplayingNameOnDashboard : list}</h5>

        <div style="display: flex; gap: 15px;">
          <a type="button" class="PreviewBTNClass" id="MinimizeAndMaximizeBTN" popupDisplayStatus="Maximize">
            <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MinimizeIcon2.svg" />
          </a>

          <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
            style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
            ×
          </button>
        </div>

      </div>

      <div class="modal-body dynamiccrud-modal__body"
        style="position: relative; padding: 1.5rem; max-height: 100%; overflow-y: auto;">
        <button type="button" id="scrollToTopBtn" class="btn-close" style="display: none;background: none;border: none;font-size: 1.5rem;font-weight: bold;cursor: pointer;padding: 0;width: 30px;height: 30px;line-height: 1;opacity: 0.5;position: fixed;right: 30px;bottom: 65px;z-index: 1000000000000;">
          <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/upArrow.svg" style="margin-bottom: 5px;" />
        </button>

        <div id="dynamic-crud-modal-body" style="position: relative; z-index: 1; visibility: visible;">
          <div class="dynamic-form-container">
            <!-- Form fields will be dynamically inserted here -->
            ${htmlFields}
          </div>
        </div>
      </div>

      <div class="modal-footer dynamiccrud-modal__footer"
        style="border-top: 1px solid #dee2e6; padding: 1rem 1.5rem; display: flex; justify-content: flex-end; gap: 0.5rem;">
        <button type="button"
          class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
          data-modal-action="close">
          Cancel
        </button>
        <button type="button"
          class="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit btn-danger btn-outline-primary"
          id="dynamic-crud-modal-submit" title="Save" aria-label="Form contains errors">
          <span class="btn-text">Save</span>
        </button>
      </div>
    </div>
  </div>
</div>
    `;

    document.body.appendChild(modalContainer);
    this.deleteModalContainer = modalContainer;
    await this.initializeUserMultiPickers(modalContainer, itemSource);

    const backdropEl = modalContainer.querySelectorAll('[data-modal-action="close"]');
    const confirmButton = modalContainer.querySelector('#dynamic-crud-modal-submit') as HTMLButtonElement | null;


    const scrollToTopBtn = modalContainer.querySelector('#scrollToTopBtn') as HTMLButtonElement | null;
    if (scrollToTopBtn) {
      scrollToTopBtn.addEventListener('click', () => {
        (modalContainer.querySelector('#headerOfForm') as HTMLElement).scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
      });
    }

    const dynamicCrudModal = modalContainer.querySelector('#dynamicCrudModal') as HTMLElement | null;
    if (dynamicCrudModal) {
      dynamicCrudModal.addEventListener('scroll', () => {
        if (dynamicCrudModal.scrollTop > 100) {
          scrollToTopBtn!.style.display = "block";
        }
        else {
          scrollToTopBtn!.style.display = "none";
        }
      });
    }



    if (backdropEl.length > 0) {
      backdropEl.forEach(el => {
        {
          el.addEventListener('click', (e) => {
            e.preventDefault();
            e.stopImmediatePropagation();
            this.closeModal();
          });
        }
      });
    }

    this.convertSelectsToStaffIdeasDropdowns(modalContainer);
    this.initializeDateCalendars(modalContainer);
    if (arrRichText.length > 0) {
      await this.initializeRichText(modalContainer, arrRichText);
    }


    if (confirmButton) {
      confirmButton.addEventListener('click', async (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();

        const validationRule = this.getListValidationRule(list ?? "", itemSource);
        var isValid = this.checkValidation(
          selectedListFields,
          list ?? "",
          validationRule?.ValidationFormula,
          validationRule?.ValidationMessage,
          modalContainer
        );
        if (isValid) {
          var isCreated = await this.createNewItem(selectedListFields, itemSource);
          if (isCreated) {

            const popupSuccess = modalContainer.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
            if (popupSuccess) {
              popupSuccess.style.display = "flex";
              const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
              actionBTNSuccess.forEach(btnSuccess => {
                btnSuccess.addEventListener('click', () => {
                  popupSuccess.style.display = "none";
                  this.closeModal();
                  this.setState({
                    loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
                    c2: 0,
                    c3: 0,
                    c4: 0
                  }, () => {
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                  });
                  // window.location.reload();
                });
              });
            }


            const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
            if (modalheader) {
              modalheader.style.display = "none";
            }

            const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
            if (modalbody) {
              modalbody.style.display = "none";
            }

            const modalactions = modalContainer.querySelector('.dynamiccrud-modal__footer') as HTMLElement | null;
            if (modalactions) {
              modalactions.style.display = "none";
            }

            // Swal.fire({
            //   title: 'Success!',
            //   text: 'Item created successfully',
            //   icon: 'success',
            //   confirmButtonText: 'OK'
            // }).then(() => {
            //   this.closeModal();
            //   window.location.reload();
            // });
          }
          else {
            const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
            if (errorPopup) {
              const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
              if (errorDescription) {
                errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
              }
              errorPopup.style.display = "flex";

              const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
              const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

              [cancelBtn, closeBtn].forEach(btn => {
                btn?.addEventListener('click', () => {
                  errorPopup.style.display = "none";
                });
              });
            }


            // Swal.fire({
            //   title: 'Error!',
            //   text: `Please fix the errors above ${this.errorCreateAndEdit}`,
            //   icon: 'error',
            //   confirmButtonText: 'OK'
            // });
          }
        }
        // await this.updateStatusOfRecord(itemId, itemType, "Approved");
        // this.closeModal();
        // if (this.state.onDeleteConfirmed) {
        //     try {
        //         await this.state.onDeleteConfirmed(itemId);
        //         this.closeModal();
        //     } catch (err: any) {
        //         console.error('[DynamicModalService] Error in delete callback:', err);
        //         // Removed alert - use console logging instead
        //     }
        // } else {
        //     this.closeModal();
        // }
      });
    }


    selectedListFields?.listFields.forEach(field => {
      var selectedInput = modalContainer.querySelector(`#${field.internalName}`) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null;
      if (selectedInput) {
        selectedInput.addEventListener('change', () => {
          this.checkValidationOnChange(field, selectedInput, list ?? "");
        }
        );
      }
    });


    const filePickerHost = modalContainer.querySelectorAll('.dynamic-filepicker-host') as NodeListOf<HTMLElement> | null;
    if (filePickerHost) {
      filePickerHost.forEach(host => {
        const initializeFilePicker = (): void => {
          ReactDOM.render(
            <FilePicker
              context={this.props.context}
              buttonLabel="Select Image"
              accepts={[".gif", ".jpg", ".jpeg", ".bmp", ".dib", ".tif", ".tiff", ".ico", ".png", ".jxr", ".svg", ".webp"]}
              hideStockImages
              hideWebSearchTab
              hideOneDriveTab
              hideLinkUploadTab
              // hideLocalUploadTab
              hideLocalMultipleUploadTab
              hideOrganisationalAssetTab
              hideRecentTab
              onSave={async (files) => {

                let file = files[0];
                const selectedImage = host.parentElement?.querySelector("#selectedImage") as HTMLElement | null;
                var selectedFieldInternalName = host.getAttribute('internalname') ?? '';

                if (!file) {
                  if (selectedImage) {
                    selectedImage.textContent = "No image selected";

                    selectedImage.style.display = "block";

                    const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                    selectedFileNameField.innerHTML = "";

                    const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                    selectedFileHrefField.href = "";

                    const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                    selectedMainContainer.style.display = "none";
                  }
                  this.selectedThumbnail.forEach(element => {
                    if (element.fieldInternalName === selectedFieldInternalName) {
                      element.file = null;
                    }
                  });
                  return;
                }
                else {
                  if (file.fileAbsoluteUrl === null && file.previewDataUrl) {

                    const dataUrl = file.previewDataUrl;

                    // split metadata and base64
                    const arr = dataUrl?.split(',');
                    const mime = arr[0].match(/:(.*?);/)![1]; // "image/jpeg"
                    const base64 = arr[1];

                    // convert to blob
                    const blob = this.base64ToBlob(base64, mime);

                    const uploadFile = async () => {
                      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/getfolderbyserverrelativeurl('${this.props.context.pageContext.web.serverRelativeUrl}/ImageLibrary/${list}')/files/add(url='${file.fileName}',overwrite=true)`;

                      const response = await this.props.context.spHttpClient.post(
                        url,
                        SPHttpClient.configurations.v1,
                        {
                          headers: {
                            'Accept': 'application/json;odata=nometadata'
                          },
                          body: blob
                        }
                      );

                      return await response.json();

                    };

                    const finalResultUpload = await uploadFile();
                    if (finalResultUpload) {

                      this.selectedThumbnail.forEach(element => {
                        if (element.fieldInternalName === selectedFieldInternalName) {
                          element.file = {
                            type: 'thumbnail',
                            fileName: finalResultUpload.Name,
                            serverUrl: window.location.origin,
                            serverRelativeUrl: finalResultUpload.ServerRelativeUrl
                          };
                        }
                      });

                      if (selectedImage) {
                        selectedImage.style.display = "none";

                        const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                        selectedFileNameField.innerHTML = finalResultUpload.Name;

                        const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                        // selectedFileHrefField.href = file.fileAbsoluteUrl;
                        const eventOpen = () => {

                          window.open(finalResultUpload.ServerRelativeUrl, '_blank');
                        };
                        selectedFileHrefField.removeEventListener('click', eventOpen);
                        selectedFileHrefField.addEventListener('click', eventOpen);

                        const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                        selectedMainContainer.style.display = "block";

                        const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                        selectedCancelBTN.addEventListener("click", () => {
                          this.selectedThumbnail.forEach(element => {
                            if (element.fieldInternalName === selectedFieldInternalName) {
                              element.file = null;
                            }
                          });
                          selectedMainContainer.style.display = "none";
                          selectedImage.style.display = "block";
                          selectedFileHrefField.removeEventListener('click', eventOpen);
                        });

                      }

                    }

                    // this.selectedThumbnail.forEach(element => {
                    //   if (element.fieldInternalName === selectedFieldInternalName) {
                    //     element.file = {
                    //       type: 'thumbnail',
                    //       fileName: file.fileName,
                    //       serverUrl: window.location.origin,
                    //       serverRelativeUrl: file.fileAbsoluteUrl
                    //     };
                    //   }
                    // });


                    // if (selectedImage) {
                    //   selectedImage.style.display = "none";

                    //   const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                    //   selectedFileNameField.innerHTML = file.fileName;

                    //   const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                    //   // selectedFileHrefField.href = file.fileAbsoluteUrl;
                    //   selectedFileHrefField.addEventListener('click', () => {
                    //     window.open(file.fileAbsoluteUrl, '_blank');
                    //   })

                    //   const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                    //   selectedMainContainer.style.display = "block";

                    //   const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                    //   selectedCancelBTN.addEventListener("click", () => {
                    //     this.selectedThumbnail.forEach(element => {
                    //       if (element.fieldInternalName === selectedFieldInternalName) {
                    //         element.file = null;
                    //       }
                    //     });
                    //     selectedMainContainer.style.display = "none";
                    //     selectedImage.style.display = "block";
                    //   });

                    // }

                  }
                  else {
                    this.selectedThumbnail.forEach(element => {
                      if (element.fieldInternalName === selectedFieldInternalName) {
                        element.file = {
                          type: 'thumbnail',
                          fileName: file.fileName,
                          serverUrl: window.location.origin,
                          serverRelativeUrl: file.fileAbsoluteUrl
                        };
                      }
                    });


                    if (selectedImage) {
                      selectedImage.style.display = "none";

                      const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                      selectedFileNameField.innerHTML = file.fileName;

                      const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                      // selectedFileHrefField.href = file.fileAbsoluteUrl;
                      const eventOpen = () => {

                        window.open(file.fileAbsoluteUrl, '_blank');
                      };
                      selectedFileHrefField.removeEventListener('click', eventOpen);
                      selectedFileHrefField.addEventListener('click', eventOpen)

                      const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                      selectedMainContainer.style.display = "block";

                      const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                      selectedCancelBTN.addEventListener("click", () => {
                        this.selectedThumbnail.forEach(element => {
                          if (element.fieldInternalName === selectedFieldInternalName) {
                            element.file = null;
                          }
                        });
                        selectedMainContainer.style.display = "none";
                        selectedImage.style.display = "block";
                        selectedFileHrefField.removeEventListener('click', eventOpen);
                      });

                    }
                  }
                }


                // this.selectedThumbnail.forEach(element => {
                //   if (element.fieldInternalName === selectedFieldInternalName) {
                //     element.file = {
                //       type: 'thumbnail',
                //       fileName: file.fileName,
                //       serverUrl: window.location.origin,
                //       serverRelativeUrl: file.fileAbsoluteUrl
                //     };
                //   }
                // });


                // if (selectedImage) {
                //   selectedImage.style.display = "none";

                //   const selectedFileNameField = host.parentElement?.querySelector("#selectedFileName") as HTMLElement;
                //   selectedFileNameField.innerHTML = file.fileName;

                //   const selectedFileHrefField = host.parentElement?.querySelector("#selectedFileHref") as HTMLAnchorElement;
                //   // selectedFileHrefField.href = file.fileAbsoluteUrl;
                //   selectedFileHrefField.addEventListener('click', () => {
                //     window.open(file.fileAbsoluteUrl, '_blank');
                //   })

                //   const selectedMainContainer = host.parentElement?.querySelector("#cvCurrentWrap-selected") as HTMLElement;
                //   selectedMainContainer.style.display = "block";

                //   const selectedCancelBTN = host.parentElement?.querySelector("#cancelFile") as HTMLElement;
                //   selectedCancelBTN.addEventListener("click", () => {
                //     this.selectedThumbnail.forEach(element => {
                //       if (element.fieldInternalName === selectedFieldInternalName) {
                //         element.file = null;
                //       }
                //     });
                //     selectedMainContainer.style.display = "none";
                //     selectedImage.style.display = "block";
                //   });

                // }

              }}
            />,
            host
          );

          const selectedbuttonofFilePicker = host.querySelectorAll('.pnp__file-picker__button') as NodeListOf<HTMLElement>;
          if (selectedbuttonofFilePicker.length > 0) {
            selectedbuttonofFilePicker.forEach(btns => {
              btns.addEventListener('click', () => {

                const intervalId = setInterval(() => {
                  var selectedFolders = document.querySelectorAll('.filePickerFolderCardTile_e94588a3');

                  if (selectedFolders.length > 0) {
                    clearInterval(intervalId);

                    const imageLibraryFolder = Array.from(selectedFolders).find(card => {
                      const titleEl = card.querySelector(
                        '.filePickerFolderCardTitle_e94588a3'
                      ) as HTMLElement | null;

                      return titleEl?.textContent?.trim() === 'Content Image Library';
                    });

                    if (imageLibraryFolder) {
                      (imageLibraryFolder as HTMLElement).click();

                      const tt = setInterval(() => {
                        const getAllSubFolders = document.querySelectorAll(".link_81856115") as NodeListOf<HTMLElement>;

                        if (getAllSubFolders.length > 0)
                          clearInterval(tt);
                        getAllSubFolders.forEach(folder => {
                          if (folder.textContent?.includes(list ?? "")) {
                            folder.click();
                            let times = 20;
                            var intervalemptyFolderAndImage = setInterval(() => {
                              const emptyFolderImage_f1a66f2f = document.querySelector('.emptyFolderImage_f1a66f2f') as HTMLElement | null;
                              if (emptyFolderImage_f1a66f2f) {
                                clearInterval(intervalemptyFolderAndImage);
                                emptyFolderImage_f1a66f2f.style.height = "auto";
                                const emptyFolderImageTag_f1a66f2f = document.querySelector('.emptyFolderImageTag_f1a66f2f') as HTMLImageElement | null;
                                if (emptyFolderImageTag_f1a66f2f) {
                                  emptyFolderImageTag_f1a66f2f.src = `../../Assets/DubaiHealth/images/Information.svg`;
                                  emptyFolderImageTag_f1a66f2f.style.height = "auto";
                                }
                              }
                              else {
                                times--;
                                if (times === 0) {
                                  clearInterval(intervalemptyFolderAndImage);
                                }
                              }
                            }, 20);

                            const tt2 = setInterval(() => {
                              var selectedAllBreadcrumbBTNs = document.querySelectorAll('button.ms-Breadcrumb-itemLink') as NodeListOf<HTMLElement>;
                              if (selectedAllBreadcrumbBTNs.length > 0) {
                                clearInterval(tt2);
                                selectedAllBreadcrumbBTNs.forEach(btn => {
                                  btn.style.pointerEvents = 'none';
                                  btn.style.cursor = 'default';
                                  btn.setAttribute('aria-disabled', 'true');
                                })
                              }

                            })

                          }
                        });
                      }, 0);




                    } else {
                      console.log('Content Image Library folder not found');
                    }

                  }

                }, 100);




                const mainInterval = setInterval(() => {
                  const selectedOpenSiteFilePickerBTN = document.querySelector('[href="#globe"]') as HTMLAnchorElement | null;

                  if (selectedOpenSiteFilePickerBTN) {
                    clearInterval(mainInterval);
                    selectedOpenSiteFilePickerBTN.addEventListener('click', (e) => {

                      const intervalId2 = setInterval(() => {
                        var selectedFolders = document.querySelectorAll('.filePickerFolderCardTile_e94588a3');

                        if (selectedFolders.length > 0) {
                          clearInterval(intervalId2);

                          const imageLibraryFolder = Array.from(selectedFolders).find(card => {
                            const titleEl = card.querySelector(
                              '.filePickerFolderCardTitle_e94588a3'
                            ) as HTMLElement | null;

                            return titleEl?.textContent?.trim() === 'Content Image Library';
                          });

                          if (imageLibraryFolder) {
                            (imageLibraryFolder as HTMLElement).click();

                            const tt = setInterval(() => {
                              const getAllSubFolders = document.querySelectorAll(".link_81856115") as NodeListOf<HTMLElement>;

                              if (getAllSubFolders.length > 0)
                                clearInterval(tt);
                              getAllSubFolders.forEach(folder => {
                                if (folder.textContent?.includes(list ?? "")) {
                                  folder.click();
                                  const tt2 = setInterval(() => {
                                    var selectedAllBreadcrumbBTNs = document.querySelectorAll('button.ms-Breadcrumb-itemLink') as NodeListOf<HTMLElement>;
                                    if (selectedAllBreadcrumbBTNs.length > 0) {
                                      clearInterval(tt2);
                                      selectedAllBreadcrumbBTNs.forEach(btn => {
                                        btn.style.pointerEvents = 'none';
                                        btn.style.cursor = 'default';
                                        btn.setAttribute('aria-disabled', 'true');
                                      })
                                    }

                                  })

                                }
                              });
                            }, 0);




                          } else {
                            console.log('Content Image Library folder not found');
                          }

                        }

                      }, 100);
                    });
                  }

                }, 50);



                const filesPreviewBTN = setInterval(() => {
                  const selectedBTN = document.querySelector('[title="Open the view options menu"]') as HTMLButtonElement | null;
                  // console.log(selectedBTN);
                  if (selectedBTN) {
                    selectedBTN.click();
                    const selectedTitlesView = document.querySelector('[title="View items with tile previews"].ms-ContextualMenu-link') as HTMLButtonElement | null;
                    if (selectedTitlesView) {
                      selectedTitlesView.click();
                      clearInterval(filesPreviewBTN);
                    }
                  }

                }, 50);

              })
            });

          }

          const selectedOpenFileBTN = host.parentElement?.querySelectorAll('.upload-box') as NodeListOf<HTMLElement> | null;
          if (selectedOpenFileBTN) {
            selectedOpenFileBTN.forEach(btn => {
              btn.addEventListener('click', (e) => {
                e.preventDefault();
                e.stopImmediatePropagation();
                const filePickerButton = host.querySelector('.pnp__file-picker__button') as HTMLElement | null;
                if (filePickerButton) {
                  filePickerButton.click();
                }
              });
            });


          }
        };

        const uploadButtons = host.parentElement?.querySelectorAll('.upload-box') as NodeListOf<HTMLElement> | null;
        let isPickerInitialized = false;
        const handlePickerRequest = (event: MouseEvent): void => {
          event.preventDefault();
          event.stopImmediatePropagation();
          if (!isPickerInitialized) {
            uploadButtons?.forEach(button => button.removeEventListener('click', handlePickerRequest));
            initializeFilePicker();
            isPickerInitialized = true;
          }
          host.querySelector<HTMLElement>('.pnp__file-picker__button')?.click();

          var times2 = 20;
          var intervalCheckRegardingGlobalButton = setInterval(() => {
            const selectedOpenSiteFilePickerBTN = document.querySelector('[href="#globe"]') as HTMLAnchorElement | null;
            if (selectedOpenSiteFilePickerBTN) {
              clearInterval(intervalCheckRegardingGlobalButton);
              selectedOpenSiteFilePickerBTN.addEventListener('click', (e) => {

                let times = 20;
                var intervalemptyFolderAndImage = setInterval(() => {
                  const emptyFolderImage_f1a66f2f = document.querySelector('.emptyFolderImage_f1a66f2f') as HTMLElement | null;
                  if (emptyFolderImage_f1a66f2f) {
                    clearInterval(intervalemptyFolderAndImage);
                    emptyFolderImage_f1a66f2f.style.height = "auto";
                    const emptyFolderImageTag_f1a66f2f = document.querySelector('.emptyFolderImageTag_f1a66f2f') as HTMLImageElement | null;
                    if (emptyFolderImageTag_f1a66f2f) {
                      emptyFolderImageTag_f1a66f2f.src = `../../Assets/DubaiHealth/images/Information.svg`;
                      emptyFolderImageTag_f1a66f2f.style.height = "auto";
                    }
                  }
                  else {
                    times--;
                    if (times === 0) {
                      clearInterval(intervalemptyFolderAndImage);
                    }
                  }
                }, 20);
              });
            }
            else {
              times2--;
              if (times2 === 0) {
                clearInterval(intervalCheckRegardingGlobalButton);
              }
            }
          }, 20);

        };
        uploadButtons?.forEach(button => button.addEventListener('click', handlePickerRequest));

      });

    }


    if (arrOfTextInputFields.length > 0) {
      arrOfTextInputFields.forEach(input => {
        const selectedinput = document.getElementById(`${input}`);
        selectedinput?.addEventListener('input', (e: Event) => {
          const eT = e.target as HTMLInputElement | HTMLTextAreaElement;
          const selectedSpan = document.getElementById(`maxLengthFor${input}`);
          if (selectedSpan) {
            selectedSpan.innerHTML = String(eT.value.length === 0 ? 0 : eT.value.length);
          }
        })
      })
    }


    const MinimizeAndMaximizeBTN = modalContainer.querySelector("#MinimizeAndMaximizeBTN") as HTMLAnchorElement | null;
    if (MinimizeAndMaximizeBTN) {
      MinimizeAndMaximizeBTN.addEventListener('click', () => {
        if (MinimizeAndMaximizeBTN.getAttribute("popupDisplayStatus") === "Maximize") {
          MinimizeAndMaximizeBTN?.setAttribute("popupDisplayStatus", "Minimize");
          (MinimizeAndMaximizeBTN.children[0] as HTMLImageElement).src = `${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MaximizeIcon3.svg`;
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.maxHeight = " 65vh";
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.minHeight = "420px";
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.overflowY = "auto";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.overflow = "hidden";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.height = "auto";

          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.margin = "1.75rem auto";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.setProperty("max-width", "65%", "important");
          // (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.maxWidth = "65% !important";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.minHeight = "calc(100% - var(--bs-modal-margin) * 2)";


          if (dynamicCrudModal) {
            dynamicCrudModal.removeEventListener('scroll', () => { });
          }
          scrollToTopBtn!.style.display = "none";
        }
        else {
          MinimizeAndMaximizeBTN?.setAttribute("popupDisplayStatus", "Maximize");
          (MinimizeAndMaximizeBTN.children[0] as HTMLImageElement).src = `${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/MinimizeIcon2.svg`;
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.maxHeight = " 100%";
          (modalContainer.querySelector(".modal-body") as HTMLElement).style.minHeight = "auto";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.overflow = "auto";
          (modalContainer.querySelector(".modal-content") as HTMLElement).style.height = "stretch";

          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.margin = "0";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.setProperty("max-width", "100%", "important");
          // (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.maxWidth = "100% !important";
          (modalContainer.querySelector(".modal-dialog") as HTMLElement).style.minHeight = "100%";


          if (dynamicCrudModal) {
            dynamicCrudModal.addEventListener('scroll', () => {
              if (dynamicCrudModal.scrollTop > 100) {
                scrollToTopBtn!.style.display = "block";
              }
              else {
                scrollToTopBtn!.style.display = "none";
              }
            });
          }
        }
      })
    }


    this.initialUrl = window.location.href;
    // window.addEventListener('hashchange', this.closeModal);
    this.urlCheckInterval = setInterval(() => {
      if (window.location.href !== this.initialUrl && window.location.href.indexOf("#upload") < 0 && window.location.href.indexOf("#globe") < 0) {
        this.closeModal();
      }
    }, 0);
  }

  private openSurveyCreation(): void {
    const surveyProps: ISurveyCreationProps = {
      showOnHomepage: false,
      surveyName: '',
      surveyDescription: '',
      quickLaunchEnabled: true,
      isDarkTheme: this.props.isDarkTheme,
      environmentMessage: this.props.environmentMessage,
      hasTeamsContext: this.props.hasTeamsContext,
      userDisplayName: this.props.userDisplayName,
      spHttpClient: this.props.context.spHttpClient,
      pageContext: this.props.context.pageContext,
      surveyPoints: 1,
      surveyShownOnHomepage: false,
      isExternal: false,
      surveyOrder: 0,
      externalLink: '',
      customSurveyPageLink: this.props.customSurveyPageLink || '',
      arabicSurveyTitle: '',
      surveyExpiryDate: '',
      context: this.props.context,
      onSaveSuccess: this.refreshStatisticsAfterSurveySave
    };
    this.openSurveyFormModal(surveyProps);
  }

  private refreshStatisticsAfterSurveySave = (): void => {
    this.closeModal();
    this.setState({
      loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
      c2: 0,
      c3: 0,
      c4: 0
    }, () => {
      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
    });
  };

  private async openSurveyApprovalModal(itemId: string, itemType: string | null, itemSource: string, preview?: boolean): Promise<void> {
    try {
      const surveyService = new SurveyService(this.props.context.pageContext, this.props.context.spHttpClient);
      const survey = await surveyService.getSurveyForEdit(itemId, itemSource);
      const surveyProps: ISurveyCreationProps = {
        showOnHomepage: survey.visibility,
        surveyName: survey.surveyName,
        surveyDescription: survey.surveyDescription,
        quickLaunchEnabled: true,
        isDarkTheme: this.props.isDarkTheme,
        environmentMessage: this.props.environmentMessage,
        hasTeamsContext: this.props.hasTeamsContext,
        userDisplayName: this.props.userDisplayName,
        spHttpClient: this.props.context.spHttpClient,
        pageContext: this.props.context.pageContext,
        surveyPoints: survey.surveyPoints,
        surveyShownOnHomepage: survey.visibility,
        isExternal: survey.isExternal,
        surveyOrder: survey.surveyOrder,
        externalLink: survey.externalLink,
        customSurveyPageLink: this.props.customSurveyPageLink || '',
        arabicSurveyTitle: survey.arabicSurveyTitle,
        surveyExpiryDate: survey.surveyExpiryDate,
        context: this.props.context,
        isEditMode: true,
        isReadOnly: true,
        latestSurveyItemId: itemId,
        surveyListId: survey.surveyListId,
        surveyQuestions: survey.surveyQuestions,
        itemSource,
        surveyDisplayLink: survey.surveyDisplayLink
      };
      this.openSurveyFormModal(surveyProps, { itemId, itemType, itemSource }, preview);
    } catch (error) {
      const message = `Could not load the survey for approval: ${error instanceof Error ? error.message : String(error)}`;
      console.error(message, error);
      window.alert(message);
    }
  }

  private openSurveyFormModal(
    surveyProps: ISurveyCreationProps,
    approval?: { itemId: string; itemType: string | null; itemSource: string },
    preview?: boolean
  ): void {
    this.closeModal();

    //<button type="button" class="btn-close" data-modal-action="close" aria-label="Close"></button>
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-modal-container';
    modalContainer.innerHTML = `
      <div class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-main-modal"
        style="position: fixed; inset: 0; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
        data-modal-action="backdrop"></div>
      <div class="modal fade show dynamiccrud-modal dynamiccrud-main-modal" id="dynamicCrudModal"
        style="display: block; position: fixed; inset: 0; z-index: 1050; overflow: auto; width: 100%;
    height: 100%;"
        tabindex="-1" role="dialog" aria-modal="true" aria-labelledby="survey-creation-modal-title">
        <div class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
          style="    max-width: 100% !important;
    margin: 0;
    min-height: 100% !important;">
          <div class="modal-content dynamiccrud-modal__content"
            style="background: #fff; border-radius: 8px; border: none; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);position: relative;
    height: stretch;">
            <div class="modal-header dynamiccrud-modal__header">
              <h2 class="modal-title" id="survey-creation-modal-title">${surveyProps.isReadOnly ? 'Review Survey' : surveyProps.isEditMode ? 'Edit Survey' : 'Create Survey'}</h2>
              <button type="button" class="btn-close" data-modal-action="close" aria-label="Close" style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
            ×
          </button>
            </div>
            <div class="modal-body dynamiccrud-modal__body" >
              <div id="survey-creation-modal-content" style="height: 100%;"></div>
              ${approval && !preview ? '<div class="survey-approval-message" role="alert" style="display: none; color: #a80000; padding: 0 1.5rem;"></div>' : ''}
            </div>
            ${approval && !preview ? `
              <div class="dynamiccrud-modal__actions" style="display: flex; gap: 12px; justify-content: center; margin: 1.5rem;">
                <button type="button" id="dynamic-crud-Approve-btn" class="btn btn-danger dynamiccrud-btn dynamiccrud-btn--delete dynamiccrud-modal__btn dynamiccrud-modal__btn--delete"
                  style="min-width: 120px; padding: 10px 16px; border-radius: 8px; font-weight: 600; background-color: #218838; border-color: #218838; font-size: 15px;">Approve</button>
                <button type="button" id="dynamic-crud-Reject-btn" class="btn btn-danger dynamiccrud-btn dynamiccrud-btn--delete dynamiccrud-modal__btn dynamiccrud-modal__btn--delete"
                  style="min-width: 120px; padding: 10px 16px; border-radius: 8px; font-weight: 600; background-color: #BB0012; border-color: #BB0012; font-size: 15px;">Reject</button>
                <button type="button" class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
                  data-modal-action="close">Cancel</button>
              </div>` : preview === true ? `
              <div class="dynamiccrud-modal__actions" style="display: flex; gap: 12px; justify-content: center; margin: 1.5rem;">
                <button type="button" class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
                  data-modal-action="close">Cancel</button>
              </div>`: ``}
          </div>
        </div>
      </div>`;

    document.body.appendChild(modalContainer);
    this.modalContainer = modalContainer;
    this.surveyCreationMount = modalContainer.querySelector<HTMLElement>('#survey-creation-modal-content');

    const closeButtons = modalContainer.querySelectorAll('[data-modal-action="close"], [data-modal-action="backdrop"]');
    closeButtons.forEach((element) => {
      element.addEventListener('click', (event: Event) => {
        if (element.hasAttribute('data-modal-action') && element.getAttribute('data-modal-action') === 'backdrop' &&
          event.target !== element) {
          return;
        }
        event.preventDefault();
        this.closeModal();
      });
    });

    if (!this.surveyCreationMount) {
      this.closeModal();
      throw new Error('Could not create the survey form mount point.');
    }

    ReactDOM.render(<SurveyCreation {...surveyProps} />, this.surveyCreationMount);

    if (approval && !preview) {
      const approveButton = modalContainer.querySelector<HTMLButtonElement>('#dynamic-crud-Approve-btn');
      const rejectButton = modalContainer.querySelector<HTMLButtonElement>('#dynamic-crud-Reject-btn');
      const actionButtons = [approveButton, rejectButton].filter((button): button is HTMLButtonElement => Boolean(button));
      const processApproval = async (status: 'Approved' | 'Rejected'): Promise<void> => {
        actionButtons.forEach((button) => { button.disabled = true; });
        const updated = await this.updateStatusOfRecord(approval.itemId, approval.itemType || 'Latest Survey', approval.itemSource, status);
        if (!updated) {
          const errorPopup = modalContainer.querySelector<HTMLElement>('#ErrorPopup');
          const errorDescription = errorPopup?.querySelector<HTMLElement>('.scDeleteConfirmDescription');
          if (errorDescription) {
            errorDescription.textContent = `The survey could not be ${status.toLowerCase()}. Please try again.`;
          }
          if (errorPopup) {
            errorPopup.style.display = 'flex';
            const closeButtons = errorPopup.querySelectorAll<HTMLElement>('.scDeleteModalCancelBtn, #CloseBTNFaildPopup');
            closeButtons.forEach((button) => {
              button.addEventListener('click', () => { errorPopup.style.display = 'none'; }, { once: true });
            });
          }
          actionButtons.forEach((button) => { button.disabled = false; });
          return;
        }

        const popupId = status === 'Approved' ? '#Popup-Successfully-Creation' : '#RejectPopup';
        const successPopup = modalContainer.querySelector<HTMLElement>(popupId);
        const title = successPopup?.querySelector<HTMLElement>('#dialogTitle');
        if (title) {
          title.textContent = status === 'Approved' ? 'Item is Approved successfully' : 'Item is Rejected';
        }
        if (successPopup) {
          successPopup.style.display = 'flex';
          successPopup.querySelectorAll<HTMLElement>('.actionBTNSuccess').forEach((button) => {
            button.addEventListener('click', () => {
              this.closeModal();
              this.setState({
                loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
                c2: 0,
                c3: 0,
                c4: 0
              }, () => {
                this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
              });
              // window.location.reload();
            }, { once: true });
          });
        }

        const modalHeader = modalContainer.querySelector<HTMLElement>('.dynamiccrud-modal__header');
        const modalActions = modalContainer.querySelector<HTMLElement>('.dynamiccrud-modal__actions');
        if (modalHeader) {
          modalHeader.style.display = 'none';
        }
        if (modalActions) {
          modalActions.style.display = 'none';
        }
      };

      approveButton?.addEventListener('click', () => { void processApproval('Approved'); });
      rejectButton?.addEventListener('click', () => { void processApproval('Rejected'); });
    }
  }


  private async initializeUserMultiPickers(
    container: HTMLElement,
    itemSource: string,
    initialItem?: Record<string, unknown>
  ): Promise<void> {
    const pickers = Array.from(container.querySelectorAll<HTMLElement>('[data-user-multi-picker]'));
    if (pickers.length === 0) {
      return;
    }

    //outline: 2px solid #107c10; outline-offset: 1px;
    // if (!document.getElementById('dynamic-user-picker-styles')) {
    //   const style = document.createElement('style');
    //   style.id = 'dynamic-user-picker-styles';
    //   style.textContent = `
    //     .dynamic-user-picker { position: relative; }
    //     .dynamic-user-picker__control {
    //       min-height: 36px; display: flex; flex-wrap: wrap; align-items: center; gap: 4px;
    //       padding: 3px 6px; border: 1px solid #8a8886; border-radius: 4px; background: #fff;
    //     }
    //     .dynamic-user-picker__control:focus-within { outline: 0;
    // box-shadow: 0 0 0 .25rem rgba(13, 110, 253, .25);
    // border-color: #86b7fe;}
    //     .dynamic-user-picker__control.field-has-error { border-color: #a80000; }
    //     .dynamic-user-picker__chips { display: contents; }
    //     .dynamic-user-picker__input { flex: 1 1 180px; min-width: 150px; height: 26px; padding: 2px 0; border: 0; outline: 0; background: transparent; font-size: 14px !important; }
    //     .dynamic-user-picker__chip { display: inline-flex; align-items: center; gap: 5px; max-width: 100%; padding: 2px 7px; border-radius: 3px; background: #edebe9; font-size: 13px; }
    //     .dynamic-user-picker__chip-remove { padding: 0 2px; border: 0; background: transparent; color: #605e5c; cursor: pointer; font-size: 16px; line-height: 1; }
    //     .dynamic-user-picker__dropdown { position: absolute; z-index: 1100; top: calc(100% + 2px); left: 0; width: 100%; max-height: 340px; border: 1px solid #d2d0ce; background: #fff; box-shadow: 0 4px 12px rgba(0,0,0,.2); }
    //     .dynamic-user-picker__results { max-height: 294px; overflow-y: auto; }
    //     .dynamic-user-picker__option { display: flex; width: 100%; align-items: center; gap: 9px; padding: 8px 12px; border: 0; background: #fff; text-align: left; cursor: pointer; }
    //     .dynamic-user-picker__option:hover, .dynamic-user-picker__option:focus { background: #f3f2f1; outline: 1px solid #605e5c; }
    //     .dynamic-user-picker__avatar { position: relative; display: flex; flex: 0 0 40px; width: 40px; height: 40px; align-items: center; justify-content: center; overflow: hidden; border-radius: 50%; background: #c8c6c4; color: #fff; font-size: 14px; }
    //     .dynamic-user-picker__avatar img { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: cover; }
    //     .dynamic-user-picker__details { display: flex; min-width: 0; flex-direction: column; }
    //     .dynamic-user-picker__name { overflow: hidden; color: #323130; text-overflow: ellipsis; white-space: nowrap; }
    //     .dynamic-user-picker__title { overflow: hidden; color: #605e5c; font-size: 12px; text-overflow: ellipsis; white-space: nowrap; }
    //     .dynamic-user-picker__message { padding: 12px; color: #605e5c; }
    //     .dynamic-user-picker__directory { display: block; width: 100%; padding: 9px; border: 0; border-top: 1px solid #edebe9; background: #fff; color: #323130; cursor: pointer; text-align: center; }
    //     .dynamic-user-picker__directory:hover { background: #f3f2f1; }
    //   `;
    //   document.head.appendChild(style);
    // }

    const targetWebUrl = `${this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '')}${itemSource && itemSource !== '/'
      ? `/${itemSource.replace(/^\/+|\/+$/g, '')}`
      : ''}`;
    const peopleSearchUrl = `${this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '')}/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser`;

    const searchDirectory = async (query: string): Promise<IUserPickerPerson[]> => {
      const response = await this.props.context.spHttpClient.post(
        peopleSearchUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose'
          },
          body: JSON.stringify({
            queryParams: {
              AllowEmailAddresses: true,
              AllowMultipleEntities: true,
              AllUrlZones: false,
              MaximumEntitySuggestions: 30,
              PrincipalSource: 15,
              PrincipalType: 1,
              QueryString: query,
              SharePointGroupID: 0,
              UrlZone: 0
            }
          })
        }
      );

      if (!response.ok) {
        const responseText = await response.text();
        console.error('SharePoint directory search request failed.', {
          url: peopleSearchUrl,
          status: response.status,
          response: responseText
        });
        throw new Error(`Directory search failed with HTTP ${response.status}. Check access to the SharePoint people directory.`);
      }

      type PeoplePickerEntity = {
        Key?: string;
        DisplayText?: string;
        EntityData?: { Title?: string | null; Email?: string | null };
      };
      const payload = await response.json() as {
        value?: string | PeoplePickerEntity[];
        d?: { ClientPeoplePickerSearchUser?: Array<string | PeoplePickerEntity> };
        ClientPeoplePickerSearchUser?: Array<string | PeoplePickerEntity>;
      };
      const responseEntities = payload.value ?? payload.d?.ClientPeoplePickerSearchUser ?? payload.ClientPeoplePickerSearchUser ?? [];
      const entities: Array<string | PeoplePickerEntity> = typeof responseEntities === 'string'
        ? JSON.parse(responseEntities) as PeoplePickerEntity[]
        : responseEntities;
      return entities.map((entry) => {
        const entity = typeof entry === 'string'
          ? JSON.parse(entry) as PeoplePickerEntity
          : entry;
        const email = entity.EntityData?.Email ?? '';
        return {
          key: entity.Key || email || entity.DisplayText || '',
          displayName: entity.DisplayText || email || entity.Key || '',
          title: entity.EntityData?.Title ?? '',
          email
        };
      }).filter((person) => person.key.length > 0);
    };

    const ensureUser = async (loginName: string): Promise<number> => {
      const response = await this.props.context.spHttpClient.post(
        `${targetWebUrl}/_api/web/ensureuser`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata'
          },
          body: JSON.stringify({ logonName: loginName })
        }
      );
      if (!response.ok) {
        throw new Error(`Resolving the selected user failed (${response.status}): ${await response.text()}`);
      }

      const user = await response.json() as { Id?: number; d?: { Id?: number } };
      const userId = user.Id ?? user.d?.Id;
      if (typeof userId !== 'number' || !Number.isInteger(userId)) {
        throw new Error('SharePoint did not return a valid ID for the selected user.');
      }
      return userId;
    };

    for (const picker of pickers) {
      const fieldContainer = picker.closest('.dynamic-user-multi-field') as HTMLElement | null;
      const hiddenInput = picker.querySelector('input[type="hidden"]') as HTMLInputElement | null;
      const control = picker.querySelector('.dynamic-user-picker__control') as HTMLElement | null;
      const chips = picker.querySelector('.dynamic-user-picker__chips') as HTMLElement | null;
      const input = picker.querySelector('.dynamic-user-picker__input') as HTMLInputElement | null;
      const dropdown = picker.querySelector('.dynamic-user-picker__dropdown') as HTMLElement | null;
      const results = picker.querySelector('.dynamic-user-picker__results') as HTMLElement | null;
      const directoryButton = picker.querySelector('.dynamic-user-picker__directory') as HTMLButtonElement | null;

      if (!fieldContainer || !hiddenInput || !control || !chips || !input || !dropdown || !results || !directoryButton) {
        continue;
      }

      let selectedPeople: ISelectedUserPickerPerson[] = [];
      let debounceTimer: number | undefined;
      let activeSearch = 0;

      const showDropdown = (): void => {
        dropdown.hidden = false;
        input.setAttribute('aria-expanded', 'true');
      };

      const hideDropdown = (): void => {
        activeSearch += 1;
        if (debounceTimer !== undefined) {
          window.clearTimeout(debounceTimer);
          debounceTimer = undefined;
        }
        dropdown.hidden = true;
        input.setAttribute('aria-expanded', 'false');
      };

      const updateSelectedValue = (): void => {
        hiddenInput.value = selectedPeople.map((person) => person.id).join(',');
        hiddenInput.dispatchEvent(new Event('change', { bubbles: true }));
      };

      const createAvatar = (person: IUserPickerPerson): HTMLElement => {
        const avatar = document.createElement('span');
        avatar.className = 'dynamic-user-picker__avatar';
        avatar.textContent = person.displayName.trim().charAt(0).toUpperCase();
        if (person.email) {
          const image = document.createElement('img');
          image.alt = '';
          image.src = `${targetWebUrl}/_layouts/15/userphoto.aspx?size=S&accountname=${encodeURIComponent(person.email)}`;
          image.addEventListener('error', () => image.remove());
          avatar.appendChild(image);
        }
        return avatar;
      };

      const renderChips = (): void => {
        chips.innerHTML = '';
        selectedPeople.forEach((person) => {
          const chip = document.createElement('span');
          chip.className = 'dynamic-user-picker__chip';
          chip.setAttribute('UserID', `${person.id}`);
          chip.textContent = person.displayName;

          const removeButton = document.createElement('button');
          removeButton.type = 'button';
          removeButton.className = 'dynamic-user-picker__chip-remove';
          removeButton.setAttribute('aria-label', `Remove ${person.displayName}`);
          removeButton.textContent = '×';
          removeButton.addEventListener('click', () => {
            selectedPeople = selectedPeople.filter((selected) => selected.id !== person.id);
            renderChips();
            updateSelectedValue();
            input.focus();
          });
          chip.appendChild(removeButton);
          chips.appendChild(chip);
        });
      };

      const showMessage = (message: string): void => {
        results.innerHTML = '';
        const messageElement = document.createElement('div');
        messageElement.className = 'dynamic-user-picker__message';
        messageElement.textContent = message;
        results.appendChild(messageElement);
        showDropdown();
      };

      const renderResults = (people: IUserPickerPerson[]): void => {
        results.innerHTML = '';
        if (people.length === 0) {
          showMessage('No users found.');
          return;
        }

        people.forEach((person) => {
          const option = document.createElement('button');
          option.type = 'button';
          option.className = 'dynamic-user-picker__option';
          option.setAttribute('role', 'option');
          option.appendChild(createAvatar(person));

          const details = document.createElement('span');
          details.className = 'dynamic-user-picker__details';
          const name = document.createElement('span');
          name.className = 'dynamic-user-picker__name';
          name.textContent = person.displayName;
          details.appendChild(name);
          if (person.title) {
            const title = document.createElement('span');
            title.className = 'dynamic-user-picker__title';
            title.textContent = person.title;
            details.appendChild(title);
          }
          option.appendChild(details);
          option.addEventListener('click', async () => {
            option.disabled = true;
            try {
              const id = await ensureUser(person.key);
              if (!selectedPeople.some((selected) => selected.id === id)) {
                selectedPeople.push({ ...person, id });
                renderChips();
                updateSelectedValue();
                control.classList.remove('field-has-error');
                const error = fieldContainer.querySelector('.dynamic-error') as HTMLElement | null;
                if (error) {
                  error.style.display = 'none';
                }
              }
              input.value = '';
              hideDropdown();
              input.focus();
            } catch (error) {
              console.error('Unable to add the selected user to the people picker.', error);
              showMessage('Unable to add this user. Please try again.');
            }
          });
          results.appendChild(option);
        });
        showDropdown();
      };

      const search = async (): Promise<void> => {
        const query = input.value.trim();
        if (query.length < 2) {
          showMessage('Enter at least 2 characters to search the directory.');
          return;
        }

        const requestId = ++activeSearch;
        showMessage('Searching directory...');
        try {
          const people = await searchDirectory(query);
          if (requestId !== activeSearch) {
            return;
          }
          const selectedKeys = new Set(selectedPeople.map((person) => person.key.toLowerCase()));
          renderResults(people.filter((person) => !selectedKeys.has(person.key.toLowerCase())));
        } catch (error) {
          if (requestId !== activeSearch) {
            return;
          }
          console.error('Unable to search the SharePoint directory.', error);
          showMessage(error instanceof Error ? error.message : 'Unable to search the directory. Please try again.');
        }
      };

      const runSearch = (): void => {
        search().catch((error: unknown) => {
          console.error('Unexpected error while searching the SharePoint directory.', error);
          showMessage('Unable to search the directory. Please try again.');
        });
      };

      input.addEventListener('input', () => {
        if (debounceTimer !== undefined) {
          window.clearTimeout(debounceTimer);
        }
        const query = input.value.trim();
        if (query.length < 2) {
          hideDropdown();
          return;
        }
        debounceTimer = window.setTimeout(() => {
          runSearch();
        }, 300);
      });

      input.addEventListener('focus', () => {
        if (input.value.trim().length >= 2) {
          runSearch();
        }
      });

      input.addEventListener('keydown', (event: KeyboardEvent) => {
        if (event.key === 'Escape') {
          hideDropdown();
        } else if (event.key === 'Enter') {
          const firstOption = results.querySelector('.dynamic-user-picker__option') as HTMLButtonElement | null;
          if (firstOption) {
            event.preventDefault();
            firstOption.click();
          }
        }
      });

      directoryButton.addEventListener('click', () => {
        if (debounceTimer !== undefined) {
          window.clearTimeout(debounceTimer);
        }
        runSearch();
      });

      const fieldName = hiddenInput.name;
      const rawIds = initialItem?.[`${fieldName}Id`];
      const rawResults = rawIds && typeof rawIds === 'object'
        ? (rawIds as { results?: unknown }).results
        : undefined;
      const possibleIds: unknown[] = Array.isArray(rawIds)
        ? rawIds
        : Array.isArray(rawResults)
          ? rawResults
          : rawIds === undefined || rawIds === null || rawIds === ''
            ? []
            : [rawIds];
      const userIds: number[] = Array.from(new Set<number>(possibleIds
        .map((value: unknown) => Number(value))
        .filter((value: number) => Number.isInteger(value) && value > 0)));

      if (userIds.length > 0) {
        const fallbackUsers = userIds.map((userId): ISelectedUserPickerPerson => ({
          id: userId,
          key: String(userId),
          displayName: `User ${userId}`,
          title: '',
          email: ''
        }));
        selectedPeople = fallbackUsers;
        renderChips();
        updateSelectedValue();

        const userDetails = await Promise.all(fallbackUsers.map(async (fallbackUser): Promise<ISelectedUserPickerPerson> => {
          try {
            const response = await this.props.context.spHttpClient.get(
              `${targetWebUrl}/_api/web/siteusers/getById(${fallbackUser.id})?$select=Id,Title,Email,LoginName`,
              SPHttpClient.configurations.v1
            );
            if (!response.ok) {
              throw new Error(`Loading current user ${fallbackUser.id} failed (${response.status}): ${await response.text()}`);
            }
            const user = await response.json() as { Id?: number; Title?: string; Email?: string; LoginName?: string };
            if (typeof user.Id !== 'number' || !user.LoginName) {
              throw new Error(`SharePoint returned incomplete details for current user ${fallbackUser.id}.`);
            }
            return {
              id: user.Id,
              key: user.LoginName,
              displayName: user.Title || user.Email || user.LoginName,
              title: '',
              email: user.Email || ''
            };
          } catch (error) {
            console.error(`Unable to load details for selected user ${fallbackUser.id}.`, error);
            return fallbackUser;
          }
        }));
        selectedPeople = userDetails;
        renderChips();
        updateSelectedValue();
      }

      updateSelectedValue();
    }

    container.addEventListener('click', (event: MouseEvent) => {
      const target = event.target as HTMLElement | null;
      if (target?.closest('[data-user-multi-picker]')) {
        return;
      }
      pickers.forEach((picker) => {
        const dropdown = picker.querySelector('.dynamic-user-picker__dropdown') as HTMLElement | null;
        const input = picker.querySelector('.dynamic-user-picker__input') as HTMLInputElement | null;
        if (dropdown) {
          dropdown.hidden = true;
        }
        input?.setAttribute('aria-expanded', 'false');
      });
    });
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
        searchCloseIcon.setAttribute('src', `${this.props.context.pageContext.site.absoluteUrl}/Assets/DubaiHealth/images/Close.svg`);
        searchCloseBTN.appendChild(searchCloseIcon);

        var searchInput = document.createElement('input');
        searchInput.className = 'custom-dropdown__search-input';
        searchInput.setAttribute('type', 'text');
        searchInput.setAttribute('placeholder', 'Search...');



        var searchBTN = document.createElement('button');
        searchBTN.className = 'custom-dropdown__search-button dbSearchBTN';
        searchBTN.setAttribute('type', 'button');

        var searchIcon = document.createElement('img');
        searchIcon.setAttribute('src', `${this.props.context.pageContext.site.absoluteUrl}/Assets/DubaiHealth/images/search.svg`);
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

  private parseFieldBinding(name: string): { fieldName: string; readonly: boolean; skipSubmit: boolean } {
    const trimmed = String(name || '').trim();
    const lower = trimmed.toLowerCase();
    const readonly = lower.endsWith('-readonly');
    const skipSubmit = lower.endsWith('-nosubmit') || lower.endsWith('-skip');
    const fieldName = trimmed.replace(/-(readonly|nosubmit|skip)$/i, '');
    return { fieldName, readonly, skipSubmit };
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

  public initializeDateCalendars(container: HTMLElement): void {
    const enableTimePicker = true;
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

    const isArabic = this.props.isArabic || false;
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
      return isNaN(date.getTime()) ? null : date;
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
      } else {
        el.removeAttribute('required');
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
      feedback.textContent = message || (this.props.isArabic ? 'هذا الحقل مطلوب' : 'This field is required');
    };

    const clearFieldValue = (el: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null): void => {
      if (!el) return;
      // Clear value when the field becomes not-applicable (disabled/not required)
      const prevValue = (el as any).value;
      if (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement) {
        el.value = '';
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
      const wrapper = input.closest('.form-group') || input.closest('.ms-Grid-row') || input.parentElement;
      if (wrapper && wrapper instanceof HTMLElement) {
        wrapper.style.display = visible ? '' : 'none';
      }
      input.required = required;
      if (!visible) {
        input.value = '';
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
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
        const statusVal = getFieldValue('Status');
        const closedOnInput = getDateField('ClosedOn');
        const isClosed = normalizeFieldKey(statusVal) === 'closed';
        setVisibleRequired(closedOnInput, isClosed, isClosed);

        // ReceivedOn max = today
        const receivedOnInput = getDateField('ReceivedOn');
        if (receivedOnInput) {
          const today = toDateOnly(new Date());
          receivedOnInput.max = formatDateForInput(today);
        }

        // Disable fields until Decision=Approved
        const decisionVal = getFieldValue('Decision');
        const isApproved = normalizeFieldKey(decisionVal) === 'approved';
        const implementationStatusEl = (container.querySelector('[name="ImplementationStatus"], #ImplementationStatus') as HTMLInputElement | HTMLSelectElement | null);
        const beReadyByInput = getDateField('BeReadyBy');
        setDisabled(implementationStatusEl, !isApproved);
        setDisabled(beReadyByInput, !isApproved);

        // When Decision=Approved, fields must be enabled AND mandatory
        setRequired(implementationStatusEl, isApproved);
        setRequired(beReadyByInput, isApproved);

        setRequiredIndicator('ImplementationStatus', isApproved);
        setRequiredIndicator('BeReadyBy', isApproved);

        // Clear validation UI when field becomes not required
        if (implementationStatusEl instanceof HTMLSelectElement && !isApproved) {
          setStaffIdeasValidationUI(implementationStatusEl, false);
        }

        const receivedOnInputForValidation = getDateField('ReceivedOn');
        if (beReadyByInput) {
          if (!isApproved) {
            beReadyByInput.setCustomValidity('');
          } else if (!beReadyByInput.value || !receivedOnInputForValidation?.value) {
            beReadyByInput.setCustomValidity('');
          } else {
            const beReadyDt = new Date(beReadyByInput.value);
            const receivedDt = new Date(receivedOnInputForValidation.value);
            if (!isNaN(beReadyDt.getTime()) && !isNaN(receivedDt.getTime()) && beReadyDt <= receivedDt) {
              beReadyByInput.setCustomValidity('Be Ready By must be greater than Received On');
            } else {
              beReadyByInput.setCustomValidity('');
            }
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
          ${enableTimePicker && input.type === "datetime-local" ? `
          <div class="dahc-calendar-footer" style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:12px;border-top:1px solid #E5EBF0">
            <select class="dahc-calendar-time-select" data-time-part="hour" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              ${Array.from({ length: 12 }, (_, index) => String(index + 1).padStart(2, '0')).map((hour) => `<option value="${hour}" ${hour === timeParts.hour ? 'selected' : ''}>${hour}</option>`).join('')}
            </select>
            <select class="dahc-calendar-time-select" data-time-part="minute" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              ${Array.from({ length: 59 }, (_, index) => String(index + 1).padStart(2, '0')).map((minute) => `<option value="${minute}" ${minute === timeParts.minute ? 'selected' : ''}>${minute}</option>`).join('')}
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
        const value = enableTimePicker && input.type === "datetime-local"
          ? combineDateAndTime(selectedDate, hour, minute, period)
          : formatDateForInput(selectedDate);
        input.value = value;
        const displayEl = input.parentElement?.querySelector('.date-input-display') as HTMLElement | null;
        if (displayEl) {
          const parsed = parseInputValue(value);
          if (parsed) {
            displayEl.textContent = enableTimePicker && input.type === "datetime-local"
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

      if (enableTimePicker && input.type === "datetime-local") {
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

      /// changes from taher
      if (enableTimePicker && input.type === "datetime-local") {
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
          displaySpan.textContent = enableTimePicker && input.type === "datetime-local"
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

        const statusEl = (container.querySelector('[name="Status"], #Status') as HTMLInputElement | HTMLSelectElement | null);
        const decisionEl = (container.querySelector('[name="Decision"], #Decision') as HTMLInputElement | HTMLSelectElement | null);
        const receivedOnEl = (container.querySelector('[name="ReceivedOn"], #ReceivedOn') as HTMLInputElement | null);
        const beReadyByEl = (container.querySelector('[name="BeReadyBy"], #BeReadyBy') as HTMLInputElement | null);

        const onRulesChange = (): void => {
          applyBusinessRules();

          // If an open calendar belongs to a field that became constrained, re-render it
          activeCalendars.forEach((data, openInput) => {
            if (data.isOpen) {
              showCalendar(openInput);
            }
          });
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

        // initial apply
        onRulesChange();
      }
    });

  }

  /* 
  Modal approve and reject
  <svg width="48" height="48" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin: 0 auto;">
              <path d="M14.2528 1.99988C15.743 1.99988 16.988 3.17804 16.9882 4.67664V5.57507H21.9999V6.98328H20.5594V18.5555C20.5594 20.5192 18.8321 21.9999 16.8456 21.9999H7.15222C5.1659 21.9997 3.43835 20.5191 3.43835 18.5555V6.98328H1.99988V5.57507H7.01062V4.67664C7.01076 3.17804 8.25578 1.99988 9.74597 1.99988H14.2528ZM4.84558 18.5555C4.84558 19.6181 5.8136 20.5915 7.15222 20.5917H16.8456C18.1844 20.5917 19.1532 19.6182 19.1532 18.5555V6.98328H4.84558V18.5555ZM10.5604 17.0057H9.1532V10.5692H10.5604V17.0057ZM14.8466 10.5692V17.0057H13.4403V10.5692H14.8466ZM9.74597 3.40808C8.99177 3.40808 8.41701 3.99601 8.41687 4.67664V5.57507H15.5819V4.67664C15.5818 3.99601 15.007 3.40808 14.2528 3.40808H9.74597Z" fill="#FF8F8A" />
            </svg>
  */
  private async openApprovalModal(itemId: string, itemType: string | null, itemSource: string): Promise<void> {

    let selectedListWithFields = this.state.ArrListsFields.find(l => l.listName === itemType &&
      l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListWithFields && selectedListWithFields.listFields.length > 0) {

    }
    else {

      const fieldsOfList: IFormField[] =
        await this.getListFormFields(itemType ?? "", itemSource ?? "");

      this.state.ArrListsFields.push({
        listName: itemType ?? "",
        listFields: fieldsOfList ?? [],
        listSource: itemSource ?? ""
      });

    }

    let arrItemContentTypeFields = await this.getItemContentTypeFields(itemType ?? "", itemSource);
    let arrHiddenFields = arrItemContentTypeFields.filter(el => el.Hidden === true);

    // Remove existing modal if any
    this.closeModal();

    const isArabic = this.state.isArabic || false;


    var selectedItem = await this.getItemData(itemId, itemType, itemSource);


    var selectedListFields = this.state.ArrListsFields.find(l => l.listName === itemType && l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListFields?.listFields) {
      const orderMap = new Map<string, number>();
      arrItemContentTypeFields.forEach((f: any) => {
        orderMap.set(f.InternalName, f.order);
      });

      selectedListFields.listFields = selectedListFields?.listFields
        .map((field) => ({
          ...field,
          order: orderMap.get(field.internalName)
        }))
        .filter((f: any) => f.order !== undefined)
        .sort((a: any, b: any) => a.order - b.order);

      selectedListFields.listFields = selectedListFields?.listFields.filter(f => !arrHiddenFields.some(hf => hf.InternalName === f.internalName));
    }

    //data-staff-ideas-dropdown="true"
    var htmlFields = ``;
    if (selectedListFields?.listFields) {
      selectedListFields?.listFields.forEach(field => {
        switch (field.type) {
          case 'DateTime':
            if (selectedItem[field.internalName]) {
              var date, localValueDate, localValueDateAndTime;

              if (selectedItem && selectedItem[field.internalName]) {


                date = new Date(selectedItem[field.internalName]);
                const parts = new Intl.DateTimeFormat("en-US", {
                  timeZone: "Asia/Dubai",
                  day: "2-digit",
                  month: "short",
                  year: "numeric",
                  hour: "2-digit",
                  minute: "2-digit",
                  hour12: true
                }).formatToParts(date);

                const getPart = (type: string): string | undefined => parts.find(p => p.type === type)?.value || "";

                localValueDateAndTime =
                  `${getPart("day")} ${getPart("month")} ${getPart("year")}, ` +
                  `${getPart("hour")}:${getPart("minute")} ${getPart("dayPeriod")?.toUpperCase()}`;

                // const parts = new Intl.DateTimeFormat("en-CA", {
                //   timeZone: "Asia/Dubai",
                //   year: "numeric",
                //   month: "2-digit",
                //   day: "2-digit",
                //   hour: "2-digit",
                //   minute: "2-digit",
                //   hour12: false
                // }).formatToParts(date);

                // const getPart = (type: string): string | undefined => parts.find(p => p.type === type)?.value;

                localValueDate =
                  `${getPart("year")}-${getPart("month")}-${getPart("day")}`;

                // localValueDateAndTime =
                //   `${getPart("year")}-${getPart("month")}-${getPart("day")}T${getPart("hour")}:${getPart("minute")}`;
              }

              if (field.displayFormat === 0) {
                //const dateValue = new Date(selectedItem[field.internalName]).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
                htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">${localValueDate}</div>
                                </div>`;
              }
              else {
                //const dateValue = new Date(selectedItem[field.internalName]).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: "2-digit" });
                htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">${localValueDateAndTime}</div>
                                </div>`;
              }

              //selectedItem[field.internalName] = dateValue.toLocaleDateString('en-US', { day: '2-digit', month: 'short', year: 'numeric' });
            } else {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">----</div>
                                </div>`;
            }
            break;

          case 'Lookup':
          case 'LookupMulti':
            if (selectedItem[field.internalName + "Id"]) {
              let lookupValue = "";
              if (field.allowMultipleValues) {
                lookupValue = field.lookupItems?.find((lv: any) => lv.id === selectedItem[field.internalName + "Id"][0])?.text || "----";
              } else {
                lookupValue = field.lookupItems?.find((lv: any) => lv.id === selectedItem[field.internalName + "Id"])?.text || "----";
              }
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">${lookupValue}</div>
                                </div>`;
            } else {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">----</div>
                                </div>`;
            }
            break;

          case 'URL':
            if (selectedItem[field.internalName]) {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">
                                        <a href="${selectedItem[field.internalName]?.Url ? selectedItem[field.internalName].Url : selectedItem[field.internalName]}" target="_blank" rel="noopener noreferrer">
                                            ${selectedItem[field.internalName]?.Url ? selectedItem[field.internalName].Url : selectedItem[field.internalName]}
                                        </a>
                                    </div>
                                </div>`;
            } else {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">----</div>
                                </div>`;
            }
            break;

          case 'Thumbnail':
            if (selectedItem[field.internalName] && selectedItem[field.internalName] !== "null") {
              var selectedImage = JSON.parse(selectedItem[field.internalName]);
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                   <div class="cv-current cv-selected" id="cvCurrentWrap-selected" style="display: block;">
  <div class=" subContainer">
    <div class="cv-selected-left d-flex gap-3 align-items-center">
      <div class="cv-icon">
        <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
          <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
        </svg>
      </div>
      <div class="d-flex flex-column gap-2">
        <div class="cv-filename" id="selectedFileName">${selectedImage.fileName}</div>
      </div>
    </div>
    <div class="justify-content-end align-items-center d-flex gap-2">
      <a class="cv-tile selectedFileHrefBTN" id="selectedFileHref" type="button" imageFileHref="${selectedImage.serverRelativeUrl ? selectedImage.serverRelativeUrl : `${this.props.context.pageContext.web.absoluteUrl}${itemSource !== "/" ? itemSource : ""}/Lists/${itemType?.replace(/%20|\s/g, '')}/Attachments/${itemId}/${selectedImage.fileName}`}">
        <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"></path>
        </svg>
      </a>
    </div>
  </div>
</div>
              </div>`;
            }
            break;
          default:
            htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value" ${field.internalName.toLowerCase().includes("arabic") && selectedItem[field.internalName] !== true && selectedItem[field.internalName] !== false ? `style="direction: rtl;"` : ""}>${selectedItem[field.internalName] ?? '----'}</div>
                                </div>`;
            break;
        }
      });
    }


    // let isHasPreviews = "Previews" in selectedItem;


    let selectedLink = this.viewDetailsLinks.find(link => link.listname === itemType);
    let isHasPreviews = selectedLink ? true : false;


    var selectedListItemfromDashboardLists = this.dashboardLists?.find(item => item.ListTitle === itemType && item.RelatedSiteId === this.dashboardSites?.find(i => i.SiteNameCode === (itemSource === "/" ? "Unified" : "IT"))?.Id);


    // Create modal container
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-delete-modal-container';
    modalContainer.innerHTML = `
<div class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-main-modal"
  style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
  data-modal-action="backdrop"></div>
                                <div class="modal fade show dynamiccrud-modal dynamiccrud-main-modal"
                                    style="display: block; position: fixed; top: 0; left: 0; width: 100%; height: 100%; z-index: 1050; overflow: auto;"
                                    tabindex="-1" role="dialog" aria-modal="true">
                                    <div class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
                                        style="max-width: 600px; margin: 1.75rem auto;" data-modal-action="dialog">
                                        <div class="modal-content dynamiccrud-modal__content"
                                            style="background: #fff; border-radius: 8px; border: none; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1); overflow: hidden; position: relative;">


                                             <div id="Popup-Successfully-Creation" class="Popup-Successfully" >
        <div class="p-5 popup-scroll-inner">
          <div class="dialog-container">
            <div class="d-flex w-100 justify-content-end px-3 pt-3">
              <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
            </div>

            <div class="dialog-content">
              <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                <g opacity="0.3">
                  <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <g opacity="0.1">
                  <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <path d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z" stroke="#32AFFC" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
              </svg>

              <div id="dialogTitle" class="my-2 success-title">Item is Approved successfully</div>
              <p id="dialogMessage" class="success-subtitle"></p>

              <button type="button" class="btn-done actionBTNSuccess">Done</button>
            </div>
          </div>
        </div>

      </div>

     <div id="RejectPopup" class="Popup-Successfully">
  <div class="p-5 popup-scroll-inner">
    <div class="dialog-container">
      <div class="d-flex w-100 justify-content-end px-3 pt-3">
        <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
      </div>

      <div class="dialog-content">
       <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
          <g opacity="0.3">
            <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#F59E0B"
              stroke-width="2">
            </rect>
          </g>

          <g opacity="0.1">
            <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#F59E0B" stroke-width="2">
            </rect>
          </g>

          <path d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
            fill="#F59E0B">
          </path>

          <path
            d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
            stroke="#F59E0B" stroke-width="1.5">
          </path>
        </svg>

        <div id="dialogTitle" class="my-2 success-title">Item is Rejected</div>

        <button type="button" class="btn-done actionBTNSuccess">Ok</button>
      </div>
    </div>
  </div>
</div>



      <div class="scDeleteModalOverlay" aria-modal="true" role="dialog" id="ErrorPopup">
          <div class="scDeleteModal">
              <div style="width: 100%; display: flex; justify-content: flex-end;">
                  <button type="button" class="btn-close" id="CloseBTNFaildPopup"
                      style="background: none; border-width: medium; border-style: none; border-color: currentcolor; border-image: initial; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0px; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">×</button>
              </div>
              <div class="scDeleteModalIcon">
                  <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <g opacity="0.3">
                          <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#ff0d00"
                              stroke-width="2">
                          </rect>
                      </g>
                      <g opacity="0.1">
                          <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#fd0d00" stroke-width="2">
                          </rect>
                      </g>
                      <path
                          d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
                          fill="#fc0d00">
                      </path>
                      <path
                          d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
                          stroke="#f70c00" stroke-width="1.5"></path>
                  </svg>
              </div>
              <div class="scDeleteModalMessage">
                  <span class="scDeleteConfirmTitle">Error!</span>
                  <br>
                  <span class="scDeleteConfirmDescription">Error message goes here</span>
              </div>
              <div class="scDeleteModalButtons">
                  <button type="button" class="scDeleteModalCancelBtn">OK</button>
              </div>
          </div>
      </div>



${isHasPreviews ? `
            <div class="modal-header dynamiccrud-modal__header" style="display: flex;
            justify-content: space-between;border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
  <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Preview ${itemSource !== "/" ? itemSource.replace("/", "") === "It" ? "Digital & AI" : itemSource.replace("/", "") : ""} ${selectedListItemfromDashboardLists ? selectedListItemfromDashboardLists.DisplayingNameOnDashboard : itemType}</h5>
  <div style="display: flex; gap: 15px;">
    <a type="button" id="PreviewBTN">
      <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/PreviewIcon.svg" />
    </a>
    
    <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
      style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
      ×
    </button>
  </div>
</div>
            ` : `<div class="modal-header dynamiccrud-modal__header"
          style="border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
          <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Preview ${itemType}</h5>
          <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
            style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
            ×
          </button>
        </div>`}
                                      

                                            <div class="modal-body dynamiccrud-modal__body"
                                                style="position: relative; padding: 1.5rem; max-height: 65vh; min-height: 420px; overflow-y: auto;">
                                                <div id="dynamic-crud-modal-body" style="position: relative; z-index: 1; visibility: visible;">
                                                    <div class="dynamic-form-container row">
                                                        <!-- Form fields will be dynamically inserted here -->
                                                        ${htmlFields}
                                                    </div>
                                                </div>
                                            </div>

                                            <div class="dynamiccrud-modal__actions" style="display: flex; gap: 12px; justify-content: center;margin: 2rem;">

                                                <button type="button" id="dynamic-crud-Approve-btn"
                                                    class="btn btn-danger dynamiccrud-btn dynamiccrud-btn--delete dynamiccrud-modal__btn dynamiccrud-modal__btn--delete"
                                                    style="min-width: 120px; padding: 10px 16px; border-radius: 8px; font-weight: 600; background-color: #218838; border-color: #218838; font-size:15px;">
                                                    ${isArabic ? "موافقة" : "Approve"}
                                                </button>
                                                <button type="button" id="dynamic-crud-Reject-btn"
                                                    class="btn btn-danger dynamiccrud-btn dynamiccrud-btn--delete dynamiccrud-modal__btn dynamiccrud-modal__btn--delete"
                                                    style="min-width: 120px; padding: 10px 16px; border-radius: 8px; font-weight: 600; background-color: #BB0012 ; border-color: #BB0012 ; font-size:15px;">
                                                    ${isArabic ? "رفض" : "Reject"}
                                                </button>
                                                <button type="button"
                                                    class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
                                                    data-modal-action="close">
                                                    ${isArabic ? "لا، إلغاء" : "Cancel"}
                                                </button>
                                            </div>


                                        </div>
                                    </div>
                                </div>
                            `;

    document.body.appendChild(modalContainer);
    this.deleteModalContainer = modalContainer;

    const backdropEl = modalContainer.querySelectorAll('[data-modal-action="close"]');
    //const backdropEl = modalContainer.querySelector('[data-delete-modal-action="backdrop"]') as HTMLElement | null;
    //const cancelEl = modalContainer.querySelector('[data-delete-modal-action="cancel"]') as HTMLButtonElement | null;
    const dialogEl = modalContainer.querySelector('[data-delete-modal-action="dialog"]') as HTMLElement | null;
    const confirmButton = modalContainer.querySelector('#dynamic-crud-Approve-btn') as HTMLButtonElement | null;
    const rejectButton = modalContainer.querySelector('#dynamic-crud-Reject-btn') as HTMLButtonElement | null;

    const PreviewBTN = modalContainer.querySelector("#PreviewBTN") as HTMLAnchorElement;

    var selectedAllHrefImageBTNs = modalContainer.querySelectorAll(".selectedFileHrefBTN");


    if (selectedAllHrefImageBTNs) {
      selectedAllHrefImageBTNs.forEach(btn => {
        btn.addEventListener('click', () => {
          const href = btn.getAttribute("imageFileHref") ?? "";
          window.open(href, '_blank');
        })
      })
    }

    if (dialogEl) {
      dialogEl.addEventListener('click', (e) => e.stopPropagation());
    }

    if (backdropEl.length > 0) {
      backdropEl.forEach(el => {
        {
          el.addEventListener('click', (e) => {
            e.preventDefault();
            e.stopImmediatePropagation();
            this.closeModal();
          });


        }
      });
    }

    if (confirmButton) {
      confirmButton.addEventListener('click', async (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();

        const res = await this.updateStatusOfRecord(itemId, itemType, itemSource, "Approved");
        if (res) {

          if (itemType === "Share Your Thoughts") {
            const pointsCreated = await this.createShareYourThoughtsPoints(itemId, itemSource);
            if (pointsCreated) {
              const popupSuccess = modalContainer.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
              if (popupSuccess) {
                popupSuccess.style.display = "flex";
                const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
                actionBTNSuccess.forEach(btnSuccess => {
                  btnSuccess.addEventListener('click', () => {
                    popupSuccess.style.display = "none";
                    this.closeModal();
                    this.setState({
                      loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
                      c2: 0,
                      c3: 0,
                      c4: 0
                    }, () => {
                      this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                    });
                    //window.location.reload();
                  });
                });
              }

              const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
              if (modalheader) {
                modalheader.style.display = "none";
              }

              const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
              if (modalbody) {
                modalbody.style.display = "none";
              }

              const modalactions = modalContainer.querySelector('.dynamiccrud-modal__actions') as HTMLElement | null;
              if (modalactions) {
                modalactions.style.display = "none";
              }
            }
            else {
              const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
              if (errorPopup) {
                const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
                if (errorDescription) {
                  errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
                }
                errorPopup.style.display = "flex";

                const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
                const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

                [cancelBtn, closeBtn].forEach(btn => {
                  btn?.addEventListener('click', () => {
                    errorPopup.style.display = "none";
                  });
                });
              }

            }
            // if (!pointsCreated) {
            //   const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
            //   if (errorPopup) {
            //     const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
            //     if (errorDescription) {
            //       errorDescription.textContent = `The item was approved, but its Star Points record could not be created. ${this.errorCreateAndEdit}`;
            //     }
            //     errorPopup.style.display = "flex";
            //   }
            //   return;
            // }
          }
          else {
            const popupSuccess = modalContainer.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
            if (popupSuccess) {
              popupSuccess.style.display = "flex";
              const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
              actionBTNSuccess.forEach(btnSuccess => {
                btnSuccess.addEventListener('click', () => {
                  popupSuccess.style.display = "none";
                  this.closeModal();
                  this.setState({
                    loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
                    c2: 0,
                    c3: 0,
                    c4: 0
                  }, () => {
                    this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                  });
                  //window.location.reload();
                });
              });
            }


            const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
            if (modalheader) {
              modalheader.style.display = "none";
            }

            const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
            if (modalbody) {
              modalbody.style.display = "none";
            }

            const modalactions = modalContainer.querySelector('.dynamiccrud-modal__actions') as HTMLElement | null;
            if (modalactions) {
              modalactions.style.display = "none";
            }
          }

          // Swal.fire({
          //   title: 'Success!',
          //   text: 'Item Approved successfully',
          //   icon: 'success',
          //   confirmButtonText: 'OK'
          // }).then(() => {
          //   this.closeModal();
          //   window.location.reload();
          // });
        }
        else {
          const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
          if (errorPopup) {
            const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
            if (errorDescription) {
              errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
            }
            errorPopup.style.display = "flex";

            const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
            const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

            [cancelBtn, closeBtn].forEach(btn => {
              btn?.addEventListener('click', () => {
                errorPopup.style.display = "none";
              });
            });
          }

          // Swal.fire({
          //   title: 'Error!',
          //   text: 'Please fix the errors above',
          //   icon: 'error',
          //   confirmButtonText: 'OK'
          // });
        }

      });
    }


    if (rejectButton) {
      rejectButton.addEventListener('click', async (e) => {
        e.preventDefault();
        e.stopImmediatePropagation();
        const res = await this.updateStatusOfRecord(itemId, itemType, itemSource, "Rejected");
        if (res) {
          const popupSuccess = modalContainer.querySelector('#RejectPopup') as HTMLElement | null;
          if (popupSuccess) {
            popupSuccess.style.display = "flex";
            const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
            actionBTNSuccess.forEach(btnSuccess => {
              btnSuccess.addEventListener('click', () => {
                popupSuccess.style.display = "none";
                this.closeModal();
                this.setState({
                  loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
                  c2: 0,
                  c3: 0,
                  c4: 0
                }, () => {
                  this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
                });
                //window.location.reload();
              });
            });
          }


          const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
          if (modalheader) {
            modalheader.style.display = "none";
          }

          const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
          if (modalbody) {
            modalbody.style.display = "none";
          }

          const modalactions = modalContainer.querySelector('.dynamiccrud-modal__actions') as HTMLElement | null;
          if (modalactions) {
            modalactions.style.display = "none";
          }

          // Swal.fire({
          //   title: 'Success!',
          //   text: 'Item Rejected successfully',
          //   icon: 'success',
          //   confirmButtonText: 'OK'
          // }).then(() => {
          //   this.closeModal();
          //   window.location.reload();
          // });
        }
        else {
          const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
          if (errorPopup) {
            const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
            if (errorDescription) {
              errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
            }
            errorPopup.style.display = "flex";

            const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
            const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

            [cancelBtn, closeBtn].forEach(btn => {
              btn?.addEventListener('click', () => {
                errorPopup.style.display = "none";
              });
            });
          }
          // Swal.fire({
          //   title: 'Error!',
          //   text: 'Please fix the errors above',
          //   icon: 'error',
          //   confirmButtonText: 'OK'
          // });
        }

      });
    }

    if (PreviewBTN) {
      PreviewBTN.addEventListener('click', () => {
        window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSource === "/It" ? itemSource + "/" : itemSource}${selectedLink?.link}${itemId}`, '_blank');
      });
    }


    this.initialUrl = window.location.href;
    // window.addEventListener('hashchange', this.closeModal);
    this.urlCheckInterval = setInterval(() => {
      if (window.location.href !== this.initialUrl && window.location.href.indexOf("#upload") < 0 && window.location.href.indexOf("#globe") < 0) {
        this.closeModal();
      }
    }, 0);
  }


  private async openPreviewModal(itemId: string, itemType: string | null, itemSource: string): Promise<void> {

    let selectedListWithFields = this.state.ArrListsFields.find(l => l.listName === itemType &&
      l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListWithFields && selectedListWithFields.listFields.length > 0) {

    }
    else {

      const fieldsOfList: IFormField[] =
        await this.getListFormFields(itemType ?? "", itemSource ?? "");

      this.state.ArrListsFields.push({
        listName: itemType ?? "",
        listFields: fieldsOfList ?? [],
        listSource: itemSource ?? ""
      });

    }

    let arrItemContentTypeFields = await this.getItemContentTypeFields(itemType ?? "", itemSource);
    let arrHiddenFields = arrItemContentTypeFields.filter(el => el.Hidden === true);

    // Remove existing modal if any
    this.closeModal();

    const isArabic = this.state.isArabic || false;


    var selectedItem = await this.getItemData(itemId, itemType, itemSource);


    var selectedListFields = this.state.ArrListsFields.find(l => l.listName === itemType && l.listSource.toLowerCase() === itemSource.toLowerCase());

    if (selectedListFields?.listFields) {
      const orderMap = new Map<string, number>();
      arrItemContentTypeFields.forEach((f: any) => {
        orderMap.set(f.InternalName, f.order);
      });

      selectedListFields.listFields = selectedListFields?.listFields
        .map((field) => ({
          ...field,
          order: orderMap.get(field.internalName)
        }))
        .filter((f: any) => f.order !== undefined)
        .sort((a: any, b: any) => a.order - b.order);

      selectedListFields.listFields = selectedListFields?.listFields.filter(f => !arrHiddenFields.some(hf => hf.InternalName === f.internalName));
    }

    //data-staff-ideas-dropdown="true"
    var htmlFields = ``;
    if (selectedListFields?.listFields) {
      selectedListFields?.listFields.forEach(field => {
        switch (field.type) {
          case 'DateTime':
            if (selectedItem[field.internalName]) {
              var date, localValueDate, localValueDateAndTime;

              if (selectedItem && selectedItem[field.internalName]) {


                date = new Date(selectedItem[field.internalName]);
                const parts = new Intl.DateTimeFormat("en-US", {
                  timeZone: "Asia/Dubai",
                  day: "2-digit",
                  month: "short",
                  year: "numeric",
                  hour: "2-digit",
                  minute: "2-digit",
                  hour12: true
                }).formatToParts(date);

                const getPart = (type: string): string | undefined => parts.find(p => p.type === type)?.value || "";

                localValueDateAndTime =
                  `${getPart("day")} ${getPart("month")} ${getPart("year")}, ` +
                  `${getPart("hour")}:${getPart("minute")} ${getPart("dayPeriod")?.toUpperCase()}`;

                // const parts = new Intl.DateTimeFormat("en-CA", {
                //   timeZone: "Asia/Dubai",
                //   year: "numeric",
                //   month: "2-digit",
                //   day: "2-digit",
                //   hour: "2-digit",
                //   minute: "2-digit",
                //   hour12: false
                // }).formatToParts(date);

                // const getPart = (type: string): string | undefined => parts.find(p => p.type === type)?.value;

                localValueDate =
                  `${getPart("year")}-${getPart("month")}-${getPart("day")}`;

                // localValueDateAndTime =
                //   `${getPart("year")}-${getPart("month")}-${getPart("day")}T${getPart("hour")}:${getPart("minute")}`;
              }

              if (field.displayFormat === 0) {
                //const dateValue = new Date(selectedItem[field.internalName]).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
                htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">${localValueDate}</div>
                                </div>`;
              }
              else {
                //const dateValue = new Date(selectedItem[field.internalName]).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: "2-digit" });
                htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">${localValueDateAndTime}</div>
                                </div>`;
              }

              //selectedItem[field.internalName] = dateValue.toLocaleDateString('en-US', { day: '2-digit', month: 'short', year: 'numeric' });
            } else {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">----</div>
                                </div>`;
            }
            break;

          case 'Lookup':
          case 'LookupMulti':
            if (selectedItem[field.internalName + "Id"]) {
              let lookupValue = "";
              if (field.allowMultipleValues) {
                lookupValue = field.lookupItems?.find((lv: any) => lv.id === selectedItem[field.internalName + "Id"][0])?.text || "----";
              } else {
                lookupValue = field.lookupItems?.find((lv: any) => lv.id === selectedItem[field.internalName + "Id"])?.text || "----";
              }
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">${lookupValue}</div>
                                </div>`;
            } else {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">----</div>
                                </div>`;
            }
            break;

          case 'URL':
            if (selectedItem[field.internalName]) {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">
                                        <a href="${selectedItem[field.internalName]?.Url ? selectedItem[field.internalName].Url : selectedItem[field.internalName]}" target="_blank" rel="noopener noreferrer">
                                            ${selectedItem[field.internalName]?.Url ? selectedItem[field.internalName].Url : selectedItem[field.internalName]}
                                        </a>
                                    </div>
                                </div>`;
            } else {
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value">----</div>
                                </div>`;
            }
            break;

          case 'Thumbnail':
            if (selectedItem[field.internalName] && selectedItem[field.internalName] !== "null") {
              var selectedImage = JSON.parse(selectedItem[field.internalName]);
              htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                   <div class="cv-current cv-selected" id="cvCurrentWrap-selected" style="display: block;">
  <div class=" subContainer">
    <div class="cv-selected-left d-flex gap-3 align-items-center">
      <div class="cv-icon">
        <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
          <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
        </svg>
      </div>
      <div class="d-flex flex-column gap-2">
        <div class="cv-filename" id="selectedFileName">${selectedImage.fileName}</div>
      </div>
    </div>
    <div class="justify-content-end align-items-center d-flex gap-2">
      <a class="cv-tile selectedFileHrefBTN" id="selectedFileHref" type="button" imageFileHref="${selectedImage.serverRelativeUrl ? selectedImage.serverRelativeUrl : `${this.props.context.pageContext.web.absoluteUrl}${itemSource !== "/" ? itemSource : ""}/Lists/${itemType?.replace(/%20|\s/g, '')}/Attachments/${itemId}/${selectedImage.fileName}`}">
        <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"></path>
        </svg>
      </a>
    </div>
  </div>
</div>
              </div>`;
            }
            break;
          default:
            htmlFields += `
                                <div class="dynamic-crud-preview-item" data-field="${field.internalName}">
                                    <div class="dynamic-crud-preview-label">${field.title}</div>
                                    <div class="dynamic-crud-preview-value" ${field.internalName.toLowerCase().includes("arabic") && selectedItem[field.internalName] !== true && selectedItem[field.internalName] !== false ? `style="direction: rtl;"` : ""}>${selectedItem[field.internalName] ?? '----'}</div>
                                </div>`;
            break;
        }
      });
    }


    // let isHasPreviews = "Previews" in selectedItem;


    let selectedLink = this.viewDetailsLinks.find(link => link.listname === itemType);
    let isHasPreviews = selectedLink ? true : false;



    var selectedListItemfromDashboardLists = this.dashboardLists?.find(item => item.ListTitle === itemType && item.RelatedSiteId === this.dashboardSites?.find(i => i.SiteNameCode === (itemSource === "/" ? "Unified" : "IT"))?.Id);



    // Create modal container
    const modalContainer = document.createElement('div');
    modalContainer.id = 'dynamic-crud-delete-modal-container';
    modalContainer.innerHTML = `
<div class="modal-backdrop fade show dynamiccrud-modal dynamiccrud-main-modal"
  style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 1040;"
  data-modal-action="backdrop"></div>
                                <div class="modal fade show dynamiccrud-modal dynamiccrud-main-modal"
                                    style="display: block; position: fixed; top: 0; left: 0; width: 100%; height: 100%; z-index: 1050; overflow: auto;"
                                    tabindex="-1" role="dialog" aria-modal="true">
                                    <div class="modal-dialog modal-dialog-centered dynamiccrud-modal__dialog"
                                        style="max-width: 600px; margin: 1.75rem auto;" data-modal-action="dialog">
                                        <div class="modal-content dynamiccrud-modal__content"
                                            style="background: #fff; border-radius: 8px; border: none; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1); overflow: hidden; position: relative;">


                                             <div id="Popup-Successfully-Creation" class="Popup-Successfully" >
        <div class="p-5 popup-scroll-inner">
          <div class="dialog-container">
            <div class="d-flex w-100 justify-content-end px-3 pt-3">
              <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
            </div>

            <div class="dialog-content">
              <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                <g opacity="0.3">
                  <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <g opacity="0.1">
                  <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" stroke-width="2"></rect>
                </g>
                <path d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z" stroke="#32AFFC" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
              </svg>

              <div id="dialogTitle" class="my-2 success-title">Item is Approved successfully</div>
              <p id="dialogMessage" class="success-subtitle"></p>

              <button type="button" class="btn-done actionBTNSuccess">Done</button>
            </div>
          </div>
        </div>

      </div>

     <div id="RejectPopup" class="Popup-Successfully">
  <div class="p-5 popup-scroll-inner">
    <div class="dialog-container">
      <div class="d-flex w-100 justify-content-end px-3 pt-3">
        <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
      </div>

      <div class="dialog-content">
       <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
          <g opacity="0.3">
            <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#F59E0B"
              stroke-width="2">
            </rect>
          </g>

          <g opacity="0.1">
            <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#F59E0B" stroke-width="2">
            </rect>
          </g>

          <path d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
            fill="#F59E0B">
          </path>

          <path
            d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
            stroke="#F59E0B" stroke-width="1.5">
          </path>
        </svg>

        <div id="dialogTitle" class="my-2 success-title">Item is Rejected</div>

        <button type="button" class="btn-done actionBTNSuccess">Ok</button>
      </div>
    </div>
  </div>
</div>



      <div class="scDeleteModalOverlay" aria-modal="true" role="dialog" id="ErrorPopup">
          <div class="scDeleteModal">
              <div style="width: 100%; display: flex; justify-content: flex-end;">
                  <button type="button" class="btn-close" id="CloseBTNFaildPopup"
                      style="background: none; border-width: medium; border-style: none; border-color: currentcolor; border-image: initial; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0px; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">×</button>
              </div>
              <div class="scDeleteModalIcon">
                  <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <g opacity="0.3">
                          <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#ff0d00"
                              stroke-width="2">
                          </rect>
                      </g>
                      <g opacity="0.1">
                          <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#fd0d00" stroke-width="2">
                          </rect>
                      </g>
                      <path
                          d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
                          fill="#fc0d00">
                      </path>
                      <path
                          d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
                          stroke="#f70c00" stroke-width="1.5"></path>
                  </svg>
              </div>
              <div class="scDeleteModalMessage">
                  <span class="scDeleteConfirmTitle">Error!</span>
                  <br>
                  <span class="scDeleteConfirmDescription">Error message goes here</span>
              </div>
              <div class="scDeleteModalButtons">
                  <button type="button" class="scDeleteModalCancelBtn">OK</button>
              </div>
          </div>
      </div>



${isHasPreviews ? `
            <div class="modal-header dynamiccrud-modal__header" style="display: flex;
            justify-content: space-between;border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
  <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Preview ${itemSource !== "/" ? itemSource.replace("/", "") === "It" ? "Digital & AI" : itemSource.replace("/", "") : ""} ${selectedListItemfromDashboardLists ? selectedListItemfromDashboardLists.DisplayingNameOnDashboard : itemType}</h5>
  <div style="display: flex; gap: 15px;">
    <a type="button" id="PreviewBTN">
      <img src="${this.props.context.pageContext.web.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '')}/Assets/DubaiHealth/images/PreviewIcon.svg" />
    </a>
    
    <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
      style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
      ×
    </button>
  </div>
</div>
            ` : `<div class="modal-header dynamiccrud-modal__header"
          style="border-bottom: 1px solid #dee2e6; padding: 1rem 1.5rem;">
          <h5 class="modal-title" style="margin: 0; font-weight: 600; font-size: 1.25rem;">Preview ${selectedListItemfromDashboardLists ? selectedListItemfromDashboardLists.DisplayingNameOnDashboard : itemType}</h5>
          <button type="button" class="btn-close" data-modal-action="close" aria-label="Close"
            style="background: none; border: none; font-size: 1.5rem; font-weight: bold; cursor: pointer; padding: 0; width: 30px; height: 30px; line-height: 1; opacity: 0.5;">
            ×
          </button>
        </div>`}
                                      

                                            <div class="modal-body dynamiccrud-modal__body"
                                                style="position: relative; padding: 1.5rem; max-height: 65vh; min-height: 420px; overflow-y: auto;">
                                                <div id="dynamic-crud-modal-body" style="position: relative; z-index: 1; visibility: visible;">
                                                    <div class="dynamic-form-container row">
                                                        <!-- Form fields will be dynamically inserted here -->
                                                        ${htmlFields}
                                                    </div>
                                                </div>
                                            </div>

                                            <div class="dynamiccrud-modal__actions" style="display: flex; gap: 12px; justify-content: center;margin: 2rem;">

                                                <button type="button"
                                                    class="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
                                                    data-modal-action="close">
                                                    ${isArabic ? "لا، إلغاء" : "Cancel"}
                                                </button>
                                            </div>


                                        </div>
                                    </div>
                                </div>
                            `;

    document.body.appendChild(modalContainer);
    this.deleteModalContainer = modalContainer;

    const backdropEl = modalContainer.querySelectorAll('[data-modal-action="close"]');
    //const backdropEl = modalContainer.querySelector('[data-delete-modal-action="backdrop"]') as HTMLElement | null;
    //const cancelEl = modalContainer.querySelector('[data-delete-modal-action="cancel"]') as HTMLButtonElement | null;
    const dialogEl = modalContainer.querySelector('[data-delete-modal-action="dialog"]') as HTMLElement | null;
    // const confirmButton = modalContainer.querySelector('#dynamic-crud-Approve-btn') as HTMLButtonElement | null;
    // const rejectButton = modalContainer.querySelector('#dynamic-crud-Reject-btn') as HTMLButtonElement | null;

    const PreviewBTN = modalContainer.querySelector("#PreviewBTN") as HTMLAnchorElement;

    var selectedAllHrefImageBTNs = modalContainer.querySelectorAll(".selectedFileHrefBTN");


    if (selectedAllHrefImageBTNs) {
      selectedAllHrefImageBTNs.forEach(btn => {
        btn.addEventListener('click', () => {
          const href = btn.getAttribute("imageFileHref") ?? "";
          window.open(href, '_blank');
        })
      })
    }

    if (dialogEl) {
      dialogEl.addEventListener('click', (e) => e.stopPropagation());
    }

    if (backdropEl.length > 0) {
      backdropEl.forEach(el => {
        {
          el.addEventListener('click', (e) => {
            e.preventDefault();
            e.stopImmediatePropagation();
            this.closeModal();
          });


        }
      });
    }

    // if (confirmButton) {
    //   confirmButton.addEventListener('click', async (e) => {
    //     e.preventDefault();
    //     e.stopImmediatePropagation();

    //     const res = await this.updateStatusOfRecord(itemId, itemType, itemSource, "Approved");
    //     if (res) {

    //       if (itemType === "Share Your Thoughts") {
    //         const pointsCreated = await this.createShareYourThoughtsPoints(itemId, itemSource);
    //         if (pointsCreated) {
    //           const popupSuccess = modalContainer.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
    //           if (popupSuccess) {
    //             popupSuccess.style.display = "flex";
    //             const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
    //             actionBTNSuccess.forEach(btnSuccess => {
    //               btnSuccess.addEventListener('click', () => {
    //                 popupSuccess.style.display = "none";
    //                 this.closeModal();
    //                 this.setState({
    //                   loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
    //                   c2: 0,
    //                   c3: 0,
    //                   c4: 0
    //                 }, () => {
    //                   this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
    //                 });
    //                 //window.location.reload();
    //               });
    //             });
    //           }

    //           const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
    //           if (modalheader) {
    //             modalheader.style.display = "none";
    //           }

    //           const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
    //           if (modalbody) {
    //             modalbody.style.display = "none";
    //           }

    //           const modalactions = modalContainer.querySelector('.dynamiccrud-modal__actions') as HTMLElement | null;
    //           if (modalactions) {
    //             modalactions.style.display = "none";
    //           }
    //         }
    //         else {
    //           const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
    //           if (errorPopup) {
    //             const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
    //             if (errorDescription) {
    //               errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
    //             }
    //             errorPopup.style.display = "flex";

    //             const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
    //             const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

    //             [cancelBtn, closeBtn].forEach(btn => {
    //               btn?.addEventListener('click', () => {
    //                 errorPopup.style.display = "none";
    //               });
    //             });
    //           }

    //         }
    //         // if (!pointsCreated) {
    //         //   const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
    //         //   if (errorPopup) {
    //         //     const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
    //         //     if (errorDescription) {
    //         //       errorDescription.textContent = `The item was approved, but its Star Points record could not be created. ${this.errorCreateAndEdit}`;
    //         //     }
    //         //     errorPopup.style.display = "flex";
    //         //   }
    //         //   return;
    //         // }
    //       }
    //       else {
    //         const popupSuccess = modalContainer.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
    //         if (popupSuccess) {
    //           popupSuccess.style.display = "flex";
    //           const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
    //           actionBTNSuccess.forEach(btnSuccess => {
    //             btnSuccess.addEventListener('click', () => {
    //               popupSuccess.style.display = "none";
    //               this.closeModal();
    //               this.setState({
    //                 loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
    //                 c2: 0,
    //                 c3: 0,
    //                 c4: 0
    //               }, () => {
    //                 this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
    //               });
    //               //window.location.reload();
    //             });
    //           });
    //         }


    //         const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
    //         if (modalheader) {
    //           modalheader.style.display = "none";
    //         }

    //         const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
    //         if (modalbody) {
    //           modalbody.style.display = "none";
    //         }

    //         const modalactions = modalContainer.querySelector('.dynamiccrud-modal__actions') as HTMLElement | null;
    //         if (modalactions) {
    //           modalactions.style.display = "none";
    //         }
    //       }

    //       // Swal.fire({
    //       //   title: 'Success!',
    //       //   text: 'Item Approved successfully',
    //       //   icon: 'success',
    //       //   confirmButtonText: 'OK'
    //       // }).then(() => {
    //       //   this.closeModal();
    //       //   window.location.reload();
    //       // });
    //     }
    //     else {
    //       const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
    //       if (errorPopup) {
    //         const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
    //         if (errorDescription) {
    //           errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
    //         }
    //         errorPopup.style.display = "flex";

    //         const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
    //         const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

    //         [cancelBtn, closeBtn].forEach(btn => {
    //           btn?.addEventListener('click', () => {
    //             errorPopup.style.display = "none";
    //           });
    //         });
    //       }

    //       // Swal.fire({
    //       //   title: 'Error!',
    //       //   text: 'Please fix the errors above',
    //       //   icon: 'error',
    //       //   confirmButtonText: 'OK'
    //       // });
    //     }

    //   });
    // }


    // if (rejectButton) {
    //   rejectButton.addEventListener('click', async (e) => {
    //     e.preventDefault();
    //     e.stopImmediatePropagation();
    //     const res = await this.updateStatusOfRecord(itemId, itemType, itemSource, "Rejected");
    //     if (res) {
    //       const popupSuccess = modalContainer.querySelector('#RejectPopup') as HTMLElement | null;
    //       if (popupSuccess) {
    //         popupSuccess.style.display = "flex";
    //         const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
    //         actionBTNSuccess.forEach(btnSuccess => {
    //           btnSuccess.addEventListener('click', () => {
    //             popupSuccess.style.display = "none";
    //             this.closeModal();
    //             this.setState({
    //               loading2: true, selectedTab: 1, selectedStatus: 0, currentPage: 1, searchValue: "", selectedType: "All", c1: 0,
    //               c2: 0,
    //               c3: 0,
    //               c4: 0
    //             }, () => {
    //               this.fetchStatisticsData(this.state.token, this.state.selectedStatus, this.getSelectedLists());
    //             });
    //             //window.location.reload();
    //           });
    //         });
    //       }


    //       const modalheader = modalContainer.querySelector('.dynamiccrud-modal__header') as HTMLElement | null;
    //       if (modalheader) {
    //         modalheader.style.display = "none";
    //       }

    //       const modalbody = modalContainer.querySelector('.dynamiccrud-modal__body') as HTMLElement | null;
    //       if (modalbody) {
    //         modalbody.style.display = "none";
    //       }

    //       const modalactions = modalContainer.querySelector('.dynamiccrud-modal__actions') as HTMLElement | null;
    //       if (modalactions) {
    //         modalactions.style.display = "none";
    //       }

    //       // Swal.fire({
    //       //   title: 'Success!',
    //       //   text: 'Item Rejected successfully',
    //       //   icon: 'success',
    //       //   confirmButtonText: 'OK'
    //       // }).then(() => {
    //       //   this.closeModal();
    //       //   window.location.reload();
    //       // });
    //     }
    //     else {
    //       const errorPopup = modalContainer.querySelector('#ErrorPopup') as HTMLElement | null;
    //       if (errorPopup) {
    //         const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
    //         if (errorDescription) {
    //           errorDescription.textContent = `Please fix the errors above ${this.errorCreateAndEdit}`;
    //         }
    //         errorPopup.style.display = "flex";

    //         const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
    //         const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

    //         [cancelBtn, closeBtn].forEach(btn => {
    //           btn?.addEventListener('click', () => {
    //             errorPopup.style.display = "none";
    //           });
    //         });
    //       }
    //       // Swal.fire({
    //       //   title: 'Error!',
    //       //   text: 'Please fix the errors above',
    //       //   icon: 'error',
    //       //   confirmButtonText: 'OK'
    //       // });
    //     }

    //   });
    // }

    if (PreviewBTN) {
      PreviewBTN.addEventListener('click', () => {
        window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSource === "/It" ? itemSource + "/" : itemSource}${selectedLink?.link}${itemId}`, '_blank');
      });
    }


    this.initialUrl = window.location.href;
    // window.addEventListener('hashchange', this.closeModal);
    this.urlCheckInterval = setInterval(() => {
      if (window.location.href !== this.initialUrl && window.location.href.indexOf("#upload") < 0 && window.location.href.indexOf("#globe") < 0) {
        this.closeModal();
      }
    }, 0);
  }

  public closeModal(): void {

    // Reset loading state before closing
    this.resetFormLoadingState();

    if (this.surveyCreationMount) {
      ReactDOM.unmountComponentAtNode(this.surveyCreationMount);
      this.surveyCreationMount = null;
    }

    // Reset Arabic override so the next modal opens with the correct language
    // this.runtimeArabicOverride = null;

    this.tinyMCEContentCache.clear();

    this.activeRichTextRoots.forEach((mountPoint) => {
      ReactDOM.unmountComponentAtNode(mountPoint);
    });
    this.activeRichTextRoots.clear();

    // 3. Cleanup calendar containers
    const calendarContainers = document.querySelectorAll('.dahc-calendar-container');
    calendarContainers.forEach(container => (container as HTMLElement).remove());

    [this.modalContainer, this.deleteModalContainer].forEach(container => {
      if (!container) return;
      container.querySelectorAll('.dynamic-filepicker-host').forEach(host => {
        ReactDOM.unmountComponentAtNode(host);
      });
    });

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


    this.selectedThumbnail = [];

    window.removeEventListener('hashchange', this.closeModal);
    if (this.urlCheckInterval) {
      clearInterval(this.urlCheckInterval);
    }
  }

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

  private async updateStatusOfRecord(itemId: string, itemType: string | null, itemSource: string, status: string): Promise<boolean> {

    try {
      const url = `${this.props.context.pageContext.web.absoluteUrl}${(itemSource !== "" ? `${itemSource}` : "")}/_api/web/lists/getbytitle('${itemType}')/items(${itemId})`;
      let body;
      if (status === "Approved") {
        body = JSON.stringify({
          ProcessStatus: status,
          ProcessApprovedBy: this.props.context.pageContext.user.displayName,
          ProcessApprovedOn: new Date().toISOString()
        });
      }
      else {
        body = JSON.stringify({
          ProcessStatus: status,
        });
      }

      const options: ISPHttpClientOptions = {
        headers: {
          "Accept": "application/json;odata=nometadata",
          "Content-Type": "application/json;odata=nometadata",
          "IF-MATCH": "*",          // overwrite regardless of version
          "X-HTTP-Method": "MERGE"  // update
        },
        body
      };

      const response = await this.props.context.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        options
      );

      if (!response.ok) {
        const error = await response.text();

        console.log(`SharePoint error: ${error}`);
        return false;
      }



      return true;

    }
    catch (error) {
      console.log("From Update Status Function", error);
      return false;
    }

  }

  private async getListFormFields(listTitle: string, listSource: string): Promise<IFormField[]> {

    /* ===========================
       1️⃣ Get fields directly from the list
       (REST-safe, no 404)
    ============================ */
    const fieldsRes = await fetch(
      `${this.baseSiteUrl}/English${listSource}/_api/web/lists/getByTitle('${listTitle}')/Fields` +
      `?$select = InternalName, Title, TypeAsString, Required, Hidden, ReadOnlyField, ` +
      `DefaultValue, Choices, LookupList, LookupWebId, LookupField, ` +
      `AllowMultipleValues, RelationshipDeleteBehavior, ` +
      `MinimumValue, MaximumValue,MaxLength,RichText,DisplayFormat,NumberOfLines, SchemaXml` +
      `&$filter=Hidden eq false and ReadOnlyField eq false and Group ne '_Hidden'`,
      {
        method: "GET",
        headers: {
          "Accept": "application/json;odata=nometadata"
        },
        credentials: "same-origin"
      }
    );

    let fields = (await fieldsRes.json()).value;
    //&& f.TypeAsString !== "Thumbnail"
    //&& f.InternalName !== "RhapsodyId" && f.InternalName !== "AnnouncementSystemID" && f.InternalName !== "ApprovedBy" && f.InternalName !== "SourceItemUrl" && f.InternalName !== "ImageUrl" && f.InternalName !== "ApprovalStatus" && f.InternalName !== "ApprovedOn" && f.InternalName !== "SourceItemId" && f.InternalName !== "SourceSiteUrl" && f.InternalName !== "SourceWorkspace"
    //fields = fields.filter((f: any) => f.TypeAsString !== "Attachments" && f.TypeAsString !== "Computed" && f.InternalName !== "ProcessApprovedOn" && f.InternalName !== "ProcessStatus" && f.InternalName !== "ProcessApprovedBy"); // Exclude attachments and file fields for now, can be added later if needed

    /* ===========================
       2️⃣ Build final form model
    ============================ */

    const finalFields: IFormField[] = fields
      .filter((field: any) => field.InternalName !== "IsSynced")
      .map((field: any) => {

        const isLookup =
          field.TypeAsString === "Lookup" ||
          field.TypeAsString === "LookupMulti";

        //const lookupItems = isLookup ? this.loadLookupItems(field.LookupList.replace(/[\{\}]/g, ''), field.LookupField) : [];

        return {
          internalName: field.InternalName,
          title: field.Title,
          type: field.TypeAsString,

          required: (field.InternalName === "Title" && listTitle === "Upcoming Events") ? true : field.Required === true,
          readOnly: field.ReadOnlyField === true,
          hidden: field.Hidden === true,
          defaultValue: field.DefaultValue,

          // Choice
          choices: field.Choices ?? [],

          // Lookup
          isLookup,
          lookupListId: isLookup ? field.LookupList.replace(/[\{\}]/g, '') : undefined,
          lookupWebId: isLookup ? field.LookupWebId.replace(/[\{\}]/g, '') : undefined,
          lookupField: isLookup ? field.LookupField.replace(/[\{\}]/g, '') : undefined,
          allowMultipleValues: isLookup ? field.AllowMultipleValues : undefined,
          relationshipDeleteBehavior: isLookup
            ? field.RelationshipDeleteBehavior
            : undefined,
          lookupItems: [],

          // Number / Currency
          min: field.MinimumValue,
          max: field.MaximumValue,

          maxLength: field.MaxLength,
          isRichText: field.RichText === true,

          schemaXml: field.SchemaXml,
          displayFormat: field.DisplayFormat,
          NumberOfLines: field.NumberOfLines,
          ValidationFormula: field.ValidationFormula ?? "",
          ValidationMessage: field.ValidationMessage ?? "",
        };
      });



    await Promise.all(
      finalFields.map(async (field) => {
        if (field.isLookup && field.lookupListId && field.lookupField) {
          field.lookupItems = await this.loadLookupItems(
            field.lookupListId,
            field.lookupField,
            listSource
          );
        }
      })
    );

    return finalFields;
  }

  private async loadLookupItems(lookupListId: string, lookupField: string, listSource: string): Promise<ILookupItem[]> {

    const res = await fetch(
      `${this.baseSiteUrl}/English${listSource}/_api/web/lists(guid'${lookupListId}')/items` +
      `?$select= Id,${lookupField}&$orderby=${lookupField} `,
      {
        method: "GET",
        headers: { "Accept": "application/json;odata=nometadata" },
        credentials: "same-origin"
      }
    );

    const items = (await res.json()).value;

    return items.map((i: any) => ({
      id: i.Id,
      text: i[lookupField]
    }));
  }

  private async getItemData(itemId: string, itemType: string | null, itemSource: string): Promise<any> {

    try {
      const res = await fetch(
        `${this.baseSiteUrl}/English${(itemSource !== "" ? `${itemSource}` : "")}/_api/web/lists/getByTitle('${itemType}')/items(${itemId})`,
        {
          method: "GET",
          headers: { "Accept": "application/json;odata=nometadata" },
          credentials: "same-origin"
        }
      );

      return await res.json();
    }
    catch (error) {
      console.log("From Get Item Data Function", error);
      return null;
    }

  }

  private getListValidationRule(
    listName: string,
    itemSource: string
  ): { ValidationFormula?: string; ValidationMessage?: string } | undefined {
    const source = itemSource.replace(/\/+$/, "").toLowerCase();
    const lists = source === "/it"
      ? this.state.accessibleITWorkSpaceLists
      : source === "/hr"
        ? this.state.accessibleHRWorkSpaceLists
        : this.state.accessibleLists;

    return lists.find(item => item.ListTitle.toLowerCase() === listName.toLowerCase());
  }

  private collectValidationFieldValues(
    selectedListFields: listFieldsOBJ | undefined,
    modalContainer: HTMLElement
  ): Map<string, unknown> {
    const values = new Map<string, unknown>();
    const elements = Array.from(modalContainer.querySelectorAll<HTMLElement>("[id]"));

    selectedListFields?.listFields.forEach(field => {
      const element = elements.find(candidate => candidate.id === field.internalName);
      let value: unknown = "";

      if (field.type === "Note" && field.isRichText) {
        const editor = elements.find(candidate => candidate.id === `richtext-mount-${field.internalName}`)
          ?.querySelector(".ql-editor");
        value = editor?.textContent ?? "";
      } else if (field.type === "UserMulti" && element) {
        value = element.closest(".mb-3")?.querySelector(".dynamic-user-picker__chips")?.textContent?.trim() ?? "";
      } else if (element instanceof HTMLSelectElement && field.allowMultipleValues) {
        value = Array.from(element.selectedOptions).map(option => option.value).join(";#");
      } else if (element instanceof HTMLInputElement && field.type.toLowerCase() === "boolean") {
        value = element.checked;
      } else if (element && "value" in element) {
        value = (element as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement).value;
      } else if (element) {
        value = element.textContent?.trim() ?? "";
      }

      const type = field.type.toLowerCase();
      if (value !== "" && (type.indexOf("number") >= 0 || type.indexOf("currency") >= 0)) {
        const numericValue = Number(value);
        value = Number.isFinite(numericValue) ? numericValue : value;
      } else if (value !== "" && (type.indexOf("date") >= 0 || type.indexOf("time") >= 0)) {
        const dateValue = new Date(String(value));
        value = Number.isNaN(dateValue.getTime()) ? value : dateValue;
      }

      values.set(field.internalName.toLowerCase(), value);
      values.set(field.title.toLowerCase(), value);
    });

    return values;
  }

  private evaluateListValidationFormula(
    formula: string,
    fieldValues: Map<string, unknown>
  ): { supported: boolean; valid?: boolean } {
    type FormulaToken = {
      kind: "number" | "string" | "date" | "field" | "identifier" | "operator" | "punctuation";
      value: string;
    };

    try {
      const tokens: FormulaToken[] = [];
      let remaining = formula.trim().replace(/^=/, "").trim();

      while (remaining.length > 0) {
        const whitespace = remaining.match(/^\s+/);
        if (whitespace) {
          remaining = remaining.slice(whitespace[0].length);
          continue;
        }

        const field = remaining.match(/^\[([^\]]+)\]/);
        if (field) {
          tokens.push({ kind: "field", value: field[1] });
          remaining = remaining.slice(field[0].length);
          continue;
        }

        const quoted = remaining.match(/^"((?:""|[^"])*)"|^'((?:''|[^'])*)'/);
        if (quoted) {
          const value = (quoted[1] !== undefined ? quoted[1].replace(/""/g, '"') : quoted[2].replace(/''/g, "'"));
          tokens.push({ kind: "string", value });
          remaining = remaining.slice(quoted[0].length);
          continue;
        }

        const dateLiteral = remaining.match(/^#([^#]+)#/);
        if (dateLiteral) {
          tokens.push({ kind: "date", value: dateLiteral[1] });
          remaining = remaining.slice(dateLiteral[0].length);
          continue;
        }

        const number = remaining.match(/^\d+(?:\.\d+)?/);
        if (number) {
          tokens.push({ kind: "number", value: number[0] });
          remaining = remaining.slice(number[0].length);
          continue;
        }

        const identifier = remaining.match(/^[A-Za-z_][A-Za-z0-9_.]*/);
        if (identifier) {
          tokens.push({ kind: "identifier", value: identifier[0] });
          remaining = remaining.slice(identifier[0].length);
          continue;
        }

        const operator = remaining.match(/^(?:<=|>=|<>|!=|==|[=<>+\-*/&])/);
        if (operator) {
          tokens.push({ kind: "operator", value: operator[0] });
          remaining = remaining.slice(operator[0].length);
          continue;
        }

        const punctuation = remaining.match(/^[(),;]/);
        if (punctuation) {
          tokens.push({ kind: "punctuation", value: punctuation[0] });
          remaining = remaining.slice(punctuation[0].length);
          continue;
        }

        return { supported: false };
      }

      let position = 0;
      const peek = (): FormulaToken | undefined => tokens[position];
      const consume = (): FormulaToken => {
        const token = tokens[position++];
        if (!token) {
          throw new Error("Unexpected end of formula.");
        }
        return token;
      };
      const isKeyword = (keyword: string): boolean =>
        peek()?.kind === "identifier" && peek()?.value.toUpperCase() === keyword;
      const acceptKeyword = (keyword: string): boolean => {
        if (!isKeyword(keyword)) {
          return false;
        }
        position++;
        return true;
      };
      const acceptOperator = (operator: string): boolean => {
        if (peek()?.kind !== "operator" || peek()?.value !== operator) {
          return false;
        }
        position++;
        return true;
      };
      const acceptPunctuation = (punctuation: string): boolean => {
        if (peek()?.kind !== "punctuation" || peek()?.value !== punctuation) {
          return false;
        }
        position++;
        return true;
      };
      const toBoolean = (value: unknown): boolean => {
        if (typeof value === "boolean") {
          return value;
        }
        if (typeof value === "number") {
          return value !== 0;
        }
        return value !== null && value !== undefined && String(value).trim() !== "" && String(value).toLowerCase() !== "false";
      };
      const toNumber = (value: unknown): number => {
        const numberValue = value instanceof Date ? value.getTime() : Number(value);
        if (!Number.isFinite(numberValue)) {
          throw new Error("A formula value is not numeric.");
        }
        return numberValue;
      };
      const asDate = (value: unknown): number | undefined => {
        if (value instanceof Date) {
          return value.getTime();
        }
        if (typeof value === "string" && value.trim() !== "") {
          const dateValue = new Date(value);
          return Number.isNaN(dateValue.getTime()) ? undefined : dateValue.getTime();
        }
        return undefined;
      };
      const areEqual = (left: unknown, right: unknown): boolean => {
        if ((left === "" || left === null || left === undefined) &&
          (right === "" || right === null || right === undefined)) {
          return true;
        }
        if (typeof left === "number" && typeof right === "number") {
          return left === right;
        }
        const leftDate = asDate(left);
        const rightDate = asDate(right);
        if (leftDate !== undefined && rightDate !== undefined && (left instanceof Date || right instanceof Date)) {
          return leftDate === rightDate;
        }
        return String(left).toLowerCase() === String(right).toLowerCase();
      };
      const compare = (left: unknown, right: unknown): number => {
        if (typeof left === "number" && typeof right === "number") {
          return left - right;
        }
        const leftDate = asDate(left);
        const rightDate = asDate(right);
        if (leftDate !== undefined && rightDate !== undefined && (left instanceof Date || right instanceof Date)) {
          return leftDate - rightDate;
        }
        return String(left).toLowerCase().localeCompare(String(right).toLowerCase());
      };

      const parseExpression = (): unknown => parseOr();
      const parseOr = (): unknown => {
        let value = parseAnd();
        while (acceptKeyword("OR") || acceptOperator("||")) {
          const right = parseAnd();
          value = toBoolean(value) || toBoolean(right);
        }
        return value;
      };
      const parseAnd = (): unknown => {
        let value = parseComparison();
        while (acceptKeyword("AND") || acceptOperator("&&")) {
          const right = parseComparison();
          value = toBoolean(value) && toBoolean(right);
        }
        return value;
      };
      const parseComparison = (): unknown => {
        let value = parseConcatenation();
        while (peek()?.kind === "operator" && ["=", "==", "!=", "<>", "<", ">", "<=", ">="].indexOf(peek()!.value) >= 0) {
          const operator = consume().value;
          const right = parseConcatenation();
          const comparison = compare(value, right);
          switch (operator) {
            case "=":
            case "==":
              value = areEqual(value, right);
              break;
            case "!=":
            case "<>":
              value = !areEqual(value, right);
              break;
            case "<":
              value = comparison < 0;
              break;
            case ">":
              value = comparison > 0;
              break;
            case "<=":
              value = comparison <= 0;
              break;
            case ">=":
              value = comparison >= 0;
              break;
          }
        }
        return value;
      };
      const parseConcatenation = (): unknown => {
        let value = parseAdditive();
        while (acceptOperator("&")) {
          value = String(value ?? "") + String(parseAdditive() ?? "");
        }
        return value;
      };
      const parseAdditive = (): unknown => {
        let value = parseMultiplicative();
        while (peek()?.kind === "operator" && (peek()?.value === "+" || peek()?.value === "-")) {
          const operator = consume().value;
          const right = parseMultiplicative();
          value = operator === "+" ? toNumber(value) + toNumber(right) : toNumber(value) - toNumber(right);
        }
        return value;
      };
      const parseMultiplicative = (): unknown => {
        let value = parseUnary();
        while (peek()?.kind === "operator" && (peek()?.value === "*" || peek()?.value === "/")) {
          const operator = consume().value;
          const right = toNumber(parseUnary());
          value = operator === "*" ? toNumber(value) * right : toNumber(value) / right;
        }
        return value;
      };
      const parseUnary = (): unknown => {
        if (acceptKeyword("NOT")) {
          return !toBoolean(parseUnary());
        }
        if (acceptOperator("-")) {
          return -toNumber(parseUnary());
        }
        if (acceptOperator("+")) {
          return toNumber(parseUnary());
        }
        return parsePrimary();
      };
      const parseFunction = (name: string): unknown => {
        if (!acceptPunctuation("(")) {
          throw new Error("Expected function arguments.");
        }
        const functionName = name.toUpperCase();

        if (functionName === "ISERROR") {
          let closingIndex = -1;
          let nestingLevel = 0;
          for (let index = position; index < tokens.length; index++) {
            if (tokens[index].kind === "punctuation" && tokens[index].value === "(") {
              nestingLevel++;
            } else if (tokens[index].kind === "punctuation" && tokens[index].value === ")") {
              if (nestingLevel === 0) {
                closingIndex = index;
                break;
              }
              nestingLevel--;
            }
          }

          if (closingIndex < 0) {
            throw new Error("Expected closing parenthesis.");
          }

          try {
            parseExpression();
            if (position !== closingIndex) {
              throw new Error("ISERROR requires one argument.");
            }
            position = closingIndex + 1;
            return false;
          } catch (error) {
            position = closingIndex + 1;
            return true;
          }
        }

        const args: unknown[] = [];
        if (!acceptPunctuation(")")) {
          do {
            args.push(parseExpression());
          } while (acceptPunctuation(",") || acceptPunctuation(";"));
          if (!acceptPunctuation(")")) {
            throw new Error("Expected closing parenthesis.");
          }
        }

        switch (functionName) {
          case "AND":
            return args.length > 0 && args.every(toBoolean);
          case "OR":
            return args.some(toBoolean);
          case "NOT":
            if (args.length !== 1) { throw new Error("NOT requires one argument."); }
            return !toBoolean(args[0]);
          case "IF":
            if (args.length !== 3) { throw new Error("IF requires three arguments."); }
            return toBoolean(args[0]) ? args[1] : args[2];
          case "LEN":
            if (args.length !== 1) { throw new Error("LEN requires one argument."); }
            return String(args[0] ?? "").length;
          case "ISBLANK":
          case "ISNULL":
            if (args.length !== 1) { throw new Error(`${functionName} requires one argument.`); }
            return args[0] === null || args[0] === undefined || String(args[0]).trim() === "";
          case "ISNUMBER":
            return args.length === 1 && String(args[0]).trim() !== "" && Number.isFinite(Number(args[0]));
          case "ABS":
            return Math.abs(toNumber(args[0]));
          case "INT":
            return Math.floor(toNumber(args[0]));
          case "ROUND":
            return Number(toNumber(args[0]).toFixed(args.length > 1 ? toNumber(args[1]) : 0));
          case "MOD":
            return toNumber(args[0]) % toNumber(args[1]);
          case "VALUE":
            return toNumber(args[0]);
          case "DATE":
            if (args.length !== 3) { throw new Error("DATE requires three arguments."); }
            return new Date(toNumber(args[0]), toNumber(args[1]) - 1, toNumber(args[2]));
          case "TODAY": {
            const today = new Date();
            return new Date(today.getFullYear(), today.getMonth(), today.getDate());
          }
          case "NOW":
            return new Date();
          case "LEFT":
            return String(args[0] ?? "").slice(0, args.length > 1 ? toNumber(args[1]) : 1);
          case "RIGHT": {
            const text = String(args[0] ?? "");
            const count = args.length > 1 ? toNumber(args[1]) : 1;
            return text.slice(Math.max(0, text.length - count));
          }
          case "MID":
            return String(args[0] ?? "").substr(toNumber(args[1]) - 1, toNumber(args[2]));
          case "FIND":
          case "SEARCH": {
            const haystack = String(args[1] ?? "");
            const needle = String(args[0] ?? "");
            const start = args.length > 2 ? Math.max(0, toNumber(args[2]) - 1) : 0;
            const index = functionName === "SEARCH"
              ? haystack.toLowerCase().indexOf(needle.toLowerCase(), start)
              : haystack.indexOf(needle, start);
            if (index < 0) { throw new Error(`${functionName} value was not found.`); }
            return index + 1;
          }
          case "EXACT":
            return args.length === 2 && String(args[0]) === String(args[1]);
          case "LOWER":
            return String(args[0] ?? "").toLowerCase();
          case "UPPER":
            return String(args[0] ?? "").toUpperCase();
          case "TRIM":
            return String(args[0] ?? "").trim().replace(/\s+/g, " ");
          case "CONCATENATE":
            return args.map(argument => String(argument ?? "")).join("");
          case "SUM":
            return args.reduce<number>((total, argument) => total + toNumber(argument), 0);
          case "MIN":
            return Math.min(...args.map(toNumber));
          case "MAX":
            return Math.max(...args.map(toNumber));
          case "COUNT":
            return args.filter(argument => String(argument).trim() !== "" && Number.isFinite(Number(argument))).length;
          default:
            throw new Error(`Unsupported function: ${name}`);
        }
      };
      const parsePrimary = (): unknown => {
        const token = consume();
        if (token.kind === "number") {
          return Number(token.value);
        }
        if (token.kind === "string") {
          return token.value;
        }
        if (token.kind === "date") {
          const dateValue = new Date(token.value);
          if (Number.isNaN(dateValue.getTime())) {
            throw new Error("Invalid date literal.");
          }
          return dateValue;
        }
        if (token.kind === "field") {
          const value = fieldValues.get(token.value.toLowerCase());
          if (value === undefined && !fieldValues.has(token.value.toLowerCase())) {
            throw new Error(`Unknown field: ${token.value}`);
          }
          return value;
        }
        if (token.kind === "identifier") {
          const identifier = token.value.toUpperCase();
          if (identifier === "TRUE") { return true; }
          if (identifier === "FALSE") { return false; }
          if (peek()?.kind === "punctuation" && peek()?.value === "(") {
            return parseFunction(token.value);
          }
          const fieldName = token.value.toLowerCase();
          if (fieldValues.has(fieldName)) {
            return fieldValues.get(fieldName);
          }
          throw new Error(`Unknown identifier: ${token.value}`);
        }
        if (token.kind === "punctuation" && token.value === "(") {
          const value = parseExpression();
          if (!acceptPunctuation(")")) {
            throw new Error("Expected closing parenthesis.");
          }
          return value;
        }
        throw new Error("Unexpected token in formula.");
      };

      const result = parseExpression();
      if (position !== tokens.length) {
        return { supported: false };
      }
      return { supported: true, valid: toBoolean(result) };
    } catch (error) {
      console.warn("Could not evaluate SharePoint list validation formula in the browser.", error);
      return { supported: false };
    }
  }

  private setListValidationMessage(
    modalContainer: HTMLElement,
    message: string
  ): void {

    console.log("Setting list validation message:", message);
    const modalBody = modalContainer.querySelector(".dynamiccrud-modal__body") as HTMLElement | null;
    const parent = modalBody || modalContainer;
    let messageElement = parent.querySelector(".dynamic-list-validation-message") as HTMLDivElement | null;

    if (!messageElement) {
      messageElement = document.createElement("div");
      messageElement.className = "dynamic-list-validation-message";
      messageElement.style.margin = "0 0 1rem";
      messageElement.style.padding = "0.75rem 1rem";
      messageElement.setAttribute("role", "alert");
      parent.insertBefore(messageElement, parent.firstChild);
    }

    if (!message) {
      messageElement.style.display = "none";
      messageElement.textContent = "";
      return;
    }

    messageElement.textContent = message;
    messageElement.style.display = "block";
    messageElement.style.color = "#a4262c";
    messageElement.style.backgroundColor = "#fde7e9";
    messageElement.setAttribute("role", "alert");
    messageElement.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  private checkValidation(
    selectedListFields: listFieldsOBJ | undefined,
    list: string,
    validationFormula: string | undefined,
    validationMessage: string | undefined,
    modalContainer: HTMLElement
  ): boolean {


    var v = true;
    for (const field of selectedListFields?.listFields || []) {

      // selectedListFields?.listFields.forEach(field => {

      var selectedfield = document.querySelector(`[id="${field.internalName}"]`) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | HTMLElement | null;

      if (field.required && selectedfield) {
        if (field.type === "UserMulti") {
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          const ifHasUsers = container?.querySelector(".dynamic-user-picker__chips")?.children.length;
          if (ifHasUsers && ifHasUsers > 0) {
            if (errorDiv) {
              errorDiv.style.display = "none";
            }
          }
          else {
            if (errorDiv) {
              errorDiv.style.display = "flex";
            }
            if (v)
              errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
            v = false;
          }



          // const hasSelection = (selectedfield as HTMLInputElement).value.trim() !== '';
          // const pickerControl = selectedfield.closest('.dynamic-user-multi-field')?.querySelector('.dynamic-user-picker__control') as HTMLElement | null;
          // const errorDiv = selectedfield.closest('.dynamic-user-multi-field')?.querySelector('.dynamic-error') as HTMLDivElement | null;
          // pickerControl?.classList.toggle('field-has-error', !hasSelection);
          // if (errorDiv) {
          //   errorDiv.style.display = hasSelection ? 'none' : 'flex';
          // }
          // if (!hasSelection) {
          //   if (v) {
          //     errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
          //   }
          //   v = false;
          // }
        }
        else if (field.type === "URL") {
          var isVaildURL = this.isValidUrl((selectedfield as HTMLInputElement | HTMLSelectElement).value);
          if (!isVaildURL) {
            selectedfield.classList.add("field-has-error");
            const container = selectedfield.closest(".mb-3");
            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "flex";
            }
            if (v)
              errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
            v = false;

          }
          else {
            selectedfield.classList.remove("field-has-error");
            const container = selectedfield.closest(".mb-3");
            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "none";
            }
          }
        }
        else if (field.type === "Choice" || field.type === "Lookup" || field.type === "LookupMulti") {
          if ((selectedfield as HTMLInputElement | HTMLSelectElement).value === "" || (selectedfield as HTMLInputElement | HTMLSelectElement).value === null || (selectedfield as HTMLInputElement | HTMLSelectElement).value === undefined || (field.allowMultipleValues && (selectedfield as HTMLSelectElement).selectedOptions.length === 0)) {
            const container = selectedfield.closest(".mb-3");

            const selectedCustomDropDown = container?.querySelector(".custom-dropdown__button") as HTMLDivElement | HTMLButtonElement | null;
            if (selectedCustomDropDown) {
              selectedCustomDropDown.classList.add("field-has-error");
            }

            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "flex";
            }
            if (v)
              errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
            v = false;
          }
          else {
            const container = selectedfield.closest(".mb-3");

            const selectedCustomDropDown = container?.querySelector(".custom-dropdown__button") as HTMLDivElement | null;
            if (selectedCustomDropDown) {
              selectedCustomDropDown.classList.remove("field-has-error");
            }

            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "none";
            }
          }
        }
        else if (field.type === "Thumbnail") {
          var selectedimageThumbnail = this.selectedThumbnail.find(t => t.fieldInternalName === field.internalName);
          if (selectedimageThumbnail && selectedimageThumbnail.file) {
            var selectederrorMessage = selectedfield.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (selectederrorMessage)
              selectederrorMessage.style.display = "none";
          }
          else {
            const selectederrorMessage = selectedfield.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (selectederrorMessage)
              selectederrorMessage.style.display = "flex";
            if (v)
              selectederrorMessage?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
            v = false;
          }
        }
        else if (field.type === "Note" && field.isRichText) {

          var isEmpty = document.querySelector(`#richtext-mount-${field.internalName} .quill .ql-container .ql-editor`)?.classList.contains("ql-blank");
          if (isEmpty) {
            selectedfield.classList.add("field-has-error");

            const container = selectedfield.closest(".mb-3");
            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "flex";
            }


            if (v)
              errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
            v = false;

          }
          else {
            selectedfield.classList.remove("field-has-error");
            const container = selectedfield.closest(".mb-3");
            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "none";
            }
          }
        }
        else if ((selectedfield as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement).value.trim() === "" || (selectedfield as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement).value === null) {

          selectedfield.classList.add("field-has-error");
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          if (v)
            errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
          v = false;
        }
        else {
          selectedfield.classList.remove("field-has-error");
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }
        }


      }
      else if (selectedfield) {
        if (field.type === "URL" && (selectedfield as HTMLInputElement | HTMLSelectElement).value !== "") {
          var isVaildURL = this.isValidUrl((selectedfield as HTMLInputElement).value);
          if (!isVaildURL) {
            selectedfield.classList.add("field-has-error");

            const container = selectedfield.closest(".mb-3");
            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "flex";
            }
            if (v)
              errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
            v = false;
          }
          else {
            selectedfield.classList.remove("field-has-error");
            const container = selectedfield.closest(".mb-3");
            const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
            if (errorDiv) {
              errorDiv.style.display = "none";
            }
          }
        }
      }




      if (field.ValidationFormula && field.ValidationFormula.trim() !== "") {
        const result = this.evaluateListValidationFormula(
          field.ValidationFormula,
          this.collectValidationFieldValues(selectedListFields, modalContainer)
        );

        console.log(result);
        if (!result.supported) {
          console.log("Validation formula not supported", field.ValidationMessage);
          this.setListValidationMessage(
            modalContainer,
            field.ValidationMessage || "This list's validation formula could not be evaluated. Submission was stopped."
          );
          v = false;
          break;
        } else if (!result.valid) {

          this.setListValidationMessage(
            modalContainer,
            field.ValidationMessage || "The list validation formula was not satisfied."
          );
          v = false;
          break;
        } else {
          this.setListValidationMessage(modalContainer, "");
        }
      }
      else {
        this.setListValidationMessage(modalContainer, "");
      }
    }

    if (!v)
      return v;


    if (list === "Announcements" && v === true) {
      var startDateField = document.querySelector(`#Date`) as HTMLInputElement | null;
      var endDateField = document.querySelector(`#ExpiryDate`) as HTMLInputElement | null;




      if (startDateField && endDateField) {

        //|| this.isSameDate(new Date(startDateField.value), new Date(endDateField.value))
        if (!(new Date(endDateField.value) > new Date(startDateField.value))) {
          startDateField.classList.add("field-has-error");
          endDateField.classList.add("field-has-error");


          startDateField.classList.add("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          if (v)
            errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });


          endDateField.classList.add("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "flex";
          }


          v = false;
        }
        else {
          startDateField.classList.remove("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }

          endDateField.classList.remove("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "none";
          }
        }

      }
    }
    else if (list === "Upcoming Events" && v === true) {
      var startDateField = document.querySelector(`#StartDate`) as HTMLInputElement | null;
      var endDateField = document.querySelector(`#EndDate`) as HTMLInputElement | null;




      if (startDateField && endDateField) {

        //|| this.isSameDate(new Date(startDateField.value), new Date(endDateField.value))
        if (!(new Date(endDateField.value) > new Date(startDateField.value))) {
          startDateField.classList.add("field-has-error");
          endDateField.classList.add("field-has-error");


          startDateField.classList.add("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          if (v)
            errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });


          endDateField.classList.add("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "flex";
          }


          v = false;
        }
        else {
          startDateField.classList.remove("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }

          endDateField.classList.remove("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "none";
          }
        }

      }
    }


    if (validationFormula && validationFormula.trim() !== "") {
      const result = this.evaluateListValidationFormula(
        validationFormula,
        this.collectValidationFieldValues(selectedListFields, modalContainer)
      );

      if (!result.supported) {
        this.setListValidationMessage(
          modalContainer,
          validationMessage || "This list's validation formula could not be evaluated. Submission was stopped."
        );
        v = false;
      } else if (!result.valid) {
        this.setListValidationMessage(
          modalContainer,
          validationMessage || "The list validation formula was not satisfied."
        );
        v = false;
      } else {
        this.setListValidationMessage(modalContainer, "");
      }
    } else {
      this.setListValidationMessage(modalContainer, "");
    }

    return v;
  }


  private checkValidationOnChange(field: IFormField, selectedfield: HTMLInputElement | HTMLSelectElement | HTMLElement | null, list: string): void {


    // var field =
    // var selectedfield =s document.querySelector(`[id="${field.internalName}"]`) as HTMLInputElement | HTMLSelectElement | HTMLElement | null;
    //var v = true;
    if (field.required && selectedfield) {
      if (field.type === "UserMulti") {
        const container = selectedfield.closest(".mb-3");
        const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
        const ifHasUsers = container?.querySelector(".dynamic-user-picker__chips")?.children.length;
        if (ifHasUsers && ifHasUsers > 0) {
          if (errorDiv) {
            errorDiv.style.display = "none";
          }
        }
        else {
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          // if (v)
          //   errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
          //v = false;
        }

        // const hasSelection = (selectedfield as HTMLInputElement).value.trim() !== '';
        // const pickerControl = selectedfield.closest('.dynamic-user-multi-field')?.querySelector('.dynamic-user-picker__control') as HTMLElement | null;
        // const errorDiv = selectedfield.closest('.dynamic-user-multi-field')?.querySelector('.dynamic-error') as HTMLDivElement | null;
        // pickerControl?.classList.toggle('field-has-error', !hasSelection);
        // if (errorDiv) {
        //   errorDiv.style.display = hasSelection ? 'none' : 'flex';
        // }
      }
      else if (field.type === "URL") {
        var isVaildURL = this.isValidUrl((selectedfield as HTMLInputElement | HTMLSelectElement).value);
        if (!isVaildURL) {
          selectedfield.classList.add("field-has-error");
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          //v = false;
        }
        else {
          selectedfield.classList.remove("field-has-error");
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }
        }
      }
      else if (field.type === "Choice" || field.type === "Lookup" || field.type === "LookupMulti") {
        if ((selectedfield as HTMLInputElement | HTMLSelectElement).value === "" || (selectedfield as HTMLInputElement | HTMLSelectElement).value === null || (selectedfield as HTMLInputElement | HTMLSelectElement).value === undefined || (field.allowMultipleValues && (selectedfield as HTMLSelectElement).selectedOptions.length === 0)) {
          const container = selectedfield.closest(".mb-3");

          const selectedCustomDropDown = container?.querySelector(".custom-dropdown__button") as HTMLDivElement | null;
          if (selectedCustomDropDown) {
            selectedCustomDropDown.classList.add("field-has-error");
          }

          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          //v = false;
        }
        else {
          const container = selectedfield.closest(".mb-3");

          const selectedCustomDropDown = container?.querySelector(".custom-dropdown__button") as HTMLDivElement | null;
          if (selectedCustomDropDown) {
            selectedCustomDropDown.classList.remove("field-has-error");
          }

          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }
        }
      }
      else if (field.type === "Thumbnail") {
        var selectedimageThumbnail = this.selectedThumbnail.find(t => t.fieldInternalName === field.internalName);
        if (selectedimageThumbnail && selectedimageThumbnail.file) {
          var selectederrorMessage = selectedfield.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (selectederrorMessage)
            selectederrorMessage.style.display = "none";
        }
        else {
          const selectederrorMessage = selectedfield.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (selectederrorMessage)
            selectederrorMessage.style.display = "flex";
          //v = false;
        }
      }
      else if (field.type === "Note" && field.isRichText) {

        var isEmpty = document.querySelector(`#richtext-mount-${field.internalName} .quill .ql-container .ql-editor`)?.classList.contains("ql-blank");
        if (isEmpty) {
          selectedfield.classList.add("field-has-error");

          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          //v = false;

        }
        else {
          selectedfield.classList.remove("field-has-error");
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }
        }
      }
      else if ((selectedfield as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement).value.trim() === "" || (selectedfield as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement).value === null) {

        selectedfield.classList.add("field-has-error");
        const container = selectedfield.closest(".mb-3");
        const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
        if (errorDiv) {
          errorDiv.style.display = "flex";
        }
        //v = false;

      }
      else {
        selectedfield.classList.remove("field-has-error");
        const container = selectedfield.closest(".mb-3");
        const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
        if (errorDiv) {
          errorDiv.style.display = "none";
        }
      }
    }
    else if (selectedfield) {
      if (field.type === "URL" && (selectedfield as HTMLInputElement | HTMLSelectElement).value !== "") {
        var isVaildURL = this.isValidUrl((selectedfield as HTMLInputElement).value);
        if (!isVaildURL) {
          selectedfield.classList.add("field-has-error");

          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          //v = false;
        }
        else {
          selectedfield.classList.remove("field-has-error");
          const container = selectedfield.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }
        }
      }
    }

    if (list === "Announcements") {
      var startDateField = document.querySelector(`#Date`) as HTMLInputElement | null;
      var endDateField = document.querySelector(`#ExpiryDate`) as HTMLInputElement | null;




      if (startDateField && endDateField) {

        //|| this.isSameDate(new Date(startDateField.value), new Date(endDateField.value))
        if (!(new Date(endDateField.value) > new Date(startDateField.value))) {
          startDateField.classList.add("field-has-error");
          endDateField.classList.add("field-has-error");


          startDateField.classList.add("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          // if (v)
          //   errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });


          endDateField.classList.add("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "flex";
          }


          //v = false;
        }
        else {
          startDateField.classList.remove("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }

          endDateField.classList.remove("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "none";
          }
        }

      }
    }
    else if (list === "Upcoming Events") {
      var startDateField = document.querySelector(`#StartDate`) as HTMLInputElement | null;
      var endDateField = document.querySelector(`#EndDate`) as HTMLInputElement | null;




      if (startDateField && endDateField) {

        //|| this.isSameDate(new Date(startDateField.value), new Date(endDateField.value))
        if (!(new Date(endDateField.value) > new Date(startDateField.value))) {
          startDateField.classList.add("field-has-error");
          endDateField.classList.add("field-has-error");


          startDateField.classList.add("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "flex";
          }
          // if (v)
          //   errorDiv?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });


          endDateField.classList.add("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "flex";
          }


          //v = false;
        }
        else {
          startDateField.classList.remove("field-has-error");
          const container = startDateField.closest(".mb-3");
          const errorDiv = container?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv) {
            errorDiv.style.display = "none";
          }

          endDateField.classList.remove("field-has-error");
          const container2 = endDateField.closest(".mb-3");
          const errorDiv2 = container2?.querySelector(".dynamic-error") as HTMLDivElement | null;
          if (errorDiv2) {
            errorDiv2.style.display = "none";
          }
        }

      }
    }

  }


  // private isSameDate(d1: Date, d2: Date): boolean {
  //   return (
  //     d1.getFullYear() === d2.getFullYear() &&
  //     d1.getMonth() === d2.getMonth() &&
  //     d1.getDate() === d2.getDate()
  //   );
  // }


  private isValidUrl(urlPath: string): boolean {
    try {
      new URL(urlPath);
      return true;
    } catch (err) {
      return false;
    }
  }

  private async createNewItem(selectedListFields: listFieldsOBJ | undefined, itemSource: string): Promise<boolean> {

    try {
      if (selectedListFields) {
        var selectedFields = selectedListFields.listFields;
        var itemData: any = {};
        selectedFields.forEach(field => {
          if (field.type === "Thumbnail") {
            var selectedfieldThumbnail = this.selectedThumbnail.find(t => t.fieldInternalName === field.internalName);
            if (selectedfieldThumbnail) {
              itemData[field.internalName] = JSON.stringify(selectedfieldThumbnail.file);
            }
          }
          else {
            var selectedfield: HTMLInputElement | HTMLSelectElement | null = document.querySelector(`[id="${field.internalName}"]`);
            if (selectedfield) {
              if (field.type === "UserMulti") {
                var selectedChips = document.querySelector(`.${field.internalName}-Picker-Chips`)
                var selectedUsersIDs = [];
                if (selectedChips) {
                  for (const child of Array.from(selectedChips.children)) {
                    console.log(child);
                    selectedUsersIDs.push(parseInt(child.getAttribute("UserID") ?? "0"));
                  }
                }
                console.log("users on create: ", selectedUsersIDs);
                itemData[field.internalName + "Id"] = selectedUsersIDs;
                // {
                //   results: selectedfield.value
                //     .split(',')
                //     .filter(value => value.trim() !== '')
                //     .map(value => Number(value))
                //     .filter(value => Number.isInteger(value))
                // };
              }
              else if (field.type === "Lookup" || field.type === "LookupMulti") {
                if (field.allowMultipleValues) {
                  const selectedOptions = Array.from((selectedfield as HTMLSelectElement).selectedOptions);
                  itemData[field.internalName + "Id"] = selectedOptions.map(option => parseInt(option.value));
                } else {
                  itemData[field.internalName + "Id"] = parseInt((selectedfield as HTMLSelectElement).value);
                }
              }
              else if (field.type === "URL") {
                itemData[field.internalName] = {
                  Url: selectedfield.value,
                  Description: selectedfield.value
                };
              }
              else if (field.type === "DateTime") {
                const dateValue = new Date(selectedfield.value);
                if (dateValue.getTimezoneOffset() === -120) {
                  dateValue.setHours(dateValue.getHours() - 2);
                }
                else if (dateValue.getTimezoneOffset() === -180) {
                  dateValue.setHours(dateValue.getHours() - 1);
                }
                else {
                  dateValue.setHours(dateValue.getHours() - 0);
                }
                itemData[field.internalName] = dateValue.toISOString();
              }
              else if (field.type === "Boolean") {
                itemData[field.internalName] = (selectedfield as HTMLInputElement).checked === true ? true : false;
              }
              else if (field.type === "Number") {
                itemData[field.internalName] = selectedfield.value ? parseInt(selectedfield.value) : 0;
              }
              else {
                itemData[field.internalName] = selectedfield.value;
              }
            }
          }

        });

        // if (selectedListFields.listName !== "Services" && selectedListFields.listName !== "Stay Connected") {
        //   itemData["ProcessStatus"] = "Pending";
        // }



        const response = await this.props.context.spHttpClient.post(
          `${this.props.context.pageContext.web.absoluteUrl}${itemSource}/_api/web/lists/getbytitle('${selectedListFields.listName}')/items`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-Type': 'application/json;odata=nometadata'
            },
            body: JSON.stringify(itemData)
          }
        );

        if (!response.ok) {
          const errorText: string = await response.text();
          const err = JSON.parse(errorText);
          this.errorCreateAndEdit = err.error.message;

          return false;
        }

        return true;

      }
      else {
        return false;
      }

    } catch (error: any) {
      console.log("From Create Item Function", error);
      const err = JSON.parse(error);
      this.errorCreateAndEdit = err.error.message;
      return false;
    }
  }

  private async updateItem(itemId: string, selectedListFields: listFieldsOBJ | undefined, itemSource: string, isHasWorkflow: string): Promise<boolean> {

    try {

      if (selectedListFields) {
        var selectedFields = selectedListFields.listFields;
        var itemData: any = {};
        selectedFields.forEach(field => {
          if (field.type === "Thumbnail") {
            var selectedfieldThumbnail = this.selectedThumbnail.find(t => t.fieldInternalName === field.internalName);
            if (selectedfieldThumbnail) {
              itemData[field.internalName] = JSON.stringify(selectedfieldThumbnail.file);
            }
          }
          else {
            var selectedfield = document.querySelector(`[id="${field.internalName}"]`) as HTMLInputElement | HTMLSelectElement | null;
            if (selectedfield) {
              if (field.type === "UserMulti") {
                itemData[field.internalName + "Id"] = selectedfield.value
                  .split(',')
                  .filter(value => value.trim() !== '')
                  .map(value => Number(value))
                  .filter(value => Number.isInteger(value))
              }
              else if (field.type === "Lookup" || field.type === "LookupMulti") {
                if (field.allowMultipleValues) {
                  const selectedOptions = Array.from((selectedfield as HTMLSelectElement).selectedOptions);
                  itemData[field.internalName + "Id"] = selectedOptions.map(option => parseInt(option.value));
                } else {
                  itemData[field.internalName + "Id"] = parseInt((selectedfield as HTMLSelectElement).value);
                }
              }
              else if (field.type === "URL") {
                itemData[field.internalName] = {
                  Url: selectedfield.value,
                  Description: selectedfield.value
                };
              }
              else if (field.type === "DateTime") {
                const dateValue = new Date(selectedfield.value);
                if (dateValue.getTimezoneOffset() === -120) {
                  dateValue.setHours(dateValue.getHours() - 2);
                }
                else if (dateValue.getTimezoneOffset() === -180) {
                  dateValue.setHours(dateValue.getHours() - 1);
                }
                else {
                  dateValue.setHours(dateValue.getHours() - 0);
                }
                itemData[field.internalName] = dateValue.toISOString();
              }
              else if (field.type === "Boolean") {
                itemData[field.internalName] = (selectedfield as HTMLInputElement).checked === true ? true : false;

                // itemData[field.internalName] = selectedfield.value === "on" ? true : false;
              }
              else if (field.type === "Number") {
                itemData[field.internalName] = selectedfield.value ? parseInt(selectedfield.value) : 0;
              }
              else {
                itemData[field.internalName] = selectedfield.value;
              }
            }
          }
        });

        const url = `${this.props.context.pageContext.web.absoluteUrl}${itemSource}/_api/web/lists/getbytitle('${selectedListFields?.listName}')/items(${itemId})`;

        // Ensure status is set to Pending when updating an item
        if (isHasWorkflow === "true") {
          itemData["ProcessStatus"] = "Pending";
          // ProcessApprovedBy: this.props.context.pageContext.user.displayName,
          //   ProcessApprovedOn: new Date().toISOString()
          itemData["ProcessApprovedBy"] = "";
          itemData["ProcessApprovedOn"] = null;
        }


        const body = JSON.stringify(itemData);

        const options: ISPHttpClientOptions = {
          headers: {
            "Accept": "application/json;odata=nometadata",
            "Content-Type": "application/json;odata=nometadata",
            "IF-MATCH": "*",
            "X-HTTP-Method": "MERGE"
          },
          body
        };

        const response = await this.props.context.spHttpClient.post(
          url,
          SPHttpClient.configurations.v1,
          options
        );

        if (!response.ok) {
          const errorText: string = await response.text();
          const err = JSON.parse(errorText);
          this.errorCreateAndEdit = err.error.message;
          return false;
        }
        return true;
      }
      else {
        return false;
      }
    }
    catch (error: any) {
      console.log("From Update Status Function", error);
      const err = JSON.parse(error);
      this.errorCreateAndEdit = err.error.message;

      return false;
    }

  }

  private async getItemContentTypeFields(listTitle: string, itemSource: string): Promise<any[]> {

    // 1. Get all content types
    const ctResponse: SPHttpClientResponse = await this.props.context.spHttpClient.get(
      `${this.props.context.pageContext.web.absoluteUrl}${itemSource}/_api/web/lists/getbytitle('${listTitle}')/contenttypes?$select=Name,StringId`,
      SPHttpClient.configurations.v1
    );

    const ctData = await ctResponse.json();

    // 2. Find "Item" content type
    const itemCT = ctData.value.find((ct: any) => ct.Name === "Item");

    if (!itemCT) {
      throw new Error("Item content type not found");
    }

    // get fields with it's ordering
    const fieldsWithOrderResponse: SPHttpClientResponse = await this.props.context.spHttpClient.get(
      `${this.props.context.pageContext.web.absoluteUrl}${itemSource}/_api/web/lists/getbytitle('${listTitle}')/contenttypes('${itemCT.StringId}')/fieldlinks?$select=Name`,
      SPHttpClient.configurations.v1
    );

    const fieldsWithOrder = await fieldsWithOrderResponse.json();
    const orderedFields = fieldsWithOrder.value.map((field: any, index: number) => {
      return {
        name: field.Name,   // InternalName
        order: index + 1    // or just index if you want zero-based
      };
    });


    const orderMap = new Map<string, number>();
    orderedFields.forEach((f: any) => {
      orderMap.set(f.name, f.order);
    });



    // 3. Get fields of Item content type
    //&$filter=Hidden eq true
    const fieldsResponse: SPHttpClientResponse = await this.props.context.spHttpClient.get(
      `${this.props.context.pageContext.web.absoluteUrl}${itemSource}/_api/web/lists/getbytitle('${listTitle}')/contenttypes('${itemCT.StringId}')/fields?$select=InternalName,Hidden`,
      SPHttpClient.configurations.v1
    );

    const fieldsData = await fieldsResponse.json();



    const mergedAndSorted = fieldsData.value
      .map((field: any) => ({
        ...field,
        order: orderMap.get(field.InternalName)
      }))
      .filter((f: any) => f.order !== undefined)
      .sort((a: any, b: any) => a.order - b.order);

    return mergedAndSorted;
  }

  private async initializeRichText(container: HTMLElement, customRichTextFields?: string[]): Promise<void> {
    // Use passed fields, or config fields, or auto-detect
    let richTextFields = customRichTextFields || this.state.richTextFields || [];

    // Auto-detection logic (if enabled but no fields specified)
    if (richTextFields.length === 0) {
      richTextFields = Array.from(container.querySelectorAll('textarea[name]'))
        .map(ta => ta.getAttribute('name')!);
    }

    for (const fieldName of richTextFields) {
      const textarea = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
      const existingMount = this.activeRichTextRoots.get(fieldName);
      if (existingMount && !existingMount.isConnected) {
        this.activeRichTextRoots.delete(fieldName);
      }
      if (!textarea || this.activeRichTextRoots.has(fieldName)) continue;

      // CRITICAL FIX: Remove 'required' from the textarea.
      // Browsers throw "An invalid form control is not focusable" if a hidden field is required.
      const wasRequired = textarea.required;
      if (wasRequired) textarea.required = false;

      // Hide the textarea
      textarea.style.display = 'none';

      // Create a mount point for the React component
      const mountPoint = document.createElement('div');
      mountPoint.id = `richtext-mount-${fieldName}`;
      mountPoint.className = 'dynamic-richtext-container';
      textarea.parentNode?.insertBefore(mountPoint, textarea.nextSibling);

      this.activeRichTextRoots.set(fieldName, mountPoint);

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


        modalOverlay.innerHTML = `
          <div style="background: white; border-radius: 8px; padding: 24px; max-width: 400px; width: 90%; box-shadow: 0 4px 20px rgba(0,0,0,0.3);">
            <h4 style="margin: 0 0 16px 0; color: #333; font-size: 18px;">Add Image</h4>
            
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
                Upload from device
              </button>
              
              <div style="display: flex; align-items: center; gap: 8px; color: #999;">
                <hr style="flex: 1; border: none; border-top: 1px solid #ddd;">
                <span style="font-size: 12px;">OR</span>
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
                Insert image from URL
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
             Cancel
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
                <span>Uploading image...</span>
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
              alert('Image upload to SharePoint failed. The image was not inserted.');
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
      <h4 style="margin: 0 0 16px 0; color: #333; font-size: 18px;">Image URL</h4>
      
      <div style="margin-bottom: 16px;">
        <label style="display: block; margin-bottom: 6px; color: #555; font-size: 14px;">Enter image URL:</label>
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
        <button id="quill-url-cancel-btn" style="flex: 1; padding: 10px; background: transparent; border: 1px solid #ddd; border-radius: 6px; cursor: pointer; color: #666;">Cancel</button>
        <button id="quill-url-insert-btn" style="flex: 1; padding: 10px; background: #107c10; border: none; border-radius: 6px; cursor: pointer; color: white;">Insert</button>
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
          <span>Processing image...</span>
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
                alert('SVG files are not allowed.');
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
          // Trigger input event for validation/listeners
          textarea.dispatchEvent(new Event('input', { bubbles: true }));
          textarea.dispatchEvent(new Event('change', { bubbles: true }));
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

      ReactDOM.render(element, mountPoint);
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

  private async uploadRichTextImage(blob: Blob, fileName: string): Promise<string> {
    const ctx = this.props.context;
    if (!ctx || !ctx.spHttpClient || !ctx.pageContext?.web?.absoluteUrl || !ctx.pageContext?.web?.serverRelativeUrl) {
      throw new Error('SharePoint context is not available for rich-text image upload');
    }

    const imageService = new ImageUploadService(ctx.spHttpClient, ctx.pageContext.web.absoluteUrl);
    const webRel = String(ctx.pageContext.web.serverRelativeUrl || '').replace(/\/$/, '');
    const docLib = "";
    const listName = "test";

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
    // if (listName === 'vacancies' || listName === 'jobs') {
    //     listTitleCandidates.push('Job Description Attachments');
    //     listTitleCandidates.push('JobDescriptionAttachments');
    // }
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

    // console.log('[DynamicModalService] uploadRichTextImage: attempting upload', {
    //   listTitleCandidates,
    //   webRel,
    //   listName,
    //   docLib: docLib || '(empty)'
    // });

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

    // if (listName === 'vacancies' || listName === 'jobs') {
    //     appendCandidates('JobDescriptionAttachments');
    // }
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
    const ctx = this.props.context;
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

  private base64ToBlob(base64: string, contentType: string): Blob {
    const byteCharacters = atob(base64);
    const byteArrays = [];

    for (let offset = 0; offset < byteCharacters.length; offset += 512) {
      const slice = byteCharacters.slice(offset, offset + 512);

      const byteNumbers = new Array(slice.length)
        .fill(0)
        .map((_, i) => slice.charCodeAt(i));

      const byteArray = new Uint8Array(byteNumbers);
      byteArrays.push(byteArray);
    }

    return new Blob(byteArrays, { type: contentType });
  }

  private async createShareYourThoughtsPoints(itemId: string, itemSource: string): Promise<boolean> {
    const webUrl = `${this.props.context.pageContext.web.absoluteUrl}${itemSource}`;
    const sourceItemUrl = `${webUrl}/_api/web/lists/getbytitle('Share Your Thoughts')/items(${itemId})` +
      `?$select=Id,Title,Created,Author/EMail&$expand=Author`;
    const configurationUrl = `${webUrl}/_api/web/lists/getbytitle('Site Settings')/items` +
      `?$select=Value&$filter=Key eq 'ShareYourThoughts'`;
    const starPointsUrl = `${webUrl}/_api/web/lists/getbytitle('Star Points')/items`;

    try {
      const [sourceResponse, configurationResponse] = await Promise.all([
        this.props.context.spHttpClient.get(
          sourceItemUrl,
          SPHttpClient.configurations.v1
        ),
        this.props.context.spHttpClient.get(
          configurationUrl,
          SPHttpClient.configurations.v1
        )
      ]);

      if (!sourceResponse.ok || !configurationResponse.ok) {
        throw new Error('Unable to read Share Your Thoughts or Site Settings.');
      }

      const sourceItem = await sourceResponse.json();
      const configurationItems = (await configurationResponse.json()).value || [];
      const points = Number(configurationItems[0]?.Value);

      if (!sourceItem?.Id || !sourceItem.Title || !sourceItem.Created || !sourceItem.Author?.EMail || !Number.isFinite(points)) {
        throw new Error('Share Your Thoughts data or points configuration is incomplete.');
      }

      const response = await this.props.context.spHttpClient.post(
        starPointsUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata'
          },
          body: JSON.stringify({
            Title: sourceItem.Title,
            UserEmail: sourceItem.Author.EMail,
            Points: points,
            Source: 'Share Your Thoughts',
            Activity_Date: sourceItem.Created,
            ThoughtsLookupId: sourceItem.Id
          })
        }
      );

      if (!response.ok) {
        throw new Error(await response.text());
      }

      return true;
    }
    catch (error) {
      console.error('Unable to create Star Points record for Share Your Thoughts:', error);
      return false;
    }
  }

}
