import { getImageAttachmentRoot, imageUrlAttribute, resolveImageUrl } from './SharePointImage';
import * as React from 'react';
import styles from './DynamicCrud.module.scss';
import type { IDynamicCrudProps } from './IDynamicCrudProps';
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import "@pnp/sp/views";
import "@pnp/sp/site-groups";
import "@pnp/sp/site-users";
import { getSP } from "../pnpjsConfig";
import SearchComponent from "./SearchComponent";
import { DynamicModalService, IModalConfig } from "./DynamicModalService";
import { HistoryTrackingService } from "./HistoryTrackingService";
import { ApplicantAssignmentService } from './ApplicantAssignmentService';
import { resolveApplicantNameId } from './ApplicantIdentity';
import AverageScoreDetailsModal from './AverageScoreDetailsModal';
import * as XLSX from 'xlsx';
import { PermissionKind } from "@pnp/sp/security";
import * as ReactDOM from 'react-dom';

import "@pnp/sp/security/web";

const ALL_TAB_ID = -1;

// Simple Loader Component (from DahcNetwaysDynamicListing)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className={styles.loaderContainer}>
    <div className={styles.loader} />
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

interface ITabItem {
  Id: number;
  TitleText: string;
  Order0?: number;
  Show?: boolean;
  [key: string]: any;
}

interface IItem {
  Id: number;
  [key: string]: any;
}

type ModalType = 'create' | 'edit' | null;

interface IDynamicCrudState {
  tabs: ITabItem[];
  selectedTabId: number | null;
  items: IItem[];
  allItems: IItem[];
  loading: boolean;
  error: string | null;
  canDelete: boolean;
  deletePermissionLoaded: boolean;
  headerDynamicItem: any | null;
  headerDynamicItemId: number | null;
  headerDynamicLoading: boolean;
  headerDynamicError: string | null;
  startupLoading: boolean;
  currentPage: number;
  searchValue: string;
  isArabic: boolean;
  isTabletOrBelow: boolean;
  sortColumn: string | null; // Keep for backwards compatibility
  sortDirection: 'asc' | 'desc'; // Keep for backwards compatibility
  sortCriteria: Array<{ column: string; direction: 'asc' | 'desc' }>; // Multi-sort support
  showModal: boolean;
  modalType: ModalType;
  editingItem: IItem | null;
  fromDate: string;
  toDate: string;
  showCalendar: boolean;
  calendarViewDate: Date;
  activeCalendarTarget: 'from' | 'to' | null;
  selectedItem: IItem | null;
  selectedColumns: string[];
  itemsPerPage: number; // Items per page from dropdown
  rowsPerPageDropdownOpen: boolean;
  selectedRowIds: number[];
  pickerOpen: boolean;
  pickerRole: 'HiringManager' | 'Evaluator' | 'Approver' | null;
  pickerLoading: boolean;
  pickerError: string | null;
  pickerItems: Array<{ Id: number; Title?: string; EmployeeId?: string; Email?: string; Department?: any; isActive?: any }>;
  pickerSearch: string;
  pickerSelectedIds: number[];
  pickerSortColumn: 'Title' | 'EmployeeId' | 'Email' | 'Department';
  pickerSortDirection: 'asc' | 'desc';
  pickerPage: number;
  pickerItemsPerPage: number;
  statusDetailsOpen: boolean;
  statusDetailsRole: 'HiringManager' | 'Evaluator' | 'Approver' | null;
  statusDetailsEmployeeJobId: number | null;
  statusDetailsLoading: boolean;
  statusDetailsError: string | null;
  statusDetailsRows: Array<{ Id: number; UpdatedOn?: any; Status?: string; Remarks?: string; Comments?: string }>;
  updateStatusOpen: boolean;
  updateStatusEmployeeJobId: number | null;
  updateStatusLoading: boolean;
  updateStatusSaving: boolean;
  updateStatusError: string | null;
  updateStatusChoices: string[];
  updateStatusSelected: string;
  updateStatusDropdownOpen: boolean;
  updateStatusAdminComments: string;
  updateStatusFieldInternalName: string | null;
  updateStatusAdminCommentsInternalName: string | null;
  updateStatusActorRole: 'HiringManager' | 'Evaluator' | 'Approver' | null;
  updateStatusActorEmployeeId: string | number | null;
  historyOpen: boolean;
  historyEmployeeJobId: number | null;
  historyLoading: boolean;
  historyError: string | null;
  historyRows: Array<{ Id: number; UpdatedOn?: any; Status?: string; Remarks?: string; Comments?: string }>;
  // AverageScore details modal state
  avgScoreDetailsOpen: boolean;
  avgScoreDetailsJobId: number | null;
  avgScoreDetailsEmployeeId: string | null;
  avgScoreDetailsLoading: boolean;
  avgScoreDetailsError: string | null;
  avgScoreDetailsRows: Array<{
    Id: number;
    __rowKey?: string;
    EmployeeName?: string;
    EvaluatorName?: string;
    Department?: string;
    Score?: number;
    EmployeeID?: string;
    EvaluatorID?: string;
    CanRevoke?: boolean;
    __source?: 'EmployeeJob' | 'EvaluatedJob';
    __employeeJobItemId?: number;
    __jobId?: number;
    __employeeId?: string;
  }>;
  avgScoreDetailsAverage: string;
  // Vacancy Status modal (for JobApplicants.aspx Update Status button)
  vacancyStatusOpen: boolean;
  vacancyStatusEmployeeJobId: number | null;
  vacancyStatusLoading: boolean;
  vacancyStatusSaving: boolean;
  vacancyStatusError: string | null;
  vacancyStatusChoices: Array<{ Id: number; Title: string; Order: number }>;
  vacancyStatusSelected: string;
  vacancyStatusComments: string;
  revokeConfirmOpen: boolean;
  revokeConfirmItemId: number | null;
  revokeConfirmMode: 'evaluation' | 'assignment' | null;
}

export default class DynamicCrud extends React.Component<IDynamicCrudProps, IDynamicCrudState> {
  private searchTimeout: any = null;
  private crudHandlers: Map<Element, (e: Event) => void> = new Map();
  private _downloadDelegateAttached: boolean = false;
  private _downloadDelegateHandler: ((e: Event) => void) | null = null;
  private titleTooltipHandlers: Map<Element, { enter: (e: Event) => void; leave: (e: Event) => void; move: (e: Event) => void; touch: (e: Event) => void }> = new Map();
  private titleTooltipHideTimer: number | null = null;
  private titleTooltipMouseEnter = (): void => {
    if (this.titleTooltipHideTimer !== null) {
      window.clearTimeout(this.titleTooltipHideTimer);
      this.titleTooltipHideTimer = null;
    }
  };
  private titleTooltipMouseLeave = (): void => {
    this.hideTitleTooltip();
  };
  private rootRef: React.RefObject<HTMLDivElement>;
  private _searchSubmitDelegateAttached: boolean = false;
  private _searchSubmitDelegateHandler: ((e: Event) => void) | null = null;
  private _searchInputDelegateAttached: boolean = false;
  private _searchInputDelegateHandler: ((e: Event) => void) | null = null;
  private _lookupArabicTitleCache: Map<string, boolean> = new Map();
  private headerTemplateKey: string = ''; // Track template to prevent unnecessary re-renders
  private headerRendered: boolean = false; // Track if header has been rendered
  private searchComponentRendered: boolean = false; // Track if search component has been rendered (like dynamic listing)
  private tabsFromChoiceField: boolean = false; // Track if tabs are from a choice field
  private tabsChoiceFieldName: string = ''; // Store the choice field name for filtering
  private tabsFromCustomConfig: boolean = false; // Track if tabs are from custom JSON configuration
  private customTabsConfig: Array<{ title: string; titleAr?: string; filterField?: string; filterValue?: any; filterOperator?: string }> = []; // Store parsed custom tabs
  private modalService: DynamicModalService | null = null; // Modal service instance
  private inlineFormHostRef: React.RefObject<HTMLDivElement>;
  private responsiveMql: MediaQueryList | null = null;
  private responsiveMqlHandler: ((e: MediaQueryListEvent) => void) | null = null;
  private dateFilterRef = React.createRef<HTMLDivElement>();
  private calendarRef = React.createRef<HTMLDivElement>();
  private _lastHeaderDynamicUrl: string = '';
  private _formLoaderSafetyTimer: any = null;
  private _formLoaderPollTimer: any = null;
  private rowsPerPageDropdownRef: React.RefObject<HTMLDivElement>;

  constructor(props: IDynamicCrudProps) {
    super(props);
    const initialOrderByField = (props.orderByField && props.orderByField.trim() !== '') ? props.orderByField.trim() : 'Created';
    const initialOrderByDirection: 'asc' | 'desc' = props.orderByAsc === 'true' ? 'asc' : 'desc';
    // Always default to 10 (itemsPerPage is now controlled by UI dropdown, not props)
    this.state = {
      tabs: [],
      selectedTabId: null,
      items: [],
      allItems: [],
      loading: false,
      error: null,
      headerDynamicItem: null,
      headerDynamicItemId: null,
      headerDynamicLoading: false,
      headerDynamicError: null,
      startupLoading: !!props.formOnly,
      currentPage: 1,
      searchValue: "",
      canDelete: false,
      deletePermissionLoaded: false,
      isArabic: false,
      isTabletOrBelow: false,
      sortColumn: initialOrderByField,
      sortDirection: initialOrderByDirection,
      sortCriteria: [{ column: initialOrderByField, direction: initialOrderByDirection }],
      showModal: false,
      modalType: null,
      fromDate: "",
      toDate: "",
      showCalendar: false,
      calendarViewDate: new Date(),
      activeCalendarTarget: null,
      editingItem: null,
      selectedItem: null,
      selectedColumns: [],
      itemsPerPage: 10,
      rowsPerPageDropdownOpen: false,
      selectedRowIds: [],
      pickerOpen: false,
      pickerRole: null,
      pickerLoading: false,
      pickerError: null,
      pickerItems: [],
      pickerSearch: '',
      pickerSelectedIds: [],
      pickerSortColumn: 'Title',
      pickerSortDirection: 'asc',
      pickerPage: 1,
      pickerItemsPerPage: 10,
      statusDetailsOpen: false,
      statusDetailsRole: null,
      statusDetailsEmployeeJobId: null,
      statusDetailsLoading: false,
      statusDetailsError: null,
      statusDetailsRows: [],
      updateStatusOpen: false,
      updateStatusEmployeeJobId: null,
      updateStatusLoading: false,
      updateStatusSaving: false,
      updateStatusError: null,
      updateStatusChoices: [],
      updateStatusSelected: '',
      updateStatusDropdownOpen: false,
      updateStatusAdminComments: '',
      updateStatusFieldInternalName: null,
      updateStatusAdminCommentsInternalName: null,
      updateStatusActorRole: null,
      updateStatusActorEmployeeId: null,
      historyOpen: false,
      historyEmployeeJobId: null,
      historyLoading: false,
      historyError: null,
      historyRows: [],
      avgScoreDetailsOpen: false,
      avgScoreDetailsJobId: null,
      avgScoreDetailsEmployeeId: null,
      avgScoreDetailsLoading: false,
      avgScoreDetailsError: null,
      avgScoreDetailsRows: [],
      avgScoreDetailsAverage: '0/60',
      vacancyStatusOpen: false,
      vacancyStatusEmployeeJobId: null,
      vacancyStatusLoading: false,
      vacancyStatusSaving: false,
      vacancyStatusError: null,
      vacancyStatusChoices: [],
      vacancyStatusSelected: '',
      vacancyStatusComments: '',
      revokeConfirmOpen: false,
      revokeConfirmItemId: null,
      revokeConfirmMode: null,
    };
    this.inlineFormHostRef = React.createRef();
    this.rootRef = React.createRef();
    this.rowsPerPageDropdownRef = React.createRef();
  }

  private toDownloadUrl = (absoluteOrServerRelativeUrl: string): string => {
    const raw = String(absoluteOrServerRelativeUrl || '').trim();
    if (!raw) return '';
    const webAbs = String(this.props.context?.pageContext?.web?.absoluteUrl || '').trim();
    if (!webAbs) return raw;
    return `${webAbs}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(raw)}`;
  };

  private ensureTableDownloadLinkStyles = (): void => {
    const styleId = 'dahc-table-download-link-styles';
    if (document.getElementById(styleId)) return;

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      .dahc-table-download-link {
        text-decoration: underline;
      }
    `;
    document.head.appendChild(style);
  };

  private isTableDownloadAnchor = (anchor: HTMLAnchorElement): boolean => {
    const hrefRaw = String(anchor.getAttribute('href') || '').trim();
    if (!hrefRaw || hrefRaw === '#') return false;

    const hrefLower = hrefRaw.toLowerCase();
    const textLower = String(anchor.textContent || '').trim().toLowerCase();
    const pathnameLower = (() => {
      try {
        return new URL(hrefRaw, window.location.href).pathname.toLowerCase();
      } catch {
        return hrefLower;
      }
    })();

    const hasDownloadAttr = anchor.hasAttribute('download');
    const isSharePointDownload = hrefLower.includes('/_layouts/15/download.aspx') && hrefLower.includes('sourceurl=');
    const hasDownloadLabel = textLower === 'download' || textLower.includes('download') || textLower.includes('تنزيل');
    const hasFileExtension = /\.(pdf|doc|docx|xls|xlsx|ppt|pptx|csv|zip|jpg|jpeg|png|gif|webp|mp4)(?:$|\?)/i.test(pathnameLower);

    return hasDownloadAttr || isSharePointDownload || hasDownloadLabel || hasFileExtension;
  };

  private applyTableDownloadLinkClasses = (): void => {
    this.ensureTableDownloadLinkStyles();

    const root = this.rootRef.current;
    if (!root) return;

    const anchors = Array.from(root.querySelectorAll('table tbody a[href]')) as HTMLAnchorElement[];
    anchors.forEach((anchor) => {
      if (!this.isTableDownloadAnchor(anchor)) return;
      anchor.classList.add(
        'dahc-table-download-link'
      );
      anchor.setAttribute('data-dahc-table-download-link', 'true');
    });
  };

  private getJobIdFromUrl(): number | null {
    try {
      const params = new URLSearchParams(window.location.search);
      const raw = params.get('JobID') || params.get('JobId') || params.get('jobid') || params.get('jobId');
      if (!raw) return null;
      const n = Number(String(raw).trim());
      return Number.isFinite(n) && n > 0 ? n : null;
    } catch {
      return null;
    }
  }

  private isJobDetailsPage = (): boolean => {
    const path = String(window.location.pathname || '').toLowerCase();
    return path.endsWith('/jobdetails.aspx') || path.endsWith('jobdetails.aspx');
  };

  private getQueryParamCaseInsensitive = (name: string): string | null => {
    try {
      const params = new URLSearchParams(window.location.search);
      const direct = params.get(name);
      if (direct !== null) return direct;
      const target = String(name || '').toLowerCase();
      let found: string | null = null;
      params.forEach((value, key) => {
        if (found !== null) return;
        if (String(key || '').toLowerCase() === target) {
          found = value;
        }
      });
      return found;
    } catch {
      return null;
    }
  };

  private isDevModeEnabled = (): boolean => {
    const raw = String(this.getQueryParamCaseInsensitive('devmode') || '').trim().toLowerCase();
    return raw === 'true' || raw === '1' || raw === 'yes' || raw === 'on';
  };

  private redirectToErrorPage = (errorId: number): boolean => {
    if (this.isDevModeEnabled()) {
      const message = this.state.isArabic
        ? `وضع المطور مفعل: تم منع التحويل إلى صفحة الخطأ (ErrorID=${errorId})`
        : `Developer mode enabled: Error page redirect was bypassed (ErrorID=${errorId})`;
      console.warn('[DynamicCRUD] Dev mode redirect bypass active', {
        errorId,
        href: window.location.href,
      });
      this.setState({
        error: message,
        loading: false,
        startupLoading: false,
      });
      return true;
    }

    try {
      const currentPath = String(window.location.pathname || '').toLowerCase();
      if (currentPath.includes('/sitepages/error.aspx')) {
        return true;
      }

      const u = new URL(window.location.href);
      const segs = u.pathname.split('/').filter(Boolean);
      const langIdx = segs.findIndex((s) => {
        const ls = String(s).toLowerCase();
        return ls === 'english' || ls === 'en' || ls === 'en-us' || ls === 'arabic' || ls === 'ar' || ls === 'ar-sa';
      });

      let langRoot = '';
      if (langIdx >= 0) {
        segs[langIdx] = this.state.isArabic ? 'Arabic' : 'English';
        langRoot = `${u.origin}/${segs.slice(0, langIdx + 1).join('/')}`;
      } else {
        try {
          const webAbs = String(this.props.context?.pageContext?.web?.absoluteUrl || '');
          const w = new URL(webAbs);
          const raw = `${w.origin}${w.pathname}`.replace(/\/$/, '');
          const normalized = raw.replace(
            /\/(english|en-us|en|arabic|ar-sa|ar)(\/|$)/i,
            `/${this.state.isArabic ? 'Arabic' : 'English'}$2`
          );
          langRoot = normalized !== raw
            ? normalized
            : `${raw}/${this.state.isArabic ? 'Arabic' : 'English'}`;
        } catch {
          langRoot = `${u.origin}`;
        }
      }

      const target = `${langRoot}/SitePages/Error.aspx?ErrorID=${encodeURIComponent(String(errorId))}`;
      window.location.replace(target);
      return true;
    } catch {
      return false;
    }
  };

  /**
   * JobDetails.aspx only: validate that a legal Vacancy ID is present in the URL
   * and that the Vacancy item actually exists in SharePoint.
   * ErrorID=1: param missing  |  ErrorID=2: param not a valid integer  |  ErrorID=3: item not found
   * Returns true when a redirect was triggered (caller should stop further init).
   */
  private jobDetailsVacancy?: { item: any; webUrl: string };

  private _validateJobDetailsRedirect = async (): Promise<boolean> => {
    if (!this.isJobDetailsPage()) return false;

    const { listName, urlParam } = this.getHeaderDynamicConfig();

    // Try configured param first, then common fallbacks so the check works
    // even if the page URL uses a different param name than the prop default.
    const candidateParams = Array.from(
      new Set([urlParam, 'JobID', 'JobId', 'CustomID', 'CustomId'].filter(Boolean))
    );

    let rawParam: string | null = null;
    for (const p of candidateParams) {
      const v = this.getQueryParamCaseInsensitive(p);
      if (v !== null && String(v).trim() !== '') {
        rawParam = v;
        break;
      }
    }

    // ErrorID=1 — no param at all
    if (rawParam === null) {
      console.warn('[DynamicCRUD] JobDetails.aspx: no job ID param found, redirecting ErrorID=1');
      this.redirectToErrorPage(1);
      return true;
    }

    // ErrorID=2 — param present but not a valid positive integer
    const n = Number(String(rawParam).trim());
    if (!Number.isSafeInteger(n) || n <= 0) {
      console.warn('[DynamicCRUD] JobDetails.aspx: invalid job ID param, redirecting ErrorID=2', { rawParam });
      this.redirectToErrorPage(2);
      return true;
    }

    if (listName.toLowerCase() === 'vacancies' && this.getNumberFromUrlParam(urlParam) === n) {
      await this.loadHeaderDynamicItemIfNeeded();
      if (Number(this.jobDetailsVacancy?.item.Id ?? this.jobDetailsVacancy?.item.ID) === n) return false;
    }

    // ErrorID=3 — vacancy item does not exist in SharePoint
    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      await targetSP.web.lists.getByTitle(listName).items.getById(n).select('Id')();
      // Item exists — proceed normally
      return false;
    } catch (e: any) {
      console.warn('[DynamicCRUD] JobDetails.aspx: vacancy not found, redirecting ErrorID=3', {
        listName,
        itemId: n,
        error: String(e?.message || e),
      });
      this.redirectToErrorPage(3);
      return true;
    }
  };

  private getNumberFromUrlParam = (paramName?: string): number | null => {
    const key = String(paramName || '').trim();
    if (!key) return null;
    try {
      const params = new URLSearchParams(window.location.search);
      const raw = params.get(key) || params.get(key.toLowerCase()) || params.get(key.toUpperCase()) || (() => {
        // case-insensitive match against existing keys
        const target = key.toLowerCase();
        let found: string | null = null;
        params.forEach((v, k) => {
          if (found !== null) return;
          if (String(k).toLowerCase() === target) found = v;
        });
        return found;
      })();
      if (!raw) return null;
      const n = Number(String(raw).trim());
      return Number.isFinite(n) && n > 0 ? n : null;
    } catch {
      return null;
    }
  };

  private escapeHtml = (value: any): string => {
    const s = String(value ?? '');
    return s
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  };

  private getFieldValueCaseInsensitive = (item: any, fieldName: string): any => {
    if (!item || !fieldName) return null;
    const keys = Object.keys(item);
    const normalize = (v: string): string => String(v || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const target = normalize(fieldName);
    for (const k of keys) {
      if (normalize(k) === target) return item[k];
    }
    return null;
  };

  private getHeaderDynamicConfig = (): { listName: string; urlParam: string; prefix: string } => {
    const listName = String(this.props.headerDynamicListName || '').trim() || 'Vacancies';
    const urlParam = String(this.props.headerDynamicUrlParam || '').trim() || 'JobID';
    const prefix = String(this.props.headerDynamicTokenPrefix || '').trim() || 'Vacancy';
    return { listName, urlParam, prefix };
  };

  private templateNeedsHeaderDynamicData = (template?: string): boolean => {
    const t = String(template || '');
    const { prefix } = this.getHeaderDynamicConfig();
    const tokenPattern = /\{\{\s*([^:]+?)\s*:/gi;
    let match: RegExpExecArray | null;
    while ((match = tokenPattern.exec(t)) !== null) {
      if (match[1].trim().toLowerCase() === prefix.toLowerCase()) return true;
    }
    return false;
  };

  private applyVacanciesArabicFallbackInPlace = (item: any): void => {
    try {
      if (!item || typeof item !== 'object') return;
      const isArabicItem = (() => {
        if (this.state.isArabic) return true;
        const v = (item as any).IsArabic;
        if (typeof v === 'boolean') return v;
        if (typeof v === 'number') return v === 1;
        const s = String(v == null ? '' : v).trim().toLowerCase();
        return s === '1' || s === 'true';
      })();
      if (!isArabicItem) return;

      const hasValue = (v: any): boolean => {
        if (v === null || v === undefined) return false;
        if (typeof v === 'string') return v.trim() !== '';
        if (Array.isArray(v)) return v.length > 0;
        return true;
      };

      Object.keys(item).forEach((rawKey) => {
        let cleanKey = rawKey;
        if (cleanKey.endsWith('.')) cleanKey = cleanKey.slice(0, -1);

        // Arabic{FieldName}
        if (/^Arabic[A-Z0-9_]/.test(cleanKey)) {
          const baseKey = cleanKey.replace(/^Arabic/, '');
          const arabicVal = (item as any)[cleanKey];
          if (baseKey && hasValue(arabicVal)) {
            (item as any)[baseKey] = arabicVal;
          }
          return;
        }

        // Common suffix Arabic variants
        const suffixes = ['Ar', 'AR', '_Ar', '_AR', 'Arabic', '_Arabic'];
        const suffix = suffixes.find(s => cleanKey.endsWith(s));
        if (suffix) {
          const baseKey = cleanKey.slice(0, -suffix.length);
          const arabicVal = (item as any)[cleanKey];
          if (baseKey && hasValue(arabicVal)) {
            (item as any)[baseKey] = arabicVal;
          }
        }
      });

      // Lookup objects / arrays: map ArabicTitle -> Title
      Object.keys(item).forEach((k) => {
        const v = (item as any)[k];
        if (v && typeof v === 'object') {
          const resolveArabicTitleValue = (obj: any): any => {
            if (!obj || typeof obj !== 'object') return null;
            const directCandidates = [
              obj.ArabicTitle,
              obj.Arabic_Title,
              obj.TitleArabic,
              obj.ArabicName,
              obj.Arabic_Name
            ];
            const firstDirect = directCandidates.find((x: any) => hasValue(x));
            if (firstDirect !== undefined) return firstDirect;

            // Heuristic: find any property whose normalized name looks like "ArabicTitle"
            try {
              const norm = (s: any): string => String(s || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
              const keys = Object.keys(obj);
              for (const kk of keys) {
                if (!kk) continue;
                const n = norm(kk);
                if (n === 'arabictitle' || n === 'titlearabic' || n === 'arabicname') {
                  const candidate = (obj as any)[kk];
                  if (hasValue(candidate)) return candidate;
                }
              }
            } catch {
              // ignore
            }
            return null;
          };

          if (Array.isArray(v)) {
            v.forEach((x: any) => {
              if (!x || typeof x !== 'object') return;
              const ar = resolveArabicTitleValue(x);
              if (hasValue(ar)) x.Title = ar;
            });
          } else {
            const ar = resolveArabicTitleValue(v);
            if (hasValue(ar)) {
              (v as any).Title = ar;
            }
          }
        }
      });
    } catch {
      // ignore
    }
  };

  private loadHeaderDynamicItemIfNeeded = async (): Promise<void> => {
    try {
      if (!this.props.customHeader || !this.props.headerTemplate) return;
      if (!this.templateNeedsHeaderDynamicData(this.props.headerTemplate)) return;

      const { listName, urlParam } = this.getHeaderDynamicConfig();
      const itemId = this.getNumberFromUrlParam(urlParam);
      this._lastHeaderDynamicUrl = String(window.location.href || '');

      console.log('[DynamicCRUD] Header dynamic: resolved config', {
        listName,
        urlParam,
        itemId,
        hasTemplate: !!this.props.headerTemplate,
      });

      if (!itemId) {
        this.setState({ headerDynamicItem: null, headerDynamicItemId: null, headerDynamicLoading: false, headerDynamicError: null });
        return;
      }

      // Always refresh to get latest lookup values (e.g., JobTitle)
      // Skip cache if item ID matches but force refresh every time to avoid stale data
      this.setState({ headerDynamicLoading: true, headerDynamicError: null });
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);

      const isVacanciesHeader = String(listName || '').trim().toLowerCase() === 'vacancies';
      const headerSelectFields: string[] = ['*'];
      const headerExpandFields: string[] = [];
      let jobTitleSchema: any;

      if (isVacanciesHeader) {
        try {
          const listFields = await targetSP.web.lists
            .getByTitle(listName)
            .fields
            .filter("Hidden eq false and ReadOnlyField eq false")
            .select("InternalName", "TypeAsString", "FieldTypeKind", "LookupList", "LookupField")();
          jobTitleSchema = listFields.find((field: any) => field.InternalName === 'JobTitle');

          // Filter to lookup fields first
          const lookupFields = (listFields as any[]).filter((field) => {
            const isLookup = (field.FieldTypeKind === 6) ||
              (field.TypeAsString && (
                field.TypeAsString === 'Lookup' ||
                field.TypeAsString === 'LookupMulti'
              ));
            const isChoice = field.FieldTypeKind === 2 || field.TypeAsString === 'Choice' || field.TypeAsString === 'MultiChoice';
            const isUser = field.FieldTypeKind === 20 || field.TypeAsString === 'User' || field.TypeAsString === 'UserMulti';
            return isLookup && !isChoice && !isUser && !!field.InternalName;
          });

          // Deduplicate lookupListIds and fetch metadata in parallel
          const uniqueLookupListIds = new Map<string, string[]>(); // lookupListId -> field InternalNames
          for (const field of lookupFields) {
            const lookupListId = String(field.LookupList || '').trim();
            if (lookupListId && lookupListId !== 'Self') {
              if (!uniqueLookupListIds.has(lookupListId)) {
                uniqueLookupListIds.set(lookupListId, []);
              }
              uniqueLookupListIds.get(lookupListId)!.push(field.InternalName);
            }
          }

          // Parallel fetch: for each unique lookupListId, get BaseTemplate + ArabicTitle check
          const lookupMetaResults = await Promise.all(
            Array.from(uniqueLookupListIds.entries()).map(async ([lookupListId, _fieldNames]) => {
              try {
                const cacheKey = lookupListId.trim().toLowerCase();
                const li: any = await targetSP.web.lists.getById(lookupListId).select('Id', 'BaseTemplate')();
                const baseTemplate = Number(li?.BaseTemplate);
                const isDocLib = baseTemplate === 101;

                let hasArabicTitle = false;
                if (!isDocLib) {
                  const cached = this._lookupArabicTitleCache.get(cacheKey);
                  if (cached !== undefined) {
                    hasArabicTitle = cached;
                  } else {
                    try {
                      const lf = await targetSP.web.lists.getById(lookupListId).fields.select('InternalName', 'Title')();
                      const norm = (s: any): string => String(s || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                      hasArabicTitle = (lf || []).some((f: any) => {
                        const internal = norm(f?.InternalName);
                        const title = norm(f?.Title);
                        return internal === 'arabictitle' || title === 'arabictitle';
                      });
                    } catch {
                      hasArabicTitle = false;
                    }
                    this._lookupArabicTitleCache.set(cacheKey, hasArabicTitle);
                  }
                }

                return { lookupListId, isDocLib, hasArabicTitle };
              } catch {
                return { lookupListId, isDocLib: false, hasArabicTitle: false };
              }
            })
          );

          // Build a map for quick lookup
          const lookupMetaMap = new Map<string, { isDocLib: boolean; hasArabicTitle: boolean }>();
          for (const meta of lookupMetaResults) {
            lookupMetaMap.set(meta.lookupListId, { isDocLib: meta.isDocLib, hasArabicTitle: meta.hasArabicTitle });
          }

          // Now process each field using the pre-fetched metadata
          for (const field of lookupFields) {
            const lookupListId = String(field.LookupList || '').trim();
            const meta = lookupMetaMap.get(lookupListId);
            const isDocLibLookup = meta?.isDocLib ?? false;

            if (meta && !isDocLibLookup && meta.hasArabicTitle) {
              const proj = `${field.InternalName}/ArabicTitle`;
              if (headerSelectFields.indexOf(proj) === -1) headerSelectFields.push(proj);
            }

            if (headerExpandFields.indexOf(field.InternalName) === -1) {
              headerExpandFields.push(field.InternalName);
            }
            const projId = `${field.InternalName}/Id`;
            if (headerSelectFields.indexOf(projId) === -1) headerSelectFields.push(projId);
            if (!isDocLibLookup) {
              const projTitle = `${field.InternalName}/Title`;
              if (headerSelectFields.indexOf(projTitle) === -1) headerSelectFields.push(projTitle);
            }
          }
        } catch {
          // ignore
        }
      } else {
        headerSelectFields.push('JobTitleId', 'JobTitle/Title');
        headerExpandFields.push('JobTitle');
      }

      let item: any = await targetSP.web.lists
        .getByTitle(listName)
        .items.getById(itemId)
        .select(...headerSelectFields)
        .expand(...headerExpandFields)();

      if (isVacanciesHeader && this.isJobDetailsPage()) {
        const siteRoot = this.props.siteRoot;
        this.jobDetailsVacancy = {
          item: { ...item, JobTitle: { Title: item?.JobTitle?.Title } },
          webUrl: this.props.context.pageContext.site.absoluteUrl + (siteRoot?.trim() ? siteRoot : '')
        };
      }

      try {
        const looksLikeFieldMetadata = (v: any): boolean => {
          if (!v || typeof v !== 'object') return false;
          const anyV = v as any;
          const odataType = String(anyV['odata.type'] || '').toLowerCase();
          if (odataType.includes('sp.fieldlookup')) return true;
          if (anyV.TypeAsString && String(anyV.TypeAsString).toLowerCase() === 'lookup') return true;
          // Heuristic: field schema usually has InternalName + odata.id/editLink
          if (anyV.InternalName && (anyV['odata.id'] || anyV.odata?.id || anyV['odata.editLink'])) return true;
          return false;
        };

        const jobTitleRaw = item?.JobTitle ?? item?.jobTitle;
        const jobTitleIdCandidate =
          item?.JobTitleId ??
          item?.JobTitleID ??
          item?.jobTitleId ??
          ((jobTitleRaw && typeof jobTitleRaw === 'object') ? ((jobTitleRaw as any).Id ?? (jobTitleRaw as any).ID) : null);
        const jobTitleId = Number(jobTitleIdCandidate);

        if (Number.isFinite(jobTitleId) && jobTitleId > 0) {
          const fieldSchema = jobTitleSchema ?? await targetSP.web.lists
            .getByTitle(listName)
            .fields.getByInternalNameOrTitle('JobTitle')
            .select('LookupList', 'LookupField')();

          const lookupListId = String((fieldSchema as any)?.LookupList || '').replace(/[{}]/g, '').trim();
          const lookupField = String((fieldSchema as any)?.LookupField || 'Title').trim() || 'Title';

          if (lookupListId) {
            const isVacanciesArabic = isVacanciesHeader && (() => {
              if (this.state.isArabic) return true;
              const v = (item as any)?.IsArabic;
              if (typeof v === 'boolean') return v;
              if (typeof v === 'number') return v === 1;
              const s = String(v == null ? '' : v).trim().toLowerCase();
              return s === '1' || s === 'true';
            })();
            let arabicLookupField: string | null = null;
            if (isVacanciesArabic) {
              try {
                const cacheKey = String(lookupListId).trim().toLowerCase();
                let hasArabicTitle = this._lookupArabicTitleCache.get(cacheKey);
                if (hasArabicTitle === undefined) {
                  try {
                    const lf = await targetSP.web.lists.getById(lookupListId).fields.select('InternalName', 'Title')();
                    const norm = (s: any): string => String(s || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                    hasArabicTitle = (lf || []).some((f: any) => {
                      const internal = norm(f?.InternalName);
                      const title = norm(f?.Title);
                      return internal === 'arabictitle' || title === 'arabictitle';
                    });
                  } catch {
                    hasArabicTitle = false;
                  }
                  this._lookupArabicTitleCache.set(cacheKey, !!hasArabicTitle);
                }

                if (hasArabicTitle) {
                  // Resolve actual internal name for ArabicTitle (may be Arabic_x0020_Title, etc.)
                  const lf = await targetSP.web.lists.getById(lookupListId).fields.select('InternalName', 'Title')();
                  const norm = (s: any): string => String(s || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                  const found = (lf || []).find((f: any) => {
                    const internal = norm(f?.InternalName);
                    const title = norm(f?.Title);
                    return internal === 'arabictitle' || title === 'arabictitle';
                  });
                  arabicLookupField = found?.InternalName ? String(found.InternalName) : 'ArabicTitle';
                }
              } catch {
                arabicLookupField = null;
              }
            }

            const lookupItem = await targetSP.web.lists
              .getById(lookupListId)
              .items.getById(jobTitleId)
              .select(...[lookupField, arabicLookupField].filter(Boolean) as string[])();

            const lookupText = (lookupItem as any)?.[lookupField];
            const lookupArabicText = arabicLookupField ? (lookupItem as any)?.[arabicLookupField] : null;
            const chosenText = (isVacanciesArabic && lookupArabicText !== null && lookupArabicText !== undefined && String(lookupArabicText).trim() !== '')
              ? lookupArabicText
              : lookupText;
            if (lookupText !== null && lookupText !== undefined && String(lookupText).trim() !== '') {
              item = {
                ...(item || {}),
                JobTitle: { Id: jobTitleId, Title: chosenText },
              };
            } else if (looksLikeFieldMetadata(jobTitleRaw)) {
              item = {
                ...(item || {}),
                JobTitle: null,
              };
            }
          } else if (looksLikeFieldMetadata(jobTitleRaw)) {
            item = {
              ...(item || {}),
              JobTitle: null,
            };
          }
        } else if (looksLikeFieldMetadata(jobTitleRaw)) {
          item = {
            ...(item || {}),
            JobTitle: null,
          };
        }
      } catch (lookupRepairErr: any) {
        console.warn('[DynamicCRUD] Header dynamic: failed to repair JobTitle lookup value', lookupRepairErr);
      }

      console.log('[DynamicCRUD] Header dynamic: fetched item', {
        listName,
        itemId,
        hasItem: !!item,
        keysSample: item ? Object.keys(item).slice(0, 20) : [],
      });

      if (isVacanciesHeader) {
        this.applyVacanciesArabicFallbackInPlace(item);
      }

      this.setState({
        headerDynamicItem: item || null,
        headerDynamicItemId: itemId,
        headerDynamicLoading: false,
        headerDynamicError: null
      });
    } catch (e: any) {
      console.error('[DynamicCRUD] Header dynamic: failed to load item', e);
      this.setState({ headerDynamicItem: null, headerDynamicItemId: null, headerDynamicLoading: false, headerDynamicError: String(e?.message || e) });
    }
  };

  private handleDateChange = (type: 'from' | 'to', value: string) => {
    // Validate that start date is less than end date
    const isArabic = this.state.isArabic;

    if (type === 'from' && value) {
      // When setting from date, check if it exceeds toDate
      if (this.state.toDate) {
        const fromDate = new Date(value);
        const toDate = new Date(this.state.toDate);
        fromDate.setHours(0, 0, 0, 0);
        toDate.setHours(0, 0, 0, 0);

        if (fromDate > toDate) {
          this.showDateValidationMessage(isArabic ? 'تاريخ البداية يجب أن يكون أقل من تاريخ النهاية' : 'Start date must be less than end date');
          return;
        }
      }
    }

    if (type === 'to' && value) {
      // When setting to date, check if it's before fromDate
      if (this.state.fromDate) {
        const fromDate = new Date(this.state.fromDate);
        const toDate = new Date(value);
        fromDate.setHours(0, 0, 0, 0);
        toDate.setHours(0, 0, 0, 0);

        if (toDate < fromDate) {
          this.showDateValidationMessage(isArabic ? 'تاريخ النهاية يجب أن يكون أكبر من تاريخ البداية' : 'End date must be greater than start date');
          return;
        }
      }
    }

    // Clear any existing validation message
    this.clearDateValidationMessage();

    this.setState({
      [type === 'from' ? 'fromDate' : 'toDate']: value,
      currentPage: 1
    } as any, () => {
      void this.loadItems(this.state.selectedTabId || undefined);
    });
  };

  private showDateValidationMessage = (message: string): void => {
    // Remove existing message first
    this.clearDateValidationMessage();

    // Create message element
    const messageEl = document.createElement('div');
    messageEl.id = 'date-filter-validation-message';
    messageEl.className = 'date-filter-validation-message';
    messageEl.textContent = message;
    messageEl.style.cssText = 'color: #dc3545; font-size: 12px; margin-top: 4px; padding: 4px 8px; background-color: #f8d7da; border: 1px solid #f5c6cb; border-radius: 4px;';

    // Find the date filter container and append the message
    const dateFilterContainer = document.querySelector('.date-filter-wrapper') as HTMLElement;
    if (dateFilterContainer) {
      dateFilterContainer.appendChild(messageEl);
    }
  };

  private clearDateValidationMessage = (): void => {
    const existingMessage = document.getElementById('date-filter-validation-message');
    if (existingMessage) {
      existingMessage.remove();
    }
  };

  /**
   * On JobDetails.aspx (formOnly mode) the loader stays visible until the
   * readonly autofill fields (EmployeeName, Email, EmployeeID) are all populated.
   * Polls every 300ms. Safety timeout hides after 8s regardless.
   * The custom JS can also call window.__dahcHideFormLoader?.() at any time.
   */
  private _setupJobDetailsFormLoaderHide = (): void => {
    let hidden = false;
    const hide = () => {
      if (hidden) return;
      hidden = true;
      if (this._formLoaderSafetyTimer !== null) {
        clearTimeout(this._formLoaderSafetyTimer);
        this._formLoaderSafetyTimer = null;
      }
      if (this._formLoaderPollTimer !== null) {
        clearInterval(this._formLoaderPollTimer);
        this._formLoaderPollTimer = null;
      }
      window.removeEventListener('dynamicCrudFormAutofillReady', hide);
      delete (window as any).__dahcHideFormLoader;
      this.setState({ startupLoading: false });
    };

    // Allow custom JS to signal early if it wants
    (window as any).__dahcHideFormLoader = hide;
    window.addEventListener('dynamicCrudFormAutofillReady', hide, { once: true });

    // Poll until the three key autofill readonly fields all have values
    const autofillFields = ['EmployeeName-readonly', 'Email-readonly', 'EmployeeID-readonly'];
    const pollStart = Date.now();
    this._formLoaderPollTimer = setInterval(() => {
      const allFilled = autofillFields.every(name => {
        const el = document.querySelector(`[name="${name}"]`) as HTMLInputElement | null;
        return el !== null && el.value.trim() !== '';
      });
      if (allFilled || Date.now() - pollStart >= 8000) {
        hide();
      }
    }, 300);
  };

  private renderInlineFormOnly = async (): Promise<void> => {
    if (!this.props.formOnly) return;
    if (!this.modalService) return;

    const host = this.inlineFormHostRef.current;
    if (!host) return;

    const template = this.props.workflowFormTemplate || '';
    const conditions = this.props.workflowFormConditions || '';
    await this.modalService.renderInline(host, template, conditions);
  };
  // private mountDateFilter() {
  //   if (!this.props.enableDateFilter) return;

  //   const anchor = document.querySelector('[data-date-filter]');
  //   if (!anchor) return;

  //   const dateFilter = this.renderDateFilter();
  //   if (!dateFilter) return; // 🔑 IMPORTANT

  //   ReactDOM.render(dateFilter, anchor);
  // }


  async componentDidMount() {
    console.log('[DynamicCRUD] Component mounted', {
      itemsList: this.props.itemsList,
      tabsList: this.props.tabsList,
      tabsField: this.props.tabsField,
      lookupField: this.props.lookupField,
      formOnly: this.props.formOnly
    });

    this.responsiveMql = window.matchMedia('(max-width: 1024px)');
    this.setState({ isTabletOrBelow: this.responsiveMql.matches });
    this.responsiveMqlHandler = (e: MediaQueryListEvent) => {
      this.setState({ isTabletOrBelow: e.matches });
    };
    this.responsiveMql.addEventListener('change', this.responsiveMqlHandler);

    this.detectLanguage();
    this.initDateFilterCalendars();
    this.attachSearchDelegates();

    // JobDetails.aspx: validate URL param and Vacancy existence before anything else.
    // Returns true and triggers window.location.replace when a redirect is needed.
    if (await this._validateJobDetailsRedirect()) return;

    // Form-only mode: don't load tabs/items (no listing/table required)
    if (this.props.formOnly) {
      
    } else {

      if (this.props.tabsField) {
        
        await this.loadTabs();
      } else {
        
        await this.loadItems();
      }
    }

    // Attach CRUD event listeners to marked elements
    
    this.attachCrudEventListeners();
    this.attachTitleTooltips();
    this.applyTableDownloadLinkClasses();
   void this.checkDeletePermission().then((canDelete) => {
  this.setState({
    canDelete,
    deletePermissionLoaded: true
  });
}).catch(() => {
  this.setState({
    canDelete: false,
    deletePermissionLoaded: true
  });
});


    // Initialize modal service and load header in parallel, then inject custom JS
    const modalServicePromise = this.initializeModalService();
    const headerPromise = this.jobDetailsVacancy ? Promise.resolve() : this.loadHeaderDynamicItemIfNeeded();

    // Listen for item created/updated events to reload data
    window.addEventListener('dynamicCrudItemCreated', this.handleItemCreated);
    window.addEventListener('dynamicCrudItemUpdated', this.handleItemUpdated);

    try {
      // Wait for both modal service and header to be ready before injecting custom script
      await Promise.all([modalServicePromise, headerPromise]);

      // Inject and execute custom JavaScript after form and header are rendered
      this.injectCustomScript();
    } finally {
      if (this.props.formOnly) {
        const isJobDetailsPage = window.location.href.toLowerCase().includes('jobdetails');
        if (isJobDetailsPage) {
          // On JobDetails, defer hiding the loader until autofill signals ready
          this._setupJobDetailsFormLoaderHide();
        } else {
          this.setState({ startupLoading: false });
        }
      }
    }

    document.addEventListener('click', this.handleCalendarClickOutside);
    window.addEventListener('scroll', this.handleCalendarClose, true);
    window.addEventListener('resize', this.handleCalendarClose);
    document.addEventListener('keydown', this.handleCalendarEscapeKey);
    document.addEventListener('mousedown', this.handleRowsPerPageClickOutside);
  }

  private initDateFilterCalendars() {
    if (!this.dateFilterRef.current) return;

    this.modalService?.initializeDateCalendars(
      this.dateFilterRef.current
    );
  }

  private attachTitleTooltips = (): void => {
    this.detachTitleTooltips();

    if (!document.getElementById('dahc-title-tooltip-styles')) {
      const style = document.createElement('style');
      style.id = 'dahc-title-tooltip-styles';
      style.textContent = `
        .dahc-title-tooltip-container { position: fixed; z-index: 10050; pointer-events: auto; display: none; }
        .dahc-title-tooltip { background: rgba(0,0,0,0.85); color: #fff; padding: 8px 10px; border-radius: 6px; font-size: 12px; max-width: 360px; max-height: 320px; overflow: auto; line-height: 1.3; }
        .dahc-title-tooltip p, .dahc-title-tooltip div { margin: 0 0 6px; }
        .dahc-title-tooltip ul, .dahc-title-tooltip ol { margin: 4px 0; padding-left: 22px; }
        .dahc-title-tooltip img { display: block; max-width: 100%; max-height: 220px; height: auto; margin: 6px 0; }
      `;
      document.head.appendChild(style);
    }

    let tooltipContainer = document.getElementById('dahc-title-tooltip-container') as HTMLDivElement | null;
    if (!tooltipContainer) {
      tooltipContainer = document.createElement('div');
      tooltipContainer.id = 'dahc-title-tooltip-container';
      tooltipContainer.className = 'dahc-title-tooltip-container';
      tooltipContainer.innerHTML = `<div class="dahc-title-tooltip"></div>`;
      document.body.appendChild(tooltipContainer);
    }

    const tooltipInner = tooltipContainer.querySelector('.dahc-title-tooltip') as HTMLDivElement | null;
    if (!tooltipInner) {
      return;
    }
    tooltipContainer.addEventListener('mouseenter', this.titleTooltipMouseEnter);
    tooltipContainer.addEventListener('mouseleave', this.titleTooltipMouseLeave);

    const setTooltipPosition = (clientX: number, clientY: number): void => {
      const padding = 12;
      const gap = 12;
      const vw = window.innerWidth;
      const vh = window.innerHeight;
      tooltipContainer!.style.display = 'block';
      tooltipContainer!.style.left = '0px';
      tooltipContainer!.style.top = '0px';
      const rect = tooltipInner.getBoundingClientRect();
      let left = clientX + gap;
      let top = clientY + gap;
      if (left + rect.width + padding > vw) {
        left = Math.max(padding, clientX - rect.width - gap);
      }
      if (top + rect.height + padding > vh) {
        top = Math.max(padding, clientY - rect.height - gap);
      }
      tooltipContainer!.style.left = `${Math.round(left)}px`;
      tooltipContainer!.style.top = `${Math.round(top)}px`;
    };

    const sanitizeTooltipHtml = (rawValue: string): DocumentFragment => {
      const parsed = new DOMParser().parseFromString(rawValue || '', 'text/html');
      const fragment = document.createDocumentFragment();
      const allowedTags = new Set([
        'A', 'B', 'BLOCKQUOTE', 'BR', 'DIV', 'EM', 'H1', 'H2', 'H3', 'H4',
        'I', 'IMG', 'LI', 'OL', 'P', 'SPAN', 'STRONG', 'U', 'UL'
      ]);
      const droppedTags = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'SVG', 'MATH']);

      const appendSafeNode = (source: Node, target: Node): void => {
        if (source.nodeType === Node.TEXT_NODE) {
          target.appendChild(document.createTextNode(source.textContent || ''));
          return;
        }
        if (!(source instanceof Element)) {
          return;
        }
        if (droppedTags.has(source.tagName)) {
          return;
        }
        if (!allowedTags.has(source.tagName)) {
          Array.from(source.childNodes).forEach((child) => appendSafeNode(child, target));
          return;
        }

        const safeElement = document.createElement(source.tagName.toLowerCase());
        if (source.tagName === 'IMG') {
          const src = source.getAttribute('src') || '';
          let safeSrc = '';
          try {
            const protocol = new URL(src, document.baseURI).protocol;
            if (src && (protocol === 'http:' || protocol === 'https:')) {
              safeSrc = src;
            }
          } catch (_error) {
            // Ignore malformed image URLs.
          }
          if (!safeSrc) {
            const alt = source.getAttribute('alt');
            if (alt) {
              target.appendChild(document.createTextNode(alt));
            }
            return;
          }
          safeElement.setAttribute('src', safeSrc);
          const alt = source.getAttribute('alt');
          if (alt) {
            safeElement.setAttribute('alt', alt);
          }
        } else if (source.tagName === 'A') {
          const href = source.getAttribute('href') || '';
          try {
            const protocol = new URL(href, document.baseURI).protocol;
            if (href && (protocol === 'http:' || protocol === 'https:')) {
              safeElement.setAttribute('href', href);
            }
          } catch (_error) {
            // Ignore malformed link URLs.
          }
        }
        Array.from(source.childNodes).forEach((child) => appendSafeNode(child, safeElement));
        target.appendChild(safeElement);
      };

      Array.from(parsed.body.childNodes).forEach((child) => appendSafeNode(child, fragment));
      return fragment;
    };

    const showTooltipForEl = (el: HTMLElement, e: Event): void => {
      this.titleTooltipMouseEnter();
      const raw = (
        el.getAttribute('data-description') ||
        el.closest('[data-description]')?.getAttribute('data-description') ||
        el.getAttribute('title') ||
        ''
      ).trim();
      const content = sanitizeTooltipHtml(raw);
      if (!(content.textContent || '').trim() && !content.querySelector('img')) {
        tooltipContainer!.style.display = 'none';
        return;
      }
      tooltipInner.replaceChildren(content);
      const me = e as MouseEvent;
      const clientX = typeof me.clientX === 'number' ? me.clientX : (el.getBoundingClientRect().left + 10);
      const clientY = typeof me.clientY === 'number' ? me.clientY : (el.getBoundingClientRect().top + 10);
      setTooltipPosition(clientX, clientY);
    };

    const hideTooltip = (): void => {
      if (this.titleTooltipHideTimer !== null) {
        window.clearTimeout(this.titleTooltipHideTimer);
        this.titleTooltipHideTimer = null;
      }
      tooltipContainer!.style.display = 'none';
    };

    // Only show tooltip on case title links
    const candidates = document.querySelectorAll('a.case-title-link') as NodeListOf<HTMLElement>;
    const elements = Array.from(candidates);

    elements.forEach((el) => {
      if (this.titleTooltipHandlers.has(el)) {
        return;
      }
      const enter = (e: Event) => showTooltipForEl(el, e);
      const move = (e: Event) => {
        const me = e as MouseEvent;
        if (typeof me.clientX === 'number' && typeof me.clientY === 'number') {
          setTooltipPosition(me.clientX, me.clientY);
        }
      };
      const leave = (_e: Event) => {
        if (this.titleTooltipHideTimer !== null) {
          window.clearTimeout(this.titleTooltipHideTimer);
        }
        this.titleTooltipHideTimer = window.setTimeout(() => {
          tooltipContainer!.style.display = 'none';
          this.titleTooltipHideTimer = null;
        }, 250);
      };
      const touch = (e: Event) => {
        e.preventDefault();
        e.stopPropagation();
        const te = e as TouchEvent;
        const t = te.touches && te.touches.length > 0 ? te.touches[0] : null;
        if (tooltipContainer!.style.display === 'block') {
          hideTooltip();
          return;
        }
        const touchRaw = (
          el.getAttribute('data-description') ||
          el.closest('[data-description]')?.getAttribute('data-description') ||
          el.getAttribute('title') ||
          ''
        );
        const touchContent = sanitizeTooltipHtml(touchRaw);
        if (!(touchContent.textContent || '').trim() && !touchContent.querySelector('img')) {
          hideTooltip();
          return;
        }
        tooltipInner.replaceChildren(touchContent);
        const x = t ? t.clientX : (el.getBoundingClientRect().left + 10);
        const y = t ? t.clientY : (el.getBoundingClientRect().top + 10);
        setTooltipPosition(x, y);
      };

      el.addEventListener('mouseenter', enter);
      el.addEventListener('mousemove', move);
      el.addEventListener('mouseleave', leave);
      el.addEventListener('touchstart', touch, { passive: false } as any);

      this.titleTooltipHandlers.set(el, { enter, leave, move, touch });
    });
  };

  private detachTitleTooltips = (): void => {
    if (this.titleTooltipHideTimer !== null) {
      window.clearTimeout(this.titleTooltipHideTimer);
      this.titleTooltipHideTimer = null;
    }
    this.titleTooltipHandlers.forEach((h, el) => {
      el.removeEventListener('mouseenter', h.enter);
      el.removeEventListener('mousemove', h.move);
      el.removeEventListener('mouseleave', h.leave);
      el.removeEventListener('touchstart', h.touch as any);
    });
    this.titleTooltipHandlers.clear();

    const tooltipContainer = document.getElementById('dahc-title-tooltip-container') as HTMLElement | null;
    if (tooltipContainer) {
      tooltipContainer.removeEventListener('mouseenter', this.titleTooltipMouseEnter);
      tooltipContainer.removeEventListener('mouseleave', this.titleTooltipMouseLeave);
      tooltipContainer.style.display = 'none';
    }
  };

  private hideTitleTooltip = (): void => {
    if (this.titleTooltipHideTimer !== null) {
      window.clearTimeout(this.titleTooltipHideTimer);
      this.titleTooltipHideTimer = null;
    }
    const tooltipContainer = document.getElementById('dahc-title-tooltip-container') as HTMLElement | null;
    if (tooltipContainer) {
      tooltipContainer.style.display = 'none';
    }
  };

  private getPickerListName = (role: 'HiringManager' | 'Evaluator' | 'Approver'): string => {
    if (role === 'HiringManager') return 'Hiring Managers';
    if (role === 'Evaluator') return 'Evaluators';
    return 'Approvers';
  };

  private getEmployeeIdFromObj = (it: any): any => {
    const keys = Object.keys(it || {});
    const unwrap = (v: any): any => {
      if (v === null || v === undefined) return null;
      if (typeof v === 'string' || typeof v === 'number') return v;
      if (typeof v === 'object') {
        // Common SP shapes
        if (typeof (v as any).lookupValue === 'string' && String((v as any).lookupValue).trim() !== '') return (v as any).lookupValue;
        if (typeof (v as any).Title === 'string' && String((v as any).Title).trim() !== '') return (v as any).Title;
        if (typeof (v as any).Name === 'string' && String((v as any).Name).trim() !== '') return (v as any).Name;
        if (typeof (v as any).Id === 'number' && Number.isFinite((v as any).Id)) return (v as any).Id;
      }
      return v;
    };

    const normalizeKey = (k: string): string => String(k || '')
      .toLowerCase()
      .replace(/[^a-z0-9]/g, '');

    const normalizedKeyMap = new Map<string, string>();
    keys.forEach((k) => normalizedKeyMap.set(normalizeKey(k), k));

    const candidates = [
      'employeeid',
      'empid',
      'empioyeeid',
      'empioyeid',
    ];

    // First pass: look for exact candidate keys (prefer text/string values)
    for (const c of candidates) {
      const real = normalizedKeyMap.get(c);
      if (real) {
        const raw = it?.[real];
        const unwrapped = unwrap(raw);
        if (unwrapped !== null && unwrapped !== undefined && String(unwrapped).trim() !== '') return unwrapped;
      }
    }

    // Second pass: generic keys containing 'employee' ending with 'id', but
    // SKIP keys that end with 'idid' (like EmployeeIDId) — those are SP lookup
    // numeric ids, not the business EmployeeID text value.
    for (const k of keys) {
      const nk = normalizeKey(k);
      if (nk === 'id' || nk === 'itemid') continue;
      if (nk.endsWith('idid')) continue; // Skip EmployeeIDId-style lookup ids
      if (nk.includes('employee') && nk.endsWith('id')) {
        const raw = it?.[k];
        const unwrapped = unwrap(raw);
        if (unwrapped !== null && unwrapped !== undefined && String(unwrapped).trim() !== '') return unwrapped;
      }
    }

    // Last resort: if nothing found above, try the <FieldName>Id pattern (lookup numeric id)
    for (const c of candidates) {
      const realId = normalizedKeyMap.get(`${c}id`);
      if (realId) {
        const raw = it?.[realId];
        const unwrapped = unwrap(raw);
        const n = Number(unwrapped);
        if (Number.isFinite(n) && n > 0) return n;
      }
    }

    return null;
  };

  private openStatusDetails = async (role: 'HiringManager' | 'Evaluator' | 'Approver', employeeJobItemId: number): Promise<void> => {
    this.setState(
      {
        statusDetailsOpen: true,
        statusDetailsRole: role,
        statusDetailsEmployeeJobId: employeeJobItemId,
        statusDetailsLoading: true,
        statusDetailsError: null,
        statusDetailsRows: [],
      },
      async () => {
        try {
          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const itemsList = this.props.itemsList;
          if (!itemsList) {
            this.setState({ statusDetailsError: 'Employee Job list is not configured', statusDetailsLoading: false });
            return;
          }

          // 1. Fetch the Employee Job item (including expanded HiringManager / Approver lookup title if available)
          const roleLookupField = role === 'HiringManager' ? 'HiringManager' : role === 'Approver' ? 'Approver' : '';
          let currentAssigneeSourceAvailable = !!roleLookupField;
          let employeeJobItem: any = null;
          try {
            if (roleLookupField) {
              employeeJobItem = await targetSP.web.lists
                .getByTitle(itemsList)
                .items.getById(employeeJobItemId)
                .select('*', `${roleLookupField}/Id`, `${roleLookupField}/Title`)
                .expand(roleLookupField)();
            } else {
              employeeJobItem = await targetSP.web.lists
                .getByTitle(itemsList)
                .items.getById(employeeJobItemId)
                .select('*')();
            }
          } catch {
            employeeJobItem = await targetSP.web.lists
              .getByTitle(itemsList)
              .items.getById(employeeJobItemId)
              .select('*')();
          }

          const getFieldDisplayValues = (value: any): { ids: number[]; labels: string[] } => {
            if (value === null || value === undefined) return { ids: [], labels: [] };
            if (Array.isArray(value)) {
              return value.reduce(
                (result: { ids: number[]; labels: string[] }, entry: any) => {
                  const parsed = getFieldDisplayValues(entry);
                  result.ids.push(...parsed.ids);
                  result.labels.push(...parsed.labels);
                  return result;
                },
                { ids: [], labels: [] }
              );
            }
            if (typeof value === 'object') {
              const id = Number(value?.Id ?? value?.ID ?? value?.lookupId);
              const label = String(value?.Title ?? value?.lookupValue ?? value?.Name ?? '').trim();
              return {
                ids: Number.isFinite(id) && id > 0 ? [id] : [],
                labels: label ? [label] : []
              };
            }
            const text = String(value).trim();
            if (!text) return { ids: [], labels: [] };
            if (text.indexOf(';#') >= 0) {
              const parts = text.split(';#');
              const ids: number[] = [];
              const labels: string[] = [];
              for (let i = 0; i < parts.length; i += 2) {
                const id = Number(parts[i]);
                if (Number.isFinite(id) && id > 0) ids.push(id);
                if (parts[i + 1]) labels.push(parts[i + 1].trim());
              }
              return { ids, labels };
            }
            const numericValue = Number(text);
            return Number.isFinite(numericValue) && numericValue > 0
              ? { ids: [numericValue], labels: [] }
              : { ids: [], labels: [text] };
          };

          let currentAssignedNameFromEmpJob = roleLookupField
            ? getFieldDisplayValues(employeeJobItem?.[roleLookupField]).labels.join(', ')
            : '';

          // Extract JobID
          const jobIdValue = (() => {
            const jid =
              employeeJobItem?.__JobLookupId ??
              employeeJobItem?.JobIDId ??
              employeeJobItem?.JobIdId ??
              employeeJobItem?.JobID?.Id ??
              employeeJobItem?.JobId?.Id ??
              employeeJobItem?.JobID ??
              employeeJobItem?.JobId;
            const n = Number(jid);
            return Number.isFinite(n) && n > 0 ? String(n) : String(jid || '').trim();
          })();

          // Extract EmployeeID
          const employeeIdRaw =
            employeeJobItem?.EmployeeID ??
            employeeJobItem?.EmployeeId ??
            employeeJobItem?.Employee ??
            '';
          const employeeIdDisplay = getFieldDisplayValues(employeeIdRaw);
          const employeeIdValue = String(
            employeeIdDisplay.labels[0] ??
            employeeIdDisplay.ids[0] ??
            employeeJobItem?.Employee?.Title ??
            ''
          ).trim();

          if (!jobIdValue || !employeeIdValue) {
            this.setState({ statusDetailsError: 'JobID or EmployeeID not found on Employee Job item', statusDetailsLoading: false });
            return;
          }

          if (role === 'Evaluator') {
            const evaluatedJobList = targetSP.web.lists.getByTitle('Evaluated Job');
            const evaluatedJobFields: any[] = await evaluatedJobList.fields
              .select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString', 'LookupList')();
            const normalizeEvaluatedFieldName = (value: any): string => String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
            const findEvaluatedJobField = (names: string[]): any => {
              const candidates = names.map(normalizeEvaluatedFieldName);
              return (evaluatedJobFields || []).find((field: any) =>
                candidates.some((candidate) =>
                  normalizeEvaluatedFieldName(field?.InternalName) === candidate ||
                  normalizeEvaluatedFieldName(field?.EntityPropertyName) === candidate ||
                  normalizeEvaluatedFieldName(field?.Title) === candidate
                )
              );
            };
            const evaluatedJobIdField = findEvaluatedJobField(['JobID', 'Job Id', 'Job']);
            const evaluatedEmployeeField = findEvaluatedJobField(['EmployeeID', 'Employee Id', 'Employee']);
            const evaluatorField = findEvaluatedJobField(['EvaluatorID', 'Evaluator Id', 'Evaluator']);
            if (!evaluatedJobIdField?.InternalName || !evaluatedEmployeeField?.InternalName || !evaluatorField?.InternalName) {
              throw new Error('JobID, EmployeeID, or EvaluatorID field was not found on Evaluated Job');
            }

            const escapeXml = (value: any): string => String(value || '')
              .replace(/&/g, '&amp;')
              .replace(/</g, '&lt;')
              .replace(/>/g, '&gt;')
              .replace(/"/g, '&quot;')
              .replace(/'/g, '&apos;');
            const getCamlValueType = (field: any): string => {
              const type = String(field?.TypeAsString || '').toLowerCase();
              if (type.indexOf('lookup') >= 0) return 'Lookup';
              if (type === 'number' || type === 'integer' || type === 'currency') return 'Number';
              return 'Text';
            };
            const jobCamlValue = String(jobIdValue);
            const jobCondition = `<Eq><FieldRef Name="${escapeXml(evaluatedJobIdField.InternalName)}" /><Value Type="${getCamlValueType(evaluatedJobIdField)}">${escapeXml(jobCamlValue)}</Value></Eq>`;
            const evaluatedViewFields = ['ID', evaluatedEmployeeField.InternalName, evaluatorField.InternalName]
              .map((fieldName) => `<FieldRef Name="${escapeXml(fieldName)}" />`)
              .join('');
            const evaluatedViewXml = `<View><Query><Where>${jobCondition}</Where></Query><ViewFields>${evaluatedViewFields}</ViewFields><RowLimit>5000</RowLimit></View>`;
            const evaluatedRows: any[] = await evaluatedJobList.getItemsByCAMLQuery({ ViewXml: evaluatedViewXml });

            const employeeJobLookupId = Number(
              employeeJobItem?.EmployeeIDId ??
              employeeJobItem?.EmployeeIdId ??
              employeeJobItem?.EmployeeID?.Id ??
              employeeJobItem?.EmployeeId?.Id
            );
            let resolvedEmployeeLookupId = Number.isFinite(employeeJobLookupId) && employeeJobLookupId > 0
              ? employeeJobLookupId
              : null;
            if (!resolvedEmployeeLookupId && String(evaluatedEmployeeField?.TypeAsString || '').toLowerCase().indexOf('lookup') >= 0) {
              const employeeLookupListId = String(evaluatedEmployeeField?.LookupList || '').trim().replace(/^\{+|\}+$/g, '');
              if (employeeLookupListId) {
                const employeeLookupList = targetSP.web.lists.getById(employeeLookupListId);
                const employeeLookupFields: any[] = await employeeLookupList.fields
                  .select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString')();
                const employeeKeyField = employeeLookupFields.find((field: any) => {
                  const candidates = ['EmployeeID', 'EmployeeId', 'EmpID', 'EmpId'].map(normalizeEvaluatedFieldName);
                  return candidates.some((candidate) =>
                    normalizeEvaluatedFieldName(field?.InternalName) === candidate ||
                    normalizeEvaluatedFieldName(field?.EntityPropertyName) === candidate ||
                    normalizeEvaluatedFieldName(field?.Title) === candidate
                  );
                });
                const lookupSearchFields = [employeeKeyField, employeeLookupFields.find((field: any) =>
                  normalizeEvaluatedFieldName(field?.InternalName) === 'title' ||
                  normalizeEvaluatedFieldName(field?.Title) === 'title'
                )].filter((field: any, index: number, fields: any[]) =>
                  field?.InternalName && fields.findIndex((candidate: any) =>
                    candidate?.InternalName === field.InternalName
                  ) === index
                );
                for (const lookupSearchField of lookupSearchFields) {
                  const employeeValueType = getCamlValueType(lookupSearchField);
                  const employeeCondition = `<Eq><FieldRef Name="${escapeXml(lookupSearchField.InternalName)}" /><Value Type="${employeeValueType}">${escapeXml(employeeIdValue)}</Value></Eq>`;
                  const employeeLookupView = `<View><Query><Where>${employeeCondition}</Where></Query><ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit>1</RowLimit></View>`;
                  const employeeLookupRows: any[] = await employeeLookupList.getItemsByCAMLQuery({ ViewXml: employeeLookupView });
                  const resolvedId = Number(employeeLookupRows?.[0]?.Id ?? employeeLookupRows?.[0]?.ID);
                  if (Number.isFinite(resolvedId) && resolvedId > 0) {
                    resolvedEmployeeLookupId = resolvedId;
                    break;
                  }
                }
              }
            }
            const expectedEmployeeLabels = [
              employeeIdValue,
              ...getFieldDisplayValues(employeeJobItem?.EmployeeID).labels,
              ...getFieldDisplayValues(employeeJobItem?.EmployeeId).labels
            ].map((value) => value.trim().toLowerCase()).filter(Boolean);
            const matchingEvaluatedRows = (evaluatedRows || []).filter((row: any) => {
              const employeeValues = getFieldDisplayValues(row?.[evaluatedEmployeeField.InternalName]);
              const employeeIds = [
                ...employeeValues.ids,
                ...getFieldDisplayValues(row?.[`${evaluatedEmployeeField.InternalName}Id`]).ids
              ];
              if (resolvedEmployeeLookupId && employeeIds.indexOf(resolvedEmployeeLookupId) >= 0) {
                return true;
              }
              const employeeLabels = employeeValues.labels.map((value) => value.trim().toLowerCase());
              return expectedEmployeeLabels.some((value) => employeeLabels.indexOf(value) >= 0);
            });

            const evaluatorValues: { ids: number[]; labels: string[] } = matchingEvaluatedRows.reduce<{ ids: number[]; labels: string[] }>(
              (result: { ids: number[]; labels: string[] }, row: any) => {
                const directValues = getFieldDisplayValues(row?.[evaluatorField.InternalName]);
                const idValues = getFieldDisplayValues(row?.[`${evaluatorField.InternalName}Id`]);
                result.ids.push(...directValues.ids, ...idValues.ids);
                result.labels.push(...directValues.labels);
                return result;
              },
              { ids: [], labels: [] }
            );
            const evaluatorNames: string[] = Array.from(new Set<string>(
              evaluatorValues.labels.map((value: string) => value.trim()).filter((value: string) => Boolean(value))
            ));
            const unresolvedEvaluatorIds: number[] = Array.from(new Set<number>(evaluatorValues.ids))
              .filter((id: number) => !evaluatorNames.some((name: string) => Number(name) === id));
            if (unresolvedEvaluatorIds.length > 0) {
              const lookupListId = String(evaluatorField?.LookupList || '').trim().replace(/^\{+|\}+$/g, '');
              const evaluatorList = lookupListId
                ? targetSP.web.lists.getById(lookupListId)
                : targetSP.web.lists.getByTitle('Evaluators');
              const resolvedNames = await Promise.all(unresolvedEvaluatorIds.map(async (id) => {
                const evaluator: any = await evaluatorList.items.getById(id).select('Title')();
                return String(evaluator?.Title || '').trim();
              }));
              evaluatorNames.push(...resolvedNames.filter(Boolean));
            }
            currentAssignedNameFromEmpJob = Array.from(new Set(evaluatorNames)).join(', ');
            currentAssigneeSourceAvailable = true;
          }

          const flowList = targetSP.web.lists.getByTitle('Application Flow');
          const flowFields: any[] = await flowList.fields
            .select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString')();
          const normalizeFieldName = (value: any): string => String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          const resolveFlowField = (name: string): any => {
            const normalizedName = normalizeFieldName(name);
            return (flowFields || []).find((field: any) =>
              normalizeFieldName(field?.InternalName) === normalizedName ||
              normalizeFieldName(field?.EntityPropertyName) === normalizedName ||
              normalizeFieldName(field?.Title) === normalizedName
            );
          };
          const employeeField = resolveFlowField('EmployeeID');
          if (!employeeField?.InternalName) {
            throw new Error('EmployeeID field was not found on Application Flow');
          }
          const jobField = resolveFlowField('JobID');

          //use CAML, which identifies fields by their internal names and uses their metadata types instead of OData’s ...ID interpretation. 
          const escapeXml = (value: any): string => String(value || '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&apos;');
          const getCamlValueType = (field: any): string => {
            const type = String(field?.TypeAsString || '').toLowerCase();
            if (type.indexOf('lookup') >= 0) return 'Lookup';
            if (type === 'number' || type === 'integer' || type === 'currency') return 'Number';
            if (type === 'datetime') return 'DateTime';
            if (type === 'boolean') return 'Boolean';
            return 'Text';
          };
          const buildCamlEquality = (field: any, value: any): string =>
            `<Eq><FieldRef Name="${escapeXml(field.InternalName)}" /><Value Type="${getCamlValueType(field)}">${escapeXml(value)}</Value></Eq>`;
          const conditions = [buildCamlEquality(employeeField, employeeIdValue)];
          if (jobField?.InternalName) {
            conditions.unshift(buildCamlEquality(jobField, jobIdValue));
          }
          const whereClause = conditions.length > 1
            ? `<And>${conditions[0]}${conditions[1]}</And>`
            : conditions[0];
          const viewFields = ['ID', 'Status', 'Comments', 'Remarks', 'UpdatedOn', 'Modified', 'Editor']
            .map((fieldName) => `<FieldRef Name="${fieldName}" />`)
            .join('');
          const viewXml = `<View><Query><Where>${whereClause}</Where><OrderBy><FieldRef Name="ID" Ascending="FALSE" /></OrderBy></Query><ViewFields>${viewFields}</ViewFields><RowLimit>5000</RowLimit></View>`;

          // 2. Fetch Application Flow items ordered by Id DESC (newest first)
          const fallbackItems: any[] = await flowList.getItemsByCAMLQuery({ ViewXml: viewXml });

          const roleKeywords: string[] = role === 'Approver'
            ? ['approver']
            : role === 'HiringManager'
              ? ['hiringmanager', 'hiring manager']
              : ['evaluator'];

          const assignPrefix = role === 'Approver'
            ? 'the application has been assigned to approver'
            : role === 'HiringManager'
              ? 'the application has been assigned to hiring manager'
              : 'the application has been assigned to evaluator';

          // Filter to only items for this role (ordered newest -> oldest by Id)
          const roleItems = (fallbackItems || []).filter((it: any) => {
            const r = String(it?.Remarks || '').toLowerCase();
            return roleKeywords.some((k) => r.includes(k));
          });

          // 3. Find the LATEST assignment record ("The application has been assigned to hiring manager - <Name>")
          const latestAssignIdx = roleItems.findIndex((it: any) =>
            String(it?.Remarks || '').trim().toLowerCase().startsWith(assignPrefix)
          );

          // Extract assignee name from "The application has been assigned to <role> - <Name>"
          const extractAssigneeNameFromRemarks = (remarks: string): string => {
            const parts = String(remarks || '').split(/\s+-\s+/);
            return parts.length > 1 ? parts.slice(1).join(' - ').trim() : '';
          };

          let activeFlowItems: any[] = [];
          let latestAssignedPersonName = currentAssigneeSourceAvailable ? currentAssignedNameFromEmpJob : '';

          if (latestAssignIdx >= 0) {
            const latestAssignItem = roleItems[latestAssignIdx];
            const parsedName = extractAssigneeNameFromRemarks(latestAssignItem?.Remarks);
            if (parsedName && !currentAssigneeSourceAvailable && !latestAssignedPersonName) {
              latestAssignedPersonName = parsedName;
            }

            // Everything from index 0 up to latestAssignIdx happened ON or AFTER the latest assignment
            // (since roleItems is sorted by Id descending, index 0 is the newest event).
            const itemsSinceLatestAssignment = roleItems.slice(0, latestAssignIdx + 1);

            // Check if the Hiring Manager / Approver has changed the status after being assigned
            const statusUpdateItems = itemsSinceLatestAssignment.filter((it: any) =>
              !String(it?.Remarks || '').trim().toLowerCase().startsWith(assignPrefix)
            );

            // If the assignee already updated the status (e.g. Shortlisted / Selected), show their status update(s);
            // otherwise show the single Pending assignment record.
            activeFlowItems = statusUpdateItems.length > 0 ? statusUpdateItems : [latestAssignItem];
          } else {
            activeFlowItems = roleItems.slice(0, 1);
          }

          // 4. Map to modal rows
          const enrichedRows = activeFlowItems.map((item: any) => {
            const remarks = String(item?.Remarks || '').trim();
            const isAssignmentRow = remarks.toLowerCase().startsWith(assignPrefix);

            const flowActorName = isAssignmentRow
              ? (extractAssigneeNameFromRemarks(remarks) || latestAssignedPersonName || String(item?.Editor?.Title || '').trim())
              : (latestAssignedPersonName || String(item?.Editor?.Title || '').trim());
            const actorName = currentAssigneeSourceAvailable ? currentAssignedNameFromEmpJob : flowActorName;

            const status = String(item?.Status || '').trim();
            const comments = String(item?.Comments || '').trim();
            const rawDate = item?.UpdatedOn || item?.Modified;
            const updatedOn = rawDate ? new Date(rawDate).toLocaleString() : '';

            return {
              Id: Number(item?.Id),
              ActorName: actorName,
              Status: status,
              Comments: comments,
              UpdatedOn: updatedOn,
            };
          });

          this.setState({ statusDetailsRows: enrichedRows, statusDetailsLoading: false });
        } catch (e: any) {
          this.setState({ statusDetailsError: String(e?.message || e), statusDetailsLoading: false });
        }
      }
    );
  };

  private closeStatusDetails = (): void => {
    this.setState({ statusDetailsOpen: false, statusDetailsRole: null, statusDetailsEmployeeJobId: null, statusDetailsRows: [], statusDetailsError: null });
  };

  private openUpdateStatus = async (
    employeeJobItemId: number,
    actorRole?: 'HiringManager' | 'Evaluator' | 'Approver' | null,
    actorEmployeeId?: string | number | null
  ): Promise<void> => {
    this.setState(
      {
        updateStatusOpen: true,
        updateStatusEmployeeJobId: employeeJobItemId,
        updateStatusLoading: true,
        updateStatusSaving: false,
        updateStatusError: null,
        updateStatusChoices: [],
        updateStatusSelected: '',
        updateStatusDropdownOpen: false,
        updateStatusAdminComments: '',
        updateStatusFieldInternalName: null,
        updateStatusAdminCommentsInternalName: null,
        updateStatusActorRole: actorRole ?? null,
        updateStatusActorEmployeeId: actorEmployeeId ?? null,
      },
      async () => {
        try {
          const itemsList = this.props.itemsList;
          if (!itemsList) {
            this.setState({ updateStatusError: 'Employee Job list is not configured', updateStatusLoading: false });
            return;
          }

          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const list = targetSP.web.lists.getByTitle(itemsList);

          const effectiveRoleRaw = (actorRole ?? this.state.updateStatusActorRole) || null;
          const effectiveRole = (() => {
            const r = String(effectiveRoleRaw || '').trim().toLowerCase();
            if (r === 'hiring manager' || r === 'hiringmanager') return 'HiringManager';
            if (r === 'approver') return 'Approver';
            if (r === 'evaluator') return 'Evaluator';
            return effectiveRoleRaw;
          })();
          // Default fields
          let statusFieldTitle = 'Status';
          let adminCommentsFieldTitle = 'AdminComments';
          // Approver should update its own status/remarks fields (not the global Status that may be workflow-controlled)
          if (effectiveRole === 'Approver') {
            statusFieldTitle = 'ApproverStatus';
            adminCommentsFieldTitle = 'ApproverRemarks';
          } else if (effectiveRole === 'HiringManager') {
            statusFieldTitle = 'HiringManagerStatus';
            // Some environments do not have a dedicated HiringManagerRemarks column.
            // Use the existing Remarks field and extract Hiring Manager specific entry from it.
            adminCommentsFieldTitle = 'Remarks';
          }

          let statusFieldInternalName: string | null = null;
          let adminCommentsInternalName: string | null = null;
          let choices: string[] = [];

          const tryResolveField = async (candidates: string[], wantChoices: boolean): Promise<{ internalName: string | null; choices?: string[] }> => {
            for (const title of candidates) {
              try {
                const q = list.fields.getByInternalNameOrTitle(title).select(wantChoices ? 'InternalName,Choices' : 'InternalName');
                const fi: any = await q();
                const internalName = String(fi?.InternalName || '').trim();
                if (internalName) {
                  return {
                    internalName,
                    choices: wantChoices ? ((fi?.Choices || []) as string[]) : undefined,
                  };
                }
              } catch {
                // try next
              }
            }
            return { internalName: null, choices: wantChoices ? [] : undefined };
          };

          try {
            const statusCandidates = effectiveRole === 'Approver'
              ? ['ApproverStatus', 'Approver Status']
              : [statusFieldTitle, 'Status'];
            const res = await tryResolveField(statusCandidates, true);
            statusFieldInternalName = res.internalName ? res.internalName : (effectiveRole === 'Approver' ? null : statusFieldTitle);
            choices = Array.isArray(res.choices) ? res.choices : [];
          } catch {
            // ignore
          }

          try {
            const commentsCandidates = effectiveRole === 'Approver'
              ? ['ApproverRemarks', 'Approver Remarks']
              : (effectiveRole === 'HiringManager'
                ? [adminCommentsFieldTitle, 'Remarks']
                : [adminCommentsFieldTitle, 'AdminComments']);
            const res2 = await tryResolveField(commentsCandidates, false);
            adminCommentsInternalName = res2.internalName ? res2.internalName : (effectiveRole === 'Approver' ? null : adminCommentsFieldTitle);
          } catch {
            // ignore
          }

          let currentStatus = '';
          let currentAdminComments = '';
          try {
            const item: any = await list.items.getById(employeeJobItemId).select('*')();
            const statusKey = statusFieldInternalName || statusFieldTitle;
            currentStatus = String(item?.[statusKey] || '').trim();
            // Prefill comments ONLY for Hiring Manager popup when there is existing data.
            // Other role-based modals remain empty to encourage fresh comment entry.
            if (effectiveRole === 'HiringManager') {
              const rawRemarksKey = adminCommentsInternalName || adminCommentsFieldTitle;
              const rawRemarks = String(item?.[rawRemarksKey] || '').trim();
              const extractHiringManagerRemarks = (remarksText: string): string => {
                const txt = String(remarksText || '').trim();
                if (!txt) return '';
                const lines = txt.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
                const keywords = ['hiringmanager', 'hiring manager', 'hm'];
                const pickFromLine = (line: string): string => {
                  // common formats: "Hiring Manager: ..." or "HiringManager - ..."
                  const m = line.match(/^(.*?)(:|-|\u2013|\u2014)\s*(.*)$/);
                  if (m && m[3]) return String(m[3]).trim();
                  // if no delimiter, return the whole line
                  return line.trim();
                };
                for (const l of lines) {
                  const lower = l.toLowerCase();
                  if (keywords.some(k => lower.includes(k))) {
                    const out = pickFromLine(l);
                    if (out) return out;
                  }
                }
                // Fallback: if remarks looks like a single entry, use it.
                if (lines.length === 1) return lines[0];
                return '';
              };
              currentAdminComments = extractHiringManagerRemarks(rawRemarks);
            } else {
              currentAdminComments = '';
            }
          } catch {
            // ignore
          }

          const normalizedChoices = Array.isArray(choices) ? choices : [];

          // Filter choices by actor role — each role only sees its allowed statuses
          const roleAllowedStatuses: Record<string, string[]> = {
            HiringManager: ['Shortlisted For Interview', 'Not Shortlisted'],
            Evaluator: [],   // empty = show all choices (configure later if needed)
            Approver: ['Selected', 'Not Selected'],    // Approver-specific choices
          };
          const actorRoleKey = (() => {
            const r = String(this.state.updateStatusActorRole || 'HiringManager').trim().toLowerCase();
            if (r === 'hiring manager' || r === 'hiringmanager') return 'HiringManager';
            if (r === 'approver') return 'Approver';
            if (r === 'evaluator') return 'Evaluator';
            return this.state.updateStatusActorRole || 'HiringManager';
          })();
          const allowed = roleAllowedStatuses[actorRoleKey] || [];
          const filteredChoices = allowed.length > 0
            ? normalizedChoices.filter(c => allowed.some(a => a.toLowerCase() === String(c).trim().toLowerCase()))
            : normalizedChoices;

          // If the allowed list has values not in the SP choice field, add them
          const finalChoices = allowed.length > 0
            ? allowed.filter(a => {
              // Include allowed values: either from SP choices or force-add
              return true;
            })
            : filteredChoices;

          const effectiveChoices = finalChoices;

          const hasCurrentInChoices = (() => {
            const cur = String(currentStatus || '').trim();
            if (!cur) return false;
            return (effectiveChoices || []).some((c) => String(c || '').trim().toLowerCase() === cur.toLowerCase());
          })();
          const selected = hasCurrentInChoices
            ? String(currentStatus || '').trim()
            : (effectiveChoices.length > 0 ? String(effectiveChoices[0]) : '');

          this.setState({
            updateStatusChoices: effectiveChoices,
            updateStatusSelected: selected,
            updateStatusAdminComments: currentAdminComments,
            updateStatusFieldInternalName: statusFieldInternalName,
            updateStatusAdminCommentsInternalName: adminCommentsInternalName,
            updateStatusLoading: false,
          });
        } catch (e: any) {
          this.setState({ updateStatusError: String(e?.message || e), updateStatusLoading: false });
        }
      }
    );
  };

  private closeUpdateStatus = (): void => {
    this.setState({
      updateStatusOpen: false,
      updateStatusEmployeeJobId: null,
      updateStatusLoading: false,
      updateStatusSaving: false,
      updateStatusError: null,
      updateStatusChoices: [],
      updateStatusSelected: '',
      updateStatusDropdownOpen: false,
      updateStatusAdminComments: '',
      updateStatusActorRole: null,
      updateStatusActorEmployeeId: null,
    });
  };

  private submitUpdateStatus = async (): Promise<void> => {
    const employeeJobItemId = this.state.updateStatusEmployeeJobId;
    const itemsList = this.props.itemsList;
    if (!employeeJobItemId || !itemsList) return;

    const selectedStatus = String(this.state.updateStatusSelected || '').trim();
    const adminComments = String(this.state.updateStatusAdminComments || '').trim();
    if (!selectedStatus) {
      this.setState({ updateStatusError: this.state.isArabic ? 'يرجى اختيار الحالة' : 'Please select a status' });
      return;
    }
    if (!adminComments) {
      this.setState({ updateStatusError: this.state.isArabic ? 'يرجى إدخال التعليقات' : 'Please enter comments' });
      return;
    }

    this.setState({ updateStatusSaving: true, updateStatusError: null });

    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const list = targetSP.web.lists.getByTitle(itemsList);

      const effectiveRole = (() => {
        const r = String(this.state.updateStatusActorRole || 'HiringManager').trim().toLowerCase();
        if (r === 'hiring manager' || r === 'hiringmanager') return 'HiringManager';
        if (r === 'approver') return 'Approver';
        if (r === 'evaluator') return 'Evaluator';
        return this.state.updateStatusActorRole || 'HiringManager';
      })();

      const updatePayload: any = {};

      if (effectiveRole === 'Approver') {
        const statusInternal = this.state.updateStatusFieldInternalName;
        if (!statusInternal) {
          this.setState({ updateStatusError: 'ApproverStatus field was not found on Employee Job', updateStatusSaving: false });
          return;
        }
        // Approver should ONLY update ApproverStatus. Do not touch global Status/Remarks/AdminComments.
        updatePayload[statusInternal] = selectedStatus;
      } else if (effectiveRole === 'HiringManager') {
        const statusInternal = this.state.updateStatusFieldInternalName;
        if (!statusInternal) {
          this.setState({ updateStatusError: 'HiringManagerStatus field was not found on Employee Job', updateStatusSaving: false });
          return;
        }
        // HiringManager should ONLY update HiringManagerStatus. Do not touch global Status/AdminComments.
        updatePayload[statusInternal] = selectedStatus;
      } else {
        // Fallback for other roles (if any) - update global Status/AdminComments
        const statusInternal = this.state.updateStatusFieldInternalName || 'Status';
        const adminCommentsInternal = this.state.updateStatusAdminCommentsInternalName || 'AdminComments';
        updatePayload[statusInternal] = selectedStatus;
        updatePayload[adminCommentsInternal] = adminComments;
      }

      await list.items.getById(employeeJobItemId).update(updatePayload);

      const jobIdRaw: any = (() => {
        const fromUrl = this.getJobIdFromUrl();
        if (fromUrl !== null) return fromUrl;

        try {
          const fromState = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
          const jid =
            fromState?.__JobLookupId ??
            fromState?.JobIDId ??
            fromState?.JobIdId ??
            fromState?.JobID?.Id ??
            fromState?.JobId?.Id;
          const n = Number(jid);
          return Number.isFinite(n) && n > 0 ? n : null;
        } catch {
          return null;
        }
      })();

      if (jobIdRaw !== null && jobIdRaw !== undefined && String(jobIdRaw).trim() !== '') {
        const now = new Date();
        const flowList = targetSP.web.lists.getByTitle('Application Flow');

        const resolveFlowField = async (fieldInternalOrTitle: string): Promise<{ internal: string; type: string }> => {
          try {
            const fi: any = await flowList.fields.getByInternalNameOrTitle(fieldInternalOrTitle)
              .select('InternalName', 'TypeAsString')();
            return {
              internal: String(fi?.InternalName || fieldInternalOrTitle).trim() || fieldInternalOrTitle,
              type: String(fi?.TypeAsString || '').toLowerCase(),
            };
          } catch {
            return { internal: fieldInternalOrTitle, type: '' };
          }
        };

        const coerceFlowFieldValue = async (fieldInternalName: string, value: any): Promise<any> => {
          try {
            const fi: any = await flowList.fields.getByInternalNameOrTitle(fieldInternalName)
              .select('TypeAsString', 'FieldTypeKind')();
            const typeAsString = String(fi?.TypeAsString || '').toLowerCase();

            if (typeAsString.includes('text') || typeAsString === 'note') {
              return value === null || value === undefined ? '' : String(value);
            }
            if (typeAsString === 'number' || typeAsString === 'integer' || typeAsString === 'currency') {
              const n = Number(value);
              return Number.isFinite(n) ? n : null;
            }
          } catch {
            // ignore
          }
          return value;
        };

        const explicitEmployeeId = this.state.updateStatusActorEmployeeId;
        let employeeIdForFlow: any = explicitEmployeeId ?? employeeJobItemId;

        // Only attempt extraction if no explicit EmployeeID was passed via data-employee-id
        if (explicitEmployeeId === null || explicitEmployeeId === undefined || String(explicitEmployeeId).trim() === '') {
          try {
            const fromState = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
            const extracted = this.getEmployeeIdFromObj(fromState);
            if (extracted !== null && extracted !== undefined && String(extracted).trim() !== '') {
              employeeIdForFlow = extracted;
            } else {
              const raw = await list.items.getById(employeeJobItemId).select('*')();
              const ex2 = this.getEmployeeIdFromObj(raw);
              if (ex2 !== null && ex2 !== undefined && String(ex2).trim() !== '') {
                employeeIdForFlow = ex2;
              }
            }
          } catch {
            // ignore
          }
        }

        const flowEmployeeId = await coerceFlowFieldValue('EmployeeID', employeeIdForFlow);

        const jobField = await resolveFlowField('JobID');
        const jobIdNumber = (() => {
          const n = Number(jobIdRaw);
          return Number.isFinite(n) ? n : null;
        })();
        const flowJobIdValue = await coerceFlowFieldValue(jobField.internal, jobIdRaw);

        const roleLabel = (() => {
          const role = this.state.updateStatusActorRole;
          if (role === 'HiringManager') return 'Hiring Manager';
          if (role === 'Approver') return 'Approver';
          if (role === 'Evaluator') return 'HR evaluator';
          return 'User';
        })();

        const flowPayload: any = {
          Status: selectedStatus,
          UpdatedOn: now,
          Remarks: `The ${roleLabel} has changed the status to ${selectedStatus}`,
          Comments: adminComments,
          EmployeeID: flowEmployeeId,
        };

        if (jobField.type.includes('lookup') && jobIdNumber !== null) {
          flowPayload[`${jobField.internal}Id`] = jobIdNumber;
        } else {
          flowPayload[jobField.internal] = flowJobIdValue;
        }

        await flowList.items.add(flowPayload);
      }

      this.setState({ updateStatusSaving: false });
      this.closeUpdateStatus();
      await this.loadItems(this.state.selectedTabId || undefined);
    } catch (e: any) {
      console.error('[DynamicCRUD] submitUpdateStatus failed', e);
      this.setState({ updateStatusError: String(e?.message || e), updateStatusSaving: false });
    }
  };

  private openVacancyStatusUpdate = async (employeeJobItemId: number): Promise<void> => {
    this.setState(
      {
        vacancyStatusOpen: true,
        vacancyStatusEmployeeJobId: employeeJobItemId,
        vacancyStatusLoading: true,
        vacancyStatusSaving: false,
        vacancyStatusError: null,
        vacancyStatusChoices: [],
        vacancyStatusSelected: '',
        vacancyStatusComments: '',
      },
      async () => {
        try {
          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);

          const vacancyStatusList = targetSP.web.lists.getByTitle('Vacancy Status');
          const items: any[] = await vacancyStatusList.items
            .select('Id', 'Title', 'Order0', 'IsActive')
            .filter('IsActive eq 1')
            .orderBy('Order0', true)
            .top(5000)();

          const choices = (items || []).map((item: any) => ({
            Id: Number(item.Id),
            Title: String(item.Title || ''),
            Order: Number(item.Order0 || 0),
          }));

          // Prefill the current Employee Job status; comments are entered fresh for each update.
          let currentStatus = '';
          try {
            const itemsList = this.props.itemsList;
            if (itemsList) {
              const ejItem: any = await targetSP.web.lists.getByTitle(itemsList).items.getById(employeeJobItemId).select('Status')();
              currentStatus = String(ejItem?.Status || '').trim();
            }
          } catch {
            // ignore
          }

          const selected = (() => {
            const cur = String(currentStatus || '').trim().toLowerCase();
            if (cur && (choices || []).some(c => String(c?.Title || '').trim().toLowerCase() === cur)) {
              return String(currentStatus || '').trim();
            }
            return choices.length > 0 ? choices[0].Title : '';
          })();

          this.setState({
            vacancyStatusChoices: choices,
            vacancyStatusSelected: selected,
            vacancyStatusComments: '',
            vacancyStatusLoading: false,
          });
        } catch (e: any) {
          this.setState({ vacancyStatusError: String(e?.message || e), vacancyStatusLoading: false });
        }
      }
    );
  };

  private closeVacancyStatusUpdate = (): void => {
    this.setState({
      vacancyStatusOpen: false,
      vacancyStatusEmployeeJobId: null,
      vacancyStatusLoading: false,
      vacancyStatusSaving: false,
      vacancyStatusError: null,
      vacancyStatusChoices: [],
      vacancyStatusSelected: '',
      vacancyStatusComments: '',
    });
  };

  private submitVacancyStatusUpdate = async (): Promise<void> => {
    const employeeJobItemId = this.state.vacancyStatusEmployeeJobId;
    const itemsList = this.props.itemsList;
    if (!employeeJobItemId || !itemsList) return;

    const selectedStatus = String(this.state.vacancyStatusSelected || '').trim();
    const comments = String(this.state.vacancyStatusComments || '').trim();
    if (!selectedStatus) {
      this.setState({ vacancyStatusError: this.state.isArabic ? 'يرجى اختيار الحالة' : 'Please select a status' });
      return;
    }
    if (!comments) {
      this.setState({ vacancyStatusError: this.state.isArabic ? 'يرجى إدخال التعليقات' : 'Please enter comments' });
      return;
    }

    this.setState({ vacancyStatusSaving: true, vacancyStatusError: null });

    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const list = targetSP.web.lists.getByTitle(itemsList);

      // Build update payload
      const updatePayload: any = {
        Status: selectedStatus,
        AdminComments: comments,
      };

      // If status is Selected or Declined, update HiredRejectedBy and HiredRejectedOn
      const statusLower = selectedStatus.toLowerCase();
      if (statusLower === 'selected' || statusLower === 'declined') {
        try {
          const currentUser = await targetSP.web.currentUser();
          const userName = currentUser?.Title || currentUser?.Email || 'Unknown User';
          updatePayload.HiredRejectedBy = userName;
          updatePayload.HiredRejectedOn = new Date().toISOString();
        } catch (userErr) {
          console.warn('[DynamicCRUD] Could not get current user for HiredRejectedBy', userErr);
        }
      }

      await list.items.getById(employeeJobItemId).update(updatePayload);

      const flowEmployeeId = await (async () => {
        try {
          const fromState = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
          const extracted = this.getEmployeeIdFromObj(fromState);
          if (extracted !== null && extracted !== undefined && String(extracted).trim() !== '') {
            return extracted;
          }
          const fetched = await list.items.getById(employeeJobItemId).select('*')();
          return this.getEmployeeIdFromObj(fetched) || employeeJobItemId;
        } catch {
          return employeeJobItemId;
        }
      })();

      const flowJobIdValue = await (async () => {
        try {
          const fromUrl = this.getJobIdFromUrl();
          if (fromUrl !== null) return fromUrl;
          const fromState = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
          if (fromState) {
            const jobId = Number(fromState?.JobIDId ?? fromState?.JobIdId ?? fromState?.JobID ?? fromState?.JobId ?? fromState?.__JobLookupId);
            if (Number.isFinite(jobId) && jobId > 0) return jobId;
          }
          // Fallback: fetch the Employee Job item to extract JobID
          try {
            const fetched = await list.items.getById(employeeJobItemId).select('*')();
            const jobId = Number(fetched?.JobIDId ?? fetched?.JobIdId ?? fetched?.JobID ?? fetched?.JobId ?? fetched?.__JobLookupId);
            if (Number.isFinite(jobId) && jobId > 0) return jobId;

            // Robust fallback: scan keys for anything that looks like a Job lookup id
            try {
              const keys = Object.keys(fetched || {});
              const normalizeKey = (k: string): string => String(k || '').toLowerCase().replace(/[^a-z0-9]/g, '');
              for (const k of keys) {
                const nk = normalizeKey(k);
                if (nk === 'id' || nk === 'itemid') continue;
                if (nk.includes('job') && (nk.endsWith('id') || nk.endsWith('idid'))) {
                  const v = Number((fetched as any)?.[k]);
                  if (Number.isFinite(v) && v > 0) return v;
                }
              }
            } catch {
              // ignore
            }

            const raw = fetched?.JobID ?? fetched?.JobId;
            const n = Number(raw);
            if (Number.isFinite(n) && n > 0) return n;
            const s = String(raw || '').trim();
            return s ? s : null;
          } catch {
            return null;
          }
        } catch {
          return null;
        }
      })();

      const flowList = targetSP.web.lists.getByTitle('Application Flow');
      const now = new Date().toISOString();

      const flowPayload: any = {
        Status: selectedStatus,
        UpdatedOn: now,
        Remarks: `Status updated to ${selectedStatus}`,
        Comments: comments,
        EmployeeID: flowEmployeeId,
      };

      if (flowJobIdValue !== null) {
        const jobField = await (async () => {
          try {
            const fields = await flowList.fields.select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString')();
            const normalize = (s: any): string => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
            const isJobIdField = (f: any): boolean => {
              const n1 = normalize(f?.InternalName);
              const n2 = normalize(f?.EntityPropertyName);
              const n3 = normalize(f?.Title);
              // Match exact and prefixed variants (e.g., JobID0)
              const candidates = ['jobid', 'jobidid'];
              const matches = candidates.some(c => n1 === c || n2 === c || n3 === c || n1.startsWith(c) || n2.startsWith(c) || n1.includes(c) || n2.includes(c) || n3.includes(c));
              return matches;
            };
            const jobF = (fields || []).find((f: any) => isJobIdField(f));
            return {
              internal: String(jobF?.InternalName || 'JobID'),
              type: String(jobF?.TypeAsString || '').toLowerCase(),
            };
          } catch {
            return { internal: 'JobID', type: '' };
          }
        })();

        try {
          console.log('[DynamicCRUD][VacancyStatus] Application Flow JobID detection:', {
            flowJobIdValue,
            detectedInternalName: jobField?.internal,
            detectedType: jobField?.type
          });
        } catch {
          // ignore
        }

        const jobIdNumber = Number(flowJobIdValue);
        if (jobField.type.includes('lookup') && Number.isFinite(jobIdNumber)) {
          flowPayload[`${jobField.internal}Id`] = jobIdNumber;
        } else {
          // Application Flow in this solution often uses a Text JobID column
          // Ensure we always write a string value (SharePoint is strict about types in some tenants)
          flowPayload[jobField.internal] = String(flowJobIdValue).trim();
        }
      }

      await flowList.items.add(flowPayload);
      await list.items.getById(employeeJobItemId).update({ AdminComments: '' });

      // ✅ LOG CAREER NOTIFICATION for status change
      try {
        // Get job title and applicant user ID from the Employee Job item
        const employeeJobItem = await list.items.getById(employeeJobItemId).select('*')();

        const applicantNameId = await resolveApplicantNameId(targetSP, itemsList, employeeJobItem);
        if (!applicantNameId) {
          console.warn('[DynamicCRUD] Could not resolve applicant userID.NameID', { employeeJobItemId });
        }
        const jobIdForNotif = Number(employeeJobItem?.JobIDId || employeeJobItem?.JobIdId || 0);

        const resolveApplicantEmail = (it: any): string => {
          const isProbablyMetadataUrl = (s: string): boolean => {
            const v = String(s || '').toLowerCase();
            return v.includes('/_api/$metadata') || v.includes('$metadata#') || v.includes('sp.listdata') || v.includes('@element');
          };

          const isEmail = (s: string): boolean => {
            const v = String(s || '').trim();
            if (!v) return false;
            if (isProbablyMetadataUrl(v)) return false;
            return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
          };

          try {
            const candidates = [
              it?.Email,
              it?.email,
              it?.UserEmail,
              it?.Useremail,
              it?.ApplicantEmail,
              it?.Applicantemail,
              it?.EmployeeEmail,
              it?.Employeeemail,
              it?.E_mail,
              it?.E_Mail,
              it?.EMail,
              it?.Eamil,
              it?.EmployeeID,
              it?.EmployeeId
            ];
            for (const v of candidates) {
              const s = String(v ?? '').trim();
              if (isEmail(s)) return s;
            }
            const values = Object.values(it || {});
            for (const v of values) {
              const s = String(v ?? '').trim();
              if (isEmail(s)) return s;
            }
          } catch {
          }
          return '';
        };
        const applicantEmail = resolveApplicantEmail(employeeJobItem);

        // Employee Job "Title" is often applicant name; fetch Vacancy title using the Job lookup id.
        let jobTitle = '';
        if (jobIdForNotif > 0) {
          try {
            const vacancy = await targetSP.web.lists.getByTitle('Vacancies').items.getById(jobIdForNotif).select('Title')();
            jobTitle = String((vacancy as any)?.Title || '').trim();
          } catch {
            // ignore; fallback below
          }
        }
        if (!jobTitle) {
          jobTitle = String(employeeJobItem?.Title || '').trim();
        }

        const userIdForNotif = applicantNameId || null;

        if (!jobTitle) {
          console.warn('[DynamicCRUD] Skip notification: missing jobTitle', { employeeJobItemId });
        } else if (!applicantEmail && !userIdForNotif) {
          console.warn('[DynamicCRUD] Skip notification: applicant NameID and email are missing', {
            employeeJobItemId,
            applicantEmail
          });
        } else {
          const buildNotificationMessage = (statusRaw: string, title: string): string => {
            const statusText = String(statusRaw || '').trim();
            const lower = statusText.toLowerCase();
            if (!statusText) return '';

            // Keep a few nice, user-friendly messages for common cases
            if (lower.includes('under review') || lower === 'reviewing') {
              return `Your application for the position of ${title} is currently under review.`;
            }
            if (lower.includes('under evaluation') || lower === 'evaluation' || lower.includes('evaluation')) {
              return `Your application for the position of ${title} is currently under evaluation.`;
            }
            if (lower.includes('shortlist') && !lower.includes('not')) {
              return `Your application for the position of ${title} has been shortlisted for an interview.`;
            }
            if (lower.includes('not shortlist')) {
              return `Your application for the position of ${title} was not shortlisted.`;
            }
            if (lower === 'selected') {
              return `Congratulations! You have been selected for the position of ${title}`;
            }
            if (lower.includes('not selected')) {
              return `Your application for the position of ${title} was not selected.`;
            }
            if (lower === 'accepted') {
              return `You have accepted the offer for the position of ${title}`;
            }
            if (lower === 'declined') {
              return `You have declined the offer for the position of ${title}`;
            }

            // Generic fallback: always notify using the real status text
            return `Your application for the position of ${title} status has been updated to: ${statusText}.`;
          };

          const notificationMessage = buildNotificationMessage(selectedStatus, jobTitle);

          if (notificationMessage) {
            // Import and call notification helper
            const { DynamicModalService } = await import('./DynamicModalService');
            const modalService = new DynamicModalService({
              context: this.props.context,
              siteRoot: this.props.siteRoot,
              itemsList: itemsList,
              isArabic: this.state.isArabic,
              enableTimePicker: this.props.enableTimePicker
            } as any);

            await (modalService as any).logCareerNotification(
              jobTitle,
              jobIdForNotif > 0 ? jobIdForNotif : null,
              userIdForNotif,
              notificationMessage,
              applicantEmail
            );
          } else {
            console.log('[DynamicCRUD] Notification not generated for this status (no mapping)', {
              selectedStatus,
              jobTitle,
              employeeJobItemId
            });
          }
        }
      } catch (notifErr) {
        console.error('[DynamicCRUD] Failed to log career notification for status update', notifErr);
      }

      this.setState({ vacancyStatusSaving: false });
      this.closeVacancyStatusUpdate();
      await this.loadItems(this.state.selectedTabId || undefined);
    } catch (e: any) {
      console.error('[DynamicCRUD] submitVacancyStatusUpdate failed', e);
      this.setState({ vacancyStatusError: String(e?.message || e), vacancyStatusSaving: false });
    }
  };

  private renderUpdateStatusModal = (): React.ReactNode => {
    if (!this.state.updateStatusOpen || !this.state.updateStatusEmployeeJobId) return null;

    const { updateStatusLoading, updateStatusSaving, updateStatusError, updateStatusChoices, updateStatusSelected, updateStatusDropdownOpen, updateStatusAdminComments } = this.state;

    const body = (
      <div
        className="dynamiccrud-modal dynamiccrud-update-status-modal"
        style={{
          position: 'fixed',
          zIndex: 10090,
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.55)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
        /* Backdrop click disabled - modal closes only via explicit buttons */
      >
        <style>{`
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown {
            position: relative;
            width: 100%;
            margin-top: .35rem;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__button {
            display: flex;
            align-items: center;
            justify-content: space-between;
            box-sizing: border-box;
            width: 100%;
            min-height: 48px;
            padding: .75rem 1rem;
            color: #002F70;
            background: #fff;
            border: 1px solid #8099B2;
            border-radius: 12px;
            font-family: Dubai, Arial, sans-serif;
            font-size: 16px;
            line-height: 20px;
            text-align: start;
            cursor: pointer;
            transition: border-color .2s ease, box-shadow .2s ease;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__button:focus-visible {
            border-color: #4d7094;
            box-shadow: 0 0 0 .2rem rgba(77, 112, 148, .2);
            outline: none;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__button:disabled {
            cursor: default;
            opacity: .65;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__value {
            min-width: 0;
            overflow: hidden;
            text-overflow: ellipsis;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__arrow {
            display: inline-flex;
            flex: 0 0 auto;
            margin-inline-start: 1rem;
            transition: transform .2s ease;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown--open .dynamiccrud-status-dropdown__arrow {
            transform: rotate(180deg);
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__menu {
            position: absolute;
            z-index: 20;
            top: calc(100% + 4px);
            inset-inline: 0;
            box-sizing: border-box;
            width: 100%;
            max-height: 240px;
            overflow-y: auto;
            background: #fff;
            border: 1px solid #8099B2;
            border-radius: 8px;
            box-shadow: 0 5px 14px rgba(0, 47, 112, .14);
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__list {
            margin: 0;
            padding: 4px 0;
            list-style: none;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__option {
            padding: .65rem 1rem;
            color: #002F70;
            font-family: Dubai, Arial, sans-serif;
            font-size: 16px;
            line-height: 20px;
            cursor: pointer;
          }
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__option:hover,
          .dynamiccrud-update-status-modal .dynamiccrud-status-dropdown__option--selected {
            background: #eef6fc;
          }
        `}</style>
        <div className="dynamiccrud-modal__content" style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '640px', padding: '16px' }}>
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{this.state.isArabic ? 'تحديث الحالة' : 'Update Status'}</h3>
            <button type="button" className="dynamiccrud-modal__close" role="button" aria-label="Close" onClick={this.closeUpdateStatus} disabled={updateStatusSaving}>×</button>
          </div>

          {updateStatusLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px 0' }}>{this.state.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {updateStatusError && <div className="dynamiccrud-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{updateStatusError}</div>}

          {!updateStatusLoading && (
            <div className="dynamiccrud-modal__body" style={{ marginTop: '12px', display: 'grid', gap: '12px' }}>
              <div className="dynamiccrud-modal__field">
                <label style={{ display: 'block', marginBottom: '6px', fontWeight: 600 }}>
                  {this.state.isArabic ? 'الحالة' : 'Status'}
                </label>
                <div
                  className={`dynamiccrud-status-dropdown ${updateStatusDropdownOpen ? 'dynamiccrud-status-dropdown--open' : ''}`}
                  dir={this.state.isArabic ? 'rtl' : 'ltr'}
                >
                  <button
                    type="button"
                    className="dynamiccrud-status-dropdown__button"
                    onClick={() => this.setState((prevState) => ({ updateStatusDropdownOpen: !prevState.updateStatusDropdownOpen }))}
                    onKeyDown={(e) => {
                      if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') {
                        e.preventDefault();
                        this.setState({ updateStatusDropdownOpen: true });
                      }
                    }}
                    disabled={updateStatusSaving}
                    aria-expanded={updateStatusDropdownOpen}
                    aria-haspopup="listbox"
                  >
                    <span className="dynamiccrud-status-dropdown__value">{updateStatusSelected}</span>
                    <span className="dynamiccrud-status-dropdown__arrow" aria-hidden="true">
                      <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                    </span>
                  </button>
                  {updateStatusDropdownOpen && (
                    <div className="dynamiccrud-status-dropdown__menu">
                      <ul className="dynamiccrud-status-dropdown__list" role="listbox">
                        {(updateStatusChoices || []).map((choice) => {
                          const isSelected = updateStatusSelected === choice;
                          return (
                            <li
                              key={choice}
                              className={`dynamiccrud-status-dropdown__option ${isSelected ? 'dynamiccrud-status-dropdown__option--selected' : ''}`}
                              onClick={() => this.setState({ updateStatusSelected: choice, updateStatusDropdownOpen: false, updateStatusError: null })}
                              role="option"
                              aria-selected={isSelected}
                            >
                              {choice}
                            </li>
                          );
                        })}
                      </ul>
                    </div>
                  )}
                </div>
              </div>

              <div className="dynamiccrud-modal__field">
                <label style={{ display: 'block', marginBottom: '6px', fontWeight: 600 }}>
                  {(() => {
                    const r = String(this.state.updateStatusActorRole || '').toLowerCase();
                    const isHm = r === 'hiringmanager' || r === 'hiring manager';
                    return this.state.isArabic ? 'تعليقات' : (isHm ? 'Comments' : 'Admin Comments');
                  })()}
                </label>
                <textarea
                  value={updateStatusAdminComments}
                  onChange={(e) => this.setState({ updateStatusAdminComments: (e.target as HTMLTextAreaElement).value, updateStatusError: null })}
                  rows={4}
                  style={{ width: '100%', padding: '8px', border: '1px solid #CCD6E0', borderRadius: '6px', resize: 'vertical' }}
                  disabled={updateStatusSaving}
                />
              </div>

              <div className="dynamiccrud-modal__actions" style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '4px' }}>
                <button type="button" className="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel" onClick={this.closeUpdateStatus} disabled={updateStatusSaving}>
                  {this.state.isArabic ? 'إلغاء' : 'Cancel'}
                </button>
                <button type="button" className="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit" onClick={() => void this.submitUpdateStatus()} disabled={updateStatusSaving}>
                  {updateStatusSaving ? (this.state.isArabic ? 'جاري الحفظ...' : 'Saving...') : (this.state.isArabic ? 'حفظ' : 'Save')}
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
    );

    return ReactDOM.createPortal(body, document.body);
  };

  private openHistory = async (employeeJobItemId: number): Promise<void> => {
    this.setState(
      {
        historyOpen: true,
        historyEmployeeJobId: employeeJobItemId,
        historyLoading: true,
        historyError: null,
        historyRows: [],
      },
      async () => {
        try {
          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const escapeOData = (s: string): string => String(s || '').replace(/'/g, "''");
          const flowList = targetSP.web.lists.getByTitle('Application Flow');

          const baseQuery = flowList.items
            .select('Id', 'UpdatedOn', 'Status', 'Remarks', 'Comments', 'EmployeeID', 'JobID')
            .orderBy('UpdatedOn', false);

          const getJobIdFromObj = (obj: any): string | number | null => {
            const raw =
              obj?.__JobLookupId ??
              obj?.JobIDId ??
              obj?.JobIdId ??
              obj?.JobID?.Id ??
              obj?.JobId?.Id ??
              obj?.JobID ??
              obj?.JobId;

            if (raw === null || raw === undefined) return null;
            const txt = String(raw).trim();
            if (!txt) return null;
            const n = Number(txt);
            return Number.isFinite(n) && n > 0 ? n : txt;
          };

          let employeeIdForFlow: string | number | null = employeeJobItemId;
          let jobIdForFlow: string | number | null = null;
          try {
            const fromState = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
            const extracted = this.getEmployeeIdFromObj(fromState);
            const extractedJobId = getJobIdFromObj(fromState);
            if (extracted !== null && extracted !== undefined && String(extracted).trim() !== '') {
              employeeIdForFlow = extracted;
            } else {
              const itemsList = this.props.itemsList;
              if (itemsList) {
                const fetched = await targetSP.web.lists.getByTitle(itemsList).items.getById(employeeJobItemId).select('*')();
                const ex2 = this.getEmployeeIdFromObj(fetched);
                if (ex2 !== null && ex2 !== undefined && String(ex2).trim() !== '') {
                  employeeIdForFlow = ex2;
                }
                const exJob = getJobIdFromObj(fetched);
                if (exJob !== null && exJob !== undefined && String(exJob).trim() !== '') {
                  jobIdForFlow = exJob;
                }
              }
            }

            if (jobIdForFlow === null && extractedJobId !== null && extractedJobId !== undefined && String(extractedJobId).trim() !== '') {
              jobIdForFlow = extractedJobId;
            }
          } catch {
            // ignore
          }

          if (jobIdForFlow === null || jobIdForFlow === undefined || String(jobIdForFlow).trim() === '') {
            try {
              const itemsList = this.props.itemsList;
              if (itemsList) {
                const fetched = await targetSP.web.lists.getByTitle(itemsList).items.getById(employeeJobItemId).select('*')();
                const exJob = getJobIdFromObj(fetched);
                if (exJob !== null && exJob !== undefined && String(exJob).trim() !== '') {
                  jobIdForFlow = exJob;
                }
                if (employeeIdForFlow === null || employeeIdForFlow === undefined || String(employeeIdForFlow).trim() === '') {
                  const exEmployee = this.getEmployeeIdFromObj(fetched);
                  if (exEmployee !== null && exEmployee !== undefined && String(exEmployee).trim() !== '') {
                    employeeIdForFlow = exEmployee;
                  }
                }
              }
            } catch {
              // ignore
            }
          }

          if (employeeIdForFlow === null || employeeIdForFlow === undefined || String(employeeIdForFlow).trim() === '' ||
            jobIdForFlow === null || jobIdForFlow === undefined || String(jobIdForFlow).trim() === '') {
            this.setState({ historyRows: [], historyLoading: false, historyError: this.state.isArabic ? 'تعذر تحديد بيانات الطلب.' : 'Unable to determine the selected application identifiers.' });
            return;
          }

          const employeeIdText = String(employeeIdForFlow).trim();
          const jobIdText = String(jobIdForFlow).trim();
          const employeeIdNumber = Number(employeeIdText);
          const jobIdNumber = Number(jobIdText);
          const hasEmployeeIdNumber = Number.isFinite(employeeIdNumber);
          const hasJobIdNumber = Number.isFinite(jobIdNumber);

          let rows: any[] = [];
          const filterCandidates: string[] = [];

          if (hasEmployeeIdNumber && hasJobIdNumber) {
            filterCandidates.push(`EmployeeID eq ${employeeIdNumber} and JobID eq ${jobIdNumber}`);
            filterCandidates.push(`EmployeeID eq ${employeeIdNumber} and JobIDId eq ${jobIdNumber}`);
          }
          if (hasEmployeeIdNumber) {
            filterCandidates.push(`EmployeeID eq ${employeeIdNumber} and JobID eq '${escapeOData(jobIdText)}'`);
          }
          if (hasJobIdNumber) {
            filterCandidates.push(`EmployeeID eq '${escapeOData(employeeIdText)}' and JobID eq ${jobIdNumber}`);
            filterCandidates.push(`EmployeeID eq '${escapeOData(employeeIdText)}' and JobIDId eq ${jobIdNumber}`);
          }
          filterCandidates.push(`EmployeeID eq '${escapeOData(employeeIdText)}' and JobID eq '${escapeOData(jobIdText)}'`);

          for (let i = 0; i < filterCandidates.length; i++) {
            const filter = filterCandidates[i];
            try {
              const result = await baseQuery.filter(filter)();
              rows = result || [];
              if (rows.length > 0 || i === filterCandidates.length - 1) {
                break;
              }
            } catch {
              // try next candidate
            }
          }

          this.setState({ historyRows: rows || [], historyLoading: false });
        } catch (e: any) {
          this.setState({ historyError: String(e?.message || e), historyLoading: false });
        }
      }
    );
  };

  private closeHistory = (): void => {
    this.setState({ historyOpen: false, historyEmployeeJobId: null, historyLoading: false, historyError: null, historyRows: [] });
  };

  private renderHistoryModal = (): React.ReactNode => {
    if (!this.state.historyOpen || !this.state.historyEmployeeJobId) return null;

    const { historyLoading, historyError, historyRows } = this.state;

    const body = (
      <div
        className="dynamiccrud-modal dynamiccrud-history-modal"
        style={{
          position: 'fixed',
          zIndex: 10085,
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.55)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
        /* Backdrop click disabled - modal closes only via explicit buttons */
      >
        <div className="dynamiccrud-modal__content" style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '1100px', maxHeight: '80vh', overflow: 'auto', padding: '16px' }}>
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{this.state.isArabic ? 'السجل' : 'History'}</h3>
            <button type="button" className="dynamiccrud-modal__close" role="button" aria-label="Close" onClick={this.closeHistory}>×</button>
          </div>

          {historyLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px 0' }}>{this.state.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {historyError && <div className="dynamiccrud-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{historyError}</div>}

          {!historyLoading && !historyError && (
            <table style={{ width: '100%', borderCollapse: 'collapse', marginTop: '12px' }}>
              <thead>
                <tr>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.state.isArabic ? 'التاريخ' : 'Date'}</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.state.isArabic ? 'الحالة' : 'Status'}</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.state.isArabic ? 'ملاحظات' : 'Remarks'}</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.state.isArabic ? 'تعليقات' : 'Comments'}</th>
                </tr>
              </thead>
              <tbody>
                {(historyRows || []).length === 0 ? (
                  <tr>
                    <td colSpan={4} style={{ padding: '10px' }}>{this.state.isArabic ? 'لا توجد بيانات' : 'No rows found'}</td>
                  </tr>
                ) : (
                  (historyRows || []).map((r) => (
                    <tr key={r.Id}>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{r.UpdatedOn ? this.formatDateTimeUniversal(String(r.UpdatedOn)).full : ''}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String(r.Status || '')}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String((r as any).Remarks || '')}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String((r as any).Comments || '')}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>
    );

    return ReactDOM.createPortal(body, document.body);
  };

  private renderStatusDetailsModal = (): React.ReactNode => {
    if (!this.state.statusDetailsOpen || !this.state.statusDetailsRole) return null;

    const { statusDetailsRole, statusDetailsLoading, statusDetailsError, statusDetailsRows } = this.state;
    const statusRoleLabel = statusDetailsRole === 'HiringManager' ? 'Hiring Manager' : statusDetailsRole;

    const body = (
      <div
        className="dynamiccrud-modal dynamiccrud-status-details-modal"
        style={{
          position: 'fixed',
          zIndex: 10080,
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.55)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
        /* Backdrop click disabled - modal closes only via explicit buttons */
      >
        <div className="dynamiccrud-modal__content" style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '900px', maxHeight: '80vh', overflow: 'auto', padding: '16px' }}>
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{`${statusRoleLabel} Status Details`}</h3>
            <button type="button" className="dynamiccrud-modal__close" role="button" aria-label="Close" onClick={this.closeStatusDetails}>×</button>
          </div>

          {statusDetailsLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px 0' }}>{this.state.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {statusDetailsError && <div className="dynamiccrud-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{statusDetailsError}</div>}

          {!statusDetailsLoading && !statusDetailsError && (
            <table style={{ width: '100%', borderCollapse: 'collapse', marginTop: '12px' }}>
              <thead>
                <tr>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{statusRoleLabel} Name</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>Status</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>Date</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>Comment</th>
                </tr>
              </thead>
              <tbody>
                {(statusDetailsRows || []).length === 0 ? (
                  <tr>
                    <td colSpan={4} style={{ padding: '10px' }}>{this.state.isArabic ? 'لا توجد بيانات' : 'No rows found'}</td>
                  </tr>
                ) : (
                  (statusDetailsRows || []).map((r) => (
                    <tr key={r.Id}>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String((r as any).ActorName || '')}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String(r.Status || '')}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{r.UpdatedOn ? this.formatDateTimeUniversal(String(r.UpdatedOn)).full : ''}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String((r as any).Comments || '')}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>
    );

    return ReactDOM.createPortal(body, document.body);
  };

  private updateAssignButtonsDisabledState = (): void => {
    const buttons = Array.from(document.querySelectorAll('[data-assign-role]')) as HTMLButtonElement[];
    const disabled = this.state.selectedRowIds.length === 0;
    buttons.forEach((btn) => {
      btn.disabled = disabled;
    });
  };

  private syncSelectionCheckboxesToDom = (): void => {
    const selected = new Set(this.state.selectedRowIds);
    const rowCbs = Array.from(document.querySelectorAll('[data-applicant-row-select][data-item-id]')) as HTMLInputElement[];
    rowCbs.forEach((cb) => {
      const rawId = cb.getAttribute('data-item-id');
      const id = rawId ? Number(rawId) : NaN;
      if (!Number.isFinite(id)) return;
      cb.checked = selected.has(id);
    });

    const selectAll = document.querySelector('[data-applicants-select-all]') as HTMLInputElement | null;
    if (selectAll) {
      const ids = rowCbs
        .map(cb => Number(cb.getAttribute('data-item-id')))
        .filter(n => Number.isFinite(n));
      const allSelected = ids.length > 0 && ids.every(id => selected.has(id));
      const someSelected = ids.some(id => selected.has(id));
      selectAll.checked = allSelected;
      selectAll.indeterminate = someSelected && !allSelected;
    }
  };

  private openPicker = async (role: 'HiringManager' | 'Evaluator' | 'Approver'): Promise<void> => {
    this.setState(
      {
        pickerOpen: true,
        pickerRole: role,
        pickerLoading: true,
        pickerError: null,
        pickerItems: [],
        pickerSearch: '',
        pickerSelectedIds: [],
        pickerSortColumn: 'Title',
        pickerSortDirection: 'asc',
        pickerPage: 1,
      },
      async () => {
        try {
          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const listName = this.getPickerListName(role);
          // Department is a lookup in some environments; it requires $expand and Department/Title in $select
          const requestWithDepartment = targetSP.web.lists
            .getByTitle(listName)
            .items
            .select('Id', 'Title', 'EmployeeId', 'Email', 'Department/Title', 'isActive')
            .expand('Department');

          const requestWithoutDepartment = targetSP.web.lists
            .getByTitle(listName)
            .items
            .select('Id', 'Title', 'EmployeeId', 'Email', 'isActive');

          let rows: any[] = [];
          try {
            try {
              rows = await requestWithDepartment.filter('isActive eq 1')();
            } catch {
              rows = await requestWithoutDepartment.filter('isActive eq 1')();
            }
          } catch {
            try {
              try {
                rows = await requestWithDepartment.filter('isActive eq true')();
              } catch {
                rows = await requestWithoutDepartment.filter('isActive eq true')();
              }
            } catch {
              try {
                rows = await requestWithDepartment();
              } catch {
                rows = await requestWithoutDepartment();
              }
            }
          }

          this.setState({ pickerItems: rows as any[], pickerLoading: false });
        } catch (e: any) {
          this.setState({ pickerError: String(e?.message || e), pickerLoading: false });
        }
      }
    );
  };

  private closePicker = (): void => {
    this.setState({ pickerOpen: false, pickerRole: null, pickerSelectedIds: [], pickerSearch: '', pickerPage: 1 });
  };

  private submitPicker = async (): Promise<void> => {
    const { pickerRole, pickerSelectedIds, selectedRowIds } = this.state;
    if (!pickerRole) return;
    if (!pickerSelectedIds || pickerSelectedIds.length === 0) {
      this.setState({ pickerError: this.state.isArabic ? 'يرجى اختيار عنصر واحد على الأقل' : 'Please select at least one item' });
      return;
    }
    if (selectedRowIds.length === 0) return;

    try {
      const itemsList = this.props.itemsList;
      if (!itemsList) return;
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);

      const selectedPeople = pickerSelectedIds
        .map((id) => (this.state.pickerItems || []).find((p) => p.Id === id))
        .filter(Boolean) as any[];
      const selectedPeopleTitles = selectedPeople
        .map((p) => String(p?.Title || '').trim())
        .filter(Boolean)
        .join('; ');
      if (selectedPeopleTitles.length === 0) {
        this.setState({ pickerError: this.state.isArabic ? 'الاسم غير متوفر' : 'Selected person Title is missing' });
        return;
      }

      // Application Flow expects JobID as a text field (not lookup)
      const jobIdText = (() => {
        const jobId = this.getJobIdFromUrl();
        return jobId !== null ? String(jobId) : null;
      })();

      // Build EmployeeID mapping from the loaded Employee Job rows.
      // We intentionally prefer the business field "EmployeeID" (case-insensitive) over the SharePoint item Id.
      const employeeIdByEmployeeJobItemId: { [k: number]: string | number } = {};
      const all = (this.state.allItems || []).concat(this.state.items || []);
      const seen = new Set<number>();
      const getEmployeeIdFromObj = (it: any): any => {
        const keys = Object.keys(it || {});
        const normalizeKey = (k: string): string => String(k || '')
          .toLowerCase()
          .replace(/[^a-z0-9]/g, '');

        // Support common variants / typos seen in templates or internal names (e.g., EmpIoyeeID).
        const candidates = new Set<string>([
          'employeeid',
          'employeeid0',
          'employeeid1',
          'employeeidvalue',
          'empioyeeid', // "EmpIoyeeID" (i instead of l)
        ]);

        const employeeIdKey = keys.find((k) => {
          const nk = normalizeKey(k);
          if (candidates.has(nk)) return true;

          // Heuristic fallback: match keys like employee_x0020_id, employeeidnumber, etc.
          // but avoid the list item Id itself.
          if (nk === 'id') return false;
          return nk.includes('employee') && nk.endsWith('id');
        });

        return employeeIdKey ? (it as any)[employeeIdKey] : undefined;
      };
      all.forEach((it: any) => {
        const id = Number(it?.Id);
        if (!Number.isFinite(id) || seen.has(id)) return;
        seen.add(id);

        const val = getEmployeeIdFromObj(it);
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          employeeIdByEmployeeJobItemId[id] = val;
        }
      });

      // If EmployeeID was not included in the view/select, it won't exist in the loaded rows.
      // Fetch it directly for the selected items so Application Flow gets the real EmployeeID.
      const missingIds = (selectedRowIds || []).filter((id) => employeeIdByEmployeeJobItemId[id] === undefined);
      if (missingIds.length > 0) {
        for (const id of missingIds) {
          try {
            const raw = await targetSP.web.lists.getByTitle(itemsList).items.getById(id).select('*')();
            const val = getEmployeeIdFromObj(raw);
            if (val !== undefined && val !== null && String(val).trim() !== '') {
              employeeIdByEmployeeJobItemId[id] = val;
            }
          } catch {
            // ignore
          }
        }
      }

      await ApplicantAssignmentService.assign(targetSP, {
        employeeJobListTitle: itemsList,
        employeeJobItemIds: selectedRowIds,
        employeeIdByEmployeeJobItemId,
        role: pickerRole,
        selectedPeople: selectedPeople.map((p) => ({
          Id: Number(p.Id),
          Title: p.Title,
          Email: p.Email,
        })),
        jobIdText,
      });

      this.closePicker();
      await this.loadItems(this.state.selectedTabId || undefined);
    } catch (e: any) {
      console.error('[DynamicCRUD] submitPicker failed', e);
      this.setState({ pickerError: this.state.isArabic ? 'فشل التحديث' : 'Update failed' });
    }
  };

private renderPickerModal = (): React.ReactNode => {
    if (!this.state.pickerOpen || !this.state.pickerRole) return null;

    const { pickerLoading, pickerError, pickerItems, pickerSearch, pickerSelectedIds, pickerSortColumn, pickerSortDirection, pickerPage, pickerItemsPerPage, pickerRole } = this.state;
    
    // Enforce single-select for HiringManager and Approver roles
    const isSingleSelect = pickerRole === 'HiringManager' || pickerRole === 'Approver';

    const q = (pickerSearch || '').toLowerCase();
    const filtered = (pickerItems || []).filter((it) => {
      if (!q) return true;
      const dept = typeof it.Department === 'string' ? it.Department : (it.Department?.Title || '');
      const hay = `${it.Title || ''} ${it.EmployeeId || ''} ${it.Email || ''} ${dept || ''}`.toLowerCase();
      return hay.includes(q);
    });

    const normalizeForSort = (v: any): string => {
      if (v === null || v === undefined) return '';
      if (typeof v === 'string') return v.toLowerCase();
      return String(v).toLowerCase();
    };

    const getSortValue = (it: any): string => {
      if (pickerSortColumn === 'Title') return normalizeForSort(it.Title);
      if (pickerSortColumn === 'EmployeeId') return normalizeForSort(it.EmployeeId);
      if (pickerSortColumn === 'Email') return normalizeForSort(it.Email);
      const dept = typeof it.Department === 'string' ? it.Department : (it.Department?.Title || '');
      return normalizeForSort(dept);
    };

    const sorted = [...filtered].sort((a, b) => {
      const av = getSortValue(a);
      const bv = getSortValue(b);
      const cmp = av.localeCompare(bv);
      return pickerSortDirection === 'asc' ? cmp : -cmp;
    });

    const total = sorted.length;
    const safePerPage = pickerItemsPerPage > 0 ? pickerItemsPerPage : 10;
    const totalPages = Math.max(1, Math.ceil(total / safePerPage));
    const safePage = Math.min(Math.max(1, pickerPage), totalPages);
    const startIndex = (safePage - 1) * safePerPage;
    const pageItems = sorted.slice(startIndex, startIndex + safePerPage);
    const showingStart = total === 0 ? 0 : startIndex + 1;
    const showingEnd = Math.min(startIndex + safePerPage, total);

    const selectedSet = new Set(pickerSelectedIds || []);
    const pageIds = pageItems.map(i => i.Id);
    const allOnPageSelected = !isSingleSelect && pageIds.length > 0 && pageIds.every(id => selectedSet.has(id));
    const someOnPageSelected = !isSingleSelect && pageIds.some(id => selectedSet.has(id));

    const modal = (
      <div
        className="dynamiccrud-modal dynamiccrud-picker-modal"
        style={{
          position: 'fixed',
          inset: 0,
          background: 'rgba(0,0,0,0.4)',
          zIndex: 10000,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
      >
        <div className="dynamiccrud-modal__content" style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '1100px', maxHeight: '80vh', overflow: 'auto', padding: '16px' }}>
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{this.state.pickerRole === 'HiringManager' ? 'Hiring Manager' : this.state.pickerRole}</h3>
            <button type="button" className="dynamiccrud-modal__close" role="button" aria-label="Close" onClick={this.closePicker}>×</button>
          </div>

          <div className="dynamiccrud-modal__search" style={{ maxWidth: '320px', marginTop: '12px' }}>
            <input
              className="form-control"
              value={pickerSearch}
              onChange={(e) => this.setState({ pickerSearch: (e.target as HTMLInputElement).value, pickerPage: 1, pickerError: null })}
              placeholder={this.state.isArabic ? 'بحث...' : 'Search For...'}
            />
          </div>

          {pickerLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px' }}>{this.state.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {pickerError && <div className="dynamiccrud-modal__error" style={{ padding: '12px', color: 'red' }}>{pickerError}</div>}

          {!pickerLoading && (
            <table style={{ width: '100%', borderCollapse: 'collapse', marginTop: '12px' }}>
              <thead>
                <tr>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px', width: '40px' }}>
                    {!isSingleSelect && (
                      <input
                        type="checkbox"
                        checked={allOnPageSelected}
                        ref={(el) => {
                          if (el) el.indeterminate = someOnPageSelected && !allOnPageSelected;
                        }}
                        onChange={(e) => {
                          const checked = (e.target as HTMLInputElement).checked;
                          const next = new Set(this.state.pickerSelectedIds || []);
                          pageIds.forEach((id) => {
                            if (checked) next.add(id); else next.delete(id);
                          });
                          this.setState({ pickerSelectedIds: Array.from(next), pickerError: null });
                        }}
                      />
                    )}
                  </th>
                  <th
                    role="button"
                    style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}
                    onClick={() => {
                      const nextDir = pickerSortColumn === 'Title' ? (pickerSortDirection === 'asc' ? 'desc' : 'asc') : 'asc';
                      this.setState({ pickerSortColumn: 'Title', pickerSortDirection: nextDir });
                    }}
                  >
                    Title
                  </th>
                  <th
                    role="button"
                    style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}
                    onClick={() => {
                      const nextDir = pickerSortColumn === 'EmployeeId' ? (pickerSortDirection === 'asc' ? 'desc' : 'asc') : 'asc';
                      this.setState({ pickerSortColumn: 'EmployeeId', pickerSortDirection: nextDir });
                    }}
                  >
                    EmployeeId
                  </th>
                  <th
                    role="button"
                    style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}
                    onClick={() => {
                      const nextDir = pickerSortColumn === 'Email' ? (pickerSortDirection === 'asc' ? 'desc' : 'asc') : 'asc';
                      this.setState({ pickerSortColumn: 'Email', pickerSortDirection: nextDir });
                    }}
                  >
                    Email
                  </th>
                  <th
                    role="button"
                    style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}
                    onClick={() => {
                      const nextDir = pickerSortColumn === 'Department' ? (pickerSortDirection === 'asc' ? 'desc' : 'asc') : 'asc';
                      this.setState({ pickerSortColumn: 'Department', pickerSortDirection: nextDir });
                    }}
                  >
                    Department
                  </th>
                </tr>
              </thead>
              <tbody>
                {pageItems.map((row) => (
                  <tr key={row.Id}>
                    <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>
                      {isSingleSelect ? (
                        <input
                          type="radio"
                          name="pickerSingleSelectRole"
                          checked={selectedSet.has(row.Id)}
                          onChange={() => {
                            this.setState({ pickerSelectedIds: [row.Id], pickerError: null });
                          }}
                        />
                      ) : (
                        <input
                          type="checkbox"
                          checked={selectedSet.has(row.Id)}
                          onChange={(e) => {
                            const checked = (e.target as HTMLInputElement).checked;
                            const next = new Set(this.state.pickerSelectedIds || []);
                            if (checked) next.add(row.Id); else next.delete(row.Id);
                            this.setState({ pickerSelectedIds: Array.from(next), pickerError: null });
                          }}
                        />
                      )}
                    </td>
                    <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{row.Title}</td>
                    <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{row.EmployeeId}</td>
                    <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{row.Email}</td>
                    <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{row.Department?.Title || row.Department || ''}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}

          {!pickerLoading && (
            <div className="dynamiccrud-modal__footer d-flex justify-content-between align-items-center" style={{ marginTop: '8px', flexWrap: 'wrap', gap: '10px' }}>
              <div className="dynamiccrud-modal__meta" style={{ color: '#666' }}>
                {this.state.isArabic
                  ? `عرض ${showingStart} إلى ${showingEnd} من أصل ${total} مدخل`
                  : `Showing ${showingStart} to ${showingEnd} of ${total} entries`}
              </div>
              <div className="pagination-controls dynamiccrud-modal__pager d-flex align-items-center justify-content-between" dir={this.state.isArabic ? 'rtl' : 'ltr'} style={{ flex: '1 1 100%', borderTop: '1px solid #CCD6E0', marginTop: '1rem', paddingTop: '1rem' }}>
                <button
                  type="button"
                  className="btn mx-1"
                  disabled={safePage === 1}
                  onClick={() => this.setState({ pickerPage: Math.max(1, safePage - 1) })}
                >
                  <span className="d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '12px' }}>
                    <svg width="10" height="19" viewBox="0 0 10 19" aria-hidden="true">
                      <path
                        d={this.state.isArabic
                          ? 'M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z'
                          : 'M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z'}
                        fill="#002F70"
                      />
                    </svg>
                    {this.state.isArabic ? 'السابق' : 'Previous'}
                  </span>
                </button>

                <div className="d-flex align-items-center">
                  {this.getVisiblePages(totalPages, safePage).map((page, index) => (
                    page === 'ellipsis' ? (
                      <span
                        key={`picker-ellipsis-${index}`}
                        style={{
                          minWidth: '40px',
                          minHeight: '40px',
                          display: 'inline-flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          color: '#002F70',
                          fontWeight: 700,
                        }}
                      >
                        ...
                      </span>
                    ) : (
                      <button
                        type="button"
                        key={page}
                        className={`btn mx-1 ${safePage === page ? 'default-active' : 'btn-outline-primary'}`}
                        onClick={() => this.setState({ pickerPage: page })}
                        aria-current={safePage === page ? 'page' : undefined}
                        style={{
                          borderColor: '#002F70',
                          color: safePage === page ? '#fff' : '#002F70',
                          background: safePage === page ? '#002F70' : 'transparent',
                          minWidth: '40px',
                          minHeight: '40px',
                          borderRadius: '50%',
                        }}
                      >
                        {page}
                      </button>
                    )
                  ))}
                </div>

                <button
                  type="button"
                  className="btn mx-1"
                  disabled={safePage === totalPages}
                  onClick={() => this.setState({ pickerPage: Math.min(totalPages, safePage + 1) })}
                >
                  <span className="d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '12px' }}>
                    {this.state.isArabic ? 'التالي' : 'Next'}
                    <svg width="10" height="19" viewBox="0 0 10 19" aria-hidden="true">
                      <path
                        d={this.state.isArabic
                          ? 'M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z'
                          : 'M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z'}
                        fill="#002F70"
                      />
                    </svg>
                  </span>
                </button>
              </div>
            </div>
          )}

          <div className="dynamiccrud-modal__actions d-flex justify-content-end" style={{ gap: '10px', marginTop: '12px' }}>
            <button type="button" className="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel" onClick={this.closePicker}>
              {this.state.isArabic ? 'إلغاء' : 'Cancel'}
            </button>
            <button type="button" className="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit" onClick={() => void this.submitPicker()}>
              {this.state.isArabic ? 'إرسال' : 'Submit'}
            </button>
          </div>
        </div>
      </div>
    );

    // Use portal so the overlay is not clipped by webpart containers (e.g., transform/overflow on parents)
    return ReactDOM.createPortal(modal, document.body);
  };

  private attachTableSortHandlers = (): void => {
    const sortableElements = document.querySelectorAll('[data-sortable]');
    sortableElements.forEach(el => {
      const element = el as HTMLElement;
      const col = element.getAttribute('data-sortable');
      if (!col) return;

      if (element.hasAttribute('data-sort-listener')) return;

      const handler = (e: Event) => {
        e.preventDefault();
        e.stopPropagation();
        this.handleSort(col, e as MouseEvent);
      };

      element.addEventListener('click', handler);
      element.setAttribute('data-sort-listener', 'true');
    });
  };
  private getWebPartInstanceKey(): string {
    const raw = (this.props?.context as any)?.instanceId;
    if (!raw) return "unknown";
    return String(raw).replace(/[^a-zA-Z0-9_-]/g, "");
  }
  // private injectCustomScript = (): void => {
  //   return;
  // };
  private injectCustomScript() {
    const scriptContent = this.props.customJs;
    if (!scriptContent) return;
    const instanceKey = this.getWebPartInstanceKey();
    const scriptId = "custom-script-crud-" + instanceKey;
    // شيل أي نسخة قديمة من السكربت
    try {
      const existingAll = document.querySelectorAll(`script#${scriptId}`);
      existingAll.forEach((el) => {
        try {
          el.remove();
        } catch {
          // ignore
        }
      });
    } catch {
      const existing = document.getElementById(scriptId);
      if (existing) existing.remove();
    }

    // ✅ شغل السكربت بعد ما يخلص الـ render
    setTimeout(() => {
      try {
        const raw = String(scriptContent || '').trim();
        if (!raw) return;

        const script = document.createElement("script");
        script.type = "text/javascript";
        script.id = scriptId;

        try {
          const getNonce = (): string => {
            try {
              const wn = (window as any).__webpack_nonce__;
              if (typeof wn === 'string' && wn.trim()) return wn.trim();
            } catch {
              // ignore
            }

            try {
              const scripts = Array.from(document.querySelectorAll('script')) as HTMLScriptElement[];
              for (const s of scripts) {
                const a = (s.getAttribute('nonce') || '').trim();
                if (a) return a;
                const p = ((s as any).nonce || '').toString().trim();
                if (p) return p;
              }
            } catch {
              // ignore
            }

            try {
              const meta = document.querySelector('meta[http-equiv="Content-Security-Policy"]') as HTMLMetaElement | null;
              const content = (meta?.content || '').toString();
              const m = content.match(/'nonce-([^']+)'/i);
              if (m && m[1]) return String(m[1]).trim();
            } catch {
              // ignore
            }

            return '';
          };

          const nonce = getNonce();
          if (nonce) {
            (script as any).nonce = nonce;
            try {
              script.setAttribute('nonce', nonce);
            } catch {
              // ignore
            }
          }
        } catch {
          // ignore
        }

        if (this.jobDetailsVacancy) script.dataset.jobDetailsVacancy = JSON.stringify(this.jobDetailsVacancy);
        script.text = raw;
        document.body.appendChild(script);
      } catch (e) {
        try {
          // eslint-disable-next-line no-console
          console.error('[DynamicCRUD] Failed to inject custom script', e);
        } catch {
          // ignore
        }
      }
    }, 0);
    return;
  }

  componentDidUpdate(prevProps: IDynamicCrudProps, prevState: IDynamicCrudState) {
    // Root ref is available after first render; attach delegated search listeners once.
    this.attachSearchDelegates();

    // Update default sorting if property pane sorting config changes
    if (prevProps.orderByField !== this.props.orderByField || prevProps.orderByAsc !== this.props.orderByAsc) {
      const nextOrderByField = (this.props.orderByField && this.props.orderByField.trim() !== '') ? this.props.orderByField.trim() : 'Created';
      const nextOrderByDirection: 'asc' | 'desc' = this.props.orderByAsc === 'true' ? 'asc' : 'desc';
      if (
        prevProps.enableDateFilter !== this.props.enableDateFilter ||
        prevState.isArabic !== this.state.isArabic
      ) {
        this.initDateFilterCalendars();
      }
      this.setState({
        sortColumn: nextOrderByField,
        sortDirection: nextOrderByDirection,
        sortCriteria: [{ column: nextOrderByField, direction: nextOrderByDirection }],
        currentPage: 1
      });
      return;
    }

    // If switching to/from formOnly, do not auto-trigger list reloads in formOnly mode.
    if (prevProps.formOnly !== this.props.formOnly) {
      
      if (this.props.formOnly) {
        // Clear listing state to avoid stale UI if toggled at runtime.
        this.setState({
          tabs: [],
          selectedTabId: null,
          items: [],
          allItems: [],
          currentPage: 1,
          loading: false,
          error: null,
          startupLoading: true
        }, () => {
          void (async () => {
            try {
              await Promise.all([
                this.initializeModalService(),
                this.loadHeaderDynamicItemIfNeeded()
              ]);
              this.injectCustomScript();
            } finally {
              this.setState({ startupLoading: false });
            }
          })();
        });
        return;
      }
      this.setState({ startupLoading: false });
      // ADD THIS BLOCK:
      // if (prevState.fromDate !== this.state.fromDate || prevState.toDate !== this.state.toDate) {
      //   this.mountDateFilter();
      // }
      // When leaving formOnly, reload based on configuration.
      if (this.props.tabsField) {
        void this.loadTabs();
      } else {
        void this.loadItems();
      }
      return;
    }

    // Re-check delete permission if configuration changes
    if (prevProps.deletePermissionGroup !== this.props.deletePermissionGroup || prevProps.itemsList !== this.props.itemsList || prevProps.siteRoot !== this.props.siteRoot) {
      void this.checkDeletePermission().then((canDelete) => this.setState({ canDelete }));
    }

    // Reload data when list configuration changes
    if (!this.props.formOnly && prevProps.itemsList !== this.props.itemsList) {
      console.log('[DynamicCRUD] Items list changed', {
        from: prevProps.itemsList,
        to: this.props.itemsList
      });
      if (this.props.tabsField) {
        void this.loadTabs();
      } else {
        void this.loadItems();
      }
    }

    // Reload tabs when tabs configuration changes
    if (!this.props.formOnly && this.props.tabsField) {
      if (
        prevProps.tabsList !== this.props.tabsList ||
        prevProps.tabsField !== this.props.tabsField ||
        prevProps.itemsList !== this.props.itemsList
      ) {
        console.log('[DynamicCRUD] Tabs configuration changed', {
          tabsList: { from: prevProps.tabsList, to: this.props.tabsList },
          tabsField: { from: prevProps.tabsField, to: this.props.tabsField },
          itemsList: { from: prevProps.itemsList, to: this.props.itemsList }
        });
        void this.loadTabs();
      }
    }

    // Reload items when lookup field changes
    if (!this.props.formOnly && prevProps.lookupField !== this.props.lookupField) {
      console.log('[DynamicCRUD] Lookup field changed', {
        from: prevProps.lookupField,
        to: this.props.lookupField
      });
      if (this.props.tabsField) {
        void this.loadTabs();
      } else {
        void this.loadItems();
      }
    }

    // Re-attach listeners if items changed, pagination changed, sorting changed, or templates changed.
    // Important: table rows/buttons are rendered via dangerouslySetInnerHTML, so DOM nodes are replaced on sort.
    if (prevState.items !== this.state.items ||
      prevState.currentPage !== this.state.currentPage ||
      prevState.loading !== this.state.loading ||
      prevState.isTabletOrBelow !== this.state.isTabletOrBelow ||
      prevState.sortColumn !== this.state.sortColumn ||
      prevState.sortDirection !== this.state.sortDirection ||
      prevState.sortCriteria !== this.state.sortCriteria ||
      prevProps.customHeader !== this.props.customHeader ||
      prevProps.headerTemplate !== this.props.headerTemplate ||
      prevProps.tableHeaderTemplate !== this.props.tableHeaderTemplate ||
      prevProps.tableBodyTemplate !== this.props.tableBodyTemplate ||
      prevProps.createFormTitle !== this.props.createFormTitle ||
      prevProps.editFormTitle !== this.props.editFormTitle ||
      prevProps.createFormTemplate !== this.props.createFormTemplate ||
      prevProps.commentList !== this.props.commentList ||
      prevProps.commentFormTemplate !== this.props.commentFormTemplate) {
      // Use setTimeout to ensure DOM is updated
      setTimeout(() => {
        this.attachCrudEventListeners();
        this.attachTableSortHandlers();
        this.attachTitleTooltips();
        this.applyTableDownloadLinkClasses();
        this.applyClosedRowHiding();
        if (this.modalService) {
          void this.modalService.attachModalListeners();
        }
      }, 100);
    }

    // Re-initialize modal service if template or related list config changed
    if (prevProps.enablePreview !== this.props.enablePreview ||
      prevProps.createFormTitle !== this.props.createFormTitle ||
      prevProps.editFormTitle !== this.props.editFormTitle ||
      prevProps.createFormTemplate !== this.props.createFormTemplate ||
      prevProps.editFormTemplate !== this.props.editFormTemplate ||
      prevProps.commentList !== this.props.commentList ||
      prevProps.commentFormTemplate !== this.props.commentFormTemplate ||
      prevProps.commentFormConditions !== this.props.commentFormConditions) {
      void this.initializeModalService();
    }

    // Re-inject custom JavaScript if it changed
    if (prevProps.customJs !== this.props.customJs) {
      this.injectCustomScript();
    }

    // Re-render inline form if formOnly mode and template/conditions changed
    if (this.props.formOnly && (prevProps.workflowFormTemplate !== this.props.workflowFormTemplate || prevProps.workflowFormConditions !== this.props.workflowFormConditions)) {
      void this.renderInlineFormOnly();
    }

    // Dynamic header: refresh when template/config/url changes
    try {
      const templateChanged = prevProps.headerTemplate !== this.props.headerTemplate || prevProps.customHeader !== this.props.customHeader;
      const configChanged =
        prevProps.headerDynamicListName !== this.props.headerDynamicListName ||
        prevProps.headerDynamicUrlParam !== this.props.headerDynamicUrlParam ||
        prevProps.headerDynamicTokenPrefix !== this.props.headerDynamicTokenPrefix;
      const urlChanged = String(window.location.href || '') !== this._lastHeaderDynamicUrl;

      if (templateChanged || configChanged || urlChanged) {
        void this.loadHeaderDynamicItemIfNeeded();
      }
    } catch {
      // ignore
    }
  }

  componentWillUnmount() {
    
    this.detachCrudEventListeners();
    this.detachTitleTooltips();
    if (this.modalService) {
      this.modalService.detachModalListeners();
      this.modalService.closeModal();
    }
    window.removeEventListener('dynamicCrudItemCreated', this.handleItemCreated);
    window.removeEventListener('dynamicCrudItemUpdated', this.handleItemUpdated);

    if (this.responsiveMql && this.responsiveMqlHandler) {
      this.responsiveMql.removeEventListener('change', this.responsiveMqlHandler);
    }

    document.removeEventListener('click', this.handleCalendarClickOutside);
    window.removeEventListener('scroll', this.handleCalendarClose, true);
    window.removeEventListener('resize', this.handleCalendarClose);
    document.removeEventListener('keydown', this.handleCalendarEscapeKey);
    document.removeEventListener('mousedown', this.handleRowsPerPageClickOutside);

    if (this._downloadDelegateHandler) {
      document.removeEventListener('click', this._downloadDelegateHandler, true);
      this._downloadDelegateHandler = null;
      this._downloadDelegateAttached = false;
    }

    if (this._searchSubmitDelegateHandler) {
      document.removeEventListener('submit', this._searchSubmitDelegateHandler, true);
      this._searchSubmitDelegateHandler = null;
      this._searchSubmitDelegateAttached = false;
    }

    if (this._searchInputDelegateHandler) {
      document.removeEventListener('input', this._searchInputDelegateHandler, true);
      this._searchInputDelegateHandler = null;
      this._searchInputDelegateAttached = false;
    }

    if (this._formLoaderSafetyTimer !== null) {
      clearTimeout(this._formLoaderSafetyTimer);
      this._formLoaderSafetyTimer = null;
    }
    if (this._formLoaderPollTimer !== null) {
      clearInterval(this._formLoaderPollTimer);
      this._formLoaderPollTimer = null;
    }
    delete (window as any).__dahcHideFormLoader;
  }

  private handleCalendarClose = (): void => {
    if (this.state.showCalendar) {
      this.setState({ showCalendar: false, activeCalendarTarget: null });
    }
  };

  private handleCalendarEscapeKey = (e: KeyboardEvent): void => {
    if (e.key === 'Escape') {
      this.handleCalendarClose();
    }
  };

  private handleCalendarClickOutside = (event: MouseEvent): void => {
    if (!this.state.showCalendar) return;
    const target = event.target as HTMLElement;
    if (this.dateFilterRef.current && this.dateFilterRef.current.contains(target)) {
      return;
    }
    if (this.calendarRef.current && this.calendarRef.current.contains(target)) {
      return;
    }
    this.handleCalendarClose();
  };

  private toArabicNumerals(value: string | number): string {
    const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
    return value.toString().replace(/[0-9]/g, (d: string) => arabicDigits[parseInt(d, 10)]);
  }

  private navigateCalendarMonth = (direction: 'prev' | 'next') => {
    this.setState(prev => {
      const newDate = new Date(prev.calendarViewDate);
      if (direction === 'prev') {
        newDate.setMonth(newDate.getMonth() - 1);
      } else {
        newDate.setMonth(newDate.getMonth() + 1);
      }
      return { calendarViewDate: newDate };
    });
  };

  private openCalendar = (target: 'from' | 'to', triggerEl: HTMLElement): void => {
    // Always anchor to the input container to avoid inconsistent "top" when user
    // clicks different parts (input vs icon) or clicks multiple times.
    const existingValue = target === 'from' ? this.state.fromDate : this.state.toDate;
    const viewDate = existingValue ? new Date(existingValue + 'T00:00:00') : new Date();
    this.setState({
      showCalendar: true,
      activeCalendarTarget: target,
      calendarViewDate: isNaN(viewDate.getTime()) ? new Date() : viewDate
    });
  };

  private formatDateForInput = (date: Date): string => {
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
  };

  private handleCalendarDayClick = (date: Date) => {
    const target = this.state.activeCalendarTarget;
    if (!target) return;
    const v = this.formatDateForInput(date);
    this.handleDateChange(target, v);
    this.setState({ showCalendar: false, activeCalendarTarget: null, calendarViewDate: date });
  };

  private renderCustomCalendar = () => {
    const { calendarViewDate, isArabic } = this.state;
    const viewDate = calendarViewDate || new Date();
    const year = viewDate.getFullYear();
    const month = viewDate.getMonth();
    const firstDay = new Date(year, month, 1);
    const lastDay = new Date(year, month + 1, 0);
    const daysInMonth = lastDay.getDate();
    const startingDayOfWeek = firstDay.getDay();
    const adjustedStartingDay = startingDayOfWeek === 0 ? 6 : startingDayOfWeek - 1;

    const prevMonth = new Date(year, month - 1, 0);
    const daysInPrevMonth = prevMonth.getDate();
    const trailingDays: number[] = [];
    for (let i = adjustedStartingDay - 1; i >= 0; i--) {
      trailingDays.push(daysInPrevMonth - i);
    }

    const currentMonthDays: number[] = [];
    for (let i = 1; i <= daysInMonth; i++) {
      currentMonthDays.push(i);
    }

    const remainingCells = 42 - (trailingDays.length + currentMonthDays.length);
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
    const displayYear = isArabic ? this.toArabicNumerals(year) : year;

    return (
      <div className="dahc-custom-calendar-card">
        <div className="dahc-calendar-header">
          <button
            type="button"
            className="dahc-calendar-nav-btn dahc-calendar-nav-prev"
            onClick={() => this.navigateCalendarMonth('prev')}
            aria-label={isArabic ? "الشهر السابق" : "Previous month"}
          >
            <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M10 12L6 8L10 4" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>
          <div className="dahc-calendar-month-year">{monthName} {displayYear}</div>
          <button
            type="button"
            className="dahc-calendar-nav-btn dahc-calendar-nav-next"
            onClick={() => this.navigateCalendarMonth('next')}
            aria-label={isArabic ? "الشهر التالي" : "Next month"}
          >
            <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M6 4L10 8L6 12" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>
        </div>

        <div className="dahc-calendar-weekdays">
          {dayNames.map((day, index) => (
            <div key={index} className="dahc-calendar-weekday">{day}</div>
          ))}
        </div>

        <div className="dahc-calendar-grid">
          {trailingDays.map((day) => {
            const date = new Date(year, month - 1, day);
            return (
              <div
                key={`prev-${day}`}
                className="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-prev"
                onClick={() => this.handleCalendarDayClick(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
              </div>
            );
          })}

          {currentMonthDays.map((day) => {
            const date = new Date(year, month, day);
            return (
              <div
                key={`current-${day}`}
                className="dahc-calendar-day"
                onClick={() => this.handleCalendarDayClick(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
              </div>
            );
          })}

          {leadingDays.map((day) => {
            const date = new Date(year, month + 1, day);
            return (
              <div
                key={`next-${day}`}
                className="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-next"
                onClick={() => this.handleCalendarDayClick(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
              </div>
            );
          })}
        </div>
      </div>
    );
  };

  private attachCrudEventListeners = (): void => {
    
    // Remove existing listeners first
    this.detachCrudEventListeners();

    // Attach Create listeners (always enabled)
    const createElements = document.querySelectorAll('.element-create, [data-crud-action="create"]');
    
    createElements.forEach(element => {
      // Check if already has listener
      if (!element.hasAttribute('data-crud-listener')) {
        const handler = (e: Event) => {
          e.preventDefault();
          e.stopPropagation();
          this.handleCreate();
        };
        element.addEventListener('click', handler);
        element.setAttribute('data-crud-listener', 'create');
        this.crudHandlers.set(element, handler);
      }
    });

    // Attach Edit listeners (always enabled)
    const editElements = document.querySelectorAll('.element-edit, [data-crud-action="edit"]');
    
    editElements.forEach(element => {
      // Check if already has listener
      if (!element.hasAttribute('data-crud-listener')) {
        const itemId = this.getItemIdFromElement(element);
        if (itemId) {
          const handler = (e: Event) => {
            e.preventDefault();
            e.stopPropagation();
            this.handleEditById(itemId);
          };
          element.addEventListener('click', handler);
          element.setAttribute('data-crud-listener', 'edit');
          element.setAttribute('data-crud-item-id', itemId.toString());
          this.crudHandlers.set(element, handler);
        }
      }
    });

    // Delete listeners are now handled by DynamicModalService (delete confirmation modal)
    // The modal service will call handleDelete via onDeleteConfirmed callback

    // Attach Export listeners (always enabled)
    const exportElements = document.querySelectorAll('.element-export, [data-crud-action="export"]');
    exportElements.forEach(element => {
      // Check if already has listener
      if (!element.hasAttribute('data-crud-listener')) {
        const handler = (e: Event) => {
          e.preventDefault();
          e.stopPropagation();
          void this.handleExport();
        };
        element.addEventListener('click', handler);
        element.setAttribute('data-crud-listener', 'export');
        this.crudHandlers.set(element, handler);
      }
    });

    // --- JobApplicants selection + assign actions (template-driven) ---
    const rowCheckboxes = Array.from(document.querySelectorAll('[data-applicant-row-select][data-item-id]')) as HTMLInputElement[];
    rowCheckboxes.forEach((cb) => {
      const handler = (e: Event) => {
        const rawId = cb.getAttribute('data-item-id');
        const id = rawId ? Number(rawId) : NaN;
        if (!Number.isFinite(id)) return;
        const checked = (e.target as HTMLInputElement).checked;
        const current = new Set(this.state.selectedRowIds);
        if (checked) current.add(id); else current.delete(id);
        this.setState({ selectedRowIds: Array.from(current) }, () => {
          this.updateAssignButtonsDisabledState();
          this.syncSelectionCheckboxesToDom();
        });
      };
      cb.addEventListener('change', handler);
      this.crudHandlers.set(cb, handler);
    });

    const selectAll = document.querySelector('[data-applicants-select-all]') as HTMLInputElement | null;
    if (selectAll) {
      const handler = (e: Event) => {
        const checked = (e.target as HTMLInputElement).checked;
        const ids = rowCheckboxes
          .map(cb => Number(cb.getAttribute('data-item-id')))
          .filter(n => Number.isFinite(n));
        this.setState({ selectedRowIds: checked ? ids : [] }, () => {
          this.updateAssignButtonsDisabledState();
          this.syncSelectionCheckboxesToDom();
        });
      };
      selectAll.addEventListener('change', handler);
      this.crudHandlers.set(selectAll, handler);
    }

    const assignButtons = Array.from(document.querySelectorAll('[data-assign-role]')) as HTMLButtonElement[];
    assignButtons.forEach((btn) => {
      const handler = (e: Event) => {
        e.preventDefault();
        const role = btn.getAttribute('data-assign-role') as any;
        if (!role) return;
        if (this.state.selectedRowIds.length === 0) return;
        if (role === 'HiringManager' || role === 'Evaluator' || role === 'Approver') {
          void this.openPicker(role);
        }
      };
      btn.addEventListener('click', handler);
      this.crudHandlers.set(btn, handler);
    });

    const statusButtons = Array.from(document.querySelectorAll('[data-status-details-role][data-item-id]')) as HTMLElement[];
    statusButtons.forEach((el) => {
      const handler = (e: Event) => {
        e.preventDefault();
        const rawId = el.getAttribute('data-item-id');
        const id = rawId ? Number(rawId) : NaN;
        const role = el.getAttribute('data-status-details-role') as any;
        if (!Number.isFinite(id)) return;
        if (role === 'Evaluator') {
          // Only JobApplicants.aspx should open the score modal.
          // Other pages (e.g., EvaluationDetails.aspx) should not.
          const path = String(window.location.pathname || '').toLowerCase();
          const isJobApplicants = path.endsWith('/jobapplicants.aspx') || path.endsWith('jobapplicants.aspx');
          if (isJobApplicants) {
            void this.openAverageScoreDetails(id);
            return;
          }
          void this.openStatusDetails('Evaluator', id);
          return;
        }
        if (role === 'HiringManager' || role === 'Approver') {
          void this.openStatusDetails(role, id);
        }
      };
      el.addEventListener('click', handler);
      this.crudHandlers.set(el, handler);
    });

    const updateStatusButtons = Array.from(document.querySelectorAll('[data-applicant-update-status][data-item-id]')) as HTMLElement[];
    updateStatusButtons.forEach((el) => {
      const handler = (e: Event) => {
        e.preventDefault();
        const rawId = el.getAttribute('data-item-id');
        const id = rawId ? Number(rawId) : NaN;
        if (!Number.isFinite(id)) return;

        // Detect if we're on JobApplicants.aspx - if so, use Vacancy Status modal
        const currentUrl = window.location.href.toLowerCase();
        const isJobApplicants = currentUrl.includes('jobapplicants.aspx');

        if (isJobApplicants) {
          // Open Vacancy Status modal for JobApplicants.aspx
          void this.openVacancyStatusUpdate(id);
          return;
        }

        const roleRaw = String(el.getAttribute('data-action-role') || '').trim();
        const role = (roleRaw === 'HiringManager' || roleRaw === 'Evaluator' || roleRaw === 'Approver') ? (roleRaw as any) : 'HiringManager';

        // For Evaluator role, redirect to EvaluationForm.aspx instead of opening modal
        if (role === 'Evaluator') {
          const row = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === id);
          const jobId = Number(row?.JobIDId ?? row?.JobIdId ?? row?.__JobLookupId);
          const employeeId = String(row?.EmployeeID || '').trim();
          const redirectToEvaluationForm = (params: Record<string, string>): void => {
            const currentUrl = new URL(window.location.href);
            const targetPath = currentUrl.pathname.replace(/[^/]*$/, 'EvaluationForm.aspx');
            const targetUrl = new URL(targetPath, window.location.origin);

            if (
              currentUrl.origin !== window.location.origin ||
              targetUrl.origin !== window.location.origin ||
              targetUrl.pathname !== targetPath ||
              !targetUrl.pathname.endsWith('/EvaluationForm.aspx')
            ) {
              throw new Error('Rejected unsafe EvaluationForm redirect URL.');
            }

            targetUrl.search = new URLSearchParams(params).toString();
            targetUrl.hash = '';
            window.location.href = targetUrl.href;
          };

          // Fetch FormType from Evaluated Job list
          (async () => {
            try {
              const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
              const evalRows = await targetSP.web.lists
                .getByTitle('Evaluated Job')
                .items
                .select('Id', 'FormType')
                .filter(`JobIDId eq ${jobId} and EmployeeID eq '${employeeId.replace(/'/g, "''")}'`)
                .top(1)();

              const formType = evalRows?.[0]?.FormType || 'Managerial'; // default fallback
              const evalItemId = evalRows?.[0]?.Id;

              redirectToEvaluationForm({
                EvalID: String(evalItemId || formType)
              });
            } catch {
              // Fallback: redirect with just the basic params
              try {
                redirectToEvaluationForm({
                  JobID: String(jobId),
                  EmployeeID: employeeId
                });
              } catch (error) {
                console.error('Unable to redirect to EvaluationForm.aspx.', error);
              }
            }
          })().catch((error) => {
            console.error('Unexpected Evaluator redirect failure.', error);
          });
          return;
        }

        // For HiringManager and Approver, use the modal
        // Try data-employee-id attribute first
        let employeeId: any = null;
        const employeeIdRaw = String(el.getAttribute('data-employee-id') || '').trim();
        if (employeeIdRaw !== '') {
          employeeId = employeeIdRaw;
        }

        // If attribute is empty, resolve from loaded items using getEmployeeIdFromObj
        if (!employeeId) {
          const row = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === id);
          if (row) {
            const extracted = this.getEmployeeIdFromObj(row);
            if (extracted !== null && extracted !== undefined && String(extracted).trim() !== '') {
              employeeId = extracted;
            }
          }
        }

        void this.openUpdateStatus(id, role, employeeId);
      };
      el.addEventListener('click', handler);
      this.crudHandlers.set(el, handler);
    });

    const historyButtons = Array.from(document.querySelectorAll('[data-applicant-history][data-item-id]')) as HTMLElement[];
    historyButtons.forEach((el) => {
      const handler = (e: Event) => {
        e.preventDefault();
        const rawId = el.getAttribute('data-item-id');
        const id = rawId ? Number(rawId) : NaN;
        if (!Number.isFinite(id)) return;
        void this.openHistory(id);
      };
      el.addEventListener('click', handler);
      this.crudHandlers.set(el, handler);
    });

    const avgScoreButtons = Array.from(document.querySelectorAll('[data-avgscore-details][data-item-id]')) as HTMLElement[];
    avgScoreButtons.forEach((el) => {
      const handler = (e: Event) => {
        e.preventDefault();
        const rawId = el.getAttribute('data-item-id');
        const id = rawId ? Number(rawId) : NaN;
        if (!Number.isFinite(id)) return;
        void this.openAverageScoreDetails(id);
      };
      el.addEventListener('click', handler);
      this.crudHandlers.set(el, handler);
    });

    // Approver Evaluation Button - opens Average Score Details modal (read-only, no revoke)
    const approverEvalButtons = Array.from(document.querySelectorAll('.approver-evaluation-btn')) as HTMLElement[];
    approverEvalButtons.forEach((el) => {
      const handler = (e: Event) => {
        e.preventDefault();
        const itemIdRaw = el.getAttribute('data-item-id');
        const itemId = itemIdRaw ? Number(itemIdRaw) : NaN;
        if (Number.isFinite(itemId) && itemId > 0) {
          void this.openAverageScoreDetails(itemId);
          return;
        }

        const jobIdRaw = el.getAttribute('data-job-id');
        const employeeIdRaw = el.getAttribute('data-employee-id');
        const jobId = jobIdRaw ? Number(jobIdRaw) : NaN;
        const employeeId = String(employeeIdRaw || '').trim();

        if (!Number.isFinite(jobId) || !employeeId) {
          console.warn('[ApproverEvalBtn] Missing jobId or employeeId');
          return;
        }

        // Open the Average Score Details modal (same as Evaluator click on JobApplicants.aspx)
        // Pass jobId and employeeId directly to skip Employee Job item lookup
        void this.openAverageScoreDetailsDirectly(jobId, employeeId);
      };
      el.addEventListener('click', handler);
      this.crudHandlers.set(el, handler);
    });

    if (!this._downloadDelegateAttached) {
      const handler = (e: Event) => {
        try {
          const me = e as MouseEvent;
          const t = (me.target as HTMLElement | null);
          if (!t) return;

          const a = (t.closest('a[href]') as HTMLAnchorElement | null);
          if (!a) return;

          const hrefRaw = (a.getAttribute('href') || '').trim();
          if (!hrefRaw) return;

          const hrefLower = hrefRaw.toLowerCase();
          const isInHistoryList = !!a.closest('.history-documents-list');
          const isSharePointDownload = hrefLower.includes('/_layouts/15/download.aspx') && hrefLower.includes('sourceurl=');
          const isMarkedDownload = a.classList.contains('history-document-download');
          if (!isInHistoryList && !isSharePointDownload && !isMarkedDownload) return;

          
          me.preventDefault();
          me.stopPropagation();
          me.stopImmediatePropagation();

          const absolute = hrefRaw.startsWith('http') ? hrefRaw : new URL(hrefRaw, window.location.origin).toString();
          const downloadUrl = absolute.toLowerCase().includes('/_layouts/15/download.aspx')
            ? absolute
            : `${window.location.origin}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(absolute)}`;

          window.open(downloadUrl, '_blank', 'noopener,noreferrer');
        } catch (ex) {
          console.warn('[DynamicCRUD] Download intercept error', ex);
        }
      };

      // Capture phase runs before any other click handlers on the page.
      document.addEventListener('click', handler, true);
      this._downloadDelegateHandler = handler;
      this._downloadDelegateAttached = true;
    }

    this.updateAssignButtonsDisabledState();
    this.syncSelectionCheckboxesToDom();
    this.normalizeApplicantsCountButtonsForManageVacancies();
    this.applyClosedRowHiding();
  };

  private normalizeApplicantsCountButtonsForManageVacancies = (): void => {
    try {
      const path = String(window.location.pathname || '').toLowerCase();
      const isManageVacancies = path.endsWith('/managevacancies.aspx') || path.endsWith('managevacancies.aspx');
      if (!isManageVacancies) return;

      const toCandidateLabel = (count: number): string => {
        if (this.state.isArabic) {
          return `${count} ${count === 1 ? 'مرشح' : 'مرشحين'}`;
        }
        return `${count} ${count === 1 ? 'Candidate' : 'Candidates'}`;
      };

      const normalizeControl = (el: HTMLElement): void => {
        const rawText = String(el.textContent || '').trim();
        if (!/^\d+$/.test(rawText)) return;

        const count = Number(rawText);
        if (!Number.isFinite(count) || count < 0) return;

        const label = toCandidateLabel(count);
        const isAnchor = el.tagName.toLowerCase() === 'a';

        el.classList.add('btn', 'btn-sm', 'dahc-applicants-count-btn');
        el.classList.remove('btn-outline-primary', 'btn-outline-secondary', 'dahc-applicants-count-btn-active', 'dahc-applicants-count-btn-disabled');
        el.classList.add(count > 0 ? 'btn-outline-primary' : 'btn-outline-secondary');
        el.classList.add(count > 0 ? 'dahc-applicants-count-btn-active' : 'dahc-applicants-count-btn-disabled');
        el.setAttribute('data-applicants-count-btn', '1');
        el.setAttribute('title', label);

        if (count > 0) {
          el.textContent = label;
          if (!isAnchor) {
            (el as HTMLButtonElement).disabled = false;
          }
          return;
        }

        if (!isAnchor) {
          (el as HTMLButtonElement).disabled = true;
          el.textContent = label;
          return;
        }

        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = el.className;
        btn.setAttribute('data-applicants-count-btn', '1');
        btn.setAttribute('title', label);
        btn.disabled = true;
        btn.classList.remove('dahc-applicants-count-btn-active');
        btn.classList.add('dahc-applicants-count-btn-disabled');
        btn.textContent = label;
        el.replaceWith(btn);
      };

      const tagged = Array.from(document.querySelectorAll('[data-applicants-count-btn]')) as HTMLElement[];
      tagged.forEach((el) => {
        const txt = String(el.textContent || '').trim();
        if (/^\d+$/.test(txt)) {
          normalizeControl(el);
        }
      });

      const legacyCandidates = Array.from(document.querySelectorAll('a,button')) as HTMLElement[];
      legacyCandidates.forEach((el) => {
        if (el.hasAttribute('data-applicants-count-btn')) return;
        const txt = String(el.textContent || '').trim();
        if (!/^\d+$/.test(txt)) return;

        const isAnchor = el.tagName.toLowerCase() === 'a';
        if (isAnchor) {
          const href = String((el as HTMLAnchorElement).getAttribute('href') || '').toLowerCase();
          const likelyApplicantsLink = href.includes('jobid=') && (href.includes('details.aspx') || href.includes('jobapplicants.aspx'));
          if (!likelyApplicantsLink) return;
        } else {
          // Skip pagination buttons and any button not explicitly tagged as an applicants count button
          if (el.classList.contains('pagination-btn') || el.classList.contains('page-link')) return;
          if (el.closest('.pagination, [data-pagination], nav[aria-label]')) return;
          return; // Only process tagged buttons; untagged buttons with bare numbers are not applicants counts
        }

        normalizeControl(el);
      });

      console.log('[DynamicCRUD] ManageVacancies applicants button normalization complete', {
        taggedCount: tagged.length
      });
    } catch (e: any) {
      console.warn('[DynamicCRUD] ManageVacancies applicants button normalization failed', String(e?.message || e));
    }
  };

  private applyClosedRowHiding = (): void => {
    try {
      const path = String(window.location.pathname || '').toLowerCase();
      const isJobApplicants = path.endsWith('/jobapplicants.aspx') || path.endsWith('jobapplicants.aspx');
      if (!isJobApplicants) return;

      const items = this.state.items || [];
      if (!items || items.length === 0) return;

      const byId = new Map<number, any>();
      items.forEach((it: any) => {
        const id = Number(it?.Id || it?.ID);
        if (Number.isFinite(id) && id > 0) byId.set(id, it);
      });

      const extra = String(this.props.closedRowHideSelectors || '')
        .split(',')
        .map(s => s.trim())
        .filter(Boolean);

      const selectors = [
        '.element-edit',
        '[data-crud-action="edit"]',
        '.element-delete',
        '[data-crud-action="delete"]',
        '[data-assign-role]',
        ...extra
      ];

      const rows = Array.from(document.querySelectorAll('tr[data-item-id]')) as HTMLTableRowElement[];
      rows.forEach((row) => {
        const raw = row.getAttribute('data-item-id');
        const id = raw ? Number(raw) : NaN;
        if (!Number.isFinite(id)) return;
        const item = byId.get(id);
        if (!item) return;
        const isClosed = !!(item as any).__IsClosed;
        if (!isClosed) return;

        selectors.forEach((sel) => {
          try {
            const els = Array.from(row.querySelectorAll(sel)) as HTMLElement[];
            els.forEach((el) => {
              const td = el.closest('td') as HTMLTableCellElement | null;
              const target = td || el;
              (target as HTMLElement).style.display = 'none';
              (target as HTMLElement).setAttribute('aria-hidden', 'true');
            });
          } catch {
            // ignore invalid selectors
          }
        });
      });
    } catch {
      // ignore
    }
  };

  private detachCrudEventListeners = (): void => {
    // Remove all stored handlers (but keep the download delegate — it is persistent)
    this.crudHandlers.forEach((handler, element) => {
      element.removeEventListener('click', handler);
      element.removeEventListener('change', handler as any);
      element.removeEventListener('input', handler as any);
      element.removeAttribute('data-crud-listener');
      element.removeAttribute('data-crud-item-id');
    });
    this.crudHandlers.clear();
  };

  private getItemIdFromElement = (element: Element): number | null => {
    // Try to get item ID from various data attributes
    const itemId =
      element.getAttribute('data-item-id') ||
      element.getAttribute('data-id') ||
      element.getAttribute('data-crud-item-id') ||
      (element.closest('[data-item-id]')?.getAttribute('data-item-id')) ||
      (element.closest('tr')?.getAttribute('data-item-id'));

    if (itemId) {
      const id = Number(itemId);
      return isNaN(id) ? null : id;
    }

    return null;
  };

  private handleEditById = (itemId: number): void => {
    
    const item = this.state.items.find(i => i.Id === itemId) ||
      this.state.allItems.find(i => i.Id === itemId);
    if (item) {
      
      this.handleEdit(item);
    } else {
      console.warn('[DynamicCRUD] Item with ID not found', { itemId, itemsCount: this.state.items.length, allItemsCount: this.state.allItems.length });
    }
  };

  private detectLanguage() {
    const pageUrl =
      this.props.context.pageContext.site.absoluteUrl +
      this.props.context.pageContext.site.serverRequestPath;

    const isArabic =
      pageUrl.toLowerCase().includes("/arabic") ||
      pageUrl.toLowerCase().includes("/ar/");

    console.log('[DynamicCRUD] Language detection', {
      pageUrl,
      isArabic,
      previous: this.state.isArabic
    });

    if (this.state.isArabic !== isArabic) {
      this.setState({ isArabic });
    }
  }

  private async loadTabs() {
    const { tabsList, tabsField, itemsList, siteRoot, context, customTabsJson, customTabsFilterField } = this.props;
    console.log('[DynamicCRUD] loadTabs called', {
      tabsList,
      tabsField,
      itemsList,
      siteRoot,
      customTabsJson,
      customTabsFilterField
    });

    // Check if custom tabs are configured
    if (customTabsJson && customTabsJson.trim() !== '') {
      
      try {
        const parsedTabs = JSON.parse(customTabsJson);
        if (!Array.isArray(parsedTabs)) {
          throw new Error('customTabsJson must be an array');
        }

        // Store custom tabs config for filtering
        this.tabsFromCustomConfig = true;
        this.customTabsConfig = parsedTabs;
        this.tabsFromChoiceField = false;
        this.tabsChoiceFieldName = '';

        // Create tabs from custom configuration
        const realTabs: ITabItem[] = parsedTabs.map((tabConfig: any, index: number) => {
          return {
            Id: index + 1,
            TitleText: tabConfig.title || tabConfig.Title || '',
            ArabicTitle: tabConfig.titleAr || tabConfig.TitleAr || '',
            Order0: index + 1,
            Show: true,
            __customTabConfig: tabConfig // Store config for filtering
          } as ITabItem;
        });

        const syntheticAll: ITabItem = {
          Id: ALL_TAB_ID,
          TitleText: this.state.isArabic ? "الكل" : "All",
        };

        const tabs: ITabItem[] = [syntheticAll, ...realTabs];

        console.log('[DynamicCRUD] Created tabs from custom configuration', {
          tabsCount: realTabs.length,
          tabs: realTabs
        });

        this.setState(
          {
            tabs,
            loading: false,
            selectedTabId: tabs.length > 0 ? ALL_TAB_ID : null,
          },
          () => {
            if (this.state.selectedTabId) {
              void this.loadItems(this.state.selectedTabId);
            }
          }
        );
        return;
      } catch (err: any) {
        console.error('[DynamicCRUD] Error parsing custom tabs JSON:', err);
        this.setState({ loading: false, error: `Invalid custom tabs JSON: ${err.message}` });
        return;
      }
    }

    // Reset custom tabs flags if not using custom tabs
    this.tabsFromCustomConfig = false;
    this.customTabsConfig = [];

    if (!tabsField) {
      console.warn('[DynamicCRUD] loadTabs: tabsField not specified, aborting');
      return;
    }

    // If tabsList is empty or same as itemsList, use itemsList
    const targetTabsList = (!tabsList || tabsList.trim() === "" || tabsList === itemsList)
      ? itemsList
      : tabsList;

    console.log('[DynamicCRUD] Target tabs list determined', {
      tabsList,
      itemsList,
      targetTabsList,
      usingItemsList: targetTabsList === itemsList
    });

    if (!targetTabsList) {
      console.warn('[DynamicCRUD] loadTabs: targetTabsList is empty, aborting');
      return;
    }

    
    this.setState({ loading: true, error: null, tabs: [], selectedTabId: null });

    const targetSP: SPFI = getSP(context, siteRoot);

    try {
      // Check if tabsField is a choice field by getting the field definition
      let isChoiceField = false;
      let choiceOptions: string[] = [];
      let isLookupField = false;

      try {
        const field = await targetSP.web.lists
          .getByTitle(targetTabsList)
          .fields.getByInternalNameOrTitle(tabsField)();

        console.log('[DynamicCRUD] Field definition retrieved', {
          fieldType: field.FieldTypeKind,
          typeAsString: field.TypeAsString,
          internalName: field.InternalName
        });

        // Check if it's a choice field (TypeAsString includes "Choice" or FieldTypeKind is 6)
        if (field.TypeAsString && field.TypeAsString.includes('Choice') ||
          (field as any).FieldTypeKind === 6) {
          isChoiceField = true;

          // Get choices from field definition
          const choiceField = field as any;
          if (choiceField.Choices && Array.isArray(choiceField.Choices)) {
            choiceOptions = choiceField.Choices;
            console.log('[DynamicCRUD] Found choice field with options', {
              fieldName: tabsField,
              choicesCount: choiceOptions.length,
              choices: choiceOptions
            });
          }
        }

        // Detect lookup field for tabs (FieldTypeKind 7 = Lookup)
        // Note: in some SP responses lookup can also be identified by TypeAsString
        if (!isChoiceField) {
          const fieldTypeKind = (field as any).FieldTypeKind;
          const typeAsString = (field as any).TypeAsString;
          if (fieldTypeKind === 7 || typeAsString === 'Lookup' || typeAsString === 'LookupMulti') {
            isLookupField = true;
            
          }
        }
      } catch (fieldError: any) {
        console.warn('[DynamicCRUD] Could not get field definition, treating as regular field', fieldError);
        // Continue with regular item-based approach
      }

      let items: any[] = [];
      let hasOrder0Field = false;
      let hasShowField = false;
      let realTabs: ITabItem[] = [];

      if (isChoiceField && choiceOptions.length > 0) {
        // Use all choices from field definition
        console.log('[DynamicCRUD] Using choice field options for tabs', {
          choices: choiceOptions,
          fieldName: tabsField
        });

        // Store that tabs are from choice field
        this.tabsFromChoiceField = true;
        this.tabsChoiceFieldName = tabsField;

        // Create tabs from all choices
        realTabs = choiceOptions.map((choice: string, index: number) => {
          return {
            Id: index + 1, // Use index as ID since we don't have item IDs
            TitleText: choice,
            Order0: index + 1, // Use index as order
            Show: true,
          } as ITabItem;
        });

        console.log('[DynamicCRUD] Created tabs from choice field', {
          tabsCount: realTabs.length,
          tabs: realTabs,
          fieldName: tabsField
        });
      } else {
        // Not a choice field, reset flags
        this.tabsFromChoiceField = false;
        this.tabsChoiceFieldName = '';
        // Original behavior: fetch from list items
        try {
          if (isLookupField) {
            items = await targetSP.web.lists
              .getByTitle(targetTabsList)
              .items
              .select("Id", `${tabsField}/Id`, `${tabsField}/Title`, "Order0", "Show")
              .expand(tabsField)();
          } else {
            items = await targetSP.web.lists
              .getByTitle(targetTabsList)
              .items.select("Id", tabsField, "Order0", "Show")();
          }

          // Check if Order0 and Show fields exist in the response
          if (items.length > 0) {
            hasOrder0Field = ('Order0' in items[0]) || ('Order' in items[0]);
            hasShowField = ('Show' in items[0]);
          }
        } catch (fieldError: any) {
          // If fields don't exist, fetch without them (fallback to original behavior)
          if (fieldError.status === 400 || fieldError.code === 400) {
            console.warn('Order0/Show fields not found, using fallback without these fields');
            if (isLookupField) {
              items = await targetSP.web.lists
                .getByTitle(targetTabsList)
                .items
                .select("Id", `${tabsField}/Id`, `${tabsField}/Title`)
                .expand(tabsField)();
            } else {
              items = await targetSP.web.lists
                .getByTitle(targetTabsList)
                .items.select("Id", tabsField)();
            }
          } else {
            throw fieldError;
          }
        }

        // Map items and perform robust client-side Show handling (accept true/'true'/1/'1')
        const mapped = items.map((item: any) => {
          const rawShow = item?.Show;
          // If Show field doesn't exist, treat as true (show all)
          const showFlag = hasShowField
            ? (rawShow === true || rawShow === 'true' || rawShow === 1 || rawShow === '1' || rawShow === 'True' || rawShow === 'TRUE')
            : true;

          const tabFieldValue = item?.[tabsField];
          const tabTitle = isLookupField
            ? (tabFieldValue?.Title || tabFieldValue?.Name || tabFieldValue?.Label || '')
            : item[tabsField];

          const tabId = isLookupField
            ? Number(tabFieldValue?.Id || item?.[`${tabsField}Id`] || item?.[`${tabsField}_x003a_Id`] || item.Id)
            : item.Id;

          return {
            ...item,
            // NOTE: spread first so computed values are not overwritten by item fields
            Id: tabId,
            TitleText: tabTitle,
            Order0: hasOrder0Field ? (item.Order0 || item.Order || 999999) : undefined,
            Show: showFlag,
          } as ITabItem;
        });

        // Filter by Show flag only if Show field exists
        realTabs = hasShowField
          ? mapped.filter((tab: ITabItem) => tab.Show === true)
          : mapped;

        // Deduplicate tabs by TitleText (common when using an item field like Status as the tab field)
        // Keep first occurrence to preserve ordering / Order0 sorting.
        const seenTitles = new Set<string>();
        realTabs = realTabs.filter((tab: ITabItem) => {
          const title = String(tab?.TitleText || '').trim();
          if (!title) return false;
          const key = isLookupField ? String(tab.Id) : title.toLowerCase();
          if (seenTitles.has(key)) return false;
          seenTitles.add(key);
          return true;
        });

        // Sort by Order0 only if Order0 field exists, otherwise keep original order
        if (hasOrder0Field) {
          realTabs.sort((a, b) => {
            const orderA = a.Order0 || 999999;
            const orderB = b.Order0 || 999999;

            if (orderA !== orderB) {
              return orderA - orderB;
            }

            // If Order0 is the same, sort alphabetically by TitleText
            return a.TitleText.localeCompare(b.TitleText);
          });
        }
      }

      const syntheticAll: ITabItem = {
        Id: ALL_TAB_ID,
        TitleText: this.state.isArabic ? "الكل" : "All",
      };

      const tabs: ITabItem[] = [syntheticAll, ...realTabs];

      this.setState(
        {
          tabs,
          loading: false,
          selectedTabId: tabs.length > 0 ? ALL_TAB_ID : null,
        },
        () => {
          if (this.state.selectedTabId) {
            void this.loadItems(this.state.selectedTabId);
          }
        }
      );
    } catch (err: any) {
      console.error("Error loading tabs:", err);
      this.setState({ loading: false, error: err.message || String(err) });
    }
  }

  private assignedVacancyTabData?: {
    rows: any[];
    assigneeId: number | null;
    assigneeField: string;
    assigneeIsMulti: boolean;
    assignmentsList: string;
    expiresAt: number;
    tabs: Map<number, { rows: any[]; imageRoot: string }>;
  };
  private itemsLoadVersion = 0;

  private async loadItems(tabId?: number, reuseAssignedVacancies = false) {
    const { itemsList, lookupField, siteRoot, context, customTabsFilterField } = this.props;
    console.log('[DynamicCRUD] loadItems called', {
      itemsList,
      lookupField,
      siteRoot,
      tabId,
      selectedTabId: this.state.selectedTabId
    });

    if (!itemsList || itemsList.trim() === "") {
      const errorMsg = this.state.isArabic ? "لم يتم تحديد قائمة العناصر" : "Items list not specified";
      console.warn('[DynamicCRUD] loadItems: itemsList not specified');
      this.setState({ loading: false, error: errorMsg });
      return;
    }

    
    const loadVersion = ++this.itemsLoadVersion;
    const showVacanciesBeforeCounts = itemsList.trim().toLowerCase() === 'vacancies' &&
      window.location.pathname.toLowerCase().includes('/admin/managecareer/') &&
      /^(hiringmanager|approver|evaluation)home[.]aspx$/i.test(window.location.pathname.split('/').pop() || '');
    const useAssignedVacancyCache = !!this.props.deriveVacanciesFromEmployeeJob && showVacanciesBeforeCounts;
    if (!reuseAssignedVacancies || !useAssignedVacancyCache ||
      (this.assignedVacancyTabData && this.assignedVacancyTabData.expiresAt <= Date.now())) {
      this.assignedVacancyTabData = undefined;
    }
    const tabKey = tabId ?? ALL_TAB_ID;
    let vacancyData = this.assignedVacancyTabData;
    const cachedTab = vacancyData?.tabs.get(tabKey);
    if (cachedTab) {
      this.imageAttachmentRoot = cachedTab.imageRoot;
      this.setState({ items: cachedTab.rows, allItems: cachedTab.rows, loading: false, error: null, currentPage: 1 });
      return;
    }

    this.setState({ loading: true, items: [], allItems: [], currentPage: 1 });
    const targetSP: SPFI = getSP(context, siteRoot);

    // Resolved at derive-mode time; reused later in tab-filter to scope Employee Job queries
    // to the current user's rows only (prevents cross-user status contamination).
    let _hmFilterId: number | null = null;
    let _hmAssigneeInternal: string = '';
    let derivedAssigneeIsMulti = false;
    let _hmEmpList: string = '';

    try {
      let allItems: any[] = [];
      let tabFilterSucceeded = true;
      if (vacancyData) {
        allItems = vacancyData.rows.map(row => ({ ...row }));
        _hmFilterId = vacancyData.assigneeId;
        _hmAssigneeInternal = vacancyData.assigneeField;
        derivedAssigneeIsMulti = vacancyData.assigneeIsMulti;
        _hmEmpList = vacancyData.assignmentsList;
      } else {
        const selectFields = ["Id", "*"];
        const expandFields: string[] = [];

        if (lookupField) {
          selectFields.push(`${lookupField}/Id`, `${lookupField}/Title`);
          expandFields.push(lookupField);
        }

        // ✅ AUTO-DETECT and expand ALL lookup fields
        try {
          const listFields = await targetSP.web.lists
            .getByTitle(itemsList)
            .fields
            .filter("Hidden eq false and ReadOnlyField eq false")
            .select("InternalName", "TypeAsString", "FieldTypeKind", "LookupList")();

          const isVacanciesListForLookup = String(itemsList || '').trim().toLowerCase() === 'vacancies';

          const lookupMetadata = new Map<string, Promise<{ isDocumentLibrary: boolean; hasArabicTitle: boolean }>>();
          const lookupFields = (listFields as any[]).filter(field => {
            const isLookup = field.FieldTypeKind === 6 || field.TypeAsString === 'Lookup' || field.TypeAsString === 'LookupMulti';
            const isChoice = field.FieldTypeKind === 2 || field.TypeAsString === 'Choice' || field.TypeAsString === 'MultiChoice';
            const isUser = field.FieldTypeKind === 20 || field.TypeAsString === 'User' || field.TypeAsString === 'UserMulti';
            return isLookup && !isChoice && !isUser && field.InternalName &&
              !expandFields.includes(field.InternalName) && field.InternalName !== this.props.caseAttachmentsLookupField;
          });

          const resolvedLookups = await Promise.all(lookupFields.map(async field => {
            const lookupListId = String(field.LookupList || '').trim();
            if (!lookupListId || lookupListId === 'Self') {
              return { field, isDocumentLibrary: false, hasArabicTitle: false };
            }

            const cacheKey = lookupListId.toLowerCase().replace(/[{}]/g, '');
            let metadata = lookupMetadata.get(cacheKey);
            if (!metadata) {
              metadata = (async () => {
                const list: any = await targetSP.web.lists.getById(lookupListId).select('Id', 'BaseTemplate')();
                const isDocumentLibrary = Number(list?.BaseTemplate) === 101;
                let hasArabicTitle = false;
                if (isVacanciesListForLookup && !isDocumentLibrary) {
                  const arabicTitleCacheKey = lookupListId.toLowerCase();
                  const cached = this._lookupArabicTitleCache.get(arabicTitleCacheKey);
                  if (cached !== undefined) {
                    hasArabicTitle = cached;
                  } else {
                    try {
                      const fields = await targetSP.web.lists.getById(lookupListId).fields.select('InternalName', 'Title')();
                      const normalize = (value: unknown): string => String(value || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                      hasArabicTitle = (fields || []).some(field => normalize(field.InternalName) === 'arabictitle' || normalize(field.Title) === 'arabictitle');
                    } catch {
                      hasArabicTitle = false;
                    }
                    this._lookupArabicTitleCache.set(arabicTitleCacheKey, hasArabicTitle);
                  }
                }
                return { isDocumentLibrary, hasArabicTitle };
              })();
              lookupMetadata.set(cacheKey, metadata);
            }

            try {
              return { field, ...await metadata };
            } catch {
              console.warn('[DynamicCRUD] Skipping broken lookup field from expand:', field.InternalName);
              return undefined;
            }
          }));

          for (const lookup of resolvedLookups) {
            if (!lookup || expandFields.includes(lookup.field.InternalName)) continue;
            const name = lookup.field.InternalName;
            if (lookup.hasArabicTitle && !selectFields.includes(`${name}/ArabicTitle`)) {
              selectFields.push(`${name}/ArabicTitle`);
            }
            selectFields.push(`${name}/Id`);
            if (!lookup.isDocumentLibrary) selectFields.push(`${name}/Title`);
            expandFields.push(name);
          }
        } catch (fieldError: any) {
          console.warn('[DynamicCRUD] Could not auto-detect lookup fields, continuing without expansion:', fieldError);
        }

        // ✅ ADD: Expand CaseAttachments lookup field if document library is configured
        if (this.props.documentLibraryName && this.props.caseAttachmentsLookupField) {
          const attachmentsFieldName = this.props.caseAttachmentsLookupField;
          console.log('[DynamicCRUD] Expanding attachments lookup field', {
            documentLibraryName: this.props.documentLibraryName,
            lookupFieldName: attachmentsFieldName
          });

          // Only expand the lookup field itself - cannot expand File through lookup
          // Note: Only select Id for lookup fields pointing to document libraries
          // Title is not accessible via projection for document library lookups
          if (!expandFields.includes(attachmentsFieldName)) {
            selectFields.push(`${attachmentsFieldName}/Id`);
            expandFields.push(attachmentsFieldName);
          }
        } else {
          console.log('[DynamicCRUD] Attachments lookup not configured', {
            hasDocumentLibrary: !!this.props.documentLibraryName,
            hasLookupField: !!this.props.caseAttachmentsLookupField
          });
        }

        // Log what we're trying to expand for debugging
        if (expandFields.length > 0) {
        
        
        }

      
        let request = targetSP.web.lists
          .getByTitle(itemsList)
          .items
          .select(...selectFields)
          .expand(...expandFields)
          .top(5000);

        console.log(`result request`, request)
        // 2. Initialize a single array for ALL OData filters
        const oDataFilters: string[] = [];


        // EvaluationHome (Vacancies) evaluator restriction: allowed vacancy Ids derived from Evaluated Job
        let evaluationHomeAllowedVacancyIds: number[] | null = null;

        // Track JobApplicants URL filter context for fallback retries
        let jobApplicantsJobId: number | null = null;
        let jobApplicantsFilterFieldTried: string | null = null;

        // --- CURRENT USER LOOKUP FILTER ---
        // Used for pages like HiringManagerHome to show only items assigned to current user.
        // Example: Employee Job list filtered by HiringManager (lookup) where HiringManagerId == (Hiring Managers list item Id for current user's email)
        try {
          const deriveVacanciesMode = !!this.props.deriveVacanciesFromEmployeeJob && String(itemsList).toLowerCase() === 'vacancies';
          if (deriveVacanciesMode) {
          
          } else {
            const itemsLookupField = String(this.props.filterCurrentUserLookupField || '').trim();
            const lookupListTitle = String(this.props.filterCurrentUserLookupList || '').trim();
            const lookupEmailField = String(this.props.filterCurrentUserLookupEmailField || '').trim();
            const lookupActiveField = String(this.props.filterCurrentUserLookupActiveField || '').trim();

            const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim();
            if (itemsLookupField && lookupListTitle && lookupEmailField && currentUserEmail) {
              let lookupRequest = targetSP.web.lists
                .getByTitle(lookupListTitle)
                .items
                .select('Id', lookupEmailField);

              if (lookupActiveField) {
                // Yes/No fields: true is 1 in OData filters
                lookupRequest = lookupRequest.filter(`${lookupActiveField} eq 1`);
              }

              // Try server-side filter first (fast path)
              let lookupRows: any[] = [];
              try {
                lookupRows = await lookupRequest
                  .filter(`${lookupEmailField} eq '${currentUserEmail.replace(/'/g, "''")}'`)
                  .top(5)();
              } catch {
                // Fallback: fetch and filter in JS if tenant doesn't like filtering on this field
                lookupRows = await lookupRequest.top(2000)();
                lookupRows = (lookupRows || []).filter(r => String(r?.[lookupEmailField] || '').trim().toLowerCase() === currentUserEmail.toLowerCase());
              }

              const lookupId = Number(lookupRows?.[0]?.Id);
              if (Number.isFinite(lookupId) && lookupId > 0) {
                oDataFilters.push(`${itemsLookupField}Id eq ${lookupId}`);
                console.log('[DynamicCRUD] Applied current user lookup filter', {
                  itemsLookupField,
                  lookupListTitle,
                  lookupEmailField,
                  lookupActiveField: lookupActiveField || null,
                  currentUserEmail,
                  lookupId
                });
              } else {
                // No match in lookup list => show nothing to avoid leaking other users' assignments
                oDataFilters.push('Id eq -1');
                console.warn('[DynamicCRUD] Current user lookup filter could not resolve lookup Id; showing none', {
                  itemsLookupField,
                  lookupListTitle,
                  lookupEmailField,
                  lookupActiveField: lookupActiveField || null,
                  currentUserEmail
                });
              }
            }
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] Current user lookup filter failed:', e?.message || e);
        }

        // --- EVALUATOR FILTER FOR EVALUATIONHOME.ASPX ---
        // Special handling: Evaluators are tracked in "Evaluated Job" list, not on Employee Job items
        // Filter Employee Job to show only applications where current user is assigned as evaluator
        try {
          const currentPath = String(window.location.pathname || '').toLowerCase();
          const isEvaluationHome = currentPath.indexOf('evaluationhome.aspx') >= 0;
          const isEmployeeJobList = String(itemsList || '').trim().toLowerCase() === 'employee job';

          // When EvaluationHome is configured to show Vacancies (not Employee Job),
          // restrict Vacancies by reading Evaluated Job assignments for the current evaluator.
          const isVacanciesList = String(itemsList || '').trim().toLowerCase() === 'vacancies';

          if (isEvaluationHome && isEmployeeJobList) {
            const lookupListTitle = String(this.props.filterCurrentUserLookupList || '').trim();
            const lookupEmailField = String(this.props.filterCurrentUserLookupEmailField || '').trim();
            const lookupActiveField = String(this.props.filterCurrentUserLookupActiveField || '').trim();
            const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim();

            if (lookupListTitle && lookupEmailField && currentUserEmail) {
              // 1. Get current user's ID from Evaluators list
              let lookupRequest = targetSP.web.lists
                .getByTitle(lookupListTitle)
                .items
                .select('Id', lookupEmailField);

              if (lookupActiveField) {
                lookupRequest = lookupRequest.filter(`${lookupActiveField} eq 1`);
              }

              let lookupRows: any[] = [];
              try {
                lookupRows = await lookupRequest
                  .filter(`${lookupEmailField} eq '${currentUserEmail.replace(/'/g, "''")}'`)
                  .top(5)();
              } catch {
                lookupRows = await lookupRequest.top(2000)();
                lookupRows = (lookupRows || []).filter(r => String(r?.[lookupEmailField] || '').trim().toLowerCase() === currentUserEmail.toLowerCase());
              }

              const evaluatorId = Number(lookupRows?.[0]?.Id);
              if (Number.isFinite(evaluatorId) && evaluatorId > 0) {
                // 2. Get all Employee Job IDs from Evaluated Job where EvaluatorIDId matches
                const evaluatedJobRows = await targetSP.web.lists
                  .getByTitle('Evaluated Job')
                  .items
                  .select('Id', 'EmployeeJobIDId')
                  .filter(`EvaluatorIDId eq ${evaluatorId}`)
                  .top(5000)();

                const employeeJobIds = Array.from(new Set(
                  evaluatedJobRows
                    .map((r: any) => Number(r?.EmployeeJobIDId))
                    .filter((id: number) => Number.isFinite(id) && id > 0)
                ));

                if (employeeJobIds.length > 0) {
                  // 3. Filter Employee Job items to only those IDs
                  const idFilters = employeeJobIds.map(id => `Id eq ${id}`).join(' or ');
                  oDataFilters.push(`(${idFilters})`);
                  console.log('[DynamicCRUD] Applied evaluator filter for EvaluationHome', {
                    evaluatorId,
                    employeeJobIdsCount: employeeJobIds.length,
                    employeeJobIds: employeeJobIds.slice(0, 10)
                  });
                } else {
                  // No assignments => show nothing
                  oDataFilters.push('Id eq -1');

                }
              } else {
                // User not found in Evaluators list => show nothing
                oDataFilters.push('Id eq -1');
                console.warn('[DynamicCRUD] Current user not found in Evaluators list; showing none', {
                  lookupListTitle,
                  currentUserEmail
                });
              }
            }
          }

          // Derived mode resolves the evaluator and assignments below using the configured fields.
          if (isEvaluationHome && isVacanciesList && !this.props.deriveVacanciesFromEmployeeJob) {
            const lookupListTitle = String(this.props.filterCurrentUserLookupList || '').trim();
            const lookupEmailField = String(this.props.filterCurrentUserLookupEmailField || '').trim();
            const lookupActiveField = String(this.props.filterCurrentUserLookupActiveField || '').trim();
            const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim();

            if (lookupListTitle && lookupEmailField && currentUserEmail) {
              // 1) Resolve current evaluator item Id from Evaluators list (by email)
              let lookupRequest = targetSP.web.lists
                .getByTitle(lookupListTitle)
                .items
                .select('Id', lookupEmailField);

              if (lookupActiveField) {
                lookupRequest = lookupRequest.filter(`${lookupActiveField} eq 1`);
              }

              let lookupRows: any[] = [];
              try {
                lookupRows = await lookupRequest
                  .filter(`${lookupEmailField} eq '${currentUserEmail.replace(/'/g, "''")}'`)
                  .top(5)();
              } catch {
                lookupRows = await lookupRequest.top(2000)();
                lookupRows = (lookupRows || []).filter(r => String(r?.[lookupEmailField] || '').trim().toLowerCase() === currentUserEmail.toLowerCase());
              }

              const evaluatorId = Number(lookupRows?.[0]?.Id);
              if (Number.isFinite(evaluatorId) && evaluatorId > 0) {
                // 2) Read Evaluated Job rows for this evaluator and collect JobIDId
                // IMPORTANT: EvaluatorID can be a multi-lookup in some environments.
                // In that case, filtering by EvaluatorIDId is unreliable/wrong.
                const evaluatedJobList = targetSP.web.lists.getByTitle('Evaluated Job');
                let evaluatorInternal = 'EvaluatorID';
                let evaluatorIsMulti = false;
                try {
                  const fi: any = await evaluatedJobList.fields
                    .getByInternalNameOrTitle('EvaluatorID')
                    .select('InternalName', 'TypeAsString', 'AllowMultipleValues')();
                  if (fi?.InternalName) evaluatorInternal = String(fi.InternalName);
                  const t = String(fi?.TypeAsString || '').toLowerCase();
                  evaluatorIsMulti = !!fi?.AllowMultipleValues || t === 'lookupmulti' || t === 'usermulti';
                } catch {
                  // keep defaults
                }

                let evaluatedJobRows: any[] = [];
                try {
                  if (evaluatorIsMulti) {
                    // Multi-lookup filter syntax
                    evaluatedJobRows = await evaluatedJobList.items
                      .select('Id', 'JobIDId')
                      .filter(`${evaluatorInternal}/any(d:d/Id eq ${evaluatorId})`)
                      .top(5000)();
                  } else {
                    // Single lookup filter syntax
                    evaluatedJobRows = await evaluatedJobList.items
                      .select('Id', 'JobIDId')
                      .filter(`${evaluatorInternal}Id eq ${evaluatorId}`)
                      .top(5000)();
                  }
                } catch (e: any) {
                  // Robust fallback: fetch and filter client-side
                  console.warn('[DynamicCRUD] EvaluationHome (Vacancies): server-side evaluator filter failed; falling back to client-side', {
                    evaluatorInternal,
                    evaluatorIsMulti,
                    evaluatorId,
                    message: String(e?.message || e)
                  });

                  try {
                    // Expand evaluator field so we can check membership when multi.
                    const rows = await evaluatedJobList.items
                      .select('Id', 'JobIDId', `${evaluatorInternal}/Id`)
                      .expand(evaluatorInternal)
                      .top(5000)();

                    evaluatedJobRows = (rows || []).filter((r: any) => {
                      const v = r?.[evaluatorInternal];
                      if (Array.isArray(v)) {
                        return v.some((x: any) => Number(x?.Id) === evaluatorId);
                      }
                      const id = Number(v?.Id);
                      return Number.isFinite(id) && id === evaluatorId;
                    });
                  } catch {
                    evaluatedJobRows = [];
                  }
                }

                const vacancyIds = Array.from(new Set(
                  (evaluatedJobRows || [])
                    .map((r: any) => Number(r?.JobIDId))
                    .filter((id: number) => Number.isFinite(id) && id > 0)
                ));

                if (vacancyIds.length > 0) {
                  evaluationHomeAllowedVacancyIds = vacancyIds;
                  console.log('[DynamicCRUD] EvaluationHome (Vacancies): resolved allowed vacancy ids for evaluator', {
                    evaluatorId,
                    evaluatorInternal,
                    evaluatorIsMulti,
                    evaluatedRowsCount: (evaluatedJobRows || []).length,
                    allowedVacancyIdsCount: vacancyIds.length,
                    sample: vacancyIds.slice(0, 10)
                  });
                } else {
                  // No assignments => show nothing
                  evaluationHomeAllowedVacancyIds = [];

                }
              } else {
                // User not found in Evaluators list => show nothing
                evaluationHomeAllowedVacancyIds = [];
                console.warn('[DynamicCRUD] EvaluationHome (Vacancies): current user not found in Evaluators list; showing none', {
                  lookupListTitle,
                  currentUserEmail
                });
              }
            }
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] Evaluator filter for EvaluationHome failed:', e?.message || e);
        }

        // --- JOBID URL FILTER ---
        // If the page URL contains JobID=<n>, filter the list accordingly.
        // This must not depend on the page name, because the component can be hosted on multiple pages.
        try {
          const jobId = this.getJobIdFromUrl();
          if (jobId !== null) {
            jobApplicantsJobId = jobId;

            const list = targetSP.web.lists.getByTitle(itemsList);
            let jobFieldInfo: any = null;
            try {
              // Prefer internal name/title "JobID" (common) and detect type.
              jobFieldInfo = await list.fields.getByInternalNameOrTitle('JobID')
                .select('InternalName', 'TypeAsString', 'FieldTypeKind')();
            } catch {
              // Try alternative casing/name
              try {
                jobFieldInfo = await list.fields.getByInternalNameOrTitle('JobId')
                  .select('InternalName', 'TypeAsString', 'FieldTypeKind')();
              } catch {
                // ignore; we'll fall back to a safe default below
              }
            }

            // If we couldn't detect the field, default to lookup semantics (JobIDId)
            // because many environments model JobID as a lookup.
            const typeAsString = String(jobFieldInfo?.TypeAsString || '').toLowerCase();
            if (!jobFieldInfo) {
              jobApplicantsFilterFieldTried = 'JobIDId';
              oDataFilters.push(`${jobApplicantsFilterFieldTried} eq ${jobId}`);
            } else if (typeAsString === 'lookup' || typeAsString === 'lookupmulti' || (jobFieldInfo as any)?.FieldTypeKind === 7) {
              // Lookup field -> filter by <InternalName>Id
              jobApplicantsFilterFieldTried = `${jobFieldInfo?.InternalName || 'JobID'}Id`;
              oDataFilters.push(`${jobApplicantsFilterFieldTried} eq ${jobId}`);
            } else {
              // Text/number field -> filter by JobID
              jobApplicantsFilterFieldTried = String(jobFieldInfo?.InternalName || 'JobID');
              oDataFilters.push(`${jobApplicantsFilterFieldTried} eq '${String(jobId)}'`);
            }
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] Could not apply JobID URL filter:', e?.message || e);
        }

        // --- DATE FILTERS ---
        if (this.props.enableDateFilter && this.props.dateFilterField) {
          const { fromDate, toDate } = this.state;
          if (fromDate) {
            oDataFilters.push(`${this.props.dateFilterField} ge datetime'${new Date(fromDate).toISOString()}'`);
          }
          if (toDate) {
            const endOfDay = new Date(toDate);
            endOfDay.setHours(23, 59, 59, 999);
            oDataFilters.push(`${this.props.dateFilterField} le datetime'${endOfDay.toISOString()}'`);
          }
        }

        // --- JOBAPPLICANTS.ASPX: ACTIVE/DRAFT FILTER ---
        // On JobApplicants.aspx showing Employee Job records, exclude items that are Draft or inactive.
        // Mirrors exactly the same exclusion rule used when counting applicants on ManageCareer/ManageVacancies.
        let jobApplicantsActiveFieldInternal: string | null = null;
        let jobApplicantsActiveFilterApplied = false;
        try {
          const currentPathJA = String(window.location.pathname || '').toLowerCase();
          const isJobApplicantsPage = currentPathJA.endsWith('/jobapplicants.aspx') || currentPathJA.endsWith('jobapplicants.aspx');
          const isEmployeeJobListJA = String(itemsList || '').trim().toLowerCase() === 'employee job';

          if (isJobApplicantsPage && isEmployeeJobListJA) {
            // Resolve active field internal name from schema (same as applicants count enrichment)
            try {
              const fi: any = await targetSP.web.lists.getByTitle(itemsList).fields
                .getByInternalNameOrTitle('IsActive').select('InternalName')();
              const n = String(fi?.InternalName || '').trim();
              if (n) jobApplicantsActiveFieldInternal = n;
            } catch {
              try {
                const fi2: any = await targetSP.web.lists.getByTitle(itemsList).fields
                  .getByInternalNameOrTitle('isActive').select('InternalName')();
                const n2 = String(fi2?.InternalName || '').trim();
                if (n2) jobApplicantsActiveFieldInternal = n2;
              } catch {
                jobApplicantsActiveFieldInternal = 'IsActive'; // safe fallback
              }
            }

            const activeField = jobApplicantsActiveFieldInternal || 'IsActive';

            // Try server-side active+draft filter. SharePoint may reject boolean filter syntax
            // in some environments, so we add it as an attempt but fall back client-side if needed.
            // We push the filter expressions optimistically; if the query fails, the retry path
            // (used for 400 errors) will handle it. The client-side guard below always runs.
            oDataFilters.push(`(${activeField} eq 1 or ${activeField} eq true)`);
            oDataFilters.push(`Status ne 'Draft'`);
            jobApplicantsActiveFilterApplied = true;

            console.log('[DynamicCRUD] JobApplicants.aspx: applied active/draft server-side filter', {
              itemsList, activeField
            });
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] JobApplicants.aspx: could not apply active/draft server-side filter', String(e?.message || e));
        }

        // --- ANNOUNCEMENT / DEPARTMENT FILTERS ---
        // const isAnnouncementArchive = this.props.isAnnouncementArchive !== "true";
      
        if (this.props.isAnnouncementArchive !== "true" && this.props.isAnnouncementForm === "true") {
          if (!this.modalService) await this.initializeModalService();

          const isAdmin = await this.modalService!.isUserAdmin();
          if (!isAdmin) {
            const userDepts = await this.modalService!.getUserDepartments();
            if (userDepts && userDepts.length > 0) {
              const deptFilter = userDepts.map(d => `DepartmentsId eq ${d.Id}`).join(" or ");
              oDataFilters.push(`(${deptFilter})`); // Wrap in parens to keep OR logic isolated
            } else {
              oDataFilters.push("Id eq -1"); // Show nothing
            }
          }
        }
        // 3. Apply ALL filters joined by 'and' at once
        if (oDataFilters.length > 0) {
          request = request.filter(oDataFilters.join(" and "));
        }
        try {
          const normalizeRow = (row: any): any => {
            const normalized = this.normalizeItemFields(row, itemsList);
            const resumeId = row?.Resume?.Id ?? row?.ResumeId;
            const otherAtt = row?.OtherAttachments;
            const otherAttIds = Array.isArray(otherAtt) ? otherAtt.map((x: any) => x?.Id).filter((x: any) => typeof x === 'number') : [];
            const jobLookupId = row?.JobID?.Id ?? row?.JobIDId ?? row?.JobId?.Id ?? row?.JobIdId;
            if (typeof resumeId === 'number') normalized.__ResumeLookupId = resumeId;
            if (otherAttIds.length > 0) normalized.__OtherAttachmentsLookupIds = otherAttIds;
            if (typeof jobLookupId === 'number') normalized.__JobLookupId = jobLookupId;
            return normalized;
          };

          const derive = !!this.props.deriveVacanciesFromEmployeeJob
            && String(itemsList || '').trim().toLowerCase() === 'vacancies';
          const deriveEmpList = String(this.props.deriveVacanciesEmployeeJobList || '').trim() || 'Employee Job';
          const deriveJobLookup = String(this.props.deriveVacanciesEmployeeJobJobLookupField || '').trim() || 'JobID';
          const deriveAssigneeField = String(this.props.deriveVacanciesEmployeeJobAssigneeField || '').trim() || 'HiringManager';

          const currentPath2 = String(window.location.pathname || '').toLowerCase();
          const isEvaluationHome2 = currentPath2.indexOf('evaluationhome.aspx') >= 0;

          // EvaluationHome.aspx + Vacancies: enforce evaluator restriction by fetching only allowed Vacancy ids.
          // This must happen BEFORE the deriveVacanciesFromEmployeeJob branch.
          if (!derive && isEvaluationHome2 && String(itemsList || '').trim().toLowerCase() === 'vacancies' && evaluationHomeAllowedVacancyIds !== null) {
            if (evaluationHomeAllowedVacancyIds.length === 0) {
              allItems = [];
            } else {
              const out: any[] = [];
              const chunkSize = 40;
              for (let i = 0; i < evaluationHomeAllowedVacancyIds.length; i += chunkSize) {
                const chunk = evaluationHomeAllowedVacancyIds.slice(i, i + chunkSize);
                const idFilter = '(' + chunk.map(id => `Id eq ${id}`).join(' or ') + ')';

                const q = targetSP.web.lists
                  .getByTitle(itemsList)
                  .items.select(...selectFields)
                  .expand(...expandFields)
                  .filter(oDataFilters.length > 0 ? `(${oDataFilters.join(' and ')}) and ${idFilter}` : idFilter);

                const rows = await q.top(5000)();
                (rows || []).forEach((r: any) => out.push(normalizeRow(r)));
              }
              allItems = out;
            }
          }
          else if (derive) {
            const lookupListTitle = String(this.props.filterCurrentUserLookupList || '').trim();
            const lookupEmailField = String(this.props.filterCurrentUserLookupEmailField || '').trim();
            const lookupActiveField = String(this.props.filterCurrentUserLookupActiveField || '').trim();
            const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim();

            let lookupId: number | null = null;
            if (lookupListTitle && lookupEmailField && currentUserEmail) {
              let lookupRequest = targetSP.web.lists
                .getByTitle(lookupListTitle)
                .items
                .select('Id', lookupEmailField);

              if (lookupActiveField) {
                lookupRequest = lookupRequest.filter(`${lookupActiveField} eq 1`);
              }

              let lookupRows: any[] = [];
              try {
                lookupRows = await lookupRequest
                  .filter(`${lookupEmailField} eq '${currentUserEmail.replace(/'/g, "''")}'`)
                  .top(5)();
              } catch {
                lookupRows = await lookupRequest.top(2000)();
                lookupRows = (lookupRows || []).filter(r => String(r?.[lookupEmailField] || '').trim().toLowerCase() === currentUserEmail.toLowerCase());
              }

              const n = Number(lookupRows?.[0]?.Id);
              if (Number.isFinite(n) && n > 0) lookupId = n;

              console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: resolved lookup id for current user', {
                lookupListTitle,
                lookupEmailField,
                lookupActiveField: lookupActiveField || null,
                currentUserEmail,
                resolvedLookupId: lookupId,
                resolvedLookupRow: lookupRows?.[0] || null,
                lookupRowsCount: (lookupRows || []).length
              });
            }

            let assigneeType: 'Lookup' | 'LookupMulti' | 'User' | 'UserMulti' | 'Unknown' = 'Unknown';
            let assigneeFieldInfo: any = null;
            let effectiveAssigneeInternal: string = deriveAssigneeField;
            try {
              assigneeFieldInfo = await targetSP.web.lists
                .getByTitle(deriveEmpList)
                .fields.getByInternalNameOrTitle(deriveAssigneeField)
                .select('InternalName', 'TypeAsString', 'FieldTypeKind', 'LookupList', 'LookupField', 'AllowMultipleValues')();
              if (assigneeFieldInfo?.InternalName) effectiveAssigneeInternal = String(assigneeFieldInfo.InternalName);
              const t = String(assigneeFieldInfo?.TypeAsString || '');
              if (t === 'Lookup') assigneeType = 'Lookup';
              else if (t === 'LookupMulti') assigneeType = 'LookupMulti';
              else if (t === 'User') assigneeType = 'User';
              else if (t === 'UserMulti') assigneeType = 'UserMulti';
              else {
                const k = Number(assigneeFieldInfo?.FieldTypeKind);
                if (k === 20) assigneeType = 'User';
                if (k === 6) assigneeType = 'Lookup';
              }
            } catch {
              // ignore
            }

            // Resolve the actual internal name for the target lookup (JobID) as well
            let jobLookupFieldInfo: any = null;
            let effectiveJobLookupInternal: string = deriveJobLookup;
            try {
              jobLookupFieldInfo = await targetSP.web.lists
                .getByTitle(deriveEmpList)
                .fields.getByInternalNameOrTitle(deriveJobLookup)
                .select('InternalName', 'TypeAsString', 'FieldTypeKind', 'LookupList', 'LookupField', 'AllowMultipleValues')();
              if (jobLookupFieldInfo?.InternalName) effectiveJobLookupInternal = String(jobLookupFieldInfo.InternalName);
            } catch {
              // ignore
            }

            let currentSpUserId: number | null = null;
            if (assigneeType === 'User' || assigneeType === 'UserMulti') {
              try {
                const u: any = await targetSP.web.currentUser.select('Id')();
                const uid = Number(u?.Id);
                if (Number.isFinite(uid) && uid > 0) currentSpUserId = uid;
              } catch {
                // ignore
              }
            }

            console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: assignee field type detected', {
              deriveEmpList,
              deriveAssigneeField,
              effectiveAssigneeInternal,
              assigneeType,
              lookupList: (assigneeFieldInfo as any)?.LookupList || null,
              lookupField: (assigneeFieldInfo as any)?.LookupField || null,
              allowMultipleValues: (assigneeFieldInfo as any)?.AllowMultipleValues ?? null,
              lookupId,
              currentSpUserId
            });

            console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: target lookup field resolved', {
              deriveEmpList,
              deriveJobLookup,
              effectiveJobLookupInternal,
              lookupList: (jobLookupFieldInfo as any)?.LookupList || null,
              lookupField: (jobLookupFieldInfo as any)?.LookupField || null,
              allowMultipleValues: (jobLookupFieldInfo as any)?.AllowMultipleValues ?? null
            });

            // Determine which id we should use in the Employee Job filter
            const filterId = (assigneeType === 'User' || assigneeType === 'UserMulti')
              ? currentSpUserId
              : lookupId;

            // Expose to the tab-filter code so it can scope Employee Job queries to this user only
            _hmFilterId = filterId;
            derivedAssigneeIsMulti = assigneeType === 'LookupMulti' || assigneeType === 'UserMulti';
            _hmAssigneeInternal = effectiveAssigneeInternal;
            _hmEmpList = deriveEmpList;

            if (filterId === null) {
              console.warn('[DynamicCRUD] deriveVacanciesFromEmployeeJob: could not resolve filter id for assignments query', {
                assigneeType,
                lookupListTitle,
                lookupEmailField,
                lookupActiveField: lookupActiveField || null,
                currentUserEmail
              });
              allItems = [];
            } else {
              const isMultiAssignee = assigneeType === 'LookupMulti' || assigneeType === 'UserMulti';
              const filterEvaluatorMembershipLocally = isEvaluationHome2 && isMultiAssignee && deriveEmpList.toLowerCase() === 'evaluated job';
              // Optional: only consider active assignments when the list has an IsActive field.
              let assignmentsActiveFieldInternal: string | null = null;
              try {
                const fields = targetSP.web.lists.getByTitle(deriveEmpList).fields;
                if (filterEvaluatorMembershipLocally) {
                  const activeFields = await fields.select('InternalName')
                    .filter("InternalName eq 'IsActive' or InternalName eq 'isActive' or Title eq 'IsActive'").top(2)();
                  assignmentsActiveFieldInternal = activeFields.find(f => /^isactive$/i.test(f.InternalName))?.InternalName
                    || activeFields[0]?.InternalName || null;
                } else {
                  const activeField = await fields.getByInternalNameOrTitle('IsActive').select('InternalName')();
                  assignmentsActiveFieldInternal = activeField.InternalName;
                }
              } catch {
                try {
                  const activeField = await targetSP.web.lists.getByTitle(deriveEmpList).fields
                    .getByInternalNameOrTitle('isActive').select('InternalName')();
                  assignmentsActiveFieldInternal = activeField.InternalName;
                } catch {
                  assignmentsActiveFieldInternal = null;
                }
              }
              // Multi-lookup filters are most reliably applied on the projected <Field>Id collection.
              // For LookupMulti/UserMulti: <Field>Id/any(x: x eq <id>)
              const assigneeFilter = isMultiAssignee
                ? `${effectiveAssigneeInternal}Id/any(x: x eq ${filterId})`
                : `${effectiveAssigneeInternal}Id eq ${filterId}`;

              // Alternative filter syntax (single-value lookup sometimes works via <Field>/Id)
              const altAssigneeFilter = `${effectiveAssigneeInternal}/Id eq ${filterId}`;

              const combinedAssignmentsFilter = assignmentsActiveFieldInternal
                ? `(${assigneeFilter}) and ((${assignmentsActiveFieldInternal} eq 1) or (${assignmentsActiveFieldInternal} eq true))`
                : assigneeFilter;

              // Always select the <AssigneeField>Id, but also expand the lookup so we can read <Field>/Id as fallback
              const assigneeIdField = `${effectiveAssigneeInternal}Id`;
              const targetIdField = `${effectiveJobLookupInternal}Id`;

              let empRows: any[] = [];
              // Dev rejects this OData filter for Evaluated Job's multi-value evaluator lookup.
              if (!filterEvaluatorMembershipLocally) {
                try {
                  empRows = await targetSP.web.lists
                    .getByTitle(deriveEmpList)
                    .items
                    .select('Id', targetIdField, assigneeIdField, `${effectiveAssigneeInternal}/Id`)
                    .expand(effectiveAssigneeInternal)
                    .filter(combinedAssignmentsFilter)
                    .top(5000)();
                } catch (e: any) {
                  console.warn('[DynamicCRUD] deriveVacanciesFromEmployeeJob: server-side assignments filter failed; will fallback to client-side filtering', {
                    assigneeFilter: combinedAssignmentsFilter,
                    message: String(e?.message || e)
                  });
                  empRows = [];
                }
              }

              // If the primary filter yields 0, try an alternative filter based on <Lookup>/Id
              if (!isMultiAssignee && (!empRows || empRows.length === 0)) {
                const combinedAltAssignmentsFilter = assignmentsActiveFieldInternal
                  ? `(${altAssigneeFilter}) and ((${assignmentsActiveFieldInternal} eq 1) or (${assignmentsActiveFieldInternal} eq true))`
                  : altAssigneeFilter;
                try {
                  const retryRows = await targetSP.web.lists
                    .getByTitle(deriveEmpList)
                    .items
                    .select('Id', targetIdField, assigneeIdField, `${effectiveAssigneeInternal}/Id`)
                    .expand(effectiveAssigneeInternal)
                    .filter(combinedAltAssignmentsFilter)
                    .top(5000)();

                  if (retryRows && retryRows.length > 0) {
                    console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: server-side assignments filter alt syntax returned rows', {
                      assigneeFilter: combinedAltAssignmentsFilter,
                      count: retryRows.length
                    });
                    empRows = retryRows;
                  }
                } catch {
                  // ignore, client-side fallback will run below
                }
              }

              // Fallback: if server-side filter yields 0, fetch and filter in JS
              if (!empRows || empRows.length === 0) {
                try {
                  const allEmpRows = await targetSP.web.lists
                    .getByTitle(deriveEmpList)
                    .items
                    .select('Id', targetIdField, assigneeIdField, `${effectiveAssigneeInternal}/Id`, ...(assignmentsActiveFieldInternal ? [assignmentsActiveFieldInternal] : []))
                    .expand(effectiveAssigneeInternal)
                    .top(5000)();

                  const matches: any[] = [];
                  const distinctAssigneeIds: any[] = [];
                  const sample: any[] = [];
                  let activeCount = 0;
                  let inactiveCount = 0;
                  (allEmpRows || []).forEach((r: any) => {
                    const activeVal = assignmentsActiveFieldInternal ? r?.[assignmentsActiveFieldInternal] : undefined;
                    const isActive = assignmentsActiveFieldInternal
                      ? (activeVal === true || activeVal === 1 || String(activeVal).toLowerCase() === 'true')
                      : true;

                    if (assignmentsActiveFieldInternal) {
                      if (isActive) activeCount += 1;
                      else inactiveCount += 1;
                    }

                    const v = r?.[assigneeIdField];
                    const lookupObj = r?.[effectiveAssigneeInternal];
                    const lookupObjId = (lookupObj && typeof lookupObj?.Id === 'number') ? lookupObj.Id : null;
                    const assigneeVal = (typeof v === 'number') ? v : lookupObjId;

                    if (sample.length < 3) {
                      sample.push({
                        Id: r?.Id,
                        assigneeIdField,
                        assigneeIdValue: v,
                        assigneeLookupIdValue: lookupObjId,
                        targetIdField,
                        targetIdValue: r?.[targetIdField],
                        activeField: assignmentsActiveFieldInternal,
                        activeValue: activeVal
                      });
                    }

                    if (assignmentsActiveFieldInternal && !isActive) return;

                    if (typeof assigneeVal === 'number') {
                      distinctAssigneeIds.push(assigneeVal);
                      if (assigneeVal === filterId) matches.push(r);
                      return;
                    }
                    const lookupIds = Array.isArray(v) ? v : v?.results;
                    const expandedAssignees = Array.isArray(lookupObj) ? lookupObj : lookupObj?.results;
                    const assigneeIds = Array.isArray(lookupIds)
                      ? lookupIds.map(Number)
                      : (expandedAssignees || []).map((entry: any) => Number(entry?.Id));
                    distinctAssigneeIds.push(...assigneeIds);
                    if (assigneeIds.includes(filterId)) matches.push(r);
                  });

                  console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: client-side assignments filter fallback used', {
                    total: (allEmpRows || []).length,
                    matched: matches.length,
                    assignmentsActiveField: assignmentsActiveFieldInternal,
                    activeCount: assignmentsActiveFieldInternal ? activeCount : null,
                    inactiveCount: assignmentsActiveFieldInternal ? inactiveCount : null,
                    distinctAssigneeIds: Array.from(new Set(distinctAssigneeIds
                      .map((x: any) => Number(x))
                      .filter((x: any) => Number.isFinite(x) && x > 0))),
                    sample
                  });

                  // If the configured assignee field has no values at all, try to detect if another lookup-to-HiringManagers field exists.
                  try {
                    const seemsEmpty = (distinctAssigneeIds || []).length === 0
                      && (sample || []).length > 0
                      && (sample || []).every((s: any) => (s?.assigneeIdValue === null || s?.assigneeIdValue === undefined) && (s?.assigneeLookupIdValue === null || s?.assigneeLookupIdValue === undefined));

                    const hiringManagersLookupListId = String((assigneeFieldInfo as any)?.LookupList || '').trim();
                    if (seemsEmpty && hiringManagersLookupListId) {
                      const list = targetSP.web.lists.getByTitle(deriveEmpList);
                      const fields: any[] = await list.fields
                        .filter(`Hidden eq false and ReadOnlyField eq false and LookupList eq '${hiringManagersLookupListId}'`)
                        .select('InternalName', 'Title', 'TypeAsString', 'AllowMultipleValues', 'LookupList', 'LookupField')
                        .top(200)();

                      const lookupFields = (fields || []).filter((f: any) => {
                        const t = String(f?.TypeAsString || '');
                        return t === 'Lookup' || t === 'LookupMulti' || t === 'User' || t === 'UserMulti';
                      });

                      const detectionResults: any[] = [];
                      const sampleSize = 50;

                      for (const f of lookupFields) {
                        const internal = String(f?.InternalName || '').trim();
                        if (!internal) continue;

                        try {
                          const idField = `${internal}Id`;
                          const rows: any[] = await list.items
                            .select('Id', idField, `${internal}/Id`)
                            .expand(internal)
                            .top(sampleSize)();

                          let nonNull = 0;
                          let matchesUser = 0;
                          (rows || []).forEach((r: any) => {
                            const v = r?.[idField];
                            const o = r?.[internal];
                            const oid = (o && typeof o?.Id === 'number') ? o.Id : null;
                            const val = (typeof v === 'number') ? v : oid;

                            if (typeof val === 'number' && val > 0) {
                              nonNull += 1;
                              if (val === filterId) matchesUser += 1;
                            } else if (Array.isArray(val)) {
                              // Handle multi-lookup
                              if (val.length > 0) nonNull += 1;
                              if (val.some((x: any) => x === filterId || x?.Id === filterId)) matchesUser += 1;
                            }
                          });

                          detectionResults.push({
                            internalName: internal,
                            title: String(f?.Title || ''),
                            typeAsString: String(f?.TypeAsString || ''),
                            allowMultipleValues: f?.AllowMultipleValues ?? null,
                            lookupField: String(f?.LookupField || ''),
                            nonNullCountInFirstN: nonNull,
                            matchesUserInFirstN: matchesUser,
                            checked: Math.min(sampleSize, (rows || []).length)
                          });
                        } catch {
                          // ignore individual field
                        }
                      }

                      const sorted = detectionResults.sort((a, b) => {
                        // Sort by matchesUser desc, then nonNull desc
                        if (b.matchesUserInFirstN !== a.matchesUserInFirstN) return b.matchesUserInFirstN - a.matchesUserInFirstN;
                        return (b?.nonNullCountInFirstN || 0) - (a?.nonNullCountInFirstN || 0);
                      });

                      console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: assignee lookup field appears empty; candidate lookup fields targeting Hiring Managers', {
                        deriveEmpList,
                        configuredAssigneeField: deriveAssigneeField,
                        effectiveAssigneeInternal,
                        hiringManagersLookupListId,
                        currentUserFilterId: filterId,
                        candidates: sorted
                      });

                      if (sorted.length > 0 && sorted[0].matchesUserInFirstN > 0) {
                        console.warn(`[DynamicCRUD] CONFIGURATION HINT: You are using field '${deriveAssigneeField}' which has 0 matches for you, but field '${sorted[0].internalName}' has ${sorted[0].matchesUserInFirstN} matches. You should probably change 'Derive Vacancies Assignee Field' to '${sorted[0].internalName}'.`);
                      }
                    }
                  } catch {
                    // ignore
                  }

                  empRows = matches;
                } catch (e: any) {
                  console.warn('[DynamicCRUD] deriveVacanciesFromEmployeeJob: client-side assignments filter fallback failed', {
                    message: String(e?.message || e)
                  });
                }
              }

              console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: assignments rows found', {
                deriveEmpList,
                deriveAssigneeField,
                assigneeType,
                filterId,
                count: (empRows || []).length
              });

              const collectedAllowedIds: any[] = [];
              (empRows || []).forEach((r: any) => {
                const rawId = r?.[`${deriveJobLookup}Id`];
                if (typeof rawId === 'number') {
                  collectedAllowedIds.push(rawId);
                  return;
                }
                if (Array.isArray(rawId)) {
                  rawId.forEach((x: any) => collectedAllowedIds.push(x));
                  return;
                }
              });

              const allowedIds = Array.from(new Set(collectedAllowedIds
                .map((n: any) => Number(n))
                .filter((n: any) => Number.isFinite(n) && n > 0)));

              console.log('[DynamicCRUD] deriveVacanciesFromEmployeeJob: allowed vacancy ids', {
                deriveEmpList,
                deriveJobLookup,
                deriveAssigneeField,
                count: allowedIds.length
              });

              if (allowedIds.length === 0) {
                allItems = [];
              } else {
                const out: any[] = [];
                const chunkSize = 40;
                for (let i = 0; i < allowedIds.length; i += chunkSize) {
                  const chunk = allowedIds.slice(i, i + chunkSize);
                  const idFilter = '(' + chunk.map(id => `Id eq ${id}`).join(' or ') + ')';
                  const q = targetSP.web.lists
                    .getByTitle(itemsList)
                    .items.select(...selectFields)
                    .expand(...expandFields)
                    .filter(oDataFilters.length > 0 ? `(${oDataFilters.join(' and ')}) and ${idFilter}` : idFilter);

                  const rows = await q.top(5000)();
                  (rows || []).forEach((r: any) => out.push(normalizeRow(r)));
                }
                allItems = out;
              }
            }
          } else {
            const rawRows = await request();
            allItems = (rawRows || []).map((row: any) => normalizeRow(row));
          }

          if (String(itemsList).toLowerCase() === 'vacancies') {
            const now = new Date();
            const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
            allItems = allItems.map((it: any) => {
              const raw = (it as any).ClosingDate;
              const d = raw ? new Date(String(raw)) : null;
              const closed = !!(d && !Number.isNaN(d.getTime()) && d < today);
              return { ...it, __IsClosed: closed };
            });
          }

          // --- JOBAPPLICANTS.ASPX: CLIENT-SIDE ACTIVE/DRAFT GUARD ---
          // Always run this after items are loaded, in case the server-side filter was skipped or
          // a retry path bypassed the filter (e.g. 400 retry with alternate field names).
          if (jobApplicantsActiveFilterApplied) {
            const beforeCount = allItems.length;
            const activeField = jobApplicantsActiveFieldInternal || 'IsActive';
            allItems = allItems.filter((it: any) => {
              const statusRaw = String(it?.Status ?? it?.status ?? '').trim().toLowerCase();
              if (statusRaw === 'draft') return false;
              const activeRaw = it?.[activeField] ?? it?.IsActive ?? it?.isActive;
              if (activeRaw === undefined || activeRaw === null || String(activeRaw).trim() === '') return true;
              if (typeof activeRaw === 'boolean') return activeRaw;
              const norm = String(activeRaw).trim().toLowerCase();
              if (norm === 'true' || norm === '1' || norm === 'yes') return true;
              if (norm === 'false' || norm === '0' || norm === 'no') return false;
              const n = Number(activeRaw);
              if (Number.isFinite(n)) return n === 1;
              return !!activeRaw;
            });
            console.log('[DynamicCRUD] JobApplicants.aspx: client-side active/draft guard applied', {
              itemsList, activeField,
              before: beforeCount, after: allItems.length, excluded: beforeCount - allItems.length
            });
          }
        } catch (err: any) {
          // If JobApplicants filter field name is wrong, SharePoint throws 400. Retry with common alternatives.
          const msg = String(err?.message || err || '');

          // If a column in select/expand does not exist in this environment, retry without that column.
          // Example: "Column 'Resume' does not exist..."
          const missingColMatch = msg.match(/Column\s+'([^']+)'\s+does\s+not\s+exist/i);
          if (missingColMatch && missingColMatch[1]) {
            const missingCol = String(missingColMatch[1]).trim();
            try {
              const safeSelect = selectFields
                .filter((f: string) => {
                  if (!f) return false;
                  if (f === '*') return true;
                  if (f === missingCol) return false;
                  if (f.startsWith(`${missingCol}/`)) return false;
                  return true;
                });
              const safeExpand = expandFields.filter((f: string) => f && f !== missingCol);

              let retryRequest = targetSP.web.lists
                .getByTitle(itemsList)
                .items.select(...safeSelect)
                .expand(...safeExpand);

              if (oDataFilters.length > 0) {
                retryRequest = retryRequest.filter(oDataFilters.join(' and '));
              }

              const rawRows = await retryRequest();
              allItems = rawRows.map((row: any) => {
                const normalized = this.normalizeItemFields(row, itemsList);
                const resumeId = row?.Resume?.Id ?? row?.ResumeId;
                const otherAtt = row?.OtherAttachments;
                const otherAttIds = Array.isArray(otherAtt) ? otherAtt.map((x: any) => x?.Id).filter((x: any) => typeof x === 'number') : [];
                const jobLookupId = row?.JobID?.Id ?? row?.JobIDId ?? row?.JobId?.Id ?? row?.JobIdId;
                if (typeof resumeId === 'number') normalized.__ResumeLookupId = resumeId;
                if (otherAttIds.length > 0) normalized.__OtherAttachmentsLookupIds = otherAttIds;
                if (typeof jobLookupId === 'number') normalized.__JobLookupId = jobLookupId;
                return normalized;
              });

              // Some tenants are sensitive to "$select=*" when schema is inconsistent.
              // If the retry still fails upstream in other paths, we also have a no-* retry below.
            } catch {
              // Try again without '*' in $select
              try {
                const safeSelectNoStar = selectFields
                  .filter((f: string) => f && f !== '*' && f !== missingCol && !f.startsWith(`${missingCol}/`));
                const safeExpandNoStar = expandFields.filter((f: string) => f && f !== missingCol);

                let retryRequest2 = targetSP.web.lists
                  .getByTitle(itemsList)
                  .items.select(...safeSelectNoStar)
                  .expand(...safeExpandNoStar);

                if (oDataFilters.length > 0) {
                  retryRequest2 = retryRequest2.filter(oDataFilters.join(' and '));
                }

                const rawRows2 = await retryRequest2();
                allItems = rawRows2.map((row: any) => {
                  const normalized = this.normalizeItemFields(row, itemsList);
                  const resumeId = row?.Resume?.Id ?? row?.ResumeId;
                  const otherAtt = row?.OtherAttachments;
                  const otherAttIds = Array.isArray(otherAtt) ? otherAtt.map((x: any) => x?.Id).filter((x: any) => typeof x === 'number') : [];
                  const jobLookupId = row?.JobID?.Id ?? row?.JobIDId ?? row?.JobId?.Id ?? row?.JobIdId;
                  if (typeof resumeId === 'number') normalized.__ResumeLookupId = resumeId;
                  if (otherAttIds.length > 0) normalized.__OtherAttachmentsLookupIds = otherAttIds;
                  if (typeof jobLookupId === 'number') normalized.__JobLookupId = jobLookupId;
                  return normalized;
                });
              } catch {
                // continue to other retry paths
              }
            }

            if (allItems.length > 0) {
              console.warn('[DynamicCRUD] Retried items load after removing missing column from expand/select', { missingCol });
            }
          }

          if (allItems.length > 0) {
            // success via missing-column retry
          } else {
            const canRetryJobFilter = jobApplicantsJobId !== null && !!jobApplicantsFilterFieldTried;
            const is400 = Number(err?.status) === 400 || Number(err?.code) === 400 || /\[400\]/.test(msg);
            const looksLikeInvalidField =
              /field\s+'[^']+'\s+is\s+not\s+valid/i.test(msg) ||
              /The\s+query\s+to\s+field\s+'[^']+'\s+is\s+not\s+valid/i.test(msg) ||
              /does\s+not\s+exist/i.test(msg);

            const normalizeRowForRetry = (row: any): any => {
              try {
                const normalized = this.normalizeItemFields(row, itemsList);
                const resumeId = row?.Resume?.Id ?? row?.ResumeId;
                const otherAtt = row?.OtherAttachments;
                const otherAttIds = Array.isArray(otherAtt) ? otherAtt.map((x: any) => x?.Id).filter((x: any) => typeof x === 'number') : [];
                const jobLookupId = row?.JobID?.Id ?? row?.JobIDId ?? row?.JobId?.Id ?? row?.JobIdId;
                if (typeof resumeId === 'number') normalized.__ResumeLookupId = resumeId;
                if (otherAttIds.length > 0) normalized.__OtherAttachmentsLookupIds = otherAttIds;
                if (typeof jobLookupId === 'number') normalized.__JobLookupId = jobLookupId;
                return normalized;
              } catch {
                return this.normalizeItemFields(row, itemsList);
              }
            };

            // Retry JobID filter variants on any 400 when we have JobID in the URL.
            if (canRetryJobFilter && (looksLikeInvalidField || is400)) {
              const candidateFields = ['JobIDId', 'JobIdId', 'JobID', 'JobId'];
              const remaining = candidateFields.filter(f => f !== jobApplicantsFilterFieldTried);

              let loaded = false;
              for (const fieldName of remaining) {
                try {
                  // Rebuild request with same select/expand, but replace JobApplicants filter field
                  let retryRequest = targetSP.web.lists
                    .getByTitle(itemsList)
                    .items.select(...selectFields)
                    .expand(...expandFields);

                  const jobFilterPrefix = jobApplicantsFilterFieldTried ? `${jobApplicantsFilterFieldTried} eq ` : '';
                  const retryFilters = oDataFilters
                    .filter(f => !(jobFilterPrefix && String(f).startsWith(jobFilterPrefix)))
                    .concat([
                      (fieldName === 'JobID' || fieldName === 'JobId')
                        ? `${fieldName} eq '${String(jobApplicantsJobId)}'`
                        : `${fieldName} eq ${jobApplicantsJobId}`
                    ]);

                  if (retryFilters.length > 0) {
                    retryRequest = retryRequest.filter(retryFilters.join(' and '));
                  }

                  allItems = (await retryRequest()).map((row: any) => normalizeRowForRetry(row));
                  loaded = true;
                  console.warn('[DynamicCRUD] JobApplicants filter retry succeeded', {
                    tried: fieldName,
                    count: allItems.length
                  });
                  break;
                } catch {
                  // try next candidate
                }
              }

              if (!loaded) {
                console.warn('[DynamicCRUD] JobApplicants filter retry failed for all candidate fields', {
                  tried: remaining,
                  original: jobApplicantsFilterFieldTried,
                  jobId: jobApplicantsJobId
                });
              }
            }
          }
        }

        /*
        // Filter out items whose related Vacancy closing date has passed
        try {
          const jobIds = Array.from(new Set(
            (allItems || [])
              .map((it: any) => it?.__JobLookupId)
              .filter((n: any) => typeof n === 'number' && Number.isFinite(n)) as number[]
          ));

          if (jobIds.length > 0) {
            const vacanciesList = targetSP.web.lists.getByTitle('Vacancies');
            const closingByJobId = new Map<number, Date>();
            const chunkSize = 20;

            for (let i = 0; i < jobIds.length; i += chunkSize) {
              const chunk = jobIds.slice(i, i + chunkSize);
              const filter = chunk.map(id => `Id eq ${id}`).join(' or ');
              try {
                const rows = await vacanciesList.items.select('Id', 'ClosingDate').filter(filter)();
                (rows || []).forEach((r: any) => {
                  const id = Number(r?.Id);
                  const raw = r?.ClosingDate;
                  if (!Number.isFinite(id) || !raw) return;
                  const d = new Date(String(raw));
                  if (!isNaN(d.getTime())) {
                    closingByJobId.set(id, d);
                  }
                });
              } catch {
                // ignore
              }
            }

            const now = new Date();
            allItems = (allItems || []).filter((it: any) => {
              const jid = it?.__JobLookupId;
              if (typeof jid !== 'number' || !Number.isFinite(jid)) return true;
              const closing = closingByJobId.get(jid);
              if (!closing) return true;
              return closing.getTime() >= now.getTime();
            });
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] Vacancy ClosingDate filtering failed:', e?.message || e);
        }
        */

        // Resolve Resume / OtherAttachments lookup values to downloadable links when applicable
        try {
          const needsResume = allItems.some((it: any) => typeof it?.__ResumeLookupId === 'number');
          const needsOther = allItems.some((it: any) => Array.isArray(it?.__OtherAttachmentsLookupIds) && it.__OtherAttachmentsLookupIds.length > 0);
          if (needsResume || needsOther) {
            const list = targetSP.web.lists.getByTitle(itemsList);

            let baseUrl = '';
            try {
              const web = await targetSP.web.select('Url')();
              const webUrl = String((web as any)?.Url || '').trim();
              if (webUrl) {
                const u = new URL(webUrl);
                baseUrl = u.origin;
              }
            } catch {
              // ignore
            }

            const resolveLookupFiles = async (
              fieldInternalName: 'Resume' | 'OtherAttachments',
              ids: number[]
            ): Promise<Map<number, { name: string; url: string; size: number; sizeFormatted: string }>> => {
              const out = new Map<number, { name: string; url: string; size: number; sizeFormatted: string }>();
              if (!ids || ids.length === 0) return out;

              let fieldInfo: any = null;
              try {
                fieldInfo = await list.fields.getByInternalNameOrTitle(fieldInternalName)
                  .select('LookupList', 'InternalName', 'TypeAsString')();
              } catch {
                return out;
              }

              const lookupListId = String(fieldInfo?.LookupList || '').trim();
              if (!lookupListId || lookupListId === 'Self') return out;

              const lookupList = targetSP.web.lists.getById(lookupListId);
              const uniqueIds = Array.from(new Set(ids)).filter(n => Number.isFinite(n));
              const chunkSize = 20;

              for (let i = 0; i < uniqueIds.length; i += chunkSize) {
                const chunk = uniqueIds.slice(i, i + chunkSize);
                const filter = chunk.map(id => `Id eq ${id}`).join(' or ');
                try {
                  const items = await lookupList.items
                    .select('Id', 'Title', 'FileRef', 'FileLeafRef', 'File/Name', 'File/ServerRelativeUrl', 'File/Length')
                    .expand('File')
                    .filter(filter)();

                  (items || []).forEach((r: any) => {
                    const id = Number(r?.Id);
                    if (!Number.isFinite(id)) return;
                    const title = String(r?.Title || '').trim();

                    const fileName = String(r?.File?.Name || '').trim();
                    const fileRel = String(r?.File?.ServerRelativeUrl || '').trim();
                    const lengthRaw = r?.File?.Length;
                    const length = typeof lengthRaw === 'number' ? lengthRaw : Number(lengthRaw || 0);

                    const fileRefFallback = String(r?.FileRef || '').trim();
                    const fileLeafFallback = String(r?.FileLeafRef || '').trim();

                    const name = fileName || fileLeafFallback || title || `Item ${id}`;
                    let url = fileRel || fileRefFallback || '';
                    if (url && baseUrl && url.startsWith('/')) {
                      url = `${baseUrl}${url}`;
                    }

                    if (url) {
                      out.set(id, {
                        name,
                        url: this.toDownloadUrl(url),
                        size: Number.isFinite(length) ? length : 0,
                        sizeFormatted: this.formatFileSize(Number.isFinite(length) ? length : 0)
                      });
                    } else {
                      console.warn('[DynamicCRUD] Could not resolve file URL for lookup item', { fieldInternalName, id });
                    }
                  });
                } catch {
                  // ignore
                }
              }

              return out;
            };

            const resumeIds: number[] = [];
            const otherIds: number[] = [];
            allItems.forEach((it: any) => {
              if (typeof it?.__ResumeLookupId === 'number') {
                resumeIds.push(it.__ResumeLookupId);
              }
              if (Array.isArray(it?.__OtherAttachmentsLookupIds)) {
                it.__OtherAttachmentsLookupIds.forEach((n: any) => {
                  if (typeof n === 'number') otherIds.push(n);
                });
              }
            });

            const [resumeMap, otherMap] = await Promise.all([
              needsResume ? resolveLookupFiles('Resume', resumeIds) : Promise.resolve(new Map()),
              needsOther ? resolveLookupFiles('OtherAttachments', otherIds) : Promise.resolve(new Map()),
            ]);

            allItems = allItems.map((it: any) => {
              const next = { ...it };
              if (typeof next.__ResumeLookupId === 'number') {
                const rec = (resumeMap as Map<number, any>).get(next.__ResumeLookupId);
                // Provide both object + flat fields for templates
                next.Resume = rec || null;
                next.ResumeName = rec?.name || '';
                next.ResumeUrl = rec?.url || '';
                next.ResumeSize = rec?.size || 0;
                next.ResumeSizeFormatted = rec?.sizeFormatted || '';
              }
              if (Array.isArray(next.__OtherAttachmentsLookupIds)) {
                next.OtherAttachments = next.__OtherAttachmentsLookupIds
                  .map((id: number) => (otherMap as Map<number, any>).get(id))
                  .filter(Boolean);
              }

              // Always expose arrays so templates can just {{#each ...}} without {{#if}}
              next.ResumeAttachments = (next.Resume && next.ResumeUrl) ? [next.Resume] : [];
              next.OtherAttachments = Array.isArray(next.OtherAttachments) ? next.OtherAttachments : [];

              // Unify Resume + OtherAttachments into Attachments (Job Logs style)
              // Always provide an array so templates can just {{#each Attachments}}.
              const unified: any[] = [];
              if (next.Resume && next.ResumeUrl) {
                unified.push(next.Resume);
              }
              if (Array.isArray(next.OtherAttachments) && next.OtherAttachments.length > 0) {
                unified.push(...next.OtherAttachments);
              }
              next.Attachments = unified;
              next.AttachmentsCount = unified.length;

              delete next.__ResumeLookupId;
              delete next.__OtherAttachmentsLookupIds;
              return next;
            });

            try {
              const sample = allItems.find((x: any) => x?.ResumeUrl || (Array.isArray(x?.OtherAttachments) && x.OtherAttachments.length > 0)) || allItems[0];
              if (sample) {
                console.log('[DynamicCRUD] Sample resolved files', {
                  itemId: sample?.Id,
                  ResumeUrl: sample?.ResumeUrl,
                  ResumeName: sample?.ResumeName,
                  OtherAttachmentsCount: Array.isArray(sample?.OtherAttachments) ? sample.OtherAttachments.length : 0,
                  FirstOtherUrl: Array.isArray(sample?.OtherAttachments) && sample.OtherAttachments[0] ? sample.OtherAttachments[0].url : null,
                });
              }
            } catch {
              // ignore
            }
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] File lookup resolution failed:', e?.message || e);
        }

        // ✅ NORMALIZE ATTACHMENTS: Convert lookup array to Attachments format
        if (this.props.caseAttachmentsLookupField && this.props.documentLibraryName) {
          console.log('[DynamicCRUD] Normalizing attachments from lookup field', {
            lookupFieldName: this.props.caseAttachmentsLookupField,
            documentLibraryName: this.props.documentLibraryName,
            itemsCount: allItems.length
          });

          const attachmentsFieldName = this.props.caseAttachmentsLookupField;
          const web = await targetSP.web.select('Url')();
          const webUrl = web.Url;
          const webUrlObj = new URL(webUrl);
          const baseUrl = webUrlObj.origin;

          // Collect all attachment IDs to fetch file details in batch
          const allAttachmentIds: number[] = [];
          allItems.forEach((item: any, itemIndex: number) => {
            // Try multiple possible field name variations
            const possibleFieldNames = [
              attachmentsFieldName,
              `${attachmentsFieldName}Id`,
              attachmentsFieldName.replace(/\s/g, ''),
              attachmentsFieldName.replace(/\s/g, '_')
            ];

            let foundAttachments = null;
            for (const fieldName of possibleFieldNames) {
              if (item[fieldName]) {
                foundAttachments = item[fieldName];
              
                break;
              }
            }

            if (foundAttachments) {
              const attachments = Array.isArray(foundAttachments)
                ? foundAttachments
                : [foundAttachments];

            

              attachments.forEach((att: any) => {
                if (att && att.Id) {
                  allAttachmentIds.push(att.Id);
                
                } else {
                  console.warn(`[DynamicCRUD] Attachment object missing Id:`, att);
                }
              });
            } else {
            
            }
          });

          console.log('[DynamicCRUD] Collected attachment IDs:', {
            totalItems: allItems.length,
            totalAttachmentIds: allAttachmentIds.length,
            uniqueIds: Array.from(new Set(allAttachmentIds)).length
          });

          // Fetch file details for all attachments from document library
          const attachmentFileMap = new Map<number, { Name: string; ServerRelativeUrl: string; Length: number }>();
          if (allAttachmentIds.length > 0) {
            try {
            

              // SharePoint doesn't support "Id in (...)" - fetch in batches or use OR conditions
              // For better performance, fetch all items and filter (if not too many)
              // Or use OR conditions for smaller sets
              const uniqueIds = Array.from(new Set(allAttachmentIds));
              const batchSize = 50; // SharePoint has limits on filter length

              for (let i = 0; i < uniqueIds.length; i += batchSize) {
                const batch = uniqueIds.slice(i, i + batchSize);
                // Build OR filter: (Id eq 1) or (Id eq 2) or ...
                const filterConditions = batch.map(id => `Id eq ${id}`).join(' or ');

                try {
                  const attachmentItems = await targetSP.web.lists
                    .getByTitle(this.props.documentLibraryName)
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
                  console.warn('[DynamicCRUD] Error fetching batch of attachments:', batchError);
                  // Continue with next batch
                }
              }


            } catch (fileFetchError: any) {
              console.error('[DynamicCRUD] Error fetching file details:', fileFetchError);
            }
          }

          // Map attachments with file details
          allItems = allItems.map((item, index) => {
            if (item[attachmentsFieldName]) {
              const attachments = Array.isArray(item[attachmentsFieldName])
                ? item[attachmentsFieldName]
                : [item[attachmentsFieldName]];

              console.log(`[DynamicCRUD] Processing attachments for item ${index + 1} (ID: ${item.Id})`, {
                itemId: item.Id,
                rawAttachmentsCount: attachments.length
              });

              item.Attachments = attachments
                .filter((att: any) => att.Id) // Only items with valid ID
                .map((att: any) => {
                  const fileInfo = attachmentFileMap.get(att.Id);
                  return {
                    id: att.Id,
                    name: fileInfo?.Name || att.Title || 'Unknown',
                    url: fileInfo?.ServerRelativeUrl ? this.toDownloadUrl(`${baseUrl}${fileInfo.ServerRelativeUrl}`) : '',
                    size: fileInfo?.Length || 0,
                    sizeFormatted: this.formatFileSize(fileInfo?.Length || 0)
                  };
                });
              item.AttachmentsCount = item.Attachments.length;

              if (item.AttachmentsCount > 0) {
                console.log(`[DynamicCRUD] Item ${item.Id} has ${item.AttachmentsCount} attachment(s)`, {
                  itemId: item.Id,
                  attachmentNames: item.Attachments.map((a: any) => a.name)
                });
              }
            } else {
              item.Attachments = [];
              item.AttachmentsCount = 0;
            }
            return item;
          });

          const itemsWithAttachments = allItems.filter((item: any) => item.AttachmentsCount > 0).length;
          console.log('[DynamicCRUD] Attachments normalization completed', {
            totalItems: allItems.length,
            itemsWithAttachments: itemsWithAttachments,
            totalAttachments: allItems.reduce((sum: number, item: any) => sum + item.AttachmentsCount, 0)
          });
        }
        if (useAssignedVacancyCache && loadVersion === this.itemsLoadVersion) {
          vacancyData = {
            rows: allItems.map(row => ({ ...row })),
            assigneeId: _hmFilterId,
            assigneeField: _hmAssigneeInternal,
            assigneeIsMulti: derivedAssigneeIsMulti,
            assignmentsList: _hmEmpList,
            expiresAt: Date.now() + 30000,
            tabs: new Map()
          };
          this.assignedVacancyTabData = vacancyData;
        }
      }
      if (loadVersion !== this.itemsLoadVersion) return;

      // Apply tab filter
      if (tabId !== null && tabId !== undefined && tabId !== ALL_TAB_ID) {
        if (this.tabsFromCustomConfig && this.customTabsConfig.length > 0) {
          // Filter by custom tab configuration
          const selectedTab = this.state.tabs.find(tab => tab.Id === tabId);
          if (selectedTab && (selectedTab as any).__customTabConfig) {
            const tabConfig = (selectedTab as any).__customTabConfig;
            const escapeOData = (s: any): string => String(s ?? '').replace(/'/g, "''");
            const toODataLiteral = (v: any): string => {
              if (v === true) return '1';
              if (v === false) return '0';
              if (typeof v === 'number' && Number.isFinite(v)) return String(v);
              if (typeof v === 'string') {
                const s = v.trim();
                if (s.toLowerCase() === 'true') return '1';
                if (s.toLowerCase() === 'false') return '0';
                const n = Number(s);
                if (s !== '' && Number.isFinite(n)) return String(n);
                return `'${escapeOData(s)}'`;
              }
              if (v === null || v === undefined) return "''";
              return `'${escapeOData(String(v))}'`;
            };

            // --- Related-list tab filtering ---
            const relatedList = String(tabConfig.relatedList || '').trim();
            const relatedJoinFieldInRelated = String(tabConfig.relatedJoinField || '').trim();
            const relatedFilterField = String(tabConfig.relatedFilterField || '').trim();
            const relatedFilterOperator = String(tabConfig.relatedFilterOperator || tabConfig.filterOperator || 'eq').trim();
            const relatedFilterValue = tabConfig.relatedFilterValue;

            if (relatedList && relatedJoinFieldInRelated && relatedFilterField && relatedFilterValue !== undefined && relatedFilterValue !== null) {
              try {
                console.log('[DynamicCRUD] Custom tab: applying related-list filter', {
                  tabId,
                  relatedList,
                  relatedJoinFieldInRelated,
                  relatedFilterField,
                  relatedFilterOperator,
                  relatedFilterValue
                });

                let relatedRows: any[] = [];
                const op = relatedFilterOperator.toLowerCase();

                // Helper: if the related list is the same derive-mode Employee Job list and we
                // resolved the current user's HM filter id, scope rows to only that user's
                // assignments (client-side, handles both single and multi-value lookup fields).
                const isScopedEmpList = _hmFilterId !== null
                  && String(relatedList || '').toLowerCase() === String(_hmEmpList || '').toLowerCase();
                const hmIdField = `${_hmAssigneeInternal}Id`;
                const scopeRowsToCurrentUser = (rows: any[]): any[] => {
                  if (!isScopedEmpList) return rows;
                  return rows.filter((r: any) => {
                    const v = r?.[hmIdField];
                    if (Array.isArray(v)) return v.some((x: any) => Number(x) === _hmFilterId);
                    return Number(v) === _hmFilterId;
                  });
                };

                // Helper: build a select array that includes the assignee Id field when scoping.
                const relatedSelectFields = ['Id', relatedJoinFieldInRelated, relatedFilterField,
                  ...(isScopedEmpList ? [hmIdField] : [])];

                try {
                  if (op === 'eq' || op === 'equals') {
                    const rawRows = await targetSP.web.lists
                      .getByTitle(relatedList)
                      .items
                      .select(...relatedSelectFields)
                      .filter(`${relatedFilterField} eq ${toODataLiteral(relatedFilterValue)}`)
                      .top(5000)();
                    relatedRows = scopeRowsToCurrentUser(rawRows || []);
                  } else if (op === 'ne' || op === 'notequals') {
                    // For 'ne' with a related list, querying the related list with ne would pull in
                    // records from other users/contexts and mis-classify items.
                    // Instead: fetch the 'eq' rows (scoped to current user) to get the set of
                    // matching IDs, then do a set complement against the already-filtered allItems.
                    let eqRows: any[] = [];
                    try {
                      const rawEq = await targetSP.web.lists
                        .getByTitle(relatedList)
                        .items
                        .select(...relatedSelectFields)
                        .filter(`${relatedFilterField} eq ${toODataLiteral(relatedFilterValue)}`)
                        .top(5000)();
                      eqRows = scopeRowsToCurrentUser(rawEq || []);
                    } catch {
                      const rawAll = await targetSP.web.lists
                        .getByTitle(relatedList)
                        .items
                        .select(...relatedSelectFields)
                        .top(5000)();
                      eqRows = scopeRowsToCurrentUser(
                        (rawAll || []).filter((r: any) =>
                          String(r?.[relatedFilterField] || '').trim() === String(relatedFilterValue || '').trim()
                        )
                      );
                    }
                    const positiveIds = new Set<number>();
                    (eqRows || []).forEach((r: any) => {
                      const raw = r?.[relatedJoinFieldInRelated];
                      const n = Number(raw);
                      if (Number.isFinite(n) && n > 0) positiveIds.add(n);
                    });
                    allItems = (allItems || []).filter((it: any) => !positiveIds.has(Number(it?.Id)));
                    // Signal that allItems has already been filtered — skip the mainIds step below.
                    relatedRows = null as any;
                  } else {
                    relatedRows = await targetSP.web.lists
                      .getByTitle(relatedList)
                      .items
                      .select('Id', relatedJoinFieldInRelated, relatedFilterField)
                      .top(5000)();

                    relatedRows = (relatedRows || []).filter((r: any) => {
                      const v = r?.[relatedFilterField];
                      switch (op) {
                        case 'contains':
                          return String(v || '').toLowerCase().includes(String(relatedFilterValue || '').toLowerCase());
                        case 'startswith':
                          return String(v || '').toLowerCase().startsWith(String(relatedFilterValue || '').toLowerCase());
                        case 'endswith':
                          return String(v || '').toLowerCase().endsWith(String(relatedFilterValue || '').toLowerCase());
                        case 'gt':
                        case 'greaterthan':
                          return Number(v) > Number(relatedFilterValue);
                        case 'gte':
                        case 'greaterthanorequal':
                          return Number(v) >= Number(relatedFilterValue);
                        case 'lt':
                        case 'lessthan':
                          return Number(v) < Number(relatedFilterValue);
                        case 'lte':
                        case 'lessthanorequal':
                          return Number(v) <= Number(relatedFilterValue);
                        default:
                          return String(v || '').trim() === String(relatedFilterValue || '').trim();
                      }
                    });
                  }
                } catch (e: any) {
                  console.warn('[DynamicCRUD] Related-list tab filter: server-side filter failed, falling back to client-side', String(e?.message || e));
                  const rawFallback = await targetSP.web.lists
                    .getByTitle(relatedList)
                    .items
                    .select(...relatedSelectFields)
                    .top(5000)();
                  relatedRows = scopeRowsToCurrentUser(
                    (rawFallback || []).filter((r: any) => {
                      const v = r?.[relatedFilterField];
                      if (relatedFilterValue === true || String(relatedFilterValue).toLowerCase() === 'true') {
                        return v === true || v === 1 || String(v).toLowerCase() === 'true';
                      }
                      if (relatedFilterValue === false || String(relatedFilterValue).toLowerCase() === 'false') {
                        return v === false || v === 0 || String(v).toLowerCase() === 'false';
                      }
                      return String(v || '').trim() === String(relatedFilterValue || '').trim();
                    })
                  );
                }

                const mainIds = new Set<number>();
                if (relatedRows !== null) {
                  (relatedRows || []).forEach((r: any) => {
                    const raw = r?.[relatedJoinFieldInRelated];
                    const n = Number(raw);
                    if (Number.isFinite(n) && n > 0) mainIds.add(n);
                  });

                  allItems = (allItems || []).filter((it: any) => mainIds.has(Number(it?.Id)));
                }
              } catch (e: any) {
                tabFilterSucceeded = false;
                console.warn('[DynamicCRUD] Related-list tab filter failed; continuing without filter', String(e?.message || e));
              }
            } else {
              const filterField = tabConfig.filterField || customTabsFilterField;
              const filterValue = tabConfig.filterValue;
              const filterOperator = tabConfig.filterOperator || 'eq'; // Default to equals

              console.log('[DynamicCRUD] Filtering by custom tab configuration', {
                tabId,
                filterField,
                filterValue,
                filterOperator,
                tabConfig
              });

              if (filterField && filterValue !== undefined && filterValue !== null) {
                allItems = allItems.filter((item) => {
                  const itemValue = item[filterField];
                  switch (filterOperator) {
                    case 'eq':
                    case 'equals':
                      return String(itemValue || '').trim() === String(filterValue || '').trim();
                    case 'ne':
                    case 'notEquals':
                      return String(itemValue || '').trim() !== String(filterValue || '').trim();
                    case 'contains':
                      return String(itemValue || '').toLowerCase().includes(String(filterValue || '').toLowerCase());
                    case 'startsWith':
                      return String(itemValue || '').toLowerCase().startsWith(String(filterValue || '').toLowerCase());
                    case 'endsWith':
                      return String(itemValue || '').toLowerCase().endsWith(String(filterValue || '').toLowerCase());
                    case 'gt':
                    case 'greaterThan':
                      return Number(itemValue) > Number(filterValue);
                    case 'gte':
                    case 'greaterThanOrEqual':
                      return Number(itemValue) >= Number(filterValue);
                    case 'lt':
                    case 'lessThan':
                      return Number(itemValue) < Number(filterValue);
                    case 'lte':
                    case 'lessThanOrEqual':
                      return Number(itemValue) <= Number(filterValue);
                    default:
                      return String(itemValue || '').trim() === String(filterValue || '').trim();
                  }
                });
              }
            }
          }
        } else if (this.tabsFromChoiceField && this.tabsChoiceFieldName) {
          // Filter by choice field value (tabs are from choice field)
          const selectedTab = this.state.tabs.find(tab => tab.Id === tabId);
          if (selectedTab) {
            const choiceValue = selectedTab.TitleText;
            console.log('[DynamicCRUD] Filtering by choice field value', {
              fieldName: this.tabsChoiceFieldName,
              choiceValue,
              tabId
            });
            allItems = allItems.filter((item) => {
              const fieldValue = item[this.tabsChoiceFieldName];
              return String(fieldValue || '').trim() === String(choiceValue || '').trim();
            });
          }
        } else if (lookupField) {
          // Filter by lookup field ID (original behavior)
          allItems = allItems.filter((item) => {
            const lookupId = item[`${lookupField}Id`] || item[`${lookupField}_x003a_Id`];
            return Number(lookupId) === Number(tabId);
          });
        }
      }

      const enrichApplicantCounts = async (allItems: any[]): Promise<any[] | null> => {
        // Enrich Jobs/Vacancies listing with Applicants count from "Employee Job" list.
        // The Employee Job list stores applications and links to the job via the lookup field JobIDId.
        try {
          const applicantsCountPath = String(window.location.pathname || '').toLowerCase();
          const isManageCareerPage = applicantsCountPath.includes('/admin/managecareer');
          const jobIds = Array.from(new Set(allItems.map((x: any) => Number(x?.Id || x?.ID)).filter((n: any) => !Number.isNaN(n) && n > 0)));
          if (!isManageCareerPage) {
            console.log('[DynamicCRUD] Applicants enrichment skipped: outside /admin/managecareer', {
              path: applicantsCountPath,
              jobsDetected: jobIds.length
            });
          } else if (jobIds.length > 0) {
            const applicantsMap = new Map<number, Set<string>>();
            const assignmentKeysByJob = new Map<number, Set<string>>();

            // Scope derived-assignee applicants count logic to ManageCareer only.
            // Role home pages should not use this assignee-specific adjustment.
            const deriveEnabledForVacancies =
              isManageCareerPage &&
              !!this.props.deriveVacanciesFromEmployeeJob &&
              String(itemsList || '').trim().toLowerCase() === 'vacancies';

            console.log('[DynamicCRUD] Applicants enrichment: derive-assignee scope', {
              path: applicantsCountPath,
              isManageCareerPage,
              deriveEnabledForVacancies
            });
            const deriveEmpList = String(this.props.deriveVacanciesEmployeeJobList || '').trim() || 'Employee Job';
            const deriveAssigneeField = String(this.props.deriveVacanciesEmployeeJobAssigneeField || '').trim() || 'HiringManager';
            const applicantsCountListName = String(deriveEmpList || '').trim() || 'Employee Job';
            const applicantsCountUsesDerivedAssignments = deriveEnabledForVacancies && applicantsCountListName.toLowerCase() !== 'employee job';

            let applicantsCountHasEmployeeJobIdField = false;
            let applicantsCountEmployeeInternal = 'EmployeeID';
            let applicantsCountEmployeeIdField = 'EmployeeIDId';
            let applicantsCountEmployeeIsLookup = false;
            let applicantsCountEmployeeLookupListId: string | null = null;
            let applicantsCountEmployeeLookupValueField = 'EmployeeID';
            let employeeJobCountEmployeeInternal = 'EmployeeID';
            let employeeJobCountEmployeeIdField = 'EmployeeIDId';
            let employeeJobCountEmployeeIsLookup = false;

            const employeeIdentifierFieldCandidates = ['EmployeeID', 'EmployeeId', 'Employee', 'Applicant', 'ApplicantID', 'ApplicantId'];
            const resolveJoinField = async (list: any, candidates: string[], ...metadataFields: string[]): Promise<any> => {
              for (const candidate of (candidates || [])) {
                const name = String(candidate || '').trim();
                if (!name) continue;
                try {
                  const fi: any = await list.fields
                    .getByInternalNameOrTitle(name)
                    .select('InternalName', ...metadataFields)();
                  if (String(fi?.InternalName || '').trim()) return fi;
                } catch {
                  // keep trying candidates
                }
              }
              return null;
            };

            const resolveJoinFieldInternalByScan = async (list: any, candidates: string[]): Promise<string | null> => {
              const normalizeFieldKey = (v: string): string => String(v || '').toLowerCase().replace(/[^a-z0-9]/g, '');
              try {
                const normalizedCandidates = new Set((candidates || []).map((candidate) => normalizeFieldKey(candidate)).filter(Boolean));
                const fields: any[] = await list.fields.select('InternalName', 'Title')();
                const matchedField = (fields || []).find((field: any) => {
                  const internalName = normalizeFieldKey(String(field?.InternalName || ''));
                  const title = normalizeFieldKey(String(field?.Title || ''));
                  if (normalizedCandidates.has(internalName) || normalizedCandidates.has(title)) {
                    return true;
                  }
                  if ((internalName.includes('employee') || internalName.includes('applicant')) && internalName.endsWith('id')) {
                    return true;
                  }
                  if ((title.includes('employee') || title.includes('applicant')) && title.endsWith('id')) {
                    return true;
                  }
                  return false;
                });
                const resolvedInternalName = String(matchedField?.InternalName || '').trim();
                return resolvedInternalName || null;
              } catch {
                return null;
              }
            };

            if (applicantsCountUsesDerivedAssignments) {
              try {
                const applicantsAssignmentList = targetSP.web.lists.getByTitle(applicantsCountListName);
                try {
                  await applicantsAssignmentList.fields.getByInternalNameOrTitle('EmployeeJobID').select('InternalName')();
                  applicantsCountHasEmployeeJobIdField = true;
                } catch {
                  applicantsCountHasEmployeeJobIdField = false;
                }

                try {
                  const efi = await resolveJoinField(applicantsAssignmentList, employeeIdentifierFieldCandidates,
                    'TypeAsString', 'FieldTypeKind', 'LookupList', 'LookupField');
                  // These metadata values are local to this evaluation request, not shared component state.
                  // eslint-disable-next-line require-atomic-updates
                  if (efi?.InternalName) applicantsCountEmployeeInternal = String(efi.InternalName);
                  const et = String(efi?.TypeAsString || '').toLowerCase();
                  applicantsCountEmployeeIsLookup = et === 'lookup' || et === 'lookupmulti' || Number(efi?.FieldTypeKind) === 7;
                  applicantsCountEmployeeIdField = `${applicantsCountEmployeeInternal}Id`;
                  const lookupListId = String(efi?.LookupList || '').trim().replace(/[{}]/g, '');
                  // eslint-disable-next-line require-atomic-updates
                  applicantsCountEmployeeLookupListId = lookupListId || null;
                  applicantsCountEmployeeLookupValueField = String(efi?.LookupField || '').trim() || 'EmployeeID';
                  if (applicantsCountEmployeeLookupListId) {
                    try {
                      const lookupList = targetSP.web.lists.getById(applicantsCountEmployeeLookupListId);
                      const resolvedLookupValueField =
                        (await resolveJoinField(lookupList, ['EmployeeID', 'EmployeeId', 'EmpID', 'EmpId']))?.InternalName ||
                        await resolveJoinFieldInternalByScan(lookupList, ['EmployeeID', 'EmployeeId', 'EmpID', 'EmpId']);
                      if (resolvedLookupValueField) {
                        applicantsCountEmployeeLookupValueField = resolvedLookupValueField;
                      }
                    } catch {
                      // ignore lookup list scan failure, keep metadata fallback
                    }
                  }
                } catch {
                  // eslint-disable-next-line require-atomic-updates
                  applicantsCountEmployeeInternal = 'EmployeeID';
                  applicantsCountEmployeeIdField = 'EmployeeIDId';
                  applicantsCountEmployeeIsLookup = false;
                  // eslint-disable-next-line require-atomic-updates
                  applicantsCountEmployeeLookupListId = null;
                  applicantsCountEmployeeLookupValueField = 'EmployeeID';
                }
              } catch {
                applicantsCountHasEmployeeJobIdField = false;
                // eslint-disable-next-line require-atomic-updates
                applicantsCountEmployeeInternal = 'EmployeeID';
                applicantsCountEmployeeIdField = 'EmployeeIDId';
                applicantsCountEmployeeIsLookup = false;
                // eslint-disable-next-line require-atomic-updates
                applicantsCountEmployeeLookupListId = null;
                applicantsCountEmployeeLookupValueField = 'EmployeeID';
              }

              try {
                const employeeJobList = targetSP.web.lists.getByTitle('Employee Job');
                const efi = await resolveJoinField(employeeJobList, employeeIdentifierFieldCandidates, 'TypeAsString', 'FieldTypeKind');
                if (efi?.InternalName) employeeJobCountEmployeeInternal = String(efi.InternalName);
                const et = String(efi?.TypeAsString || '').toLowerCase();
                employeeJobCountEmployeeIsLookup = et === 'lookup' || et === 'lookupmulti' || Number(efi?.FieldTypeKind) === 7;
                employeeJobCountEmployeeIdField = `${employeeJobCountEmployeeInternal}Id`;
              } catch {
                employeeJobCountEmployeeInternal = 'EmployeeID';
                employeeJobCountEmployeeIdField = 'EmployeeIDId';
                employeeJobCountEmployeeIsLookup = false;
              }

              console.log('[DynamicCRUD] EvaluationHome applicants count: assignment field resolution', {
                applicantsCountListName,
                applicantsCountHasEmployeeJobIdField,
                applicantsCountEmployeeInternal,
                applicantsCountEmployeeIdField,
                applicantsCountEmployeeIsLookup,
                applicantsCountEmployeeLookupListId,
                applicantsCountEmployeeLookupValueField,
                employeeJobCountEmployeeInternal,
                employeeJobCountEmployeeIdField,
                employeeJobCountEmployeeIsLookup,
              });
            }

            const getAssignmentJoinKeys = (row: any): string[] => {
              const jid = Number(row?.JobIDId);
              if (!Number.isFinite(jid) || jid <= 0) return [];

              const keys: string[] = [];
              const employeeJobItemId = Number(row?.EmployeeJobIDId);
              if (Number.isFinite(employeeJobItemId) && employeeJobItemId > 0) {
                keys.push(`${jid}|ej:${employeeJobItemId}`);
              }

              const assignmentRow: any = row || {};
              const assignmentKeys = Object.keys(assignmentRow || {});
              const normalizeKey = (k: string): string => String(k || '').toLowerCase().replace(/[^a-z0-9]/g, '');
              const isEmployeeLikeKey = (k: string): boolean => {
                const nk = normalizeKey(k);
                return nk.startsWith('employee') || nk.startsWith('applicant');
              };

              const employeeLookupIdFieldCandidates = [
                applicantsCountEmployeeIdField,
                'EmployeeIDId',
                'EmployeeIdId',
                'Employee_x0020_IDId',
                'ApplicantId',
                'ApplicantIDId',
                'ApplicantIdId'
              ].filter(Boolean);

              for (const k of assignmentKeys) {
                const nk = normalizeKey(k);
                if (isEmployeeLikeKey(k) && nk.endsWith('id') && employeeLookupIdFieldCandidates.indexOf(k) === -1) {
                  employeeLookupIdFieldCandidates.push(k);
                }
              }

              let employeeLookupId: number = NaN;
              for (const candidate of employeeLookupIdFieldCandidates) {
                const n = Number(assignmentRow?.[candidate]);
                if (Number.isFinite(n) && n > 0) {
                  employeeLookupId = n;
                  break;
                }
              }

              if (!Number.isFinite(employeeLookupId) || employeeLookupId <= 0) {
                const candidateObjs = [
                  assignmentRow?.[applicantsCountEmployeeInternal],
                  assignmentRow?.EmployeeID,
                  assignmentRow?.EmployeeId,
                  assignmentRow?.Applicant,
                  assignmentRow?.ApplicantID,
                  assignmentRow?.ApplicantId
                ];

                for (const k of assignmentKeys) {
                  if (!isEmployeeLikeKey(k)) continue;
                  const v = assignmentRow?.[k];
                  if (v && typeof v === 'object') {
                    candidateObjs.push(v);
                  }
                }

                for (const obj of candidateObjs) {
                  const n = Number((obj as any)?.Id);
                  if (Number.isFinite(n) && n > 0) {
                    employeeLookupId = n;
                    break;
                  }
                }
              }

              if (Number.isFinite(employeeLookupId) && employeeLookupId > 0) {
                keys.push(`${jid}|emp:${employeeLookupId}`);
              }

              const employeeLookupObj =
                assignmentRow?.[applicantsCountEmployeeInternal] ??
                assignmentRow?.EmployeeID ??
                assignmentRow?.EmployeeId ??
                assignmentRow?.Applicant ??
                assignmentRow?.ApplicantID ??
                assignmentRow?.ApplicantId;
              const rawEmployeeText = applicantsCountEmployeeIsLookup ? undefined :
                (employeeLookupObj?.Title ?? employeeLookupObj?.Name ?? employeeLookupObj ?? this.getEmployeeIdFromObj(assignmentRow));
              const employeeText = String(
                assignmentRow?.__ApplicantsCountEmployeeText ||
                employeeLookupObj?.EmployeeID ||
                employeeLookupObj?.EmployeeId ||
                employeeLookupObj?.ApplicantID ||
                employeeLookupObj?.ApplicantId ||
                rawEmployeeText || ''
              ).trim();

              // SharePoint lookup IDs are local to their list and cannot stand in for employee codes.
              if (employeeText && employeeText !== '[object Object]' &&
                (!applicantsCountEmployeeIsLookup || employeeText !== String(employeeLookupId))) {
                keys.push(`${jid}|txt:${employeeText}`);
              }

              return Array.from(new Set(keys));
            };

            const getEmployeeJobJoinKeys = (row: any): string[] => {
              const jid = Number(row?.JobIDId ?? row?.JobIdId ?? row?.__JobLookupId);
              if (!Number.isFinite(jid) || jid <= 0) return [];

              const keys: string[] = [];
              const itemId = Number(row?.Id);
              if (Number.isFinite(itemId) && itemId > 0) {
                keys.push(`${jid}|ej:${itemId}`);
              }

              const employeeLookupId = Number(
                (row as any)?.[employeeJobCountEmployeeIdField] ??
                (row as any)?.EmployeeIDId ??
                (row as any)?.EmployeeIdId ??
                (row as any)?.ApplicantIDId ??
                (row as any)?.ApplicantIdId ??
                (row as any)?.ApplicantId ??
                (row as any)?.[employeeJobCountEmployeeInternal]?.Id ??
                (row as any)?.EmployeeID?.Id ??
                (row as any)?.EmployeeId?.Id ??
                (row as any)?.Applicant?.Id ??
                (row as any)?.ApplicantID?.Id ??
                (row as any)?.ApplicantId?.Id
              );
              if (Number.isFinite(employeeLookupId) && employeeLookupId > 0) {
                keys.push(`${jid}|emp:${employeeLookupId}`);
              }

              const employeeObj =
                (row as any)?.[employeeJobCountEmployeeInternal] ??
                (row as any)?.EmployeeID ??
                (row as any)?.EmployeeId ??
                (row as any)?.Applicant ??
                (row as any)?.ApplicantID ??
                (row as any)?.ApplicantId;
              const employeeText = String(
                employeeObj?.EmployeeID ??
                employeeObj?.EmployeeId ??
                employeeObj?.ApplicantID ??
                employeeObj?.ApplicantId ??
                employeeObj?.Title ??
                employeeObj?.Name ??
                (row as any)?.[employeeJobCountEmployeeInternal] ??
                (row as any)?.EmployeeID ??
                (row as any)?.EmployeeId ??
                (row as any)?.Applicant ??
                (row as any)?.ApplicantID ??
                (row as any)?.ApplicantId ??
                this.getEmployeeIdFromObj(row) ?? ''
              ).trim();
              if (employeeText && employeeText !== '[object Object]') {
                keys.push(`${jid}|txt:${employeeText}`);
              }

              return Array.from(new Set(keys));
            };

            // If vacancies are derived from Employee Job assignments, ApplicantsCount should reflect ONLY applications assigned to the current user.
            // Otherwise, the badge will show total applications for the job (leaking other assignees' workloads).
            let deriveAssigneeFilter: string | null = null;
            let deriveAssigneeFilterId: number | null = null;
            let deriveAssigneeInternal: string = deriveAssigneeField;
            let deriveAssigneeIsMulti: boolean = false;
            if (deriveEnabledForVacancies) {
              // Reuse the same assignee scope that selected these vacancies.
              if (_hmFilterId !== null) {
                deriveAssigneeIsMulti = derivedAssigneeIsMulti;
                deriveAssigneeInternal = _hmAssigneeInternal;
                deriveAssigneeFilterId = _hmFilterId;
                deriveAssigneeFilter = deriveAssigneeIsMulti
                  ? `${deriveAssigneeInternal}Id/any(x: x eq ${deriveAssigneeFilterId})`
                  : `${deriveAssigneeInternal}Id eq ${deriveAssigneeFilterId}`;
              } else {
                deriveAssigneeFilter = 'Id eq -1';
              }
            }

            const buildApplicantsDetailsUrl = (jobId: number): string => {
              try {
                const u = new URL(window.location.href);
                const currentPath = String(u.pathname || '').toLowerCase();
                const assigneeField = String(this.props.deriveVacanciesEmployeeJobAssigneeField || '').trim().toLowerCase();

                // Determine target page based on current page and role
                let detailsPage = 'EvaluationDetails.aspx';

                // If on EvaluationHome.aspx, always go to EvaluationDetails.aspx
                if (currentPath.indexOf('evaluationhome.aspx') >= 0) {
                  detailsPage = 'EvaluationDetails.aspx';
                }
                // If on ApproverHome.aspx, go to ApproverDetails.aspx
                else if (currentPath.indexOf('approverhome.aspx') >= 0) {
                  detailsPage = 'ApproverDetails.aspx';
                }
                // Role-based routing for other pages
                else if (assigneeField === 'evaluator') {
                  detailsPage = 'EvaluationDetails.aspx';
                } else if (assigneeField === 'approver') {
                  detailsPage = 'ApproverDetails.aspx';
                } else {
                  // HR or other roles
                  detailsPage = 'HiringManagerDetails.aspx';
                }

                // Put details page in the same folder as current page (e.g. .../SitePages/)
                const parts = u.pathname.split('/').filter(Boolean);
                if (parts.length > 0) {
                  parts[parts.length - 1] = detailsPage;
                  u.pathname = `/${parts.join('/')}`;
                } else {
                  u.pathname = `/${detailsPage}`;
                }
                u.search = `?JobID=${jobId}`;
                u.hash = '';
                return u.toString();
              } catch {
                const currentPath = String(window.location.pathname || '').toLowerCase();
                const assigneeField = String(this.props.deriveVacanciesEmployeeJobAssigneeField || '').trim().toLowerCase();

                let detailsPage = 'EvaluationDetails.aspx';
                if (currentPath.indexOf('evaluationhome.aspx') >= 0) {
                  detailsPage = 'EvaluationDetails.aspx';
                } else if (currentPath.indexOf('approverhome.aspx') >= 0) {
                  detailsPage = 'ApproverDetails.aspx';
                } else if (assigneeField === 'evaluator') {
                  detailsPage = 'EvaluationDetails.aspx';
                } else if (assigneeField === 'approver') {
                  detailsPage = 'ApproverDetails.aspx';
                } else {
                  detailsPage = 'HiringManagerDetails.aspx';
                }

                return `${detailsPage}?JobID=${jobId}`;
              }
            };

            const listName = String(deriveEmpList || '').trim() || 'Employee Job';
            const isApplicantsCountFromEmployeeJob = String(listName || '').trim().toLowerCase() === 'employee job';
            let applicantsCountActiveFieldInternal: string | null = null;
            if (isApplicantsCountFromEmployeeJob) {
              try {
                const fi: any = await targetSP.web.lists.getByTitle(listName).fields.getByInternalNameOrTitle('IsActive').select('InternalName')();
                const internal = String(fi?.InternalName || '').trim();
                if (internal) applicantsCountActiveFieldInternal = internal;
              } catch {
                try {
                  const fi2: any = await targetSP.web.lists.getByTitle(listName).fields.getByInternalNameOrTitle('isActive').select('InternalName')();
                  const internal2 = String(fi2?.InternalName || '').trim();
                  if (internal2) applicantsCountActiveFieldInternal = internal2;
                } catch {
                  applicantsCountActiveFieldInternal = null;
                }
              }
              console.log('[DynamicCRUD] Applicants enrichment: resolved Employee Job active field', {
                listName,
                applicantsCountActiveFieldInternal
              });
            }
            const assignmentListForCounts = applicantsCountUsesDerivedAssignments
              ? targetSP.web.lists.getByTitle(listName)
              : null;
            const hydratedAssignmentRowsForCounts = new Map<number, any>();
            const assignmentEmployeeLookupTextById = new Map<number, string | null>();

            const isEmployeeJobActiveForCount = (row: any): boolean => {
              const statusRaw = String(row?.Status ?? row?.status ?? '').trim().toLowerCase();
              if (statusRaw === 'draft') return false;

              const activeRaw = applicantsCountActiveFieldInternal
                ? row?.[applicantsCountActiveFieldInternal]
                : (row?.IsActive ?? row?.isActive);
              if (activeRaw === undefined || activeRaw === null || String(activeRaw).trim() === '') {
                return true;
              }

              if (typeof activeRaw === 'boolean') {
                return activeRaw;
              }

              const normalized = String(activeRaw).trim().toLowerCase();
              if (normalized === 'true' || normalized === '1' || normalized === 'yes') return true;
              if (normalized === 'false' || normalized === '0' || normalized === 'no') return false;

              const n = Number(activeRaw);
              if (Number.isFinite(n)) return n === 1;

              return !!activeRaw;
            };

            const getAssignmentEmployeeLookupId = (row: any): number => Number(
              row?.[applicantsCountEmployeeIdField] ??
              row?.EmployeeIDId ??
              row?.EmployeeIdId ??
              row?.[applicantsCountEmployeeInternal]?.Id ??
              row?.EmployeeID?.Id ??
              row?.EmployeeId?.Id
            );

            const getAssignmentEmployeeCode = (item: any): string => String(
              item?.[applicantsCountEmployeeLookupValueField] ?? item?.Title ?? ''
            ).trim();

            const resolveAssignmentEmployeeLookupText = async (row: any): Promise<string> => {
              if (!applicantsCountEmployeeIsLookup || !applicantsCountEmployeeLookupListId) return '';
              const lookupId = getAssignmentEmployeeLookupId(row);
              if (!Number.isFinite(lookupId) || lookupId <= 0) return '';

              if (assignmentEmployeeLookupTextById.has(lookupId)) {
                return String(assignmentEmployeeLookupTextById.get(lookupId) || '').trim();
              }

              try {
                const lookupItem: any = await targetSP.web.lists
                  .getById(applicantsCountEmployeeLookupListId)
                  .items.getById(lookupId)
                  .select(applicantsCountEmployeeLookupValueField, 'Title')();

                const resolvedText = getAssignmentEmployeeCode(lookupItem);

                assignmentEmployeeLookupTextById.set(lookupId, resolvedText || null);
                console.log('[DynamicCRUD] Applicants enrichment: resolved assignment EmployeeID lookup text', {
                  lookupListId: applicantsCountEmployeeLookupListId,
                  lookupId,
                  applicantsCountEmployeeLookupValueField,
                  resolvedText,
                  lookupItemKeys: Object.keys(lookupItem || {}).slice(0, 20)
                });
                return resolvedText;
              } catch (lookupErr: any) {
                console.warn('[DynamicCRUD] Applicants enrichment: failed to resolve assignment EmployeeID lookup text', {
                  lookupListId: applicantsCountEmployeeLookupListId,
                  lookupId,
                  applicantsCountEmployeeLookupValueField,
                  message: String(lookupErr?.message || lookupErr)
                });
                assignmentEmployeeLookupTextById.set(lookupId, null);
                return '';
              }
            };

            const getRowItemIdForLogs = (row: any): number | null => {
              const n = Number(row?.Id ?? row?.ID ?? row?.id);
              return Number.isFinite(n) && n > 0 ? n : null;
            };

            const getRowJobIdForLogs = (row: any): number | null => {
              const n = Number(row?.JobIDId ?? row?.JobIdId ?? row?.JobID ?? row?.JobId ?? row?.__JobLookupId);
              return Number.isFinite(n) && n > 0 ? n : null;
            };

            const getHydratedAssignmentRowForCount = async (row: any, fullRows: Map<number, any>): Promise<any | null> => {
              if (!applicantsCountUsesDerivedAssignments || !assignmentListForCounts) return null;

              const rowId = Number(row?.Id);
              if (!Number.isFinite(rowId) || rowId <= 0) return null;

              if (hydratedAssignmentRowsForCounts.has(rowId)) {
                return hydratedAssignmentRowsForCounts.get(rowId) || null;
              }

              try {
                const full: any = fullRows.get(rowId) ?? await assignmentListForCounts.items.getById(rowId).select('*')();
                const normalizedFull = this.normalizeItemFields(full, listName);
                const merged = {
                  ...row,
                  ...full,
                  ...normalizedFull
                };
                const resolvedEmployeeText = await resolveAssignmentEmployeeLookupText(merged);
                const hydrated = {
                  ...merged,
                  __ApplicantsCountEmployeeText: resolvedEmployeeText || merged?.__ApplicantsCountEmployeeText || ''
                };
                console.log('[DynamicCRUD] Applicants enrichment: hydrated assignment row detail', {
                  rowId,
                  listName,
                  jobId: Number(hydrated?.JobIDId),
                  employeeInternal: applicantsCountEmployeeInternal,
                  employeeIdField: applicantsCountEmployeeIdField,
                  employeeLookupId: Number(
                    hydrated?.[applicantsCountEmployeeIdField] ??
                    hydrated?.EmployeeIDId ??
                    hydrated?.EmployeeIdId ??
                    hydrated?.[applicantsCountEmployeeInternal]?.Id ??
                    hydrated?.EmployeeID?.Id ??
                    hydrated?.EmployeeId?.Id
                  ),
                  resolvedEmployeeText: hydrated?.__ApplicantsCountEmployeeText || '',
                  sampleKeys: Object.keys(hydrated || {}).slice(0, 40)
                });
                hydratedAssignmentRowsForCounts.set(rowId, hydrated);
                return hydrated;
              } catch (hydrateErr: any) {
                console.warn('[DynamicCRUD] Applicants enrichment: failed to hydrate assignment row for key extraction', {
                  listName,
                  rowId,
                  message: String(hydrateErr?.message || hydrateErr)
                });
                hydratedAssignmentRowsForCounts.set(rowId, null);
                return null;
              }
            };

            const chunkSize = 40;
            for (let i = 0; i < jobIds.length; i += chunkSize) {
              const chunk = jobIds.slice(i, i + chunkSize);
              const baseFilter = chunk.map(id => `JobIDId eq ${id}`).join(' or ');
              const filter = deriveAssigneeFilter ? `(${baseFilter}) and (${deriveAssigneeFilter})` : baseFilter;
              let rows: any[] = [];
              // Multi-value assignee filters are evaluated locally on rows for the visible jobs.
              let loadByJob = deriveAssigneeIsMulti && deriveAssigneeFilterId !== null;
              if (!loadByJob) {
                try {
                  // Build all select fields in one array to avoid PnPjs chained .select() overwriting previous fields
                  const countSelectFields: string[] = ['Id', 'JobIDId'];
                  if (isApplicantsCountFromEmployeeJob) {
                    countSelectFields.push('Status');
                    if (applicantsCountActiveFieldInternal) {
                      countSelectFields.push(applicantsCountActiveFieldInternal);
                    }
                  }
                  if (applicantsCountUsesDerivedAssignments) {
                    if (applicantsCountHasEmployeeJobIdField) {
                      countSelectFields.push('EmployeeJobIDId');
                    }
                    countSelectFields.push(applicantsCountEmployeeInternal, applicantsCountEmployeeIdField);
                    if (applicantsCountEmployeeIsLookup) {
                      countSelectFields.push(
                        `${applicantsCountEmployeeInternal}/Id`,
                        `${applicantsCountEmployeeInternal}/Title`,
                        `${applicantsCountEmployeeInternal}/EmployeeID`
                      );
                    }
                  }
                  let countQuery = targetSP.web.lists
                    .getByTitle(listName)
                    .items
                    .select(...countSelectFields);
                  if (applicantsCountUsesDerivedAssignments && applicantsCountEmployeeIsLookup) {
                    countQuery = countQuery.expand(applicantsCountEmployeeInternal);
                  }

                  if (isApplicantsCountFromEmployeeJob) {
                    const activeExprCandidates = applicantsCountActiveFieldInternal
                      ? [`${applicantsCountActiveFieldInternal} eq 1`, `${applicantsCountActiveFieldInternal} eq true`]
                      : ['IsActive eq 1', 'IsActive eq true', 'isActive eq 1', 'isActive eq true'];
                    const countFilters = [
                      ...activeExprCandidates.map((expr) => `(${filter}) and (${expr}) and (Status ne 'Draft')`),
                      `(${filter}) and (Status ne 'Draft')`,
                      ...activeExprCandidates.map((expr) => `(${filter}) and (${expr})`),
                      filter
                    ];

                    let rowsFetched = false;
                    for (const candidateFilter of countFilters) {
                      try {
                        console.log('[DynamicCRUD] Applicants enrichment: trying Employee Job count filter', {
                          listName,
                          filter: candidateFilter,
                          jobChunkSize: chunk.length,
                          jobIdsSample: chunk.slice(0, 8)
                        });
                        rows = await countQuery
                          .filter(candidateFilter)
                          .top(5000)();
                        rowsFetched = true;
                        console.log('[DynamicCRUD] Applicants enrichment: Employee Job count filter succeeded', {
                          listName,
                          filter: candidateFilter,
                          rowsFetched: (rows || []).length,
                          sampleRowKeys: Object.keys((rows || [])[0] || {}).slice(0, 30),
                          sampleResolvedIds: (rows || []).slice(0, 6).map((r: any) => ({
                            id: getRowItemIdForLogs(r),
                            jobId: getRowJobIdForLogs(r),
                            status: String(r?.Status ?? r?.status ?? ''),
                            isActive: r?.IsActive,
                            isactive: r?.isActive
                          }))
                        });
                        break;
                      } catch (candidateErr: any) {
                        console.warn('[DynamicCRUD] Applicants enrichment: Employee Job count filter failed', {
                          listName,
                          filter: candidateFilter,
                          message: String(candidateErr?.message || candidateErr)
                        });
                        // Try the next filter candidate
                      }
                    }

                    if (!rowsFetched) {
                      console.warn('[DynamicCRUD] Applicants enrichment: all Employee Job count filters failed; no rows fetched for this chunk', {
                        listName,
                        jobIds: chunk
                      });
                      throw new Error(`All Employee Job count filters failed for chunk: ${chunk.join(',')}`);
                    }
                  } else {
                    rows = await countQuery
                      .filter(filter)
                      .top(5000)();
                  }
                } catch (e: any) {
                  console.warn('[DynamicCRUD] Applicants enrichment: server-side filter failed', {
                    filter,
                    message: String(e?.message || e)
                  });
                  loadByJob = true;
                }
              }

              if (loadByJob && deriveAssigneeFilterId !== null) {
                const idField = `${deriveAssigneeInternal}Id`;
                const assignmentFields = ['Id', 'JobIDId', idField];
                if (isApplicantsCountFromEmployeeJob) {
                  assignmentFields.push('Status');
                  if (applicantsCountActiveFieldInternal) assignmentFields.push(applicantsCountActiveFieldInternal);
                }
                if (applicantsCountUsesDerivedAssignments) {
                  if (applicantsCountHasEmployeeJobIdField) assignmentFields.push('EmployeeJobIDId');
                  assignmentFields.push(applicantsCountEmployeeIsLookup
                    ? applicantsCountEmployeeIdField
                    : applicantsCountEmployeeInternal);
                }

                try {
                  const assignmentList = targetSP.web.lists.getByTitle(listName);
                  const loadJobRows = (fields: string[]): Promise<any[]> => assignmentList.items
                    .select(...fields).filter(`(${baseFilter})`).top(5000)();
                  let jobRows: any[];
                  try {
                    jobRows = await loadJobRows(assignmentFields);
                  } catch (projectionError) {
                    if (!applicantsCountUsesDerivedAssignments) throw projectionError;
                    jobRows = await loadJobRows(['Id', 'JobIDId', idField]);
                  }
                  rows = (jobRows || []).filter(row => {
                    const value = row?.[idField];
                    if (!deriveAssigneeIsMulti) return Number(value) === deriveAssigneeFilterId;
                    const ids = Array.isArray(value) ? value : value?.results ?? String(value ?? '').split(',');
                    return Array.isArray(ids) && ids.some(id => Number(id) === deriveAssigneeFilterId);
                  });
                } catch (error: any) {
                  console.warn('[DynamicCRUD] Applicants enrichment: job-scoped assignee query failed', {
                    listName,
                    baseFilter,
                    message: String(error?.message || error)
                  });
                }
              }

              if (isApplicantsCountFromEmployeeJob && rows.length > 0) {
                const preFilterRowsCount = rows.length;
                rows = rows.filter((r: any) => isEmployeeJobActiveForCount(r));
                console.log('[DynamicCRUD] Applicants enrichment: Employee Job active/draft guard applied', {
                  listName,
                  applicantsCountActiveFieldInternal,
                  before: preFilterRowsCount,
                  after: rows.length,
                  excluded: preFilterRowsCount - rows.length,
                  sample: (rows || []).slice(0, 6).map((r: any) => ({
                    id: getRowItemIdForLogs(r),
                    jobId: getRowJobIdForLogs(r),
                    status: String(r?.Status ?? r?.status ?? ''),
                    activeResolved: applicantsCountActiveFieldInternal ? r?.[applicantsCountActiveFieldInternal] : undefined,
                    isActive: r?.IsActive,
                    isactive: r?.isActive
                  }))
                });
              }

              const fullAssignmentRows = new Map<number, any>();
              if (applicantsCountUsesDerivedAssignments && assignmentListForCounts) {
                const missingIds = Array.from(new Set(rows
                  .filter(row => getAssignmentJoinKeys(row).length === 0)
                  .map(row => Number(row?.Id))
                  .filter(id => Number.isInteger(id) && id > 0 && !hydratedAssignmentRowsForCounts.has(id))));
                for (let offset = 0; offset < missingIds.length; offset += chunkSize) {
                  const idsFilter = missingIds.slice(offset, offset + chunkSize).map(id => `Id eq ${id}`).join(' or ');
                  try {
                    const fullRows = await assignmentListForCounts.items.select('*').filter(idsFilter).top(chunkSize)();
                    fullRows.forEach(row => fullAssignmentRows.set(Number(row.Id), row));
                  } catch {
                    // Individual lookups remain available if the grouped fetch fails.
                  }
                }
              }

              if (applicantsCountUsesDerivedAssignments && applicantsCountEmployeeIsLookup && applicantsCountEmployeeLookupListId) {
                const lookupList = targetSP.web.lists.getById(applicantsCountEmployeeLookupListId);
                const lookupIds = Array.from(new Set(rows
                  .map(row => getAssignmentEmployeeLookupId(fullAssignmentRows.get(Number(row?.Id)) ?? row))
                  .filter(id => Number.isInteger(id) && id > 0 && !assignmentEmployeeLookupTextById.has(id))));
                for (let offset = 0; offset < lookupIds.length; offset += chunkSize) {
                  const lookupFilter = lookupIds.slice(offset, offset + chunkSize).map(id => `Id eq ${id}`).join(' or ');
                  try {
                    const employees = await lookupList.items.select('Id', applicantsCountEmployeeLookupValueField, 'Title')
                      .filter(lookupFilter).top(chunkSize)();
                    employees.forEach(employee => assignmentEmployeeLookupTextById.set(Number(employee.Id), getAssignmentEmployeeCode(employee) || null));
                  } catch {
                    // Individual lookups remain available when the grouped request fails.
                  }
                }
              }

              let skippedRowsWithoutStableKey = 0;
              let hydratedRowsUsedForKeys = 0;
              const skippedAssignmentRowDiagnostics: any[] = [];
              for (const r of (rows || [])) {
                const jid = Number(r?.JobIDId);
                if (Number.isNaN(jid) || jid <= 0) continue;

                let stableKeys = applicantsCountUsesDerivedAssignments
                  ? getAssignmentJoinKeys(r)
                  : [`${jid}|ej:${Number(r?.Id)}`];

                if (applicantsCountUsesDerivedAssignments && applicantsCountEmployeeIsLookup &&
                  stableKeys.some(key => key.startsWith(`${jid}|emp:`)) && !stableKeys.some(key => key.startsWith(`${jid}|ej:`))) {
                  // A lookup ID is list-specific. Keep the employee text key for joins across different lists.
                  const employeeText = await resolveAssignmentEmployeeLookupText(r);
                  if (employeeText) stableKeys.push(`${jid}|txt:${employeeText}`);
                }

                if (applicantsCountUsesDerivedAssignments) {
                  console.log('[DynamicCRUD] Applicants enrichment: assignment row before hydration', {
                    rowId: Number(r?.Id),
                    jobId: jid,
                    employeeInternal: applicantsCountEmployeeInternal,
                    employeeIdField: applicantsCountEmployeeIdField,
                    employeeLookupId: Number(
                      r?.[applicantsCountEmployeeIdField] ??
                      r?.EmployeeIDId ??
                      r?.EmployeeIdId ??
                      r?.[applicantsCountEmployeeInternal]?.Id ??
                      r?.EmployeeID?.Id ??
                      r?.EmployeeId?.Id
                    ),
                    directEmployeeText: String(
                      r?.__ApplicantsCountEmployeeText ??
                      r?.[applicantsCountEmployeeInternal]?.EmployeeID ??
                      r?.[applicantsCountEmployeeInternal]?.EmployeeId ??
                      r?.[applicantsCountEmployeeInternal]?.Title ??
                      r?.EmployeeID?.EmployeeID ??
                      r?.EmployeeID?.EmployeeId ??
                      r?.EmployeeID?.Title ??
                      r?.EmployeeId?.EmployeeID ??
                      r?.EmployeeId?.EmployeeId ??
                      r?.EmployeeId?.Title ??
                      r?.[applicantsCountEmployeeInternal] ??
                      r?.EmployeeID ??
                      r?.EmployeeId ??
                      ''
                    ).trim(),
                    stableKeys,
                    sampleKeys: Object.keys(r || {}).slice(0, 30)
                  });
                }

                if (applicantsCountUsesDerivedAssignments && stableKeys.length === 0) {
                  const hydratedAssignment = await getHydratedAssignmentRowForCount(r, fullAssignmentRows);
                  if (hydratedAssignment) {
                    stableKeys = getAssignmentJoinKeys(hydratedAssignment);
                    console.log('[DynamicCRUD] Applicants enrichment: assignment row after hydration', {
                      rowId: Number(hydratedAssignment?.Id),
                      jobId: Number(hydratedAssignment?.JobIDId),
                      resolvedEmployeeText: String(hydratedAssignment?.__ApplicantsCountEmployeeText || '').trim(),
                      stableKeys,
                      sampleKeys: Object.keys(hydratedAssignment || {}).slice(0, 30)
                    });
                    if (stableKeys.length > 0) {
                      hydratedRowsUsedForKeys += 1;
                    }
                  }
                }

                if (stableKeys.length === 0) {
                  skippedRowsWithoutStableKey += 1;
                  if (skippedAssignmentRowDiagnostics.length < 10) {
                    skippedAssignmentRowDiagnostics.push({
                      rowId: Number(r?.Id),
                      jobId: jid,
                      employeeInternal: applicantsCountEmployeeInternal,
                      employeeIdField: applicantsCountEmployeeIdField,
                      applicantsCountEmployeeIsLookup,
                      applicantsCountEmployeeLookupListId,
                      applicantsCountEmployeeLookupValueField,
                      preHydrationKeys: Object.keys(r || {}).slice(0, 30)
                    });
                  }
                  continue;
                }

                const bucket = applicantsCountUsesDerivedAssignments
                  ? (assignmentKeysByJob.get(jid) || new Set<string>())
                  : (applicantsMap.get(jid) || new Set<string>());

                stableKeys.forEach((stableKey) => bucket.add(stableKey));

                if (applicantsCountUsesDerivedAssignments) {
                  assignmentKeysByJob.set(jid, bucket);
                } else {
                  applicantsMap.set(jid, bucket);
                }
              }

              if (skippedRowsWithoutStableKey > 0) {
                console.warn('[DynamicCRUD] Applicants enrichment: skipped assignment rows without a stable application key', {
                  listName,
                  skippedRowsWithoutStableKey,
                  jobIds: chunk,
                  applicantsCountEmployeeInternal,
                  applicantsCountEmployeeIdField,
                  sampleRowKeys: Object.keys((rows || [])[0] || {}).slice(0, 40),
                  skippedAssignmentRowDiagnostics
                });
              }

              if (hydratedRowsUsedForKeys > 0) {
                console.log('[DynamicCRUD] Applicants enrichment: hydrated assignment rows contributed stable keys', {
                  listName,
                  hydratedRowsUsedForKeys,
                  jobIds: chunk
                });
              }
            }

            if (applicantsCountUsesDerivedAssignments) {
              console.log('[DynamicCRUD] EvaluationHome applicants count: assignment keys summary', {
                jobs: jobIds,
                perJob: jobIds.map((jid) => ({
                  jobId: jid,
                  assignmentKeyCount: (assignmentKeysByJob.get(jid) || new Set<string>()).size,
                  assignmentKeysSample: Array.from(assignmentKeysByJob.get(jid) || []).slice(0, 10)
                }))
              });
            }

            if (applicantsCountUsesDerivedAssignments && assignmentKeysByJob.size > 0) {
              const employeeJobList = targetSP.web.lists.getByTitle('Employee Job');
              const employeeJobChunkSize = 40;
              const hydratedEmployeeJobRows = new Map<number, any>();
              const matchedEmployeeJobIdsByJob = new Map<number, Set<number>>();
              const unmatchedEmployeeJobDiagnostics: Array<{
                rowId: number;
                jobId: number;
                employeeJobKeys: string[];
                assignmentKeysSample: string[];
                rowSampleKeys: string[];
              }> = [];

              const normalizeEmployeeJobRow = (full: any): any => {
                const normalizedFull = this.normalizeItemFields(full, 'Employee Job');
                return {
                  ...full,
                  ...normalizedFull,
                  __JobLookupId: Number(full?.JobIDId ?? full?.JobIdId ?? full?.JobID?.Id ?? full?.JobId?.Id ?? normalizedFull?.__JobLookupId)
                };
              };

              const prefetchUnmatchedEmployeeJobRows = async (rowIds: number[]): Promise<void> => {
                const uniqueIds = Array.from(new Set(rowIds.filter(id =>
                  Number.isSafeInteger(id) && id > 0 && !hydratedEmployeeJobRows.has(id)
                )));
                for (let i = 0; i < uniqueIds.length; i += employeeJobChunkSize) {
                  const ids = uniqueIds.slice(i, i + employeeJobChunkSize);
                  if (ids.length < 2) continue;

                  try {
                    const rows = await employeeJobList.items
                      .select('*')
                      .filter(ids.map(id => `Id eq ${id}`).join(' or '))
                      .top(ids.length)();
                    for (const full of rows) {
                      const id = Number(full?.Id ?? full?.ID);
                      hydratedEmployeeJobRows.set(id, normalizeEmployeeJobRow(full));
                    }
                  } catch (batchError: any) {
                    console.warn('[DynamicCRUD] Applicants enrichment: grouped Employee Job hydration failed', {
                      rowIds: ids,
                      message: String(batchError?.message || batchError)
                    });
                  }
                }
                // Missing rows and failed grouped reads use the existing item-by-ID fallback.
              };

              const getHydratedEmployeeJobRow = async (rowId: number): Promise<any | null> => {
                if (!Number.isFinite(rowId) || rowId <= 0) return null;
                if (hydratedEmployeeJobRows.has(rowId)) {
                  return hydratedEmployeeJobRows.get(rowId) || null;
                }

                try {
                  const full: any = await employeeJobList.items.getById(rowId).select('*')();
                  const hydrated = normalizeEmployeeJobRow(full);
                  hydratedEmployeeJobRows.set(rowId, hydrated);
                  return hydrated;
                } catch (hydrateErr: any) {
                  console.warn('[DynamicCRUD] Applicants enrichment: failed to hydrate Employee Job row for count matching', {
                    rowId,
                    message: String(hydrateErr?.message || hydrateErr)
                  });
                  hydratedEmployeeJobRows.set(rowId, null);
                  return null;
                }
              };

              for (let i = 0; i < jobIds.length; i += employeeJobChunkSize) {
                const chunk = jobIds.slice(i, i + employeeJobChunkSize);
                const filter = chunk.map(id => `JobIDId eq ${id}`).join(' or ');

                let employeeJobQuery = employeeJobList.items.select('Id', 'JobIDId', employeeJobCountEmployeeInternal, 'Status');
                if (applicantsCountActiveFieldInternal) {
                  employeeJobQuery = employeeJobQuery.select(applicantsCountActiveFieldInternal);
                }
                if (employeeJobCountEmployeeIsLookup) {
                  employeeJobQuery = employeeJobQuery.select(employeeJobCountEmployeeIdField);
                }
                if (employeeJobCountEmployeeIsLookup) {
                  employeeJobQuery = employeeJobQuery
                    .select(`${employeeJobCountEmployeeInternal}/Id`, `${employeeJobCountEmployeeInternal}/Title`, `${employeeJobCountEmployeeInternal}/EmployeeID`)
                    .expand(employeeJobCountEmployeeInternal);
                }

                let employeeJobRows: any[] = [];
                const employeeActiveExprCandidates = applicantsCountActiveFieldInternal
                  ? [`${applicantsCountActiveFieldInternal} eq 1`, `${applicantsCountActiveFieldInternal} eq true`]
                  : ['IsActive eq 1', 'IsActive eq true', 'isActive eq 1', 'isActive eq true'];
                const employeeJobFilters = [
                  ...employeeActiveExprCandidates.map((expr) => `(${filter}) and (${expr}) and (Status ne 'Draft')`),
                  `(${filter}) and (Status ne 'Draft')`,
                  ...employeeActiveExprCandidates.map((expr) => `(${filter}) and (${expr})`),
                  filter
                ];

                let employeeRowsFetched = false;
                for (const employeeFilter of employeeJobFilters) {
                  try {
                    employeeJobRows = await employeeJobQuery.filter(employeeFilter).top(5000)();
                    employeeRowsFetched = true;
                    break;
                  } catch {
                    // Try next candidate filter
                  }
                }
                if (!employeeRowsFetched) {
                  employeeJobRows = [];
                }
                employeeJobRows = (employeeJobRows || []).filter((r: any) => isEmployeeJobActiveForCount(r));
                console.log('[DynamicCRUD] Applicants enrichment: Employee Job candidate rows fetched', {
                  jobIds: chunk,
                  fetchedCount: (employeeJobRows || []).length,
                  sample: (employeeJobRows || []).slice(0, 5).map((r: any) => ({
                    rowId: Number(r?.Id),
                    jobId: Number(r?.JobIDId),
                    sampleKeys: Object.keys(r || {}).slice(0, 20)
                  }))
                });

                const countCandidates: Array<{
                  row: any;
                  jid: number;
                  assignmentKeys: Set<string>;
                  employeeJobKeys: string[];
                  isMatched: boolean;
                }> = [];
                for (const row of employeeJobRows) {
                  const jid = Number(row?.JobIDId);
                  if (!Number.isFinite(jid) || jid <= 0) continue;

                  const assignmentKeys = assignmentKeysByJob.get(jid);
                  if (!assignmentKeys?.size) continue;

                  const employeeJobKeys = getEmployeeJobJoinKeys(row);
                  countCandidates.push({
                    row,
                    jid,
                    assignmentKeys,
                    employeeJobKeys,
                    isMatched: employeeJobKeys.some(key => assignmentKeys.has(key))
                  });
                }

                if (applicantsCountPath.endsWith('/evaluationhome.aspx')) {
                  await prefetchUnmatchedEmployeeJobRows(countCandidates
                    .filter(candidate => !candidate.isMatched)
                    .map(candidate => Number(candidate.row?.Id)));
                }

                for (const candidate of countCandidates) {
                  const { row, jid, assignmentKeys } = candidate;
                  let { employeeJobKeys, isMatched } = candidate;

                  if (!isMatched) {
                    const rowId = Number(row?.Id);
                    const hydratedRow = await getHydratedEmployeeJobRow(rowId);
                    if (hydratedRow) {
                      employeeJobKeys = getEmployeeJobJoinKeys(hydratedRow);
                      isMatched = employeeJobKeys.some((key) => assignmentKeys.has(key));
                    }
                  }

                  if (!isMatched) {
                    if (unmatchedEmployeeJobDiagnostics.length < 15) {
                      unmatchedEmployeeJobDiagnostics.push({
                        rowId: Number(row?.Id),
                        jobId: jid,
                        employeeJobKeys: employeeJobKeys.slice(0, 10),
                        assignmentKeysSample: Array.from(assignmentKeys).slice(0, 10),
                        rowSampleKeys: Object.keys(row || {}).slice(0, 20)
                      });
                    }
                    continue;
                  }

                  const bucket = applicantsMap.get(jid) || new Set<string>();
                  bucket.add(`${jid}|ej:${Number(row?.Id)}`);
                  applicantsMap.set(jid, bucket);

                  const matchedIds = matchedEmployeeJobIdsByJob.get(jid) || new Set<number>();
                  matchedIds.add(Number(row?.Id));
                  matchedEmployeeJobIdsByJob.set(jid, matchedIds);
                }
              }

              if (unmatchedEmployeeJobDiagnostics.length > 0) {
                console.warn('[DynamicCRUD] Applicants enrichment: unmatched Employee Job diagnostics', {
                  count: unmatchedEmployeeJobDiagnostics.length,
                  sample: unmatchedEmployeeJobDiagnostics
                });
              }

              console.log('[DynamicCRUD] EvaluationHome applicants count: matched Employee Job rows', {
                jobs: jobIds,
                perJob: jobIds.map((jid) => ({
                  jobId: jid,
                  matchedEmployeeJobCount: (matchedEmployeeJobIdsByJob.get(jid) || new Set<number>()).size,
                  matchedEmployeeJobIds: Array.from(matchedEmployeeJobIdsByJob.get(jid) || []).slice(0, 20),
                  finalApplicantKeysCount: (applicantsMap.get(jid) || new Set<string>()).size
                }))
              });
            }

            allItems = allItems.map((it: any) => {
              const jid = Number(it?.Id || it?.ID);
              const count = (applicantsMap.get(jid) || new Set<string>()).size;
              const candidateLabel = this.state.isArabic
                ? `${count} ${count === 1 ? 'مرشح' : 'مرشحين'}`
                : `${count} ${count === 1 ? 'Candidate' : 'Candidates'}`;
              const buttonHtml = count > 0
                ? `<a href="${this.escapeHtml(buildApplicantsDetailsUrl(jid))}" class="btn btn-sm btn-outline-primary dahc-applicants-count-btn dahc-applicants-count-btn-active" data-applicants-count-btn="1" data-job-id="${jid}" title="${this.escapeHtml(candidateLabel)}">${this.escapeHtml(candidateLabel)}</a>`
                : `<button type="button" class="btn btn-sm btn-outline-secondary dahc-applicants-count-btn dahc-applicants-count-btn-disabled" data-applicants-count-btn="1" data-job-id="${jid}" disabled title="${this.escapeHtml(candidateLabel)}">${this.escapeHtml(candidateLabel)}</button>`;
              return {
                ...it,
                Applicants: count,
                ApplicantsCount: count,
                ApplicantsCountLabel: candidateLabel,
                ApplicantsCountButton: buttonHtml,
                ApplicantsDisplay: buttonHtml,
                ApplicantsUrl: buildApplicantsDetailsUrl(jid)
              };
            });

            console.log('[DynamicCRUD] EvaluationHome applicants count: final vacancy badge counts', {
              perJob: allItems.map((it: any) => ({
                jobId: Number(it?.Id || it?.ID),
                applicantsCount: Number(it?.ApplicantsCount || 0),
                applicants: Number(it?.Applicants || 0)
              }))
            });
          }
        } catch (e: any) {
          console.warn('[DynamicCRUD] Applicants enrichment failed:', e?.message || e);
          return null;
        }
        return allItems;
      };
      if (!showVacanciesBeforeCounts) allItems = await enrichApplicantCounts(allItems) ?? allItems;

      // EvaluationDetails.aspx: when "Assigned Items (Derived)" is enabled, restrict Employee Job rows to those
      // assigned to the current user (based on the configured assignments list).
      try {
        const isEvaluationDetailsPage = /evaluationdetails\.aspx$/i.test(String(window.location.pathname || ''));
        const isEmployeeJobList = String(itemsList || '').trim().toLowerCase() === 'employee job';
        const deriveEnabled = !!this.props.deriveVacanciesFromEmployeeJob;

        if (isEvaluationDetailsPage && isEmployeeJobList && deriveEnabled) {
          const assignmentsListTitle = String(this.props.deriveVacanciesEmployeeJobList || '').trim() || 'Evaluated Job';
          const assigneeFieldTitle = String(this.props.deriveVacanciesEmployeeJobAssigneeField || '').trim() || 'EvaluatorID';

          const assignmentList = targetSP.web.lists.getByTitle(assignmentsListTitle);

          let assignmentRows: any[] = [];

          const jobId = this.getJobIdFromUrl();
          const jobFilter = jobId !== null ? `(JobIDId eq ${jobId})` : '';

          // Detect if the assignments list has EmployeeJobID lookup (best join key)
          let hasEmployeeJobIdField = false;
          try {
            await assignmentList.fields.getByInternalNameOrTitle('EmployeeJobID').select('InternalName')();
            hasEmployeeJobIdField = true;
          } catch {
            hasEmployeeJobIdField = false;
          }

          // Detect EmployeeID field internal name/type on assignments list
          let employeeInternal = 'EmployeeID';
          let employeeIsLookup = false;
          try {
            const efi: any = await assignmentList.fields
              .getByInternalNameOrTitle('EmployeeID')
              .select('InternalName', 'TypeAsString', 'FieldTypeKind')();
            if (efi?.InternalName) employeeInternal = String(efi.InternalName);
            const et = String(efi?.TypeAsString || '').toLowerCase();
            employeeIsLookup = et === 'lookup' || et === 'lookupmulti' || Number(efi?.FieldTypeKind) === 7;
          } catch {
            // keep defaults
          }

          const employeeIdField = `${employeeInternal}Id`;

          // Determine if assignee field is multi and whether it is a SharePoint User field.
          let assigneeInternal = assigneeFieldTitle;
          let assigneeIsMulti = false;
          let assigneeIsUserField = false;
          try {
            const fi: any = await assignmentList.fields
              .getByInternalNameOrTitle(assigneeFieldTitle)
              .select('InternalName', 'TypeAsString', 'AllowMultipleValues', 'FieldTypeKind')();
            if (fi?.InternalName) assigneeInternal = String(fi.InternalName);
            const t = String(fi?.TypeAsString || '').toLowerCase();
            assigneeIsMulti = !!fi?.AllowMultipleValues || t === 'lookupmulti' || t === 'usermulti';
            assigneeIsUserField = t === 'user' || t === 'usermulti' || Number(fi?.FieldTypeKind) === 20;
          } catch {
            // keep defaults
          }

          // Resolve which id to filter by.
          // - If assignee field is a SharePoint user field -> use current SP user id.
          // - Otherwise -> use the configured lookup list id (e.g., Evaluators/Hiring Managers list) resolved by email.
          let filterId: number | null = null;
          try {
            if (assigneeIsUserField) {
              const u: any = await targetSP.web.currentUser.select('Id')();
              const uid = Number(u?.Id);
              filterId = Number.isFinite(uid) && uid > 0 ? uid : null;
            } else {
              const lookupListTitle = String(this.props.filterCurrentUserLookupList || '').trim();
              const lookupEmailField = String(this.props.filterCurrentUserLookupEmailField || '').trim();
              const lookupActiveField = String(this.props.filterCurrentUserLookupActiveField || '').trim();
              const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim();

              if (lookupListTitle && lookupEmailField && currentUserEmail) {
                let lookupRequest = targetSP.web.lists
                  .getByTitle(lookupListTitle)
                  .items
                  .select('Id', lookupEmailField);
                if (lookupActiveField) {
                  lookupRequest = lookupRequest.filter(`${lookupActiveField} eq 1`);
                }

                let lookupRows: any[] = [];
                try {
                  lookupRows = await lookupRequest
                    .filter(`${lookupEmailField} eq '${currentUserEmail.replace(/'/g, "''")}'`)
                    .top(5)();
                } catch {
                  lookupRows = await lookupRequest.top(2000)();
                  lookupRows = (lookupRows || []).filter(r => String(r?.[lookupEmailField] || '').trim().toLowerCase() === currentUserEmail.toLowerCase());
                }

                const lid = Number(lookupRows?.[0]?.Id);
                filterId = Number.isFinite(lid) && lid > 0 ? lid : null;
              }
            }
          } catch {
            filterId = null;
          }

          if (!filterId) {
            // If the assignee field is a lookup and user lookup list isn't configured, we can still
            // derive assignments by expanding the lookup and matching on current user's email/name.
            try {
              const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim().toLowerCase();
              const currentUserName = String(this.props.context?.pageContext?.user?.displayName || '').trim().toLowerCase();

              if (!assigneeIsUserField && (currentUserEmail || currentUserName)) {
                // Query assignments by JobID when possible, then client-side match evaluator lookup.
                let rows: any[] = [];
                try {
                  const select: string[] = hasEmployeeJobIdField
                    ? ['Id', 'JobIDId', 'EmployeeJobIDId', employeeInternal, employeeIdField]
                    : ['Id', 'JobIDId', employeeInternal, employeeIdField];

                  let q = assignmentList.items.select(...select);
                  if (employeeIsLookup) {
                    q = q.select(`${employeeInternal}/Id`, `${employeeInternal}/Title`, `${employeeInternal}/EmployeeID`).expand(employeeInternal);
                  }

                  // Some environments reject selecting non-existent subfields on lookup expansions.
                  // Try a richer select first, then fall back to a minimal Id/Title expansion.
                  const qBase = jobFilter ? q.filter(jobFilter) : q;
                  try {
                    rows = await qBase
                      .select(
                        `${assigneeInternal}/Id`,
                        `${assigneeInternal}/Title`,
                        `${assigneeInternal}/Email`,
                        `${assigneeInternal}/EMail`
                      )
                      .expand(assigneeInternal)
                      .top(5000)();
                  } catch {
                    rows = await qBase
                      .select(`${assigneeInternal}/Id`, `${assigneeInternal}/Title`)
                      .expand(assigneeInternal)
                      .top(5000)();
                  }
                } catch {
                  // ignore
                  rows = [];
                }

                const evaluatorMatchesCurrentUser = (v: any): boolean => {
                  if (!v) return false;
                  const candidates: string[] = [];
                  const add = (x: any) => {
                    const s = String(x || '').trim().toLowerCase();
                    if (s) candidates.push(s);
                  };
                  add(v?.Email);
                  add(v?.EMail);
                  add(v?.WorkEmail);
                  add(v?.Mail);
                  add(v?.Title);
                  add(v?.Name);
                  return candidates.some(c => (currentUserEmail && c === currentUserEmail) || (currentUserName && c === currentUserName));
                };

                rows = (rows || []).filter((r: any) => {
                  const ev = (r as any)?.[assigneeInternal];
                  if (Array.isArray(ev)) return ev.some(evaluatorMatchesCurrentUser);
                  return evaluatorMatchesCurrentUser(ev);
                });

                if (rows.length === 0) {
                  console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: cannot resolve filter id and no matching assignments found by expanded assignee lookup; showing none', {
                    assignmentsListTitle,
                    assigneeFieldTitle,
                    assigneeIsUserField,
                    jobId,
                    currentUserEmail: currentUserEmail || null,
                    currentUserName: currentUserName || null
                  });
                  allItems = [];
                } else {
                  assignmentRows = rows;
                }
              } else {
                console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: cannot resolve filter id; showing none', {
                  assignmentsListTitle,
                  assigneeFieldTitle,
                  assigneeIsUserField
                });
                allItems = [];
              }
            } catch {
              console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: cannot resolve filter id; showing none', {
                assignmentsListTitle,
                assigneeFieldTitle,
                assigneeIsUserField
              });
              allItems = [];
            }

          }

          // Prefer server-side filter when we have a filterId; otherwise we may already have assignmentRows from fallback.
          if (filterId) {
            const assigneeFilter = assigneeIsMulti
              ? `${assigneeInternal}Id/any(x: x eq ${filterId})`
              : `${assigneeInternal}Id eq ${filterId}`;
            const selectFields = hasEmployeeJobIdField
              ? ['Id', 'EmployeeJobIDId', 'JobIDId', employeeInternal, employeeIdField]
              : ['Id', 'JobIDId', employeeInternal, employeeIdField];

            try {
              const combined = jobFilter ? `(${assigneeFilter}) and ${jobFilter}` : assigneeFilter;
              let q = assignmentList.items.select(...selectFields);
              if (employeeIsLookup) {
                q = q.select(`${employeeInternal}/Id`, `${employeeInternal}/Title`, `${employeeInternal}/EmployeeID`).expand(employeeInternal);
              }
              try {
                assignmentRows = await q.filter(combined).top(5000)();
              } catch (inner: any) {
                const msg = String(inner?.message || inner || '').toLowerCase();
                if (hasEmployeeJobIdField && msg.includes('employeejobid')) {
                  // Field doesn't exist or can't be queried; retry without it.
                  hasEmployeeJobIdField = false;
                  const safeSelectFields = ['Id', 'JobIDId', employeeInternal, employeeIdField];
                  let q2 = assignmentList.items.select(...safeSelectFields);
                  if (employeeIsLookup) {
                    q2 = q2.select(`${employeeInternal}/Id`, `${employeeInternal}/Title`, `${employeeInternal}/EmployeeID`).expand(employeeInternal);
                  }
                  assignmentRows = await q2.filter(combined).top(5000)();
                } else {
                  throw inner;
                }
              }
            } catch (e: any) {
              console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: server-side filter failed; falling back to client-side', {
                message: String(e?.message || e),
                assigneeFilter,
                jobFilter
              });
              try {
                // Client-side fallback must still filter by assignee; for multi-lookups some tenants reject any(...)
                // so we expand the lookup and filter in JS.
                // IMPORTANT: Never select EmployeeJobIDId in fallback since it often doesn't exist.
                const safeSelectFields = ['Id', 'JobIDId', employeeInternal, employeeIdField];

                let q = assignmentList.items;
                // Apply JobID filter server-side (without the rejected any() assignee filter)
                if (jobFilter) q = q.filter(jobFilter);

                // IMPORTANT: When selecting lookup subfields, SharePoint requires the lookup to be included in $expand.
                // We must expand BOTH EmployeeID and EvaluatorID together (calling expand twice can overwrite).
                const expandFields = employeeIsLookup ? [employeeInternal, assigneeInternal] : [assigneeInternal];

                try {
                  const selectFields = employeeIsLookup
                    ? [
                      'Id',
                      'JobIDId',
                      employeeIdField,
                      `${employeeInternal}/Id`,
                      `${employeeInternal}/Title`,
                      `${employeeInternal}/EmployeeID`,
                      `${assigneeInternal}/Id`,
                      `${assigneeInternal}/Title`,
                      `${assigneeInternal}/Email`,
                      `${assigneeInternal}/EMail`
                    ]
                    : [
                      ...safeSelectFields,
                      `${assigneeInternal}/Id`,
                      `${assigneeInternal}/Title`,
                      `${assigneeInternal}/Email`,
                      `${assigneeInternal}/EMail`
                    ];

                  assignmentRows = await q
                    .select(...selectFields)
                    .expand(...expandFields)
                    .top(5000)();
                } catch (e1: any) {
                  console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: fallback query (rich select) failed; retrying minimal', {
                    message: String(e1?.message || e1),
                    jobFilter: jobFilter || null,
                    safeSelectFields
                  });
                  try {
                    const minimalSelectFields = employeeIsLookup
                      ? [
                        'Id',
                        'JobIDId',
                        employeeIdField,
                        `${employeeInternal}/Id`,
                        `${employeeInternal}/Title`,
                        `${employeeInternal}/EmployeeID`,
                        `${assigneeInternal}/Id`,
                        `${assigneeInternal}/Title`
                      ]
                      : [...safeSelectFields, `${assigneeInternal}/Id`, `${assigneeInternal}/Title`];

                    assignmentRows = await q
                      .select(...minimalSelectFields)
                      .expand(...expandFields)
                      .top(5000)();
                  } catch (e2: any) {
                    console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: fallback query (minimal select) failed; last-resort retry without EmployeeID expansion', {
                      message: String(e2?.message || e2),
                      jobFilter: jobFilter || null
                    });
                    // Last resort: do not select EmployeeID field or expand it (SharePoint rejects it)
                    // Only select EmployeeIDId (the lookup id) and expand EvaluatorID
                    let q3 = assignmentList.items;
                    if (jobFilter) q3 = q3.filter(jobFilter);
                    assignmentRows = await q3
                      .select(
                        'Id',
                        'JobIDId',
                        employeeIdField,
                        `${assigneeInternal}/Id`,
                        `${assigneeInternal}/Title`
                      )
                      .expand(assigneeInternal)
                      .top(5000)();
                  }
                }

                console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: fallback raw assignmentRows', {
                  count: (assignmentRows || []).length,
                  sample: (assignmentRows || []).slice(0, 3).map((r: any) => ({
                    Id: r?.Id,
                    JobIDId: r?.JobIDId,
                    EmployeeIDId: (r as any)?.[employeeIdField],
                    EmployeeID: (r as any)?.[employeeInternal],
                    EvaluatorID: (r as any)?.[assigneeInternal]
                  }))
                });

                const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim().toLowerCase();
                const currentUserName = String(this.props.context?.pageContext?.user?.displayName || '').trim().toLowerCase();

                const assigneeMatches = (x: any): boolean => {
                  if (!x) return false;
                  if (Number.isFinite(Number(filterId)) && Number(x?.Id) === Number(filterId)) return true;

                  const candidates: string[] = [];
                  const add = (v: any) => {
                    const s = String(v || '').trim().toLowerCase();
                    if (s) candidates.push(s);
                  };

                  // Common fields for user-like lookup items (may vary by list)
                  add(x?.Email);
                  add(x?.EMail);
                  add(x?.UserPrincipalName);
                  add(x?.LoginName);

                  // Common fields for custom lookup lists
                  add(x?.Title);
                  add(x?.Name);

                  return candidates.some(c => (currentUserEmail && c === currentUserEmail) || (currentUserName && c === currentUserName));
                };

                // Narrow by current assignee (id OR email/name)
                const beforeAssignee = (assignmentRows || []).length;
                assignmentRows = (assignmentRows || []).filter((r: any) => {
                  const v = (r as any)?.[assigneeInternal];
                  if (assigneeIsMulti && Array.isArray(v)) return v.some(assigneeMatches);
                  return assigneeMatches(v);
                });

                console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: fallback after assignee match', {
                  before: beforeAssignee,
                  after: (assignmentRows || []).length,
                  filterId,
                  currentUserEmail: currentUserEmail || null,
                  currentUserName: currentUserName || null,
                  sampleEvaluator: (assignmentRows || []).slice(0, 3).map((r: any) => (r as any)?.[assigneeInternal])
                });
              } catch {
                assignmentRows = [];
              }
            }

            // Client-side narrowing if we had to fetch all (only applies to server-side filterId path)
            if (filterId && assignmentRows.length > 0 && jobId !== null) {
              assignmentRows = assignmentRows.filter((r: any) => Number(r?.JobIDId) === jobId);
            }
          }

          // Apply join filtering for both paths (server-side filterId OR fallback expanded lookup).
          console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: assignmentRows summary', {
            assignmentsListTitle,
            assigneeFieldTitle,
            assigneeInternal,
            assigneeIsMulti,
            filterId,
            jobId,
            hasEmployeeJobIdField,
            employeeInternal,
            employeeIdField,
            employeeIsLookup,
            assignmentRowsCount: (assignmentRows || []).length,
            assignmentRowsSample: (assignmentRows || []).slice(0, 2)
          });

          if (assignmentRows.length === 0) {
            allItems = [];
          } else if (hasEmployeeJobIdField) {
            const allowedEmployeeJobIds = new Set<number>(
              assignmentRows
                .map((r: any) => Number(r?.EmployeeJobIDId))
                .filter((n: any) => Number.isFinite(n) && n > 0)
            );

            console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: allowedEmployeeJobIds', {
              count: allowedEmployeeJobIds.size,
              sample: Array.from(allowedEmployeeJobIds).slice(0, 10)
            });

            allItems = (Array.isArray(allItems) ? allItems : []).filter((it: any) => allowedEmployeeJobIds.has(Number(it?.Id)));
          } else {
            const getEmployeeJobLookupId = (it: any): number => Number(it?.JobIDId ?? it?.JobIdId ?? it?.__JobLookupId);
            const getEmployeeLookupId = (it: any): number => Number((it as any)?.EmployeeIDId ?? (it as any)?.EmployeeIdId ?? (it as any)?.EmployeeID?.Id ?? (it as any)?.EmployeeId?.Id);
            const getEmployeeJoinText = (it: any): string => {
              const objectValue = (it as any)?.EmployeeID ?? (it as any)?.EmployeeId;
              if (objectValue && typeof objectValue === 'object') {
                const fromLookup = String(objectValue?.EmployeeID || objectValue?.EmployeeId || objectValue?.Title || objectValue?.Name || '').trim();
                if (fromLookup) return fromLookup;
              }

              const direct = String((it as any)?.EmployeeID ?? (it as any)?.EmployeeId ?? '').trim();
              if (direct && direct !== '[object Object]') return direct;

              const fallback = String(this.getEmployeeIdFromObj(it) || '').trim();
              return fallback;
            };

            const currentEmployeeJobRows = Array.isArray(allItems) ? allItems : [];
            const unresolvedEmployeeJobIds = currentEmployeeJobRows
              .filter((it: any) => {
                const jobLookupId = getEmployeeJobLookupId(it);
                const employeeLookupId = getEmployeeLookupId(it);
                const employeeJoinText = getEmployeeJoinText(it);
                return !(Number.isFinite(jobLookupId) && jobLookupId > 0 && ((Number.isFinite(employeeLookupId) && employeeLookupId > 0) || !!employeeJoinText));
              })
              .map((it: any) => Number(it?.Id))
              .filter((id: any) => Number.isFinite(id) && id > 0);

            if (unresolvedEmployeeJobIds.length > 0) {
              const employeeJobList = targetSP.web.lists.getByTitle(itemsList);
              const hydratedRows = new Map<number, any>();

              await Promise.all(Array.from(new Set(unresolvedEmployeeJobIds)).map(async (id: number) => {
                try {
                  const full: any = await employeeJobList.items.getById(id).select('*')();
                  const normalizedFull = this.normalizeItemFields(full, itemsList);
                  const hydratedJobLookupId = Number(full?.JobIDId ?? full?.JobIdId ?? full?.JobID?.Id ?? full?.JobId?.Id ?? normalizedFull?.__JobLookupId);
                  const hydratedEmployeeLookupId = Number(full?.EmployeeIDId ?? full?.EmployeeIdId ?? full?.EmployeeID?.Id ?? full?.EmployeeId?.Id);
                  const hydratedEmployeeText = String(
                    full?.EmployeeID?.EmployeeID ??
                    full?.EmployeeID?.EmployeeId ??
                    full?.EmployeeID?.Title ??
                    full?.EmployeeId?.EmployeeID ??
                    full?.EmployeeId?.EmployeeId ??
                    full?.EmployeeId?.Title ??
                    normalizedFull?.EmployeeID ??
                    normalizedFull?.EmployeeId ??
                    this.getEmployeeIdFromObj(full) ?? ''
                  ).trim();

                  hydratedRows.set(id, {
                    ...normalizedFull,
                    __JobLookupId: Number.isFinite(hydratedJobLookupId) && hydratedJobLookupId > 0 ? hydratedJobLookupId : normalizedFull?.__JobLookupId,
                    EmployeeIDId: Number.isFinite(hydratedEmployeeLookupId) && hydratedEmployeeLookupId > 0 ? hydratedEmployeeLookupId : normalizedFull?.EmployeeIDId,
                    EmployeeIdId: Number.isFinite(hydratedEmployeeLookupId) && hydratedEmployeeLookupId > 0 ? hydratedEmployeeLookupId : normalizedFull?.EmployeeIdId,
                    EmployeeID: hydratedEmployeeText || normalizedFull?.EmployeeID || normalizedFull?.EmployeeId || ''
                  });
                } catch (hydrateErr: any) {
                  console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: failed to hydrate Employee Job row for join keys', {
                    id,
                    message: String(hydrateErr?.message || hydrateErr)
                  });
                }
              }));

              if (hydratedRows.size > 0) {
                allItems = currentEmployeeJobRows.map((it: any) => {
                  const id = Number(it?.Id);
                  if (!Number.isFinite(id) || !hydratedRows.has(id)) return it;
                  return { ...it, ...hydratedRows.get(id) };
                });

                console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: hydrated Employee Job join fields', {
                  requested: Array.from(new Set(unresolvedEmployeeJobIds)).length,
                  resolved: hydratedRows.size
                });
              }
            }

            const allowedKeys = new Set<string>();
            (assignmentRows || []).forEach((r: any) => {
              const j = Number(r?.JobIDId);
              const empId = Number((r as any)?.[employeeIdField]);
              const empTextFromField = String((r as any)?.[employeeInternal] || '').trim();
              const empTextFromLookup = employeeIsLookup
                ? (String((r as any)?.[employeeInternal]?.EmployeeID || '').trim() || String((r as any)?.[employeeInternal]?.Title || '').trim())
                : '';
              const empText = empTextFromLookup || empTextFromField;
              if (!Number.isFinite(j) || j <= 0) return;
              if (Number.isFinite(empId) && empId > 0) {
                allowedKeys.add(`${j}|id:${empId}`);
              }
              if (empText) {
                allowedKeys.add(`${j}|txt:${empText}`);
              }
            });

            console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: allowedKeys', {
              count: allowedKeys.size,
              sample: Array.from(allowedKeys).slice(0, 10)
            });

            if (allowedKeys.size === 0) {
              console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter: no join keys found on assignments list; skipping Employee Job filtering', {
                assignmentsListTitle,
                assigneeFieldTitle,
                jobId,
                assignmentRowsSample: (assignmentRows || []).slice(0, 1)
              });
            } else {
              console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: Employee Job sample before filtering', {
                employeeJobCount: (Array.isArray(allItems) ? allItems : []).length,
                sample: (Array.isArray(allItems) ? allItems : []).slice(0, 1),
                firstItemKeys: (Array.isArray(allItems) && allItems.length > 0) ? Object.keys(allItems[0]) : []
              });

              allItems = (Array.isArray(allItems) ? allItems : []).filter((it: any) => {
                const j = getEmployeeJobLookupId(it);
                const itEmpId = getEmployeeLookupId(it);
                const itEmpText = getEmployeeJoinText(it);
                if (Number.isFinite(itEmpId) && itEmpId > 0) {
                  return allowedKeys.has(`${j}|id:${itEmpId}`);
                }
                if (itEmpText) {
                  return allowedKeys.has(`${j}|txt:${itEmpText}`);
                }
                return false;
              });

              console.log('[DynamicCRUD] EvaluationDetails derive-assigned filter: Employee Job count after filtering', {
                count: (Array.isArray(allItems) ? allItems : []).length
              });
            }
          }
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] EvaluationDetails derive-assigned filter failed:', e?.message || e);
      }

      // EvaluationDetails.aspx: enrich Employee Job rows with AverageScore from "Evaluated Job" list
      try {
        const isEvaluationDetailsPage = /evaluationdetails\.aspx$/i.test(String(window.location.pathname || ''));
        if (isEvaluationDetailsPage && String(itemsList || '').trim().toLowerCase() === 'employee job') {
          const rows = Array.isArray(allItems) ? allItems : [];

          const normalizeEmpKey = (v: any): string => {
            if (v === null || v === undefined) return '';
            if (typeof v === 'number') return Number.isFinite(v) ? String(v) : '';
            if (typeof v === 'string') return String(v).trim();
            if (typeof v === 'object') {
              const id = (v as any)?.Id ?? (v as any)?.ID;
              if (Number.isFinite(Number(id)) && Number(id) > 0) return String(Number(id));
              const t = (v as any)?.Title ?? (v as any)?.Name ?? (v as any)?.EmployeeID;
              return t === null || t === undefined ? '' : String(t).trim();
            }
            return String(v).trim();
          };

          const tryGetEmployeeNumberFromLookup = (v: any): string => {
            try {
              if (!v || typeof v !== 'object') return '';
              const num = (v as any)?.EmployeeID;
              if (num === null || num === undefined) return '';
              return String(num).trim();
            } catch {
              return '';
            }
          };

          // Keep the submitted evaluation editable until it is assigned to an approver.
          const buildEvaluationFormUrl = (evaluatedJobItemId: number, approverAssigned: boolean): string => {
            try {
              const u = new URL(window.location.href);
              const parts = u.pathname.split('/').filter(Boolean);
              if (parts.length > 0) {
                parts[parts.length - 1] = 'EvaluationForm.aspx';
                u.pathname = `/${parts.join('/')}`;
              } else {
                u.pathname = '/EvaluationForm.aspx';
              }

              // Check if we're on JobApplicants page to add JobApp parameter
              const currentPage = window.location.pathname.toLowerCase();
              const isJobApplicantsPage = currentPage.includes('jobapplicants.aspx');
              const jobIdParam = new URLSearchParams(window.location.search).get('JobID');

              if (isJobApplicantsPage && jobIdParam) {
                u.search = approverAssigned
                  ? `?FormID=${evaluatedJobItemId}&JobApp=${jobIdParam}`
                  : `?EvalID=${evaluatedJobItemId}&JobApp=${jobIdParam}`;
              } else {
                u.search = approverAssigned ? `?FormID=${evaluatedJobItemId}` : `?EvalID=${evaluatedJobItemId}`;
              }

              u.hash = '';
              return u.toString();
            } catch {
              const currentPage = window.location.pathname.toLowerCase();
              const isJobApplicantsPage = currentPage.includes('jobapplicants.aspx');
              const jobIdParam = new URLSearchParams(window.location.search).get('JobID');

              if (isJobApplicantsPage && jobIdParam) {
                return approverAssigned
                  ? `EvaluationForm.aspx?FormID=${evaluatedJobItemId}&JobApp=${jobIdParam}`
                  : `EvaluationForm.aspx?EvalID=${evaluatedJobItemId}&JobApp=${jobIdParam}`;
              }
              return approverAssigned ? `EvaluationForm.aspx?FormID=${evaluatedJobItemId}` : `EvaluationForm.aspx?EvalID=${evaluatedJobItemId}`;
            }
          };

          const hasAssignedLookupValue = (value: any): boolean => {
            if (value === null || value === undefined || value === '') return false;
            if (Array.isArray(value)) return value.some(hasAssignedLookupValue);
            if (typeof value === 'object') {
              if (Array.isArray(value.results)) return value.results.some(hasAssignedLookupValue);
              const id = Number(value.Id ?? value.ID ?? value.lookupId);
              if (Number.isFinite(id) && id > 0) return true;
              return Boolean(String(value.Title ?? value.LookupValue ?? '').trim());
            }
            const text = String(value).trim();
            if (!text) return false;
            const id = Number(text);
            return Number.isFinite(id) ? id > 0 : true;
          };
          const hasApproverAssignment = (item: any): boolean => (
            hasAssignedLookupValue(item?.ApproverId)
            || hasAssignedLookupValue(item?.ApproverIDId)
            || hasAssignedLookupValue(item?.Approver)
          );

          const normalizeFormTypeKey = (raw: any): string => {
            const v = String(raw || '').trim();
            const lower = v.toLowerCase();
            if (lower === 'physicians' || lower === 'physician') return 'Physician';
            if (lower === 'managerial') return 'Managerial';
            if (lower === 'professional') return 'Professional';
            return v;
          };

          const computeBcScore = (item: any): number | null => {
            try {
              if (!item || typeof item !== 'object') return null;
              let total = 0;
              let found = false;
              const isBcKey = (k: string): boolean => {
                const key = String(k || '').trim();
                if (/^BC\d+$/i.test(key)) return true;
                if (/^_x0042_C\d+$/i.test(key)) return true;
                if (/^OData__x0042_C\d+$/i.test(key)) return true;
                return false;
              };
              Object.keys(item).forEach((k) => {
                if (!isBcKey(k)) return;
                const n = Number((item as any)[k]);
                if (!Number.isFinite(n)) return;
                total += n;
                found = true;
              });
              return found ? total : null;
            } catch {
              return null;
            }
          };

          const keys: { jobId: number; employeeId: string }[] = [];
          const seen = new Set<string>();

          rows.forEach((r: any) => {
            const jobId = Number(r?.JobIDId ?? r?.JobIdId ?? r?.__JobLookupId);
            const employeeLookupId = normalizeEmpKey((r as any)?.EmployeeIDId ?? (r as any)?.EmployeeIdId);
            const employeeNumber = normalizeEmpKey(r?.EmployeeID);
            if (!Number.isFinite(jobId) || jobId <= 0) return;
            // We support two join keys:
            // 1) Lookup id (EmployeeIDId) if present
            // 2) Employee number text stored on Employee Job (EmployeeID)
            const k1 = employeeLookupId ? `${jobId}|id:${employeeLookupId}` : '';
            const k2 = employeeNumber ? `${jobId}|num:${employeeNumber}` : '';
            const candidateKeys = [k1, k2].filter(Boolean);
            if (candidateKeys.length === 0) return;

            // Store a single representative key record (we only use jobIdsForEval from keys)
            const rep = candidateKeys[0];
            if (!seen.has(rep)) {
              seen.add(rep);
              keys.push({ jobId, employeeId: rep });
            }
          });

          if (keys.length > 0) {
            const currentUserEmail = String(this.props.context?.pageContext?.user?.email || '').trim();
            const evaluatorListName = String(this.props.filterCurrentUserLookupList || '').trim() || 'Evaluators';
            const evaluatorEmailField = String(this.props.filterCurrentUserLookupEmailField || '').trim() || 'Email';
            let currentEvaluatorId: number | null = null;
            if (currentUserEmail) {
              const evaluatorList = targetSP.web.lists.getByTitle(evaluatorListName);
              let evaluatorRows: any[] = [];
              try {
                evaluatorRows = await evaluatorList.items
                  .select('Id', evaluatorEmailField)
                  .filter(`${evaluatorEmailField} eq '${currentUserEmail.replace(/'/g, "''")}'`)
                  .top(5)();
              } catch {
                evaluatorRows = await evaluatorList.items.select('Id', evaluatorEmailField).top(5000)();
              }
              const currentEvaluator = (evaluatorRows || []).find((item: any) =>
                String(item?.[evaluatorEmailField] || '').trim().toLowerCase() === currentUserEmail.toLowerCase()
              );
              const id = Number(currentEvaluator?.Id);
              currentEvaluatorId = Number.isFinite(id) && id > 0 ? id : null;
            }

            let evaluatorInternal = 'EvaluatorID';
            try {
              const fieldInfo: any = await targetSP.web.lists
                .getByTitle('Evaluated Job')
                .fields.getByInternalNameOrTitle('EvaluatorID')
                .select('InternalName')();
              if (fieldInfo?.InternalName) evaluatorInternal = String(fieldInfo.InternalName);
            } catch {
              // Keep the standard field name.
            }
            const evaluatorIdField = `${evaluatorInternal}Id`;

            const jobIdsForEval = Array.from(new Set(keys.map(k => k.jobId)));
            const evaluatedListName = 'Evaluated Job';
            const allEvalRows: any[] = [];
            const chunkSize = 40;
            for (let i = 0; i < jobIdsForEval.length; i += chunkSize) {
              const chunk = jobIdsForEval.slice(i, i + chunkSize);
              const filter = chunk.map(id => `JobIDId eq ${id}`).join(' or ');
              const evalRows = await targetSP.web.lists
                .getByTitle(evaluatedListName)
                .items
                .select(
                  '*',
                  'Id',
                  'JobIDId',
                  'EmployeeID',
                  'EmployeeIDId',
                  'EmployeeID/Id',
                  'EmployeeID/Title',
                  'EmployeeID/EmployeeID',
                  'Score',
                  'FormType',
                  'IsSubmitted',
                  evaluatorIdField,
                  `${evaluatorInternal}/Id`
                )
                .expand('EmployeeID', evaluatorInternal)
                .filter(filter)
                .top(5000)();
              (evalRows || []).forEach((x: any) => allEvalRows.push(x));
            }

            const agg = new Map<string, { sum: number; count: number }>();
            const maxByKey = new Map<string, number>();
            const latestEvalIdByKey = new Map<string, number>();
            (allEvalRows || []).forEach((x: any) => {
              const jobId = Number(x?.JobIDId);
              const employeeLookupId = normalizeEmpKey((x as any)?.EmployeeIDId ?? (x as any)?.EmployeeID?.Id);
              const employeeNumber = tryGetEmployeeNumberFromLookup((x as any)?.EmployeeID) || normalizeEmpKey((x as any)?.EmployeeID);
              const rawScore = Number(x?.Score);
              if (!Number.isFinite(jobId) || jobId <= 0) return;
              if (!employeeLookupId && !employeeNumber) return;

              const evaluatorValue = x?.[evaluatorIdField] ?? x?.[evaluatorInternal];
              const evaluatorValues = Array.isArray(evaluatorValue)
                ? evaluatorValue
                : (Array.isArray(evaluatorValue?.results) ? evaluatorValue.results : [evaluatorValue]);
              const resolvedEvaluatorId = currentEvaluatorId;
              const belongsToCurrentEvaluator = resolvedEvaluatorId !== null && evaluatorValues.some((value: any) => {
                const id = Number(value && typeof value === 'object' ? (value.Id ?? value.ID) : value);
                return Number.isFinite(id) && id === resolvedEvaluatorId;
              });
              const evalId = Number(x?.Id);
              const isSubmittedValue = x?.IsSubmitted;
              const isSubmitted = isSubmittedValue === true
                || isSubmittedValue === 1
                || String(isSubmittedValue ?? '').trim().toLowerCase() === 'true'
                || String(isSubmittedValue ?? '').trim() === '1';
              const formTypeKey = normalizeFormTypeKey((x as any)?.FormType);
              const maxScore = formTypeKey === 'Physician' ? 50 : (formTypeKey === 'Managerial' ? 60 : 35);
              const score = Number.isFinite(rawScore) ? rawScore : (computeBcScore(x) ?? NaN);

              const pushRecord = (k: string): void => {
                if (belongsToCurrentEvaluator && Number.isFinite(evalId) && evalId > 0) {
                  const previousEvalId = latestEvalIdByKey.get(k);
                  if (!previousEvalId || evalId > previousEvalId) latestEvalIdByKey.set(k, evalId);
                }
                if (!isSubmitted || !Number.isFinite(score)) return;

                const cur = agg.get(k) || { sum: 0, count: 0 };
                cur.sum += score;
                cur.count += 1;
                agg.set(k, cur);
                if (!maxByKey.has(k)) maxByKey.set(k, maxScore);
              };

              if (employeeLookupId) pushRecord(`${jobId}|id:${employeeLookupId}`);
              if (employeeNumber) pushRecord(`${jobId}|num:${employeeNumber}`);
            });

            allItems = rows.map((r: any) => {
              const jobId = Number(r?.JobIDId ?? r?.JobIdId ?? r?.__JobLookupId);
              const employeeLookupId = normalizeEmpKey((r as any)?.EmployeeIDId ?? (r as any)?.EmployeeIdId);
              const employeeNumber = normalizeEmpKey(r?.EmployeeID);
              const kId = employeeLookupId ? `${jobId}|id:${employeeLookupId}` : '';
              const kNum = employeeNumber ? `${jobId}|num:${employeeNumber}` : '';
              const a = (kId && agg.get(kId)) || (kNum && agg.get(kNum)) || undefined;
              const maxScore = (kId && maxByKey.get(kId)) || (kNum && maxByKey.get(kNum)) || 60;
              const avg = a && a.count > 0 ? (a.sum / a.count) : null;
              const evalId = (kId && latestEvalIdByKey.get(kId)) || (kNum && latestEvalIdByKey.get(kNum)) || null;
              const approverAssigned = hasApproverAssignment(r);
              const evaluationFormUrl = evalId ? buildEvaluationFormUrl(evalId, approverAssigned) : '';
              return {
                ...r,
                AverageScore: avg === null ? `0/${maxScore}` : `${Math.round(avg * 100) / 100}/${maxScore}`,
                EvaluationFormUrl: evaluationFormUrl,
                __EvaluatedJobId: evalId
              };
            });
          } else {
            // No valid keys, set default AverageScore for all items
            allItems = rows.map((r: any) => ({
              ...r,
              AverageScore: '0/60',
              EvaluationFormUrl: '',
              __EvaluatedJobId: null
            }));
          }
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] EvaluationDetails AverageScore enrichment failed:', e?.message || e);
      }

      // ApproverDetails.aspx: enrich Employee Job rows with AverageScore from "Evaluated Job" list
      try {
        const isApproverDetailsPage = /approverdetails\.aspx$/i.test(String(window.location.pathname || ''));
        if (isApproverDetailsPage && String(itemsList || '').trim().toLowerCase() === 'employee job') {
          const rows = Array.isArray(allItems) ? allItems : [];

          const buildEvaluationFormUrl = (evaluatedJobItemId: number): string => {
            try {
              const u = new URL(window.location.href);
              const parts = u.pathname.split('/').filter(Boolean);
              if (parts.length > 0) {
                parts[parts.length - 1] = 'EvaluationForm.aspx';
                u.pathname = `/${parts.join('/')}`;
              } else {
                u.pathname = '/EvaluationForm.aspx';
              }

              // ApproverDetails always adds Source=Approver for breadcrumb
              const jobIdParam = new URLSearchParams(window.location.search).get('JobID');
              const params = new URLSearchParams();
              params.set('FormID', String(evaluatedJobItemId));
              params.set('Source', 'Approver');
              if (jobIdParam) {
                params.set('JobID', jobIdParam);
              }

              u.search = `?${params.toString()}`;
              u.hash = '';
              return u.toString();
            } catch {
              const jobIdParam = new URLSearchParams(window.location.search).get('JobID');
              const params = new URLSearchParams();
              params.set('FormID', String(evaluatedJobItemId));
              params.set('Source', 'Approver');
              if (jobIdParam) {
                params.set('JobID', jobIdParam);
              }
              return `EvaluationForm.aspx?${params.toString()}`;
            }
          };

          const normalizeFormTypeKey = (raw: any): string => {
            const v = String(raw || '').trim();
            const lower = v.toLowerCase();
            if (lower === 'physicians' || lower === 'physician') return 'Physician';
            if (lower === 'managerial') return 'Managerial';
            if (lower === 'professional') return 'Professional';
            return v;
          };

          const normalizeEmpKey = (v: any): string => {
            if (v === null || v === undefined) return '';
            if (typeof v === 'number') return Number.isFinite(v) ? String(v) : '';
            if (typeof v === 'string') return v.trim();
            if (typeof v === 'object') {
              const id = v.Id ?? v.ID;
              if (Number.isFinite(Number(id)) && Number(id) > 0) return String(Number(id));
              const value = v.Title ?? v.Name ?? v.EmployeeID;
              return value === null || value === undefined ? '' : String(value).trim();
            }
            return String(v).trim();
          };

          const tryGetEmployeeNumberFromLookup = (v: any): string => {
            if (!v || typeof v !== 'object') return '';
            const employeeNumber = v.EmployeeID;
            return employeeNumber === null || employeeNumber === undefined ? '' : String(employeeNumber).trim();
          };

          const jobIdFromUrl = this.getJobIdFromUrl();
          const rowJobIds = Array.from(new Set(
            rows
              .map((r: any) => Number(r?.JobIDId ?? r?.JobIdId ?? r?.__JobLookupId))
              .filter((n: any) => Number.isFinite(n) && n > 0)
          )) as number[];
          const jobIdsForEval = (jobIdFromUrl && Number.isFinite(jobIdFromUrl) && jobIdFromUrl > 0)
            ? [jobIdFromUrl]
            : rowJobIds;

          if (jobIdsForEval.length > 0) {
            const evaluatedListName = 'Evaluated Job';
            const allEvalRows: any[] = [];
            const chunkSize = 40;
            for (let i = 0; i < jobIdsForEval.length; i += chunkSize) {
              const chunk = jobIdsForEval.slice(i, i + chunkSize);
              const filter = chunk.map(id => `JobIDId eq ${id}`).join(' or ');
              const evalRows = await targetSP.web.lists
                .getByTitle(evaluatedListName)
                .items
                .select(
                  '*',
                  'Id',
                  'JobIDId',
                  'EmployeeID',
                  'EmployeeIDId',
                  'EmployeeID/Id',
                  'EmployeeID/Title',
                  'EmployeeID/EmployeeID',
                  'Score',
                  'FormType',
                  'IsSubmitted',
                  'EvaluatorIDId'
                )
                .expand('EmployeeID')
                .filter(filter)
                .top(5000)();
              (evalRows || []).forEach((x: any) => allEvalRows.push(x));
            }

            const isSubmittedTrue = (v: any): boolean => {
              if (v === true || v === 1 || v === '1') return true;
              const s = String(v ?? '').trim().toLowerCase();
              return s === 'true' || s === 'yes';
            };

            const toLookupIds = (value: any): number[] => {
              if (value === null || value === undefined) return [];
              if (Array.isArray(value)) {
                const ids: number[] = [];
                value.forEach((entry: any) => ids.push(...toLookupIds(entry)));
                return ids;
              }
              if (typeof value === 'object') {
                if (Array.isArray(value.results)) {
                  const ids: number[] = [];
                  value.results.forEach((entry: any) => ids.push(...toLookupIds(entry)));
                  return ids;
                }
                const id = Number(value.Id ?? value.ID ?? value.lookupId);
                return Number.isFinite(id) && id > 0 ? [id] : [];
              }
              const id = Number(value);
              return Number.isFinite(id) && id > 0 ? [id] : [];
            };

            const evaluationActionByEmployee = new Map<string, {
              evaluatorIds: Set<number>;
              evaluationIds: Set<number>;
            }>();
            (allEvalRows || []).forEach((x: any) => {
              const jobId = Number(x?.JobIDId);
              if (!Number.isFinite(jobId) || jobId <= 0) return;

              const employeeLookupId = normalizeEmpKey(x?.EmployeeIDId ?? x?.EmployeeID?.Id);
              const employeeNumber = tryGetEmployeeNumberFromLookup(x?.EmployeeID) || normalizeEmpKey(x?.EmployeeID);
              if (!employeeLookupId && !employeeNumber) return;

              const evaluatorIds = Array.from(new Set<number>([
                ...toLookupIds(x?.EvaluatorIDId),
                ...toLookupIds(x?.EvaluatorID)
              ]));
              const evaluationId = Number(x?.Id);
              const addActionInfo = (key: string): void => {
                const info = evaluationActionByEmployee.get(key) || {
                  evaluatorIds: new Set<number>(),
                  evaluationIds: new Set<number>()
                };
                evaluatorIds.forEach((id) => info.evaluatorIds.add(id));
                if (Number.isFinite(evaluationId) && evaluationId > 0) info.evaluationIds.add(evaluationId);
                evaluationActionByEmployee.set(key, info);
              };

              if (employeeLookupId) addActionInfo(`${jobId}|id:${employeeLookupId}`);
              if (employeeNumber) addActionInfo(`${jobId}|num:${employeeNumber}`);
            });

            const submittedEvalRows = (allEvalRows || []).filter((x: any) => isSubmittedTrue((x as any)?.IsSubmitted));

            console.log('[DynamicCRUD] ApproverDetails evaluated-job diagnostics', {
              jobIdFromUrl,
              rowJobIds,
              jobIdsForEval,
              evalRowsFetched: allEvalRows.length,
              submittedRows: submittedEvalRows.length,
              submittedSample: submittedEvalRows.slice(0, 5).map((x: any) => ({
                Id: x?.Id,
                JobIDId: x?.JobIDId,
                EmployeeIDId: x?.EmployeeIDId,
                Score: x?.Score,
                IsSubmitted: x?.IsSubmitted,
              })),
            });

            const employeeAgg = new Map<string, { sum: number; count: number; maxScore: number; latestEvalId: number | null }>();

            (submittedEvalRows || []).forEach((x: any) => {
              const jobId = Number(x?.JobIDId);
              if (!Number.isFinite(jobId) || jobId <= 0) return;

              const employeeLookupId = normalizeEmpKey(x?.EmployeeIDId ?? x?.EmployeeID?.Id);
              const employeeNumber = tryGetEmployeeNumberFromLookup(x?.EmployeeID) || normalizeEmpKey(x?.EmployeeID);
              if (!employeeLookupId && !employeeNumber) return;

              const rawScore = Number(x?.Score);
              const formTypeKey = normalizeFormTypeKey((x as any)?.FormType);
              const maxScore = formTypeKey === 'Physician' ? 50 : (formTypeKey === 'Professional' ? 35 : 60);
              if (!Number.isFinite(rawScore)) return;

              const evalId = Number((x as any)?.Id);
              const addScore = (key: string): void => {
                const aggregate = employeeAgg.get(key) || { sum: 0, count: 0, maxScore, latestEvalId: null as number | null };
                aggregate.sum += rawScore;
                aggregate.count += 1;
                if (Number.isFinite(evalId) && evalId > 0) {
                  if (!aggregate.latestEvalId || evalId > aggregate.latestEvalId) aggregate.latestEvalId = evalId;
                }
                employeeAgg.set(key, aggregate);
              };

              if (employeeLookupId) addScore(`${jobId}|id:${employeeLookupId}`);
              if (employeeNumber) addScore(`${jobId}|num:${employeeNumber}`);
            });

            allItems = rows.map((r: any) => {
              const rowJobId = Number(r?.JobIDId ?? r?.JobIdId ?? r?.__JobLookupId);
              const jobId = (jobIdFromUrl && Number.isFinite(jobIdFromUrl) && jobIdFromUrl > 0) ? jobIdFromUrl : rowJobId;
              const employeeLookupId = normalizeEmpKey(r?.EmployeeIDId ?? r?.EmployeeIdId);
              const employeeNumber = normalizeEmpKey(r?.EmployeeID);
              const kId = employeeLookupId ? `${jobId}|id:${employeeLookupId}` : '';
              const kNum = employeeNumber ? `${jobId}|num:${employeeNumber}` : '';

              const employeeBucket = (kId ? employeeAgg.get(kId) : undefined)
                ?? (kNum ? employeeAgg.get(kNum) : undefined);
              const actionInfo = (kId ? evaluationActionByEmployee.get(kId) : undefined)
                ?? (kNum ? evaluationActionByEmployee.get(kNum) : undefined);
              const avg = (employeeBucket && employeeBucket.count > 0) ? (employeeBucket.sum / employeeBucket.count) : null;
              const maxScore = employeeBucket?.maxScore || 60;
              const latestEvaluationId = actionInfo
                ? Array.from(actionInfo.evaluationIds).reduce((latest, id) => Math.max(latest, id), 0)
                : 0;
              const evaluatorCount = actionInfo?.evaluatorIds.size || actionInfo?.evaluationIds.size || 0;
              const hasMultipleEvaluators = evaluatorCount > 1;
              const evaluationFormUrl = latestEvaluationId > 0
                ? (hasMultipleEvaluators ? '#' : buildEvaluationFormUrl(latestEvaluationId))
                : '';

              return {
                ...r,
                AverageScore: avg === null ? `0/${maxScore}` : `${Math.round(avg * 100) / 100}/${maxScore}`,
                EvaluationFormUrl: evaluationFormUrl,
                __HasMultipleEvaluators: hasMultipleEvaluators,
                __EvaluatedJobId: latestEvaluationId > 0 ? latestEvaluationId : null
              };
            });
          } else {
            allItems = rows.map((r: any) => ({
              ...r,
              AverageScore: '0/60',
              EvaluationFormUrl: '',
              __EvaluatedJobId: null
            }));
          }
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] ApproverDetails AverageScore enrichment failed:', e?.message || e);
      }

      // JobApplicants.aspx: enrich Employee Job rows with IsSubmitted from "Evaluated Job" list
      try {
        const isJobApplicantsPage = /jobapplicants\.aspx$/i.test(String(window.location.pathname || ''));
        if (isJobApplicantsPage && String(itemsList || '').trim().toLowerCase() === 'employee job') {
          const rows = Array.isArray(allItems) ? allItems : [];

          const normalizeEmpKey = (v: any): string => {
            if (v === null || v === undefined) return '';
            if (typeof v === 'number') return Number.isFinite(v) ? String(v) : '';
            if (typeof v === 'string') return String(v).trim();
            if (typeof v === 'object') {
              const id = (v as any)?.Id ?? (v as any)?.ID;
              if (Number.isFinite(Number(id)) && Number(id) > 0) return String(Number(id));
              const t = (v as any)?.Title ?? (v as any)?.Name ?? (v as any)?.EmployeeID;
              return t === null || t === undefined ? '' : String(t).trim();
            }
            return String(v).trim();
          };

          const tryGetEmployeeNumberFromLookup = (v: any): string => {
            try {
              if (!v || typeof v !== 'object') return '';
              const num = (v as any)?.EmployeeID;
              if (num === null || num === undefined) return '';
              return String(num).trim();
            } catch {
              return '';
            }
          };

          const keys: { jobId: number; employeeId: string }[] = [];
          const seen = new Set<string>();

          rows.forEach((r: any) => {
            const jobId = Number(r?.JobIDId ?? r?.JobIdId ?? r?.__JobLookupId);
            const employeeLookupId = normalizeEmpKey((r as any)?.EmployeeIDId ?? (r as any)?.EmployeeIdId);
            const employeeNumber = normalizeEmpKey(r?.EmployeeID);
            if (!Number.isFinite(jobId) || jobId <= 0) return;
            const k1 = employeeLookupId ? `${jobId}|id:${employeeLookupId}` : '';
            const k2 = employeeNumber ? `${jobId}|num:${employeeNumber}` : '';
            const candidateKeys = [k1, k2].filter(Boolean);
            if (candidateKeys.length === 0) return;

            const rep = candidateKeys[0];
            if (!seen.has(rep)) {
              seen.add(rep);
              keys.push({ jobId, employeeId: rep });
            }
          });

          if (keys.length > 0) {
            const jobIdsForEval = Array.from(new Set(keys.map(k => k.jobId)));
            const evaluatedListName = 'Evaluated Job';
            const allEvalRows: any[] = [];
            const chunkSize = 40;
            for (let i = 0; i < jobIdsForEval.length; i += chunkSize) {
              const chunk = jobIdsForEval.slice(i, i + chunkSize);
              const filter = chunk.map(id => `JobIDId eq ${id}`).join(' or ');
              const evalRows = await targetSP.web.lists
                .getByTitle(evaluatedListName)
                .items
                .select(
                  'Id',
                  'JobIDId',
                  'EmployeeID',
                  'EmployeeIDId',
                  'EmployeeID/Id',
                  'EmployeeID/Title',
                  'EmployeeID/EmployeeID',
                  'IsSubmitted',
                  'Score',
                  'FormType'
                )
                .expand('EmployeeID')
                .filter(filter)
                .top(5000)();
              (evalRows || []).forEach((x: any) => allEvalRows.push(x));
            }

            const isSubmittedByKey = new Map<string, boolean>();
            const scoresByKey = new Map<string, { sum: number; count: number; maxScore: number }>();
            (allEvalRows || []).forEach((x: any) => {
              const jobId = Number(x?.JobIDId);
              const employeeLookupId = normalizeEmpKey((x as any)?.EmployeeIDId ?? (x as any)?.EmployeeID?.Id);
              const employeeNumber = tryGetEmployeeNumberFromLookup((x as any)?.EmployeeID) || normalizeEmpKey((x as any)?.EmployeeID);
              const isSubmitted = Boolean((x as any)?.IsSubmitted);
              const scoreNum = Number((x as any)?.Score);
              const formType = String((x as any)?.FormType || '').trim().toLowerCase();
              const maxScore = formType === 'physician' || formType === 'physicians'
                ? 50
                : (formType === 'professional' ? 35 : 60);
              if (!Number.isFinite(jobId) || jobId <= 0) return;
              if (!employeeLookupId && !employeeNumber) return;

              const pushSubmitted = (k: string): void => {
                isSubmittedByKey.set(k, isSubmitted);
              };

              if (employeeLookupId) pushSubmitted(`${jobId}|id:${employeeLookupId}`);
              if (employeeNumber) pushSubmitted(`${jobId}|num:${employeeNumber}`);

              const pushScore = (k: string): void => {
                if (!Number.isFinite(scoreNum)) return;
                const aggregate = scoresByKey.get(k) || { sum: 0, count: 0, maxScore };
                aggregate.sum += scoreNum;
                aggregate.count += 1;
                scoresByKey.set(k, aggregate);
              };

              if (isSubmitted) {
                if (employeeLookupId) pushScore(`${jobId}|id:${employeeLookupId}`);
                if (employeeNumber) pushScore(`${jobId}|num:${employeeNumber}`);
              }
            });

            const averageScoreTextByKey = new Map<string, string>();
            scoresByKey.forEach((aggregate, k) => {
              if (aggregate.count === 0) return;
              const avg = aggregate.sum / aggregate.count;
              const avgText = `${Math.round(avg * 100) / 100}/${aggregate.maxScore}`;
              averageScoreTextByKey.set(k, avgText);
            });

            allItems = rows.map((r: any) => {
              const jobId = Number(r?.JobIDId ?? r?.JobIdId ?? r?.__JobLookupId);
              const employeeLookupId = normalizeEmpKey((r as any)?.EmployeeIDId ?? (r as any)?.EmployeeIdId);
              const employeeNumber = normalizeEmpKey(r?.EmployeeID);
              const kId = employeeLookupId ? `${jobId}|id:${employeeLookupId}` : '';
              const kNum = employeeNumber ? `${jobId}|num:${employeeNumber}` : '';
              const isSubmitted = Boolean((kId && isSubmittedByKey.get(kId)) || (kNum && isSubmittedByKey.get(kNum)));
              const computedAvg = (kId && averageScoreTextByKey.get(kId)) || (kNum && averageScoreTextByKey.get(kNum)) || '';
              const currentAvg = r?.AverageScore;
              return {
                ...r,
                __EvaluationIsSubmitted: isSubmitted,
                __EvaluationAverageScore: computedAvg,
                AverageScore: computedAvg || currentAvg
              };
            });
          } else {
            allItems = rows.map((r: any) => ({
              ...r,
              __EvaluationIsSubmitted: false,
              __EvaluationAverageScore: ''
            }));
          }
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] JobApplicants IsSubmitted enrichment failed:', e?.message || e);
      }

      // --- COMPUTE __IsClosed ---
      // For Employee Job items, fetch parent Vacancy ClosingDate to determine if job is closed
      const isEmployeeJobList = String(itemsList || '').trim().toLowerCase() === 'employee job';
      try {
        const now = new Date();

        if (isEmployeeJobList) {
          // For Employee Job, we need to check the parent Vacancy's ClosingDate and Status
          const jobIds = Array.from(new Set(allItems.map((x: any) => Number(x?.JobIDId ?? x?.JobIdId ?? x?.__JobLookupId)).filter((n: any) => Number.isFinite(n) && n > 0)));

          if (jobIds.length > 0) {
            const vacancyClosingDates = new Map<number, string>();
            const vacancyStatuses = new Map<number, string>();
            const chunkSize = 40;

            for (let i = 0; i < jobIds.length; i += chunkSize) {
              const chunk = jobIds.slice(i, i + chunkSize);
              const filter = chunk.map(id => `Id eq ${id}`).join(' or ');

              try {
                const vacRows = await targetSP.web.lists
                  .getByTitle('Vacancies')
                  .items
                  .select('Id', 'ClosingDate', 'Status')
                  .filter(filter)
                  .top(5000)();

                (vacRows || []).forEach((v: any) => {
                  const vid = Number(v?.Id);
                  if (vid > 0) {
                    if (v?.ClosingDate) vacancyClosingDates.set(vid, v.ClosingDate);
                    if (v?.Status) vacancyStatuses.set(vid, v.Status);

                    // Log vacancy data for debugging
                    console.log('[DynamicCRUD] Fetched vacancy data:', {
                      id: vid,
                      closingDate: v.ClosingDate,
                      status: v.Status
                    });
                  }
                });
              } catch {
                // ignore individual chunk errors
              }
            }

            allItems = allItems.map((item: any) => {
              const jobId = Number(item?.JobIDId ?? item?.JobIdId ?? item?.__JobLookupId);
              const closingDate = vacancyClosingDates.get(jobId);
              const status = vacancyStatuses.get(jobId);
              let isClosed = false;

              // Check if Status is 'Closed' (not 'Cancelled')
              const statusRaw = String(status || '').trim().toLowerCase();
              if (statusRaw === 'closed') {
                isClosed = true;
              }

              // If not closed by status, check ClosingDate
              if (!isClosed && closingDate) {
                const d = new Date(closingDate);
                if (!isNaN(d.getTime())) {
                  d.setHours(23, 59, 59, 999);
                  if (now > d) {
                    isClosed = true;
                  }
                }
              }

              return { ...item, __IsClosed: isClosed };
            });
          }
        } else {
          // For Vacancies or other lists, check ClosingDate and Status directly on the item
          allItems = allItems.map((item: any) => {
            let isClosed = false;
            const closingDateRaw = item.ClosingDate || item.closingDate || item.Closingdate;
            const statusRaw = String(item.Status || '').trim().toLowerCase();

            // Check if Status is 'Closed' (not 'Cancelled')
            if (statusRaw === 'closed') {
              isClosed = true;
            }

            // If not closed by status, check ClosingDate
            if (!isClosed && closingDateRaw) {
              const d = new Date(closingDateRaw);
              if (!isNaN(d.getTime())) {
                d.setHours(23, 59, 59, 999);
                if (now > d) {
                  isClosed = true;
                }
              }
            }

            return { ...item, __IsClosed: isClosed };
          });
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] Failed to compute __IsClosed:', e);
      }

      // Employee Job pages: keep template tokens stable across environments.
      // Some environments only provide applicant info through the UserEmailID lookup.
      // Applies to all pages using the "Employee Job" list (JobApplicants, HiringManagerHome,
      // ApproverHome, EvaluationHome, etc.).
      try {
        const isEmployeeJobList = String(itemsList || '').trim().toLowerCase() === 'employee job';

        if (isEmployeeJobList) {
          const normalizeKey = (v: string): string => String(v || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          const getAny = (obj: any, names: string[]): any => {
            if (!obj) return undefined;
            const keys = Object.keys(obj || {});
            for (const name of names) {
              const target = normalizeKey(name);
              const found = keys.find((k) => normalizeKey(k) === target);
              if (!found) continue;
              const v = obj[found];
              if (v !== undefined && v !== null && String(v).trim() !== '') return v;
            }
            return undefined;
          };

          const toText = (v: any): string => (v === undefined || v === null ? '' : String(v).trim());
          const pickText = (...vals: any[]): string => {
            for (const v of vals) {
              const s = toText(v);
              if (s) return s;
            }
            return '';
          };

          const parseUserLookupId = (row: any): number | null => {
            const raw = getAny(row, ['UserEmailIDId', 'UserEmailIdId', 'UserEmailID']);
            if (raw && typeof raw === 'object') {
              const oid = Number((raw as any)?.Id);
              if (Number.isFinite(oid) && oid > 0) return oid;
            }
            const n = Number(raw);
            return Number.isFinite(n) && n > 0 ? n : null;
          };

          const canonicalizeJobApplicant = (it: any, lookupUser?: any): any => {
            const title = pickText(
              it?.Title,
              getAny(it, ['EmployeeName', 'ApplicantName', 'FullName', 'Name']),
              lookupUser?.Title,
              getAny(it, ['UserEmailID'])
            );

            const employeeId = pickText(
              it?.EmployeeID,
              getAny(it, ['EmployeeId', 'Employee No', 'Employee Number', 'EmpID']),
              lookupUser?.EmployeeId,
              lookupUser?.EmployeeID,
              this.getEmployeeIdFromObj(it)
            );

            const appliedDate = pickText(
              it?.AppliedDate,
              getAny(it, ['ApplicationDate', 'SubmittedDate', 'Created']),
              it?.Created
            );

            // Do not infer "Assigned" from lookup presence; only show explicit status values.
            const hiringManagerStatus = pickText(
              it?.HiringManagerStatus,
              getAny(it, ['Hiring Manager Status'])
            );

            const evaluatorStatus = pickText(
              it?.EvaluatorStatus,
              getAny(it, ['Evaluator Status'])
            );

            const approverStatus = pickText(
              it?.ApproverStatus,
              getAny(it, ['Approver Status'])
            );

            const status = pickText(
              it?.Status,
              getAny(it, ['ApplicationStatus']),
              hiringManagerStatus,
              evaluatorStatus,
              approverStatus
            );

            return {
              ...it,
              Title: title,
              EmployeeID: employeeId,
              AppliedDate: appliedDate,
              Status: status,
              HiringManagerStatus: hiringManagerStatus,
              EvaluatorStatus: evaluatorStatus,
              ApproverStatus: approverStatus,
            };
          };

          const beforeSample = (Array.isArray(allItems) ? allItems : []).slice(0, 3).map((it: any) => ({
            itemId: it?.Id,
            Title: toText(it?.Title),
            EmployeeID: pickText(it?.EmployeeID, getAny(it, ['EmployeeId', 'Employee No'])),
            AppliedDate: pickText(it?.AppliedDate, it?.Created),
            Status: toText(it?.Status),
            userLookupId: parseUserLookupId(it)
          }));

          const missingRows = (Array.isArray(allItems) ? allItems : []).filter((it: any) => {
            const title = toText(it?.Title);
            const emp = pickText(it?.EmployeeID, getAny(it, ['EmployeeId', 'Employee No']));
            const applied = pickText(it?.AppliedDate, getAny(it, ['ApplicationDate', 'SubmittedDate']), it?.Created);
            return !title || !emp || !applied;
          });

          const userLookupIds = Array.from(new Set(
            missingRows
              .map((it: any) => parseUserLookupId(it))
              .filter((n: any) => Number.isFinite(n) && n > 0)
          )) as number[];

          const userLookupMap = new Map<number, any>();
          if (userLookupIds.length > 0) {
            try {
              const employeeJobList = targetSP.web.lists.getByTitle(itemsList);
              const userFieldInfo: any = await employeeJobList.fields
                .getByInternalNameOrTitle('UserEmailID')
                .select('LookupList')();

              const lookupListId = String(userFieldInfo?.LookupList || '').trim();
              if (lookupListId && lookupListId !== 'Self') {
                const lookupList = targetSP.web.lists.getById(lookupListId);
                const chunks: number[][] = [];
                for (let i = 0; i < userLookupIds.length; i += 40) chunks.push(userLookupIds.slice(i, i + 40));

                for (const chunk of chunks) {
                  const filter = chunk.map((id) => `Id eq ${id}`).join(' or ');
                  const rows: any[] = await lookupList.items
                    .select('Id', 'Title', 'EmployeeId', 'EmployeeID', 'Email')
                    .filter(filter)
                    .top(5000)();

                  (rows || []).forEach((r: any) => {
                    const id = Number(r?.Id);
                    if (!Number.isFinite(id) || id <= 0) return;
                    userLookupMap.set(id, r);
                  });
                }
              }
            } catch (e: any) {
              console.warn('[DynamicCRUD] EmployeeJob lookup hydration skipped:', e?.message || e);
            }
          }

          allItems = (Array.isArray(allItems) ? allItems : []).map((it: any) => {
            const lookupId = parseUserLookupId(it);
            const lookupUser = lookupId ? userLookupMap.get(lookupId) : null;
            return canonicalizeJobApplicant(it, lookupUser);
          });

          // If key fields are still unresolved, rehydrate those rows by Id using select('*')
          // to bypass limited/safe select fallbacks (common after missing-column retries).
          const unresolvedIds = (Array.isArray(allItems) ? allItems : [])
            .filter((it: any) => !toText(it?.Title) || !toText(it?.EmployeeID) || !toText(it?.AppliedDate))
            .map((it: any) => Number(it?.Id))
            .filter((n: any) => Number.isFinite(n) && n > 0);

          const unresolvedUnique = Array.from(new Set(unresolvedIds));
          const rehydratedById = new Map<number, any>();
          if (unresolvedUnique.length > 0) {
            const employeeJobList = targetSP.web.lists.getByTitle(itemsList);
            for (const id of unresolvedUnique) {
              try {
                const full = await employeeJobList.items.getById(id).select('*')();
                const normalizedFull = this.normalizeItemFields(full, itemsList);
                const fullLookupId = parseUserLookupId(normalizedFull);
                const fullLookupUser = fullLookupId ? userLookupMap.get(fullLookupId) : null;
                const hydrated = canonicalizeJobApplicant(normalizedFull, fullLookupUser);
                rehydratedById.set(id, hydrated);
              } catch (e: any) {
                console.warn('[DynamicCRUD] EmployeeJob rehydrate-by-id failed', { id, message: String(e?.message || e) });
              }
            }

            if (rehydratedById.size > 0) {
              allItems = (Array.isArray(allItems) ? allItems : []).map((it: any) => {
                const id = Number(it?.Id);
                return (Number.isFinite(id) && rehydratedById.has(id)) ? { ...it, ...rehydratedById.get(id) } : it;
              });
            }
          }

          const afterSample = (Array.isArray(allItems) ? allItems : []).slice(0, 3).map((it: any) => ({
            itemId: it?.Id,
            Title: toText(it?.Title),
            EmployeeID: toText(it?.EmployeeID),
            AppliedDate: toText(it?.AppliedDate),
            Status: toText(it?.Status),
            HiringManagerStatus: toText(it?.HiringManagerStatus),
            EvaluatorStatus: toText(it?.EvaluatorStatus),
            ApproverStatus: toText(it?.ApproverStatus),
            userLookupId: parseUserLookupId(it)
          }));

          const unresolved = afterSample.filter((x: any) => !x.Title || !x.EmployeeID || !x.AppliedDate);
          const unresolvedRawPreview = (Array.isArray(allItems) ? allItems : [])
            .filter((it: any) => !toText(it?.Title) || !toText(it?.EmployeeID) || !toText(it?.AppliedDate))
            .slice(0, 2)
            .map((it: any) => {
              const keys = Object.keys(it || {});
              const interesting = keys
                .filter((k) => /(title|employee|apply|date|status|user)/i.test(k))
                .slice(0, 30)
                .reduce((acc: any, k: string) => {
                  acc[k] = it?.[k];
                  return acc;
                }, {} as any);
              return {
                itemId: it?.Id,
                keysCount: keys.length,
                interesting
              };
            });

          console.log('[DynamicCRUD] EmployeeJob canonical mapping diagnostics', {
            itemsCount: (Array.isArray(allItems) ? allItems.length : 0),
            missingBefore: missingRows.length,
            lookupIdsRequested: userLookupIds.length,
            lookupRowsResolved: userLookupMap.size,
            rehydrateRequested: unresolvedUnique.length,
            rehydrateResolved: rehydratedById.size,
            beforeSample,
            afterSample,
            unresolvedCount: unresolved.length,
            unresolvedSample: unresolved.slice(0, 3),
            unresolvedRawPreview
          });
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] EmployeeJob canonical mapping failed:', e?.message || e);
      }

      // Evaluated Job pages: apply the same canonical token stabilization used for Employee Job.
      // Needed for role home pages configured against "Evaluated Job" (e.g., EvaluationHome).
      try {
        const isEvaluatedJobList = String(itemsList || '').trim().toLowerCase() === 'evaluated job';

        if (isEvaluatedJobList) {
          const normalizeKey = (v: string): string => String(v || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          const getAny = (obj: any, names: string[]): any => {
            if (!obj) return undefined;
            const keys = Object.keys(obj || {});
            for (const name of names) {
              const target = normalizeKey(name);
              const found = keys.find((k) => normalizeKey(k) === target);
              if (!found) continue;
              const v = obj[found];
              if (v !== undefined && v !== null && String(v).trim() !== '') return v;
            }
            return undefined;
          };

          const toText = (v: any): string => (v === undefined || v === null ? '' : String(v).trim());
          const pickText = (...vals: any[]): string => {
            for (const v of vals) {
              const s = toText(v);
              if (s) return s;
            }
            return '';
          };

          const parseEmployeeJobLookupId = (row: any): number | null => {
            const raw = getAny(row, ['EmployeeJobIDId', 'EmployeeJobIdId', 'EmployeeJobID']);
            if (raw && typeof raw === 'object') {
              const oid = Number((raw as any)?.Id);
              if (Number.isFinite(oid) && oid > 0) return oid;
            }
            const n = Number(raw);
            return Number.isFinite(n) && n > 0 ? n : null;
          };

          const canonicalizeEvaluatedJob = (it: any, employeeJob?: any): any => {
            const title = pickText(
              it?.Title,
              getAny(it, ['EmployeeName', 'ApplicantName', 'FullName', 'Name']),
              employeeJob?.Title,
              getAny(employeeJob, ['EmployeeName', 'ApplicantName', 'FullName', 'Name'])
            );

            const employeeId = pickText(
              it?.EmployeeID,
              getAny(it, ['EmployeeId', 'Employee No', 'Employee Number', 'EmpID']),
              employeeJob?.EmployeeID,
              employeeJob?.EmployeeId,
              this.getEmployeeIdFromObj(employeeJob),
              this.getEmployeeIdFromObj(it)
            );

            const appliedDate = pickText(
              it?.AppliedDate,
              getAny(it, ['ApplicationDate', 'SubmittedDate']),
              employeeJob?.AppliedDate,
              getAny(employeeJob, ['ApplicationDate', 'SubmittedDate', 'Created']),
              it?.Created,
              employeeJob?.Created
            );

            // Keep status mapping explicit only; never infer from lookup presence.
            const hiringManagerStatus = pickText(
              it?.HiringManagerStatus,
              getAny(it, ['Hiring Manager Status']),
              employeeJob?.HiringManagerStatus,
              getAny(employeeJob, ['Hiring Manager Status'])
            );

            const evaluatorStatus = pickText(
              it?.EvaluatorStatus,
              getAny(it, ['Evaluator Status']),
              employeeJob?.EvaluatorStatus,
              getAny(employeeJob, ['Evaluator Status'])
            );

            const approverStatus = pickText(
              it?.ApproverStatus,
              getAny(it, ['Approver Status']),
              employeeJob?.ApproverStatus,
              getAny(employeeJob, ['Approver Status'])
            );

            const status = pickText(
              it?.Status,
              getAny(it, ['ApplicationStatus']),
              employeeJob?.Status,
              getAny(employeeJob, ['ApplicationStatus']),
              hiringManagerStatus,
              evaluatorStatus,
              approverStatus
            );

            return {
              ...it,
              Title: title,
              EmployeeID: employeeId,
              AppliedDate: appliedDate,
              Status: status,
              HiringManagerStatus: hiringManagerStatus,
              EvaluatorStatus: evaluatorStatus,
              ApproverStatus: approverStatus,
            };
          };

          const employeeJobById = new Map<number, any>();

          allItems = (Array.isArray(allItems) ? allItems : []).map((it: any) => canonicalizeEvaluatedJob(it));

          const unresolvedByEvaluatedRowId = (Array.isArray(allItems) ? allItems : [])
            .filter((it: any) => !toText(it?.Title) || !toText(it?.EmployeeID) || !toText(it?.AppliedDate));

          const employeeJobIds = Array.from(new Set(
            unresolvedByEvaluatedRowId
              .map((it: any) => parseEmployeeJobLookupId(it))
              .filter((n: any) => Number.isFinite(n) && n > 0)
          )) as number[];

          if (employeeJobIds.length > 0) {
            const employeeJobList = targetSP.web.lists.getByTitle('Employee Job');
            for (const id of employeeJobIds) {
              try {
                const raw = await employeeJobList.items.getById(id).select('*')();
                employeeJobById.set(id, this.normalizeItemFields(raw, 'Employee Job'));
              } catch (e: any) {
                console.warn('[DynamicCRUD] EvaluatedJob employee-job rehydrate failed', { id, message: String(e?.message || e) });
              }
            }

            if (employeeJobById.size > 0) {
              allItems = (Array.isArray(allItems) ? allItems : []).map((it: any) => {
                const employeeJobId = parseEmployeeJobLookupId(it);
                const employeeJob = employeeJobId ? employeeJobById.get(employeeJobId) : null;
                return canonicalizeEvaluatedJob(it, employeeJob);
              });
            }
          }

          // Final pass: rehydrate unresolved Evaluated Job rows by Id, then re-canonicalize.
          const unresolvedEvaluatedIds = (Array.isArray(allItems) ? allItems : [])
            .filter((it: any) => !toText(it?.Title) || !toText(it?.EmployeeID) || !toText(it?.AppliedDate))
            .map((it: any) => Number(it?.Id))
            .filter((n: any) => Number.isFinite(n) && n > 0);

          const unresolvedEvaluatedUnique = Array.from(new Set(unresolvedEvaluatedIds));
          const evaluatedRehydratedById = new Map<number, any>();
          if (unresolvedEvaluatedUnique.length > 0) {
            const evaluatedList = targetSP.web.lists.getByTitle(itemsList);
            for (const id of unresolvedEvaluatedUnique) {
              try {
                const full = await evaluatedList.items.getById(id).select('*')();
                const normalizedFull = this.normalizeItemFields(full, itemsList);
                const employeeJobId = parseEmployeeJobLookupId(normalizedFull);
                let employeeJob = employeeJobId ? employeeJobById.get(employeeJobId) : null;

                if (!employeeJob && employeeJobId) {
                  try {
                    const rawEmployeeJob = await targetSP.web.lists.getByTitle('Employee Job').items.getById(employeeJobId).select('*')();
                    employeeJob = this.normalizeItemFields(rawEmployeeJob, 'Employee Job');
                    employeeJobById.set(employeeJobId, employeeJob);
                  } catch (rehydrateErr: any) {
                    console.warn('[DynamicCRUD] EvaluatedJob employee-job lazy rehydrate failed', {
                      employeeJobId,
                      message: String(rehydrateErr?.message || rehydrateErr)
                    });
                  }
                }

                const hydrated = canonicalizeEvaluatedJob(normalizedFull, employeeJob);
                evaluatedRehydratedById.set(id, hydrated);
              } catch (e: any) {
                console.warn('[DynamicCRUD] EvaluatedJob rehydrate-by-id failed', { id, message: String(e?.message || e) });
              }
            }

            if (evaluatedRehydratedById.size > 0) {
              allItems = (Array.isArray(allItems) ? allItems : []).map((it: any) => {
                const id = Number(it?.Id);
                return (Number.isFinite(id) && evaluatedRehydratedById.has(id)) ? { ...it, ...evaluatedRehydratedById.get(id) } : it;
              });
            }
          }

          const afterSample = (Array.isArray(allItems) ? allItems : []).slice(0, 3).map((it: any) => ({
            itemId: it?.Id,
            employeeJobLookupId: parseEmployeeJobLookupId(it),
            Title: toText(it?.Title),
            EmployeeID: toText(it?.EmployeeID),
            AppliedDate: toText(it?.AppliedDate),
            Status: toText(it?.Status),
            HiringManagerStatus: toText(it?.HiringManagerStatus),
            EvaluatorStatus: toText(it?.EvaluatorStatus),
            ApproverStatus: toText(it?.ApproverStatus),
          }));

          const unresolved = (Array.isArray(allItems) ? allItems : [])
            .filter((it: any) => !toText(it?.Title) || !toText(it?.EmployeeID) || !toText(it?.AppliedDate));

          const unresolvedRawPreview = unresolved
            .slice(0, 2)
            .map((it: any) => {
              const keys = Object.keys(it || {});
              const interesting = keys
                .filter((k) => /(title|employee|apply|date|status|job)/i.test(k))
                .slice(0, 30)
                .reduce((acc: any, k: string) => {
                  acc[k] = it?.[k];
                  return acc;
                }, {} as any);
              return {
                itemId: it?.Id,
                keysCount: keys.length,
                interesting
              };
            });

          console.log('[DynamicCRUD] EvaluatedJob canonical mapping diagnostics', {
            itemsCount: (Array.isArray(allItems) ? allItems.length : 0),
            employeeJobRequested: employeeJobIds.length,
            employeeJobResolved: employeeJobById.size,
            rehydrateRequested: unresolvedEvaluatedUnique.length,
            rehydrateResolved: evaluatedRehydratedById.size,
            unresolvedCount: unresolved.length,
            afterSample,
            unresolvedRawPreview
          });
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] EvaluatedJob canonical mapping failed:', e?.message || e);
      }

      if (this.isJobDetailsPage() && (!allItems || allItems.length === 0)) {
        if (this.redirectToErrorPage(3)) {
          return;
        }
      }

      const imageRoot = await getImageAttachmentRoot(targetSP, itemsList, allItems);
      if (loadVersion !== this.itemsLoadVersion) return;
      this.imageAttachmentRoot = imageRoot;
      let countsLoaded = true;
      if (showVacanciesBeforeCounts && allItems.length > 0) {
        const pendingRows = allItems.map(row => ({ ...row, __ApplicantCountStatus: 'pending' }));
        this.setState({ items: pendingRows, allItems: pendingRows, loading: false });
        const countedRows = await enrichApplicantCounts(allItems);
        if (loadVersion !== this.itemsLoadVersion) return;
        countsLoaded = countedRows !== null;
        allItems = countedRows ?? allItems.map(row => ({ ...row, __ApplicantCountStatus: 'unavailable' }));
      }
      if (tabFilterSucceeded && countsLoaded) vacancyData?.tabs.set(tabKey, { rows: allItems, imageRoot });
      this.setState({ items: allItems, allItems, loading: false });
    } catch (err: any) {
      if (loadVersion !== this.itemsLoadVersion) return;
      console.error("Error loading items:", err);
      const msg = String(err?.message || err || '');
      if (this.isJobDetailsPage() && (/Item not found\.?/i.test(msg) || /does not exist/i.test(msg))) {
        if (this.redirectToErrorPage(3)) {
          return;
        }
      }
      this.setState({ loading: false, error: err.message });
    }
  }

  /**
   * Format file size in bytes to human-readable format
   */
  private formatFileSize = (bytes: number): string => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
  }

  private normalizeItemFields(item: any, listName?: string): any {
    const normalized: any = {};
    const isVacancies = String(listName || '').trim().toLowerCase() === 'vacancies';
    const isArabicItemRaw = !!(item as any)?.IsArabic;
    const originalKeys = Object.keys(item);

    originalKeys.forEach(key => {
      let cleanKey = key;
      if (cleanKey.endsWith(".")) {
        cleanKey = cleanKey.slice(0, -1);
      }

      if (Array.isArray(item[key])) {
        // Preserve arrays of link objects for templating (e.g., {name,url})
        if (item[key].length > 0 && typeof item[key][0] === 'object' && (item[key][0].url || item[key][0].name)) {
          normalized[cleanKey] = item[key];
        } else {
          normalized[cleanKey] = item[key].map((v: any) =>
            v.lookupValue || (isVacancies && isArabicItemRaw ? (v.ArabicTitle || v.Title) : v.Title) || v.Name || v.Label || ""
          ).join(", ");
        }
      } else if (
        item[key] &&
        typeof item[key] === "object" &&
        (item[key].serverRelativeUrl || item[key].serverUrl || item[key].absoluteUrl || item[key].Url || item[key].url || item[key].fileName)
      ) {
        normalized[cleanKey] = item[key];
      } else if (item[key] && typeof item[key] === "object") {
        normalized[cleanKey] =
          item[key].lookupValue ||
          (isVacancies && isArabicItemRaw ? (item[key].ArabicTitle || item[key].Title) : item[key].Title) ||
          item[key].Name ||
          item[key].Label ||
          "";
      } else {
        normalized[cleanKey] = item[key];
      }

      // Only attempt date conversion if it looks like a date string AND is not a JSON string
      if (typeof normalized[cleanKey] === "string" && /\d{4}-\d{2}-\d{2}T/.test(normalized[cleanKey])) {
        // Skip if it's a JSON string (Thumbnail field stores JSON with dates inside)
        if (normalized[cleanKey].trim().startsWith('{') || normalized[cleanKey].trim().startsWith('[')) {
          // This is JSON, not a date - keep as is
          // Skip to next iteration
          return;
        }

        // Validate date before converting to ISO string
        const dateValue = new Date(normalized[cleanKey]);
        if (!isNaN(dateValue.getTime()) && dateValue.getFullYear() > 1900) {
          normalized[cleanKey] = dateValue.toISOString();
        } else {
          // Invalid date - keep original value
          console.warn('[DynamicCRUD] Invalid date value detected, keeping original:', { key: cleanKey, value: normalized[cleanKey] });
          // Keep the original value instead of converting
        }
      }
    });

    console.log('[DynamicCRUD] Item fields normalized', {
      originalKeys: originalKeys.length,
      normalizedKeys: Object.keys(normalized).length,
      itemId: normalized.Id || item.Id
    });

    try {
      const isArabicItem = !!(normalized as any)?.IsArabic;
      if (isVacancies && isArabicItem) {
        const suffixes = ['Ar', 'AR', '_Ar', '_AR', 'Arabic', '_Arabic'];
        const hasValue = (v: any): boolean => {
          if (v === null || v === undefined) return false;
          if (typeof v === 'string') return v.trim() !== '';
          if (Array.isArray(v)) return v.length > 0;
          return true;
        };

        // If Arabic variants exist (e.g., QualificationAr), map them onto their base keys (Qualification).
        originalKeys.forEach((rawKey) => {
          let cleanKey = rawKey;
          if (cleanKey.endsWith('.')) cleanKey = cleanKey.slice(0, -1);

          // Support Arabic{FieldName} naming convention
          if (/^Arabic[A-Z0-9_]/.test(cleanKey)) {
            const baseKey = cleanKey.replace(/^Arabic/, '');
            if (baseKey) {
              const arabicVal = (normalized as any)[cleanKey];
              if (hasValue(arabicVal)) {
                (normalized as any)[baseKey] = arabicVal;
              }
            }
            return;
          }

          const suffix = suffixes.find(s => cleanKey.endsWith(s));
          if (!suffix) return;

          const baseKey = cleanKey.slice(0, -suffix.length);
          if (!baseKey) return;

          const arabicVal = (normalized as any)[cleanKey];
          if (!hasValue(arabicVal)) return;

          (normalized as any)[baseKey] = arabicVal;
        });
      }
    } catch {
    }

    return normalized;
  }

  private selectTab = async (tabId: number) => {
    console.log('[DynamicCRUD] Tab selected', {
      tabId,
      previousTabId: this.state.selectedTabId,
      tabsCount: this.state.tabs.length
    });
    this.setState({ selectedTabId: tabId, currentPage: 1 });
    await this.loadItems(tabId, true);
  };

  private handleSearchChange = (value: string) => {
    console.log('[DynamicCRUD] Search value changed', {
      newValue: value,
      previousValue: this.state.searchValue,
      itemsCount: this.state.items.length
    });
    if (this.searchTimeout) {
      clearTimeout(this.searchTimeout);
    }

    this.setState({ searchValue: value, currentPage: 1 }, () => {
      // Update search input value in header template if it exists (sync after state update)
      setTimeout(() => {
        const searchInput = document.querySelector('.search-input') as HTMLInputElement;
        if (searchInput && searchInput.value !== value) {
          
          searchInput.value = value || '';
        }
      }, 10);
    });
    this.setState({ searchValue: value, currentPage: 1 });
  };

  private attachSearchDelegates = (): void => {
    const root = this.rootRef.current;
    if (!root) return;

    if (!this._searchSubmitDelegateAttached) {
      this._searchSubmitDelegateHandler = (e: Event) => {
        const form = e.target as HTMLFormElement | null;
        if (!form || !form.classList || !form.classList.contains('search-form')) return;
        if (!root.contains(form)) return;

        // Prevent navigation/reload and keep search as in-place filtering.
        e.preventDefault();
        e.stopPropagation();

        const input = form.querySelector('.search-input') as HTMLInputElement | null;
        if (input) {
          this.handleSearchChange(input.value || '');
        }
      };
      document.addEventListener('submit', this._searchSubmitDelegateHandler, true);
      this._searchSubmitDelegateAttached = true;
    }

    if (!this._searchInputDelegateAttached) {
      this._searchInputDelegateHandler = (e: Event) => {
        const input = e.target as HTMLInputElement | null;
        if (!input || !input.classList || !input.classList.contains('search-input')) return;
        if (!root.contains(input)) return;
        this.handleSearchChange(input.value || '');
      };
      document.addEventListener('input', this._searchInputDelegateHandler, true);
      this._searchInputDelegateAttached = true;
    }
  };

  private applySearch(items: any[], searchValue: string): any[] {
    if (!searchValue || !items?.length) {
      return items;
    }
    if (!searchValue || !items?.length) return items;

    const search = searchValue.toLowerCase();
    const { tableBodyTemplate, mobileTemplate, headerTemplate } = this.props;

    // Extract field names from templates to search only displayed data
    const templateFields = new Map<string, Set<'date' | 'time' | 'full' | 'any'>>();
    const fieldRegex = /\{\{\s*#?(?:if|each)?\s*([A-Za-z0-9_.]+)(?:\|[a-z]+)?\s*\}\}/g;
    const addTemplateField = (field: string, format: 'date' | 'time' | 'full' | 'any'): void => {
      if (!field) return;
      const formats = templateFields.get(field) || new Set<'date' | 'time' | 'full' | 'any'>();
      formats.add(format);
      templateFields.set(field, formats);
    };

    [tableBodyTemplate, mobileTemplate, headerTemplate].forEach(t => {
      if (!t) return;
      let m;
      while ((m = fieldRegex.exec(t)) !== null) {
        const token = m[1];
        const dateToken = token.match(/^(.*)_(date|time|full)$/i);
        const field = dateToken ? dateToken[1] : token;
        const format = dateToken ? dateToken[2].toLowerCase() as 'date' | 'time' | 'full' : 'any';
        addTemplateField(field, format);
        if (field.includes('.')) addTemplateField(field.split('.')[0], 'any');
      }
    });

    // Core identifying fields
    ['Title', 'Id', 'ID', 'CaseNumber', 'CaseNo', 'Status'].forEach(f => addTemplateField(f, 'any'));

    return items.filter(item => {
      return Array.from(templateFields.entries()).some(([key, formats]) => {
        const itemKey = Object.keys(item || {}).find(candidate => candidate.toLowerCase() === key.toLowerCase());
        if (!itemKey) return false;
        const val = item[itemKey];
        return Array.from(formats).some(format => this.deepSearch(val, search, format));
      });
    });
  }

  /**
   * Recursively checks if a value (or any of its children) matches the search string
   */
  private deepSearch(val: any, search: string, dateFormat: 'date' | 'time' | 'full' | 'any' = 'any'): boolean {
    if (val === null || val === undefined) return false;

    // Search date values using the same Dubai-time display format as the table.
    const isIsoDate = typeof val === 'string' && /^\d{4}-\d{2}-\d{2}(?:T.*)?$/.test(val);
    if (val instanceof Date || isIsoDate) {
      const dateOnly = typeof val === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(val);
      const dateObj = val instanceof Date
        ? val
        : new Date(dateOnly ? `${val}T12:00:00Z` : val);

      if (!isNaN(dateObj.getTime())) {
        const displayDate = this.formatDateTimeUniversal(dateObj.toISOString());
        if (dateFormat !== 'any') {
          const renderedValue = displayDate[dateFormat];
          return renderedValue.toLowerCase().includes(search);
        }

        const numericDateGB = new Intl.DateTimeFormat('en-GB', {
          day: '2-digit',
          month: '2-digit',
          year: 'numeric',
          timeZone: 'Asia/Dubai'
        }).format(dateObj);
        const numericDateUS = new Intl.DateTimeFormat('en-US', {
          day: '2-digit',
          month: '2-digit',
          year: 'numeric',
          timeZone: 'Asia/Dubai'
        }).format(dateObj);
        const dateFormats = [
          displayDate.date,
          displayDate.full,
          new Intl.DateTimeFormat('en-GB', {
            day: 'numeric',
            month: 'short',
            year: 'numeric',
            timeZone: 'Asia/Dubai'
          }).format(dateObj),
          new Intl.DateTimeFormat('en-GB', {
            day: '2-digit',
            month: 'short',
            year: 'numeric',
            timeZone: 'Asia/Dubai'
          }).format(dateObj),
          numericDateGB,
          numericDateGB.replace(/\//g, '-'),
          new Intl.DateTimeFormat('en-US', {
            day: 'numeric',
            month: 'numeric',
            year: 'numeric',
            timeZone: 'Asia/Dubai'
          }).format(dateObj),
          numericDateUS,
          numericDateUS.replace(/\//g, '-'),
          new Intl.DateTimeFormat('en-US', {
            day: 'numeric',
            month: 'long',
            year: 'numeric',
            timeZone: 'Asia/Dubai'
          }).format(dateObj),
          dateObj.toLocaleDateString(),
          dateObj.toISOString()
        ];

        if (dateFormats.some(formattedDate => formattedDate.toLowerCase().includes(search))) {
          return true;
        }
      }
    }

    // Preserve substring search on the stored value for non-date values and
    // ISO strings that could not be parsed as a valid date.
    if (typeof val !== 'object') {
      if (String(val).toLowerCase().includes(search)) {
        return true;
      }
      return false;
    }

    return Object.values(val).some(childValue => this.deepSearch(childValue, search, dateFormat));
  }

  private handleSort = (column: string, event?: MouseEvent) => {
    this.setState(prev => {
      const existingIndex = prev.sortCriteria.findIndex(c => c.column === column);

      let newCriteria: Array<{ column: string; direction: 'asc' | 'desc' }> = [];

      if (existingIndex >= 0) {
        const existing = prev.sortCriteria[existingIndex];
        if (existing.direction === 'asc') {
          // Second click: asc -> desc (and promote to primary)
          newCriteria = [
            { column, direction: 'desc' },
            ...prev.sortCriteria.filter((c, idx) => idx !== existingIndex)
          ];
        } else {
          // Third click: desc -> remove from sorting
          newCriteria = prev.sortCriteria.filter((_, idx) => idx !== existingIndex);
        }
      } else {
        // New column: add as primary (asc) and keep existing criteria as secondary.
        newCriteria = [{ column, direction: 'asc' }, ...prev.sortCriteria];
      }

      // Update backwards compatibility fields
      const primarySort = newCriteria[0] || null;

      console.log('[DynamicCRUD] Sort triggered', {
        column,
        newCriteria,
        primarySort
      });

      return {
        sortColumn: primarySort?.column || null,
        sortDirection: primarySort?.direction || 'asc',
        sortCriteria: newCriteria
      };
    });
  };

  private getSortedItems(items: any[]): any[] {
    const { sortCriteria } = this.state;
    if (!sortCriteria || sortCriteria.length === 0) {
      
      return items;
    }

    

    return [...items].sort((a, b) => {
      // Apply each sort criteria in order
      for (const { column, direction } of sortCriteria) {
        let aVal = a[column];
        let bVal = b[column];

        // Handle null/undefined values
        if (aVal == null) aVal = "";
        if (bVal == null) bVal = "";

        // Handle objects (lookup fields)
        if (typeof aVal === "object" && !Array.isArray(aVal)) {
          aVal = aVal.Title || aVal.Name || aVal.Label || "";
        }
        if (typeof bVal === "object" && !Array.isArray(bVal)) {
          bVal = bVal.Title || bVal.Name || bVal.Label || "";
        }

        // Handle arrays (multi-lookup)
        if (Array.isArray(aVal)) {
          aVal = aVal.map((v: any) => v.lookupValue || v.Title || v.Name || "").join(", ");
        }
        if (Array.isArray(bVal)) {
          bVal = bVal.map((v: any) => v.lookupValue || v.Title || v.Name || "").join(", ");
        }

        // Detect field type and sort accordingly
        const compareResult = this.compareValues(aVal, bVal, column);

        // If values are different, return comparison result (adjusted for direction)
        if (compareResult !== 0) {
          return direction === 'asc' ? compareResult : -compareResult;
        }
        // If values are equal, continue to next sort criteria
      }

      // All criteria compared equal
      return 0;
    });
  }

  private parseSortableDateValue(value: any): number | null {
    if (value === null || value === undefined || value === '') {
      return null;
    }

    if (value instanceof Date) {
      const time = value.getTime();
      return !isNaN(time) ? time : null;
    }

    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return null;
      const asDate = new Date(value);
      return !isNaN(asDate.getTime()) && asDate.getFullYear() > 1900 ? value : null;
    }

    const raw = String(value).trim();
    if (!raw) return null;

    const spJsonMatch = /^\/Date\((\d+)(?:[+-]\d+)?\)\/$/i.exec(raw);
    if (spJsonMatch) {
      const spTime = Number(spJsonMatch[1]);
      return Number.isFinite(spTime) ? spTime : null;
    }

    const normalized = raw.replace(/\u200f|\u200e/g, '').trim();
    const looksLikeDateText =
      /^\d{4}-\d{1,2}-\d{1,2}(?:[T\s].*)?$/.test(normalized) ||
      /^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM)?)?$/i.test(normalized) ||
      /^\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM)?)?$/i.test(normalized);

    if (!looksLikeDateText) {
      return null;
    }

    const directDate = new Date(normalized);
    if (!isNaN(directDate.getTime()) && directDate.getFullYear() > 1900) {
      return directDate.getTime();
    }

    const slashOrDashMatch = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})(?:\s+(.*))?$/i.exec(normalized);
    if (slashOrDashMatch) {
      const first = Number(slashOrDashMatch[1]);
      const second = Number(slashOrDashMatch[2]);
      let year = Number(slashOrDashMatch[3]);
      const timePart = String(slashOrDashMatch[4] || '').trim();

      if (year < 100) {
        year += year >= 70 ? 1900 : 2000;
      }

      let day = first;
      let month = second;

      // Prefer dd/mm/yyyy when ambiguous; if the second part exceeds 12, flip accordingly.
      if (first <= 12 && second > 12) {
        day = second;
        month = first;
      }

      let hours = 0;
      let minutes = 0;
      let seconds = 0;

      if (timePart) {
        const timeMatch = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i.exec(timePart);
        if (timeMatch) {
          hours = Number(timeMatch[1]);
          minutes = Number(timeMatch[2]);
          seconds = Number(timeMatch[3] || 0);
          const meridiem = String(timeMatch[4] || '').toUpperCase();
          if (meridiem === 'PM' && hours < 12) hours += 12;
          if (meridiem === 'AM' && hours === 12) hours = 0;
        }
      }

      const parsed = new Date(year, month - 1, day, hours, minutes, seconds);
      if (!isNaN(parsed.getTime()) && parsed.getFullYear() === year && parsed.getMonth() === month - 1 && parsed.getDate() === day) {
        return parsed.getTime();
      }
    }

    return null;
  }

  /**
   * Compare two values based on their type
   * Handles: Numbers, Dates, Booleans, Strings, Choice fields
   */
  private compareValues(aVal: any, bVal: any, columnName: string): number {
    // Handle null/undefined/empty values - always put them last
    const aIsEmpty = aVal === null || aVal === undefined || aVal === '';
    const bIsEmpty = bVal === null || bVal === undefined || bVal === '';

    if (aIsEmpty && bIsEmpty) return 0;
    if (aIsEmpty) return 1;  // Empty values go to the end
    if (bIsEmpty) return -1; // Empty values go to the end

    // Boolean comparison
    if (typeof aVal === 'boolean' && typeof bVal === 'boolean') {
      return aVal === bVal ? 0 : (aVal ? 1 : -1);
    }

    // Detect date fields - check column name first, then value format
    const colLower = columnName.toLowerCase();
    const isDateField = colLower.includes('date') ||
      colLower.includes('on') ||
      colLower.includes('created') ||
      colLower.includes('modified') ||
      colLower.includes('received') ||
      colLower === 'closingdate' ||
      colLower === 'startdate' ||
      colLower === 'applieddate';

    const aDateValue = this.parseSortableDateValue(aVal);
    const bDateValue = this.parseSortableDateValue(bVal);
    const canCompareAsDate = aDateValue !== null && bDateValue !== null;

    if (canCompareAsDate && (isDateField || aDateValue !== null || bDateValue !== null)) {
      return aDateValue - bDateValue;
    }

    // Try to detect if it's a number
    // Only treat as number if it's a pure number (not a string that happens to contain digits)
    const aStr = String(aVal).trim();
    const bStr = String(bVal).trim();

    // Check if values are pure numbers (can be integers or decimals, may have negative sign)
    const isNumericA = /^-?\d+(\.\d+)?$/.test(aStr) && aStr !== '';
    const isNumericB = /^-?\d+(\.\d+)?$/.test(bStr) && bStr !== '';

    if (isNumericA && isNumericB) {
      // Both are valid numbers - numeric comparison (low to high or high to low depending on sort direction)
      const aNum = parseFloat(aStr);
      const bNum = parseFloat(bStr);
      return aNum - bNum;
    }

    // Check if it's a number type
    if (typeof aVal === 'number' && typeof bVal === 'number') {
      return aVal - bVal;
    }

    // Try parseFloat as fallback (for strings that can be parsed as numbers)
    const aNum = typeof aVal === 'number' ? aVal : parseFloat(aStr);
    const bNum = typeof bVal === 'number' ? bVal : parseFloat(bStr);

    // Only use numeric comparison if both parse successfully AND original values weren't text with numbers
    if (!isNaN(aNum) && !isNaN(bNum) &&
      aStr !== '' && bStr !== '' &&
      // Don't treat as numeric if it's clearly a text field (e.g., "Case123" should be alphabetical)
      !(/[a-zA-Z]/.test(aStr) && /[a-zA-Z]/.test(bStr))) {
      // Both are valid numbers - numeric comparison
      return aNum - bNum;
    }

    // String/Choice field comparison (alphabetical, case-insensitive, locale-aware)
    // For choice fields, this will sort alphabetically by choice value
    return aStr.localeCompare(bStr, undefined, {
      numeric: true,      // Natural sort (e.g., "item2" comes before "item10")
      sensitivity: 'base' // Case-insensitive
    });
  }

  // Smooth scroll to the top of the page.
  // SharePoint modern pages scroll inside contentScrollRegion (not window).
  //
  // Why the height lock: when the next page has fewer items (e.g. the last page) the
  // document gets shorter during re-render, which clamps the scroll position. So before
  // the page changes we pin the listing's current height (min-height), animate to the
  // top, and release the pin as soon as we're there (scrollPageToTop always ends at 0,
  // so releasing can never leave the user in the middle of the page).
  private scrollLockToken = 0;

  private lockListingHeight = (): void => {
    const root = this.rootRef.current;
    if (root) root.style.minHeight = `${root.offsetHeight}px`;
  };

  private releaseListingHeight = (): void => {
    const root = this.rootRef.current;
    if (root) root.style.minHeight = '';
  };

  private getScrollRegion = (): HTMLElement | null =>
    document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;

  // Sets a scroll position instantly, even if the page has CSS `scroll-behavior: smooth`
  // (which would otherwise turn every per-frame write into its own animation).
  private setScrollTopInstant = (el: HTMLElement | null, top: number): void => {
    if (el) {
      el.scrollTo({ top, behavior: 'instant' as ScrollBehavior });
    } else {
      window.scrollTo({ top, left: 0, behavior: 'instant' as ScrollBehavior });
    }
  };

  // Smooth scroll to top, driven by our own requestAnimationFrame loop instead of the
  // browser's `behavior: 'smooth'`.
  private scrollPageToTop = (): void => {
    const token = ++this.scrollLockToken;
    const region = this.getScrollRegion();
    const startedAt = Date.now();
    const MAX_MS = 1500;           // safety: never run longer than this
    let lastTs = startedAt;
    let userAborted = false;

    const onUserInput = () => { userAborted = true; };
    window.addEventListener('touchstart', onUserInput, { passive: true });
    window.addEventListener('wheel', onUserInput, { passive: true });

    const finish = (snapToTop: boolean) => {
      window.removeEventListener('touchstart', onUserInput);
      window.removeEventListener('wheel', onUserInput);
      if (snapToTop) {
        this.setScrollTopInstant(region, 0);
        this.setScrollTopInstant(null, 0);
      }
      if (token === this.scrollLockToken) this.releaseListingHeight();
    };

    const step = () => {
      if (token !== this.scrollLockToken) { finish(false); return; }
      if (userAborted) { finish(false); return; }

      const now = Date.now();
      const dt = Math.min(64, now - lastTs);
      lastTs = now;

      const regionTop = region ? region.scrollTop : 0;
      const windowTop = window.pageYOffset || document.documentElement.scrollTop || 0;

      if (regionTop <= 1 && windowTop <= 1) { finish(true); return; }
      if (now - startedAt > MAX_MS) { finish(true); return; }

      const k = 1 - Math.exp(-dt / 90);
      const ease = (pos: number) => Math.max(0, pos - Math.max(pos * k, Math.min(pos, 2)));

      if (region && regionTop > 1) this.setScrollTopInstant(region, ease(regionTop));
      if (windowTop > 1) this.setScrollTopInstant(null, ease(windowTop));

      window.requestAnimationFrame(step);
    };

    window.requestAnimationFrame(step);
  };

  // Mobile pager: viewport <= 767px (Bootstrap "md" breakpoint).
  private isMobilePager = (): boolean => {
    const w = typeof window !== 'undefined' ? window.innerWidth : 1024;
    return w <= 767;
  };

  // Style for the Previous / Next label div.
  // Desktop: arrow + text. Mobile: text is removed and the arrow sits in a 45px circle.
  private getPagerBtnStyle = (): React.CSSProperties => {
    if (this.isMobilePager()) {
      return {
        fontSize: '18px',
        fontWeight: 700,
        border: '1px solid #002F70',
        alignItems: 'center',
        justifyContent: 'center',
        borderRadius: '50%',
        padding: '14px',
        width: '45px',
        height: '45px'
      };
    }
    return { fontSize: '18px', fontWeight: 700, gap: '18px' };
  };

  private handlePageChange = (page: number, maxPages: number) => {
    console.log('[DynamicCRUD] Page change requested', {
      requestedPage: page,
      maxPages,
      currentPage: this.state.currentPage
    });
    if (page < 1 || page > maxPages) {
      console.warn('[DynamicCRUD] Invalid page number', { page, maxPages });
      return;
    }
    const scrollToTop = this.isMobilePager();
    if (scrollToTop) this.lockListingHeight();
    this.setState({ currentPage: page }, () => {
      if (scrollToTop) this.scrollPageToTop();
    });
  };

  // Previous / Next buttons: change page, and on mobile jump back to the top.
  private handlePagerStep = (page: number, maxPages: number) => {
    this.handlePageChange(page, maxPages);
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

  private handleRowsPerPageToggle = (event: React.MouseEvent<HTMLButtonElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    this.setState((prev) => ({ rowsPerPageDropdownOpen: !prev.rowsPerPageDropdownOpen }));
  };

  private handleRowsPerPageSelect = (newItemsPerPage: number): void => {
    if (newItemsPerPage === this.state.itemsPerPage) {
      this.setState({ rowsPerPageDropdownOpen: false });
      return;
    }

    this.setState({
      itemsPerPage: newItemsPerPage,
      currentPage: 1,
      rowsPerPageDropdownOpen: false
    });
  };

  private handleRowsPerPageClickOutside = (event: MouseEvent): void => {
    if (!this.state.rowsPerPageDropdownOpen) return;

    const target = event.target as Node | null;
    if (!target) return;

    // Fast fix: if click happened inside ANY rows-per-page dropdown, do nothing.
    if (target instanceof Element) {
      const clickedInsideRowsDropdown = !!target.closest('.dahc-rows-per-page-custom-dropdown');
      if (clickedInsideRowsDropdown) return;
    }

    this.setState({ rowsPerPageDropdownOpen: false });
  };

  private handleCreate = () => {
    
    if (this.modalService) {
      void this.modalService.openCreateModal();
    } else {
      console.error('[DynamicCRUD] Modal service not initialized.');
      this.setState({ error: this.state.isArabic ? "خدمة النموذج غير مهيأة." : "Modal service not initialized." });
    }
  };

  private handleEdit = (item: IItem) => {
    
    this.setState({
      showModal: true,
      modalType: 'edit',
      editingItem: item,
      selectedItem: item
    });
  };


  private closeModal = () => {
    console.log('[DynamicCRUD] closeModal called', {
      previousModalType: this.state.modalType,
      hadEditingItem: !!this.state.editingItem
    });
    this.setState({
      showModal: false,
      modalType: null,
      editingItem: null,
      selectedItem: null
    });
  };

  private handleXButtonClick = (e: React.MouseEvent) => {
    
    e.preventDefault();
    e.stopPropagation();
    this.closeModal();
  };

  private handleCancelButtonClick = (e: React.MouseEvent) => {
    
    e.preventDefault();
    e.stopPropagation();
    this.closeModal();
  };

  private handleBackdropClick = (_e: React.MouseEvent) => {
    // Backdrop click disabled - modal closes only via explicit buttons
  };

  /**
   * Check if current user has permission to delete items
   * Returns true if:
   * - User is a site owner (ALWAYS allowed), OR
   * - User is a member of the specified SharePoint group (if deletePermissionGroup is set)
   * Returns false otherwise
   * 
   * Note: Owners are ALWAYS allowed to delete, regardless of group configuration.
   */
  private async checkDeletePermission(): Promise<boolean> {
    const { deletePermissionGroup, siteRoot, context } = this.props;

    
    
    

    try {
      
      const targetSP: SPFI = getSP(context, siteRoot);
      

      // ✅ Always allow Site Collection Admins (strict check: IsSiteAdmin only)
      try {
        if (!this.modalService) {
          await this.initializeModalService();
        }

        const isSiteAdmin = await this.modalService!.isUserSiteAdmin();
        
        if (isSiteAdmin) {
          
          
          
          return true;
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] Site admin check failed (continuing with other checks):', e?.message || e);
      }

      const currentUserLoginName = context.pageContext.user.loginName;
      

      // Get the actual current user from SharePoint to get the correct login format
      let actualCurrentUser: any = null;
      try {
        actualCurrentUser = await targetSP.web.currentUser();
        console.log('[DynamicCRUD] Got current user from SharePoint:', {
          loginName: actualCurrentUser.LoginName,
          id: actualCurrentUser.Id,
          isSiteAdmin: actualCurrentUser.IsSiteAdmin,
          email: actualCurrentUser.Email
        });
      } catch {
        console.warn('[DynamicCRUD] Could not get current user from SharePoint, using context login name');
      }

      // Use SharePoint login name if available, otherwise use context login name
      const userLoginName = actualCurrentUser?.LoginName || currentUserLoginName;

      // Fast path: user has explicit permission to delete list items
      try {
        const perms = await targetSP.web.getCurrentUserEffectivePermissions();
        const canDelete = targetSP.web.hasPermissions(perms, PermissionKind.ManageWeb);
        
        if (canDelete) {
          
          
          
          return true;
        }
      } catch (e: any) {
        console.warn('[DynamicCRUD] Could not evaluate DeleteListItems permission (continuing):', e?.message || e);
      }

      console.log('[DynamicCRUD] Checking delete permission', {
        contextLoginName: currentUserLoginName,
        sharePointLoginName: actualCurrentUser?.LoginName,
        usingLoginName: userLoginName,
        deletePermissionGroup: deletePermissionGroup || '(not specified)',
        siteRoot: siteRoot || '(current site)',
        userDisplayName: context.pageContext.user.displayName,
        userEmail: context.pageContext.user.email,
        siteAbsoluteUrl: context.pageContext.site.absoluteUrl
      });

      // Helper function to normalize login names for comparison
      // SharePoint login names can be in format: "i:0#.f|membership|user@domain.com" or just "user@domain.com"
      const normalizeLoginName = (login: string): string => {
        if (!login) return '';
        // Remove the claim prefix if present (e.g., "i:0#.f|membership|" or "i:0#.w|")
        return login.replace(/^i:0#\.(f|w)\|membership\|/i, '').toLowerCase().trim();
      };

      const normalizedUserLogin = normalizeLoginName(userLoginName);
      console.log('[DynamicCRUD] Normalized user login for comparison:', {
        original: userLoginName,
        normalized: normalizedUserLogin
      });

      // ALWAYS check if user is site owner first - owners can ALWAYS delete
      // Try multiple possible owner group names
      const ownerGroupNames = ['Owners', 'Site Owners', 'Site Collection Owners'];
      const adminGroupNames = ['Admins', 'Site Admins', 'Administrators', 'Site Collection Administrators'];

      

      // Try site collection level first (where Owners group usually is)
      
      for (const groupName of ownerGroupNames) {
        try {
          
          const ownerGroups = await targetSP.site.rootWeb.siteGroups.filter(`Title eq '${groupName}'`)();
          

          if (ownerGroups && ownerGroups.length > 0) {
            
            const ownerGroupUsers = await targetSP.site.rootWeb.siteGroups.getById(ownerGroups[0].Id).users();
            console.log('[DynamicCRUD] Site collection owner group users:', {
              groupName,
              groupId: ownerGroups[0].Id,
              userCount: ownerGroupUsers.length,
              userLogins: ownerGroupUsers.map((u: any) => u.LoginName)
            });

            // Check by LoginName (normalized comparison)
            const isOwner = ownerGroupUsers.some((groupUser: any) => {
              const groupLogin = groupUser.LoginName || '';
              const normalizedGroupLogin = normalizeLoginName(groupLogin);
              const matches = normalizedGroupLogin === normalizedUserLogin ||
                groupLogin === userLoginName ||
                groupLogin.toLowerCase() === userLoginName.toLowerCase();
              if (matches) {
                
              }
              return matches;
            });

            if (isOwner) {
              
              
              
              
              return true;
            } else {
              
            }
          } else {
            
          }
        } catch (ownerCheckError) {
          console.error(`[DynamicCRUD] ❌ Error checking site collection ${groupName} group:`, ownerCheckError);
          console.error('[DynamicCRUD] Error details:', {
            message: ownerCheckError?.message,
            stack: ownerCheckError?.stack
          });
        }
      }

      // Also try web level groups (in case they're defined at web level)
      
      for (const groupName of ownerGroupNames) {
        try {
          
          const ownerGroups = await targetSP.web.siteGroups.filter(`Title eq '${groupName}'`)();
          

          if (ownerGroups && ownerGroups.length > 0) {
            
            const ownerGroupUsers = await targetSP.web.siteGroups.getById(ownerGroups[0].Id).users();
            console.log('[DynamicCRUD] Web owner group users:', {
              groupName,
              groupId: ownerGroups[0].Id,
              userCount: ownerGroupUsers.length,
              userLogins: ownerGroupUsers.map((u: any) => u.LoginName)
            });

            // Check by LoginName (normalized comparison)
            const isOwner = ownerGroupUsers.some((groupUser: any) => {
              const groupLogin = groupUser.LoginName || '';
              const normalizedGroupLogin = normalizeLoginName(groupLogin);
              const matches = normalizedGroupLogin === normalizedUserLogin ||
                groupLogin === userLoginName ||
                groupLogin.toLowerCase() === userLoginName.toLowerCase();
              if (matches) {
                
              }
              return matches;
            });

            if (isOwner) {
              
              
              
              
              return true;
            } else {
              
            }
          } else {
            
          }
        } catch (ownerCheckError) {
          console.error(`[DynamicCRUD] ❌ Error checking web ${groupName} group:`, ownerCheckError);
          console.error('[DynamicCRUD] Error details:', {
            message: ownerCheckError?.message,
            stack: ownerCheckError?.stack
          });
        }
      }
      

      // Check if user is in an Admins group (also allowed to delete by default)
      
      
      for (const groupName of adminGroupNames) {
        try {
          
          const adminGroups = await targetSP.site.rootWeb.siteGroups.filter(`Title eq '${groupName}'`)();
          

          if (adminGroups && adminGroups.length > 0) {
            
            const adminGroupUsers = await targetSP.site.rootWeb.siteGroups.getById(adminGroups[0].Id).users();

            const isAdminGroupMember = adminGroupUsers.some((groupUser: any) => {
              const groupLogin = groupUser.LoginName || '';
              const normalizedGroupLogin = normalizeLoginName(groupLogin);
              const matches = normalizedGroupLogin === normalizedUserLogin ||
                groupLogin === userLoginName ||
                groupLogin.toLowerCase() === userLoginName.toLowerCase();
              if (matches) {
                
              }
              return matches;
            });

            if (isAdminGroupMember) {
              
              
              
              
              return true;
            }
          }
        } catch (adminCheckError) {
          console.error(`[DynamicCRUD] ❌ Error checking site collection ${groupName} group:`, adminCheckError);
          console.error('[DynamicCRUD] Error details:', {
            message: adminCheckError?.message,
            stack: adminCheckError?.stack
          });
        }
      }

      
      for (const groupName of adminGroupNames) {
        try {
          
          const adminGroups = await targetSP.web.siteGroups.filter(`Title eq '${groupName}'`)();
          

          if (adminGroups && adminGroups.length > 0) {
            
            const adminGroupUsers = await targetSP.web.siteGroups.getById(adminGroups[0].Id).users();

            const isAdminGroupMember = adminGroupUsers.some((groupUser: any) => {
              const groupLogin = groupUser.LoginName || '';
              const normalizedGroupLogin = normalizeLoginName(groupLogin);
              const matches = normalizedGroupLogin === normalizedUserLogin ||
                groupLogin === userLoginName ||
                groupLogin.toLowerCase() === userLoginName.toLowerCase();
              if (matches) {
                
              }
              return matches;
            });

            if (isAdminGroupMember) {
              
              
              
              
              return true;
            }
          }
        } catch (adminCheckError) {
          console.error(`[DynamicCRUD] ❌ Error checking web ${groupName} group:`, adminCheckError);
          console.error('[DynamicCRUD] Error details:', {
            message: adminCheckError?.message,
            stack: adminCheckError?.stack
          });
        }
      }
      

      // Also check if user is a site collection administrator
      try {
        
        const currentUser = await targetSP.web.currentUser();
        console.log('[DynamicCRUD] Current user info', {
          loginName: currentUser.LoginName,
          id: currentUser.Id,
          isSiteAdmin: currentUser.IsSiteAdmin,
          email: currentUser.Email
        });

        if (currentUser.IsSiteAdmin) {
          
          
          
          return true;
        } else {
          
        }
      } catch (adminCheckError) {
        console.error('[DynamicCRUD] ❌ Error checking site admin status:', adminCheckError);
        console.error('[DynamicCRUD] Error details:', {
          message: adminCheckError?.message,
          stack: adminCheckError?.stack
        });
      }

      
      // Check if user has Full Control permissions by checking effective permissions on the list
      // This is a more reliable way to check if user has owner-level permissions
      try {
  const { itemsList } = this.props;

  if (itemsList) {
    const currentUser = await targetSP.web.currentUser();
    const list = targetSP.web.lists.getByTitle(itemsList);

    // Safely attempt effective permissions check, swallowing 403 gracefully
    try {
      const userEffectivePermissions = await list.getUserEffectivePermissions(currentUser.LoginName);

      console.log('[DynamicCRUD] User effective permissions:', {
        High: userEffectivePermissions.High,
        Low: userEffectivePermissions.Low,
        hasFullControl: userEffectivePermissions.High === 2147483647 && userEffectivePermissions.Low === 4294967295
      });

      // Check if user has Full Control (owner) permissions
      if (userEffectivePermissions.High === 2147483647 && userEffectivePermissions.Low === 4294967295) {
        return true;
      }
    } catch (permInnerErr: any) {
      // Silently bypass 403 errors for regular users to prevent execution delay
      const msg = String(permInnerErr?.message || permInnerErr);
      if (!msg.includes('403') && !msg.includes('UnauthorizedAccessException')) {
        console.warn('[DynamicCRUD] Non-403 error checking user effective permissions:', permInnerErr);
      }
    }
  }
} catch (permissionCheckError) {
  console.warn('[DynamicCRUD] Error in permissions block skipped.');
}

      // If no permission group is specified, only owners can delete (already checked above)
      if (!deletePermissionGroup || deletePermissionGroup.trim() === '') {
        
        return false;
      }

      // Check if user is in the specified group
      if (deletePermissionGroup && deletePermissionGroup.trim() !== '') {
        try {
          

          // Try site collection level first
          
          let groups = await targetSP.site.rootWeb.siteGroups.filter(`Title eq '${deletePermissionGroup}'`)();
          

          // If not found at site collection level, try web level
          if (!groups || groups.length === 0) {
            
            groups = await targetSP.web.siteGroups.filter(`Title eq '${deletePermissionGroup}'`)();
            
          }

          if (groups && groups.length > 0) {
            const groupId = groups[0].Id;
            

            // Try to get users - try site collection first, then web
            let groupUsers: any[] = [];
            try {
              groupUsers = await targetSP.site.rootWeb.siteGroups.getById(groupId).users();
              
            } catch {
              
              groupUsers = await targetSP.web.siteGroups.getById(groupId).users();
              
            }
            console.log('[DynamicCRUD] Permission group users:', {
              groupName: deletePermissionGroup,
              groupId,
              userCount: groupUsers.length,
              userLogins: groupUsers.map((u: any) => u.LoginName),
              normalizedUserLogins: groupUsers.map((u: any) => normalizeLoginName(u.LoginName || ''))
            });

            // Check by LoginName (normalized comparison)
            const isInGroup = groupUsers.some((user: any) => {
              const groupLogin = user.LoginName || '';
              const normalizedGroupLogin = normalizeLoginName(groupLogin);
              const matches = normalizedGroupLogin === normalizedUserLogin ||
                groupLogin === userLoginName ||
                groupLogin.toLowerCase() === userLoginName.toLowerCase();
              if (matches) {
                
              } else {
                
              }
              return matches;
            });

            if (isInGroup) {
              
              
              
              
              return true;
            } else {
              
            }
          } else {
            console.warn(`[DynamicCRUD] ❌ Delete permission group not found: "${deletePermissionGroup}"`);
            console.warn('[DynamicCRUD] Make sure the group name is exactly correct (case-sensitive)');
          }
        } catch (groupCheckError) {
          console.error('[DynamicCRUD] ❌ Error checking group membership:', groupCheckError);
          console.error('[DynamicCRUD] Error details:', {
            message: groupCheckError?.message,
            stack: groupCheckError?.stack
          });
        }
      }

      
      
      
      
      
      
      
      return false;
    } catch (error: any) {
      console.error('========================================');
      console.error('[DynamicCRUD] ❌ EXCEPTION IN DELETE PERMISSION CHECK');
      console.error('[DynamicCRUD] Error type:', typeof error);
      console.error('[DynamicCRUD] Error:', error);
      console.error('[DynamicCRUD] Error message:', error?.message || 'No message');
      console.error('[DynamicCRUD] Error stack:', error?.stack || 'No stack');
      if (error?.response) {
        console.error('[DynamicCRUD] Error response status:', error.response.status);
        console.error('[DynamicCRUD] Error response data:', error.response.data);
      }
      if (error?.status) {
        console.error('[DynamicCRUD] Error status:', error.status);
      }
      if (error?.statusText) {
        console.error('[DynamicCRUD] Error statusText:', error.statusText);
      }
      console.error('========================================');
      console.error('========================================');
      console.error('[DynamicCRUD] ❌ ERROR CHECKING DELETE PERMISSION');
      console.error('[DynamicCRUD] Error:', error);
      console.error('========================================');
      // On error, deny permission for safety
      return false;
    }
  }

  private handleDelete = async (itemId: number) => {
    
    // Confirmation is now handled by the delete confirmation modal

    // Check delete permission
    const hasPermission = await this.checkDeletePermission();
    if (!hasPermission) {
      const errorMsg = this.state.isArabic
        ? "ليس لديك صلاحية لحذف العناصر. يجب أن تكون مالك الموقع أو عضواً في المجموعة المحددة."
        : "You do not have permission to delete items. You must be a site owner or a member of the specified group.";
      this.setState({ error: errorMsg });
      console.warn('[DynamicCRUD] Delete denied: insufficient permissions');
      return;
    }

    const { itemsList, siteRoot, context } = this.props;
    if (!itemsList || itemsList.trim() === "") {
      console.warn('[DynamicCRUD] Delete failed: itemsList not specified');
      this.setState({ error: this.state.isArabic ? "لم يتم تحديد قائمة العناصر" : "Items list not specified" });
      return;
    }

    
    const targetSP: SPFI = getSP(context, siteRoot);

    try {
      // ✅ Get item values before deletion for history tracking
      const item = await targetSP.web.lists.getByTitle(itemsList)
        .items.getById(itemId)
        .select('*')();

      // Delete the item
      await targetSP.web.lists.getByTitle(itemsList).items.getById(itemId).delete();
      

      // ✅ Track deletion in history
      const historyService = new HistoryTrackingService(targetSP, 'Case Logs');
      const userName = context.pageContext.user.displayName || context.pageContext.user.email || context.pageContext.user.loginName || 'Unknown';
      void historyService.trackDeletion(
        itemId,
        item as Record<string, any>,
        itemsList,
        userName
      );

      await this.loadItems(this.state.selectedTabId || undefined);
    } catch (err: any) {
      console.error('[DynamicCRUD] Error deleting item:', err);
      this.setState({ error: this.state.isArabic ? "فشل الحذف" : "Failed to delete item" });
    }
  };

  private handleSave = async (itemData: Record<string, unknown>): Promise<void> => {
    const { itemsList, siteRoot, context } = this.props;
    const isUpdate = !!this.state.editingItem;
    console.log('[DynamicCRUD] Save action triggered', {
      isUpdate,
      itemId: this.state.editingItem?.Id,
      itemDataKeys: Object.keys(itemData),
      itemsList
    });

    if (!itemsList || itemsList.trim() === "") {
      console.warn('[DynamicCRUD] Save failed: itemsList not specified');
      this.setState({ error: this.state.isArabic ? "لم يتم تحديد قائمة العناصر" : "Items list not specified" });
      return;
    }

    const targetSP: SPFI = getSP(context, siteRoot);

    try {
      if (this.state.editingItem) {
        // Update existing item
        console.log('[DynamicCRUD] Updating item in SharePoint', {
          itemsList,
          itemId: this.state.editingItem.Id,
          itemData
        });
        await targetSP.web.lists.getByTitle(itemsList).items.getById(this.state.editingItem.Id).update(itemData);
        
      } else {
        // Create new item
        
        const newItem = await targetSP.web.lists.getByTitle(itemsList).items.add(itemData);
        console.log('[DynamicCRUD] Item created successfully', { newItemId: newItem.data?.Id });
      }

      this.closeModal();
      await this.loadItems(this.state.selectedTabId || undefined);
    } catch (err: any) {
      console.error('[DynamicCRUD] Error saving item:', err);
      this.setState({ error: this.state.isArabic ? "فشل الحفظ" : "Failed to save item" });
    }
  };

  private initializeModalService = async (): Promise<void> => {
    const createTemplateToUse = this.props.formOnly ? this.props.workflowFormTemplate : this.props.createFormTemplate;
    const editTemplateToUse = this.props.formOnly ? this.props.workflowFormTemplate : this.props.editFormTemplate;
    const createConditionsToUse = this.props.formOnly ? this.props.workflowFormConditions : this.props.createFormConditions;
    const editConditionsToUse = this.props.formOnly ? this.props.workflowFormConditions : this.props.editFormConditions;

    const config: IModalConfig = {
      itemsList: this.props.itemsList,
      AnnouncementTestEmail: this.props.AnnouncementTestEmail,
      siteRoot: this.props.siteRoot,
      enablePreview: this.props.enablePreview,
      createFormTitle: this.props.createFormTitle,
      editFormTitle: this.props.editFormTitle,
      createFormTemplate: createTemplateToUse,
      editFormTemplate: editTemplateToUse,
      createFormConditions: createConditionsToUse,
      editFormConditions: editConditionsToUse,
      context: this.props.context,
      isArabic: this.state.isArabic,
      workflowMappingJson: this.props.formOnly ? this.props.workflowMappingJson : undefined,
      workflowReadLists: this.props.formOnly ? this.props.workflowReadLists : undefined,
      workflowWriteLists: this.props.formOnly ? this.props.workflowWriteLists : undefined,
      commentList: this.props.commentList ? {
        listName: this.props.commentList,
        formTemplate: this.props.commentFormTemplate
      } : undefined,
      commentFormConditions: this.props.commentFormConditions,
      enableRichText: this.props.enableRichText,
      enableTimePicker: this.props.enableTimePicker,
      beforeSubmit: this.props.beforeSubmit,
      richTextFields: this.props.richTextFields,
      documentLibraryName: this.props.documentLibraryName,
      attachmentsFieldName: this.props.attachmentsFieldName,
      isAnnouncementForm: this.props.isAnnouncementForm,
      isAnnouncementArchive: this.props.isAnnouncementArchive,
      caseAttachmentsLookupField: this.props.caseAttachmentsLookupField,
      customJs: this.props.customJs,
      onDeleteConfirmed: this.handleDelete,
      checkDeletePermission: () => this.checkDeletePermission()
    };

    console.log('[DynamicCRUD] Rich text props passed to modal service', {
      enableRichText: this.props.enableRichText,
      richTextFields: this.props.richTextFields,
      richTextFieldsCount: this.props.richTextFields?.length || 0
    });

    console.log('[DynamicCRUD] Modal service config with form conditions:', {
      hasCreateConditions: !!config.createFormConditions,
      createConditionsLength: config.createFormConditions?.length || 0,
      createConditionsPreview: config.createFormConditions?.substring(0, 100) || 'none',
      hasEditConditions: !!config.editFormConditions,
      editConditionsLength: config.editFormConditions?.length || 0,
      editConditionsPreview: config.editFormConditions?.substring(0, 100) || 'none'
    });

    console.log('[DynamicCRUD] Initializing modal service', {
      hasTemplate: !!this.props.createFormTemplate,
      templateLength: this.props.createFormTemplate?.length || 0,
      templatePreview: this.props.createFormTemplate?.substring(0, 100) || 'empty',
      itemsList: this.props.itemsList
    });

    // If service exists, update its config instead of recreating
    if (this.modalService) {
      this.modalService.updateConfig(config);
      this.modalService.detachModalListeners();
      await this.modalService.attachModalListeners();
    } else {
      // Create new service
      this.modalService = new DynamicModalService(config);
      await this.modalService.attachModalListeners();
    }

    if (this.props.formOnly) {
      await this.renderInlineFormOnly();
    }

    console.log('[DynamicCRUD] Modal service initialized', {
      hasTemplate: !!this.props.createFormTemplate,
      templateLength: this.props.createFormTemplate?.length || 0
    });
  };

  private handleItemCreated = async (event: CustomEvent): Promise<void> => {
    
    // Reload items after creation
    await this.loadItems(this.state.selectedTabId || undefined);
  };

  private handleItemUpdated = async (event: CustomEvent): Promise<void> => {
    
    // Reload items after update
    await this.loadItems(this.state.selectedTabId || undefined);
  };

  /**
   * Get visible fields from SharePoint list default view
   * Returns array of field internal names that are visible in the list view
   */
  // private async getListViewFields(listName?: string): Promise<string[]> {
  //   if (!listName || !this.props.context) {
  //     return [];
  //   }

  //   try {
  //     const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
  //     const baseUrl = this.props.siteRoot || this.props.context.pageContext.web.absoluteUrl;

  //     // Try to get the default view (usually "All Items")
  //     let viewFields: string[] = [];

  //     try {
  //       // First, try to get "All Items" view with ListViewXml to parse fields
  //       const defaultView = await targetSP.web.lists
  //         .getByTitle(listName)
  //         .views
  //         .getByTitle('All Items')
  //         .select('Id', 'ListViewXml')();

  //       

  //       // Parse ListViewXml to extract field references
  //       if (defaultView.ListViewXml) {
  //         const xmlString = defaultView.ListViewXml as string;
  //         // Extract field references from ViewFields in XML
  //         const fieldMatches = xmlString.match(/<FieldRef\s+Name="([^"]+)"/gi);
  //         if (fieldMatches) {
  //           viewFields = fieldMatches.map(match => {
  //             const nameMatch = match.match(/Name="([^"]+)"/i);
  //             return nameMatch ? nameMatch[1] : null;
  //           }).filter((f): f is string => f !== null);
  //           
  //         }
  //       }

  //       // If ListViewXml parsing didn't work, try REST API ViewFields endpoint
  //       if (viewFields.length === 0) {
  //         
  //         const viewFieldsUrl = `${baseUrl}/_api/web/lists/getByTitle('${encodeURIComponent(listName)}')/views('${defaultView.Id}')/ViewFields`;
  //         const response: SPHttpClientResponse = await this.props.context.spHttpClient.get(
  //           viewFieldsUrl,
  //           SPHttpClient.configurations.v1,
  //           {
  //             headers: {
  //               'Accept': 'application/json;odata=verbose',
  //               'Content-Type': 'application/json'
  //             }
  //           }
  //         );

  //         if (response.ok) {
  //           const data = await response.json();
  //           

  //           // The response structure can vary - try different possible structures
  //           if (data.d && data.d.Items) {
  //             viewFields = data.d.Items;
  //           } else if (data.Items) {
  //             viewFields = data.Items;
  //           } else if (data.d && Array.isArray(data.d)) {
  //             viewFields = data.d;
  //           } else if (Array.isArray(data)) {
  //             viewFields = data;
  //           } else if (data.d && data.d.results) {
  //             viewFields = data.d.results;
  //           } else if (data.d && typeof data.d === 'object') {
  //             // Try to extract any array-like properties
  //             const keys = Object.keys(data.d);
  //             
  //             for (const key of keys) {
  //               if (Array.isArray(data.d[key])) {
  //                 viewFields = data.d[key];
  //                 
  //                 break;
  //               }
  //             }
  //           }

  //           
  //         } else {
  //           const errorText = await response.text();
  //           console.warn('[DynamicCRUD] Failed to get ViewFields:', response.status, errorText);
  //         }
  //       }
  //     } catch (error) {
  //       console.warn('[DynamicCRUD] Could not get "All Items" view, trying default view:', error);

  //       // Try to get default view or first view
  //       const views = await targetSP.web.lists
  //         .getByTitle(listName)
  //         .views
  //         .select('Id', 'Title', 'DefaultView')
  //         .top(10)();

  //       // Find default view or use first view
  //       const defaultViewItem = views.find((v: any) => v.DefaultView === true) || views[0];

  //       if (defaultViewItem) {
  //         // Get view with ListViewXml to parse fields
  //         const viewWithXml = await targetSP.web.lists
  //           .getByTitle(listName)
  //           .views
  //           .getById(defaultViewItem.Id)
  //           .select('Id', 'ListViewXml')();

  //         

  //         // Parse ListViewXml to extract field references
  //         if (viewWithXml.ListViewXml) {
  //           const xmlString = viewWithXml.ListViewXml as string;
  //           // Extract field references from ViewFields in XML
  //           const fieldMatches = xmlString.match(/<FieldRef\s+Name="([^"]+)"/gi);
  //           if (fieldMatches) {
  //             viewFields = fieldMatches.map(match => {
  //               const nameMatch = match.match(/Name="([^"]+)"/i);
  //               return nameMatch ? nameMatch[1] : null;
  //             }).filter((f): f is string => f !== null);
  //             
  //           }
  //         }

  //         // If ListViewXml parsing didn't work, try REST API ViewFields endpoint
  //         if (viewFields.length === 0) {
  //           
  //           const viewFieldsUrl = `${baseUrl}/_api/web/lists/getByTitle('${encodeURIComponent(listName)}')/views('${defaultViewItem.Id}')/ViewFields`;
  //           const response: SPHttpClientResponse = await this.props.context.spHttpClient.get(
  //             viewFieldsUrl,
  //             SPHttpClient.configurations.v1,
  //             {
  //               headers: {
  //                 'Accept': 'application/json;odata=verbose',
  //                 'Content-Type': 'application/json'
  //               }
  //             }
  //           );

  //           if (response.ok) {
  //             const data = await response.json();
  //             

  //             // The response structure can vary - try different possible structures
  //             if (data.d && data.d.Items) {
  //               viewFields = data.d.Items;
  //             } else if (data.Items) {
  //               viewFields = data.Items;
  //             } else if (data.d && Array.isArray(data.d)) {
  //               viewFields = data.d;
  //             } else if (Array.isArray(data)) {
  //               viewFields = data;
  //             } else if (data.d && data.d.results) {
  //               viewFields = data.d.results;
  //             } else if (data.d && typeof data.d === 'object') {
  //               // Try to extract any array-like properties
  //               const keys = Object.keys(data.d);
  //               
  //               for (const key of keys) {
  //                 if (Array.isArray(data.d[key])) {
  //                   viewFields = data.d[key];
  //                   
  //                   break;
  //                 }
  //               }
  //             }

  //             
  //           } else {
  //             const errorText = await response.text();
  //             console.warn('[DynamicCRUD] Failed to get ViewFields (default view):', response.status, errorText);
  //           }
  //         }
  //       }
  //     }

  //     // Always include Id (it's usually not in ViewFields but is always visible)
  //     const fields = ['Id', ...viewFields].filter((f, i, arr) => arr.indexOf(f) === i); // Remove duplicates

  //     
  //     return fields;
  //   } catch (error) {
  //     console.warn('[DynamicCRUD] Could not get list view fields:', error);
  //     return [];
  //   }
  // }

  private handleExport = async () => {
    const { items } = this.state;
    const filteredItems = this.getSortedItems(this.applySearch(items, this.state.searchValue));

    if (!filteredItems || filteredItems.length === 0) {
      this.setState({ error: this.state.isArabic ? "لا توجد عناصر للتصدير" : "No items to export" });
      return;
    }

    // Helper to clean HTML content and format values
    const cleanValue = (value: any, header: string): string => {
      if (value === null || value === undefined || value === '') {
        return '';
      }

      const headerLower = String(header || '').toLowerCase();

      // Handle boolean-like strings/numbers (SharePoint sometimes returns Yes/No as string/number)
      if (typeof value === 'string') {
        const v = value.trim().toLowerCase();
        if (v === 'true' || v === 'yes' || v === '1') return 'TRUE';
        if (v === 'false' || v === 'no' || v === '0') return 'FALSE';
      }
      if (typeof value === 'number') {
        if (value === 1) return 'TRUE';
        if (value === 0) return 'FALSE';
      }

      const formatDateForExport = (raw: any): string | null => {
        // Prefer formatting in Dubai timezone to match SharePoint site timezone display
        try {
          // Date instance
          if (raw instanceof Date) {
            if (isNaN(raw.getTime()) || raw.getFullYear() <= 1900) return null;
            const fmt = new Intl.DateTimeFormat('en-CA', {
              timeZone: 'Asia/Dubai',
              year: 'numeric',
              month: '2-digit',
              day: '2-digit'
            });
            return fmt.format(raw);
          }

          // String cases
          if (typeof raw === 'string') {
            const s = raw.trim();

            // Already yyyy-mm-dd
            if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
              return s;
            }

            // ISO datetime
            if (/^\d{4}-\d{2}-\d{2}T/.test(s)) {
              const d = new Date(s);
              if (isNaN(d.getTime()) || d.getFullYear() <= 1900) return null;
              const fmt = new Intl.DateTimeFormat('en-CA', {
                timeZone: 'Asia/Dubai',
                year: 'numeric',
                month: '2-digit',
                day: '2-digit'
              });
              return fmt.format(d);
            }

            // Date-only formats like 1/12/2026 (assume M/D/YYYY to match your example)
            const mdy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
            if (mdy) {
              const month = Number(mdy[1]);
              const day = Number(mdy[2]);
              const year = Number(mdy[3]);
              if (!month || !day || !year) return null;
              const mm = String(month).padStart(2, '0');
              const dd = String(day).padStart(2, '0');
              return `${year}-${mm}-${dd}`;
            }
          }

          return null;
        } catch {
          return null;
        }
      };

      // Handle lookup fields (objects) - should already be normalized, but add safety check
      // This matches the logic in normalizeItemFields
      if (value && typeof value === "object" && !Array.isArray(value) && !(value instanceof Date)) {
        // Single lookup object (if not normalized)
        return value.lookupValue || value.Title || value.Name || value.Label || String(value);
      } else if (Array.isArray(value) && value.length > 0 && typeof value[0] === "object" && !(value[0] instanceof Date)) {
        // Multi-lookup field (if not normalized)
        return value.map((v: any) =>
          v.lookupValue || v.Title || v.Name || v.Label || ""
        ).filter(v => v).join(", ");
      }

      // Handle boolean values
      if (typeof value === 'boolean') {
        return value ? 'TRUE' : 'FALSE';
      }

      // Handle date fields - format consistently
      // NOTE: exclude IsApprovedDate/IsDueDate (they are boolean flags, despite containing "date")
      if (headerLower !== 'isapproveddate' && headerLower !== 'isduedate' && (
        headerLower.includes('date') ||
        headerLower.includes('on') ||
        headerLower.includes('created') ||
        headerLower.includes('modified') ||
        headerLower.includes('received')
      )) {
        const formatted = formatDateForExport(value);
        if (formatted) {
          return formatted;
        }
      }

      let stringValue = String(value);

      if (String(header || '').toLowerCase().endsWith('status')) {
        stringValue = stringValue.replace(/-/g, ' ');
      }

      // Remove "FALSE" prefix that sometimes appears in SharePoint fields
      if (stringValue.startsWith('FALSE ')) {
        stringValue = stringValue.substring(6);
      }
      if (stringValue.startsWith('TRUE ')) {
        stringValue = stringValue.substring(5);
      }

      // Strip HTML tags from content
      if (stringValue.includes('<') && stringValue.includes('>')) {
        stringValue = stringValue.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
      }

      // Clean up the string
      stringValue = stringValue.trim();

      return stringValue;
    };

    const exportColumns: Array<{ label: string; keys: string[] }> = [
      { label: 'Id', keys: ['Id', 'ID'] },
      { label: 'Title', keys: ['Title'] },
      { label: 'CaseNumber', keys: ['CaseNumber', 'CaseNo', 'Case_No', 'Case_x0020_Number'] },
      { label: 'Description', keys: ['Description', 'Description_x003a_', 'Body'] },
      { label: 'PatientName', keys: ['PatientName', 'Patient_x0020_Name', 'Patient'] },
      { label: 'ContactNumber', keys: ['ContactNumber', 'PatientContactNumber', 'PatientContact', 'Contact_x0020_Number', 'Phone', 'Mobile'] },
      { label: 'Email', keys: ['Email', 'PatientEmail', 'E_x002d_mail', 'EmailAddress'] },
      { label: 'ReceivedOn', keys: ['ReceivedOn', 'Received_x0020_On', 'ReceivedDate', 'Created'] },
      { label: 'CaseStatus', keys: ['CaseStatus', 'Status', 'Case_x0020_Status'] },
      { label: 'Type', keys: ['Type', 'Types', 'CaseType', 'Case_x0020_Type'] },
      { label: 'BusFeedback', keys: ['BusFeedback', 'BusinessF', 'BusinessFeedback', 'Business_x0020_Feedback'] },
      { label: 'TechFd', keys: ['TechFd', 'Technical', 'TechnicalFeedback', 'TechFeedback', 'Technical_x0020_Feedback'] },
      { label: 'FinalDec', keys: ['FinalDec', 'FinalDecis', 'FinalDecision', 'Final_x0020_Decision'] },
      { label: 'PatientRply', keys: ['PatientRply', 'PatientRe', 'PatientReply', 'Patient_x0020_Reply'] },
      { label: 'Implementation', keys: ['Implementation', 'Implemen', 'ImplementationStatus', 'Implementation_x0020_Status'] },
      { label: 'Ivanti', keys: ['Ivanti', 'IvantiTick', 'IvantiTicket', 'Ivanti_x0020_Ticket'] },
      { label: 'ClosedDate', keys: ['ClosedDate', 'ClosedOn', 'Closed_x0020_On', 'Closed'] },
      { label: 'ApprovedDate', keys: ['ApprovedDate', 'ApprovedOn', 'Approved_x0020_Date', 'ApprovalDate', 'Approval_x0020_Date', 'BeReadyBy', 'BeReady_x0020_By'] },
      { label: 'DueDate', keys: ['DueDate', 'PortalDueDate', 'Due_x0020_Date'] },
      { label: 'Decision', keys: ['Decision', 'Decision0', 'Decision_x0020_', 'Decision_x0020_Status'] },
      { label: 'IsApprovedDate', keys: ['IsApprovedDate', 'IsApproved', 'Approved', 'ApprovalStatus', 'IsApproved_x003f_'] },
      { label: 'IsDueDate', keys: ['IsDueDate', 'DueDateFlag', 'IsDue_x0020_Date', 'IsDue', 'DueFlag'] }
    ];

    const getItemValueByAliases = (item: any, keys: string[]): any => {
      if (!item || typeof item !== 'object') return undefined;
      for (const k of keys) {
        if (Object.prototype.hasOwnProperty.call(item, k)) {
          return item[k];
        }
        const foundKey = Object.keys(item).find(existing => existing.toLowerCase() === String(k).toLowerCase());
        if (foundKey) {
          return (item as any)[foundKey];
        }
      }
      return undefined;
    };

    // Prepare data for Excel
    const excelData = filteredItems.map(item => {
      const row: any = {};
      exportColumns.forEach(col => {
        let value = getItemValueByAliases(item, col.keys);

        // Fallbacks for boolean flags if field is missing
        if (value === undefined) {
          if (col.label === 'IsApprovedDate') {
            // If an ApprovedDate exists, treat flag as TRUE; otherwise FALSE
            const approvedDateVal = getItemValueByAliases(item, ['ApprovedDate', 'ApprovedOn', 'Approved_x0020_Date', 'ApprovalDate', 'Approval_x0020_Date']);
            value = approvedDateVal ? true : false;
          } else if (col.label === 'IsDueDate') {
            // Default to FALSE when flag is missing
            value = false;
          }
        }

        row[col.label] = cleanValue(value, col.label);
      });
      return row;
    });

    // Create workbook and worksheet
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(excelData);

    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');

    // Generate Excel file buffer
    const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.setAttribute('href', url);
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, -5);
    link.setAttribute('download', `Cases_${timestamp}.xlsx`);
    link.style.visibility = 'hidden';

    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  private formatDateTimeUniversal(value: string): { date: string; time: string; full: string } {
    if (!value) return { date: "", time: "", full: "" };

    const dtRaw = new Date(value);
    if (isNaN(dtRaw.getTime())) return { date: "", time: "", full: "" };

    // --- Convert to Dubai timezone ---
    const dt = new Date(dtRaw.toLocaleString("en-US", { timeZone: "Asia/Dubai" }));

    const isArabic = this.state.isArabic;

    // --- General Utils ---
    const two = (n: number) => n.toString().padStart(2, "0");
    const toArabic = (str: string) =>
      str.replace(/[0-9]/g, d => this.toArabicNumerals(d));

    const monthsShortEN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const monthsAR = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];

    const day = dt.getDate();
    const month = dt.getMonth();
    const year = dt.getFullYear();

    const hours = dt.getHours();
    const minutes = two(dt.getMinutes());
    const ampm = hours >= 12 ? "PM" : "AM";
    const ampmAr = hours >= 12 ? "م" : "ص";
    const hour12 = hours % 12 || 12;
    const hour12_2 = two(hour12);

    // Base outputs
    let outDate = "";
    let outTime = "";
    let outFull = "";

    // Default format: dd MMM yyyy (like "08 Aug 2025" with zero-padded day)
    const monthName = isArabic ? monthsAR[month] : monthsShortEN[month];
    const day2 = two(day); // Zero-padded day
    outDate = `${day2} ${monthName} ${year}`;
    outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
    outFull = `${outDate} ${outTime}`.trim();

    // ----------- ARABIC TRANSLATION -----------
    if (isArabic) {
      outDate = toArabic(outDate);
      outTime = toArabic(outTime);
      outFull = toArabic(outFull);
    }

    return {
      date: outDate,
      time: outTime,
      full: outFull
    };
  }

  private renderModal = (): React.ReactElement => {
    const { modalType, editingItem, isArabic } = this.state;

    if (!modalType) return <></>;

    let modalTitle = "";
    let modalBody: React.ReactNode = null;
    const showFooter = true;
    let footerButtons: React.ReactNode = null;

    switch (modalType) {
      case 'create': {
        modalTitle = String(this.props.createFormTitle || '').trim() || (isArabic ? "إضافة عنصر جديد" : "Add New Item");
        modalBody = (
          <div>
            <p style={{ marginBottom: "1rem" }}>
              {isArabic ? "نموذج الإضافة سيتم إضافته لاحقاً" : "Create form will be added later"}
            </p>
            <p style={{ fontSize: "14px", color: "#666" }}>
              {isArabic
                ? "سيتم إنشاء نموذج ديناميكي بناءً على حقول القائمة"
                : "A dynamic form will be created based on list fields"}
            </p>
          </div>
        );
        footerButtons = (
          <>
            <button
              type="button"
              className="btn btn-secondary"
              onClick={this.handleCancelButtonClick}
            >
              {isArabic ? "إلغاء" : "Cancel"}
            </button>
            <button
              type="button"
              className="btn btn-primary"
              onClick={() => this.handleSave({})}
            >
              {isArabic ? "حفظ" : "Save"}
            </button>
          </>
        );
        break;
      }

      case 'edit': {
        modalTitle = String(this.props.editFormTitle || '').trim() || (isArabic ? "تعديل العنصر" : "Edit Item");
        modalBody = (
          <div>
            <p style={{ marginBottom: "1rem" }}>
              {isArabic ? "نموذج التعديل سيتم إضافته لاحقاً" : "Edit form will be added later"}
            </p>
            {editingItem && (
              <div style={{ fontSize: "14px", color: "#666" }}>
                <p><strong>{isArabic ? "معرف العنصر:" : "Item ID:"}</strong> {editingItem.Id}</p>
                <p style={{ fontSize: "14px", color: "#666" }}>
                  {isArabic
                    ? "سيتم إنشاء نموذج ديناميكي بناءً على حقول القائمة"
                    : "A dynamic form will be created based on list fields"}
                </p>
              </div>
            )}
          </div>
        );
        footerButtons = (
          <>
            <button
              type="button"
              className="btn btn-secondary"
              onClick={this.handleCancelButtonClick}
            >
              {isArabic ? "إلغاء" : "Cancel"}
            </button>
            <button
              type="button"
              className="btn btn-primary"
              onClick={() => this.handleSave({})}
            >
              {isArabic ? "حفظ" : "Save"}
            </button>
          </>
        );
        break;
      }


      default:
        return <></>;
    }

    return (
      <>
        {/* Modal Backdrop */}
        <div
          className="modal-backdrop fade show"
          style={{
            position: "fixed",
            top: 0,
            left: 0,
            width: "100%",
            height: "100%",
            backgroundColor: "rgba(0, 0, 0, 0.5)",
            zIndex: 1040
          }}
          onClick={this.handleBackdropClick}
        />

        {/* Modal */}
        <div
          className="modal fade show"
          style={{
            display: "block",
            position: "fixed",
            top: 0,
            left: 0,
            width: "100%",
            height: "100%",
            zIndex: 1050,
            overflow: "auto",
            backgroundColor: "rgba(0, 0, 0, 0.5)"
          }}
          tabIndex={-1}
          role="dialog"
          aria-modal="true"
          onClick={this.handleBackdropClick}
        >
          <div
            className="modal-dialog modal-dialog-centered modal-dialog-scrollable"
            style={{ maxWidth: "600px", margin: "1.75rem auto" }}
            onClick={(e) => e.stopPropagation()}
          >
            <div className="modal-content" style={{ borderRadius: "8px", border: "none", boxShadow: "0 4px 6px rgba(0, 0, 0, 0.1)" }}>
              <div className="modal-header" style={{ borderBottom: "1px solid #dee2e6", padding: "1rem 1.5rem" }}>
                <h5 className="modal-title" style={{ margin: 0, fontWeight: 600, fontSize: "1.25rem" }}>
                  {modalTitle}
                </h5>
                <button
                  type="button"
                  className="btn-close"
                  onClick={this.handleXButtonClick}
                  aria-label={isArabic ? "إغلاق" : "Close"}
                  style={{
                    background: "none",
                    border: "none",
                    fontSize: "1.5rem",
                    fontWeight: "bold",
                    cursor: "pointer",
                    padding: "0",
                    width: "30px",
                    height: "30px",
                    lineHeight: "1",
                    opacity: 0.5
                  }}
                >
                  ×
                </button>
              </div>

              <div className="modal-body" style={{ padding: "1.5rem", maxHeight: "70vh", overflowY: "auto" }}>
                {modalBody}
              </div>

              {showFooter && (
                <div className="modal-footer" style={{ borderTop: "1px solid #dee2e6", padding: "1rem 1.5rem" }}>
                  {footerButtons}
                </div>
              )}
            </div>
          </div>
        </div>
      </>
    );
  };

  private extractSortableColumns = (headerTemplate?: string): string[] => {
    if (!headerTemplate) {
      
      return [];
    }

    // Extract field names from data-sortable attributes
    const sortableMatches = headerTemplate.match(/data-sortable="([^"]+)"/g);
    if (!sortableMatches) {
      
      return [];
    }

    const columns = sortableMatches.map(match => {
      const fieldMatch = match.match(/data-sortable="([^"]+)"/);
      return fieldMatch ? fieldMatch[1] : '';
    }).filter(Boolean);

    
    return columns;
  };

  private imageAttachmentRoot = '';

  private replaceTemplatePlaceholders = (template: string, item: any): string => {
    let result = template;
    const placeholders: string[] = [];

    console.log('[DynamicCRUD] Replacing template placeholders', {
      templateLength: template.length,
      itemId: item.Id,
      itemKeys: Object.keys(item).length
    });

    // Fix unquoted attribute placeholders that would break when values contain spaces.
    // Example: data-status={{Status}} -> data-status="{{Status}}"
    // This is intentionally narrow (data-status only) to avoid unintended template mutations.
    result = result.replace(/\bdata-status\s*=\s*\{\{(\w+)\}\}/g, 'data-status="{{$1}}"');

    // EvaluationDetails.aspx: prevent template-injected status update action buttons from rendering.
    // These are meant for JobApplicants/flow pages and cause duplicate action buttons on responsive/card layouts.
    try {
      const path = String(window.location.pathname || '').toLowerCase();
      const isEvaluationDetails = path.endsWith('/evaluationdetails.aspx') || path.endsWith('evaluationdetails.aspx');
      if (isEvaluationDetails) {
        // Remove any button that triggers the update status modal/redirect.
        result = result.replace(/<button\b[^>]*\bdata-applicant-update-status\b[^>]*>[\s\S]*?<\/button>/gi, '');
      }
    } catch {
      // ignore
    }

    // Hide row actions ONLY in JobApplicants.aspx when the vacancy is closed.
    // We rely on headerDynamicItem (Vacancies by JobID) to determine ClosingDate.
    try {
      const path = String(window.location.pathname || '').toLowerCase();
      const isJobApplicants = path.endsWith('/jobapplicants.aspx') || path.endsWith('jobapplicants.aspx');
      if (isJobApplicants) {
        const closingRaw = (this.state.headerDynamicItem && (this.state.headerDynamicItem as any).ClosingDate) ||
          (this.state.headerDynamicItem && (this.state.headerDynamicItem as any).closingDate) ||
          (this.state.headerDynamicItem && (this.state.headerDynamicItem as any).Closingdate);

        let vacancyClosed = false;
        if (closingRaw) {
          const d = new Date(String(closingRaw));
          if (!isNaN(d.getTime())) {
            d.setHours(23, 59, 59, 999);
            vacancyClosed = new Date() > d;
          }
        }

        if (vacancyClosed) {
          // Remove the entire Actions cell if present, otherwise remove the actions wrapper.
          result = result.replace(/<td\b[^>]*data-label\s*=\s*["']Actions["'][^>]*>[\s\S]*?<\/td>/gi, '');
          result = result.replace(/<td\b[^>]*>[\s\S]*?dynamic-crud-actions-wrapper[\s\S]*?<\/td>/gi, '');
          result = result.replace(/<div\b[^>]*class\s*=\s*["'][^"']*dynamic-crud-actions-wrapper[^"']*["'][^>]*>[\s\S]*?<\/div>/gi, '');
        }
      }
    } catch {
      // ignore
    }

    // Handle simple if blocks: {{#if Field}}...{{/if}}
    // Truthy check against the current context object.
    const ifBlockRegex = /\{\{#if\s+(\w+)\s*\}\}([\s\S]*?)\{\{\/if\s*\}\}/g;
    const isTruthyForIf = (v: any): boolean => {
      if (Array.isArray(v)) return v.length > 0;
      return !!v;
    };
    const applyIfBlocks = (ctx: any, input: string): string => {
      let out = input;
      for (let pass = 0; pass < 10; pass++) {
        ifBlockRegex.lastIndex = 0;
        const next = out.replace(ifBlockRegex, (_m: string, fieldName: string, inner: string) => {
          const imageField = /^(\w+)_url$/i.exec(fieldName);
          const v = imageField
            ? resolveImageUrl(this.getFieldValueCaseInsensitive(ctx, imageField[1]), this.imageAttachmentRoot, ctx?.Id)
            : ctx?.[fieldName];
          return isTruthyForIf(v) ? String(inner) : '';
        });
        if (next === out) break;
        out = next;
      }
      return out;
    };

    result = applyIfBlocks(item, result);

    // Handle simple each blocks: {{#each Field}}...{{/each}}
    // Supports inner placeholders like {{name}} and {{url}} against each element.
    const eachBlockRegex = /\{\{#each\s+(\w+)\s*\}\}([\s\S]*?)\{\{\/each\s*\}\}/g;
    result = result.replace(eachBlockRegex, (match, arrayField, inner) => {
      const arr = item?.[arrayField];
      if (!Array.isArray(arr) || arr.length === 0) return '';

      return arr.map((row: any) => {
        const innerWithIf = applyIfBlocks(row, String(inner));
        return innerWithIf.replace(/\{\{(\w+)\}\}/g, (_m: string, k: string) => {
          let v = row?.[k];

          // Case-insensitive field access inside each-row objects
          if (v === undefined || v === null) {
            const rowKeys = Object.keys(row || {});
            const mk = rowKeys.find((rk) => rk.toLowerCase() === String(k || '').toLowerCase());
            if (mk) {
              v = row?.[mk];
            }
          }

          if (v === null || v === undefined) return '';

          let s = String(v);
          if (String(k || '').toLowerCase().includes('status')) {
            s = s.replace(/[-\u00AD\u2010-\u2015\u2212\uFE63\uFF0D]/g, ' ');
          }
          return s;
        });
      }).join('');
    });

    // Run if blocks again after each expansion
    result = applyIfBlocks(item, result);

    const isApproverDetailsPage = /approverdetails\.aspx$/i.test(String(window.location.pathname || ''));
    if (isApproverDetailsPage && item?.__HasMultipleEvaluators) {
      result = result.replace(/<a\b[^>]*\bhref\s*=\s*(["'])\{\{EvaluationFormUrl\}\}\1[^>]*>/gi, (openingTag: string) => {
        let tagged = openingTag;
        const classMatch = tagged.match(/\bclass\s*=\s*(["'])(.*?)\1/i);
        if (classMatch) {
          if (!classMatch[2].split(/\s+/).includes('approver-evaluation-btn')) {
            tagged = tagged.replace(classMatch[0], `class=${classMatch[1]}${classMatch[2]} approver-evaluation-btn${classMatch[1]}`);
          }
        } else {
          tagged = tagged.replace(/<a\b/i, '<a class="approver-evaluation-btn"');
        }
        if (!/\bdata-item-id\s*=/i.test(tagged)) {
          tagged = tagged.replace(/>$/, ' data-item-id="{{Id}}">');
        }
        return tagged;
      });
    }

    // Helper function to check if placeholder is in a class attribute
    const isInClassAttribute = (str: string, matchIndex: number, matchLength: number): boolean => {
      // Robust check without substring truncation (prevents false positives when a `class="..."`
      // appears earlier in the template but gets cut mid-attribute by a fixed-size substring).
      const before = str.substring(0, matchIndex);
      const lastClassEq = before.toLowerCase().lastIndexOf('class');
      if (lastClassEq === -1) return false;

      // Ensure it actually looks like `class=`
      const classEqMatch = before.slice(lastClassEq).match(/^class\s*=\s*(["'])/i);
      if (!classEqMatch) return false;

      const quote = classEqMatch[1];
      const valueStart = lastClassEq + classEqMatch[0].length;

      // If we crossed a tag boundary after `class=` then we're not inside the attribute.
      const afterClassEqToMatch = before.substring(valueStart);
      if (afterClassEqToMatch.includes('>')) return false;

      // If the class attribute is already closed before the placeholder, we're not inside it.
      const closingQuoteIndex = before.indexOf(quote, valueStart);
      if (closingQuoteIndex !== -1 && closingQuoteIndex < matchIndex) return false;

      // Also ensure the placeholder is still within the same tag (no `>` between class start and placeholder)
      const lastTagClose = before.lastIndexOf('>');
      if (lastTagClose !== -1 && lastTagClose > lastClassEq) return false;

      return true;
    };

    // Helper function to sanitize value for CSS class names (replace spaces with hyphens)
    const sanitizeForClass = (value: string): string => {
      return String(value).trim().replace(/\s+/g, '-');
    };

    // First, handle date-specific placeholders ({{FieldName_date}}, {{FieldName_time}}, {{FieldName_full}})
    const datePlaceholderRegex = /\{\{(\w+)_(date|time|full)\}\}/g;
    result = result.replace(datePlaceholderRegex, (match, fieldName, suffix, offset) => {
      if (!placeholders.includes(`${fieldName}_${suffix}`)) {
        placeholders.push(`${fieldName}_${suffix}`);
      }

      let value = item[fieldName];

      // Case-insensitive fallback for internal name mismatches
      if (value === undefined || value === null) {
        const itemKeys = Object.keys(item || {});
        const matchingKey = itemKeys.find(k => k.toLowerCase() === String(fieldName || '').toLowerCase());
        if (matchingKey) {
          value = item[matchingKey];
        }
      }

      // Case-insensitive fallback for internal name mismatches (e.g., IsActive vs isActive)
      if (value === undefined || value === null) {
        const itemKeys = Object.keys(item || {});
        const matchingKey = itemKeys.find(k => k.toLowerCase() === String(fieldName || '').toLowerCase());
        if (matchingKey) {
          value = item[matchingKey];
        }
      }

      // Handle nested properties (e.g., LookupField/Title)
      if (value === undefined || value === null) {
        // Try alternative field names
        const altNames = [
          `${fieldName}_x003a_Title`,
          `${fieldName}Title`,
          `${fieldName}_x0020_Title`
        ];
        for (const altName of altNames) {
          if (item[altName] !== undefined) {
            value = item[altName];
            break;
          }
        }
      }

      // Check if it's a date field (ISO format or date string)
      if (value && (typeof value === "string" && /\d{4}-\d{2}-\d{2}T/.test(value))) {
        const formatted = this.formatDateTimeUniversal(value);
        let resultValue = '';
        if (suffix === 'date') resultValue = formatted.date;
        if (suffix === 'time') resultValue = formatted.time;
        if (suffix === 'full') resultValue = formatted.full;

        // If in class attribute, sanitize spaces (check original template for context)
        if (isInClassAttribute(template, offset, match.length)) {
          return sanitizeForClass(resultValue);
        }
        return resultValue;
      }

      // If not a date or date formatting failed, return empty
      return '';
    });

    const imageUrlPlaceholderRegex = /\{\{(\w+)_url\}\}/gi;
    result = result.replace(imageUrlPlaceholderRegex, (_match: string, fieldName: string) => {
      let value = item?.[fieldName];
      if (value === undefined || value === null) {
        const matchingKey = Object.keys(item || {}).find(
          key => key.toLowerCase() === String(fieldName || '').toLowerCase()
        );
        if (matchingKey) value = item[matchingKey];
      }
      return imageUrlAttribute(resolveImageUrl(value, this.imageAttachmentRoot, item?.Id));
    });

    // Then, replace all regular {{FieldName}} placeholders with actual values
    const placeholderRegex = /\{\{(\w+)\}\}/g;
    result = result.replace(placeholderRegex, (match, fieldName, offset) => {
      // JobApplicants.aspx: show EvaluatorStatus first, then AverageScore when submitted
      if (String(fieldName || '').toLowerCase() === 'evaluatorstatus') {
        const path = String(window.location.pathname || '').toLowerCase();
        const isJobApplicants = path.endsWith('/jobapplicants.aspx') || path.endsWith('jobapplicants.aspx');
        if (isJobApplicants) {
          // Check if submitted - if so, show AverageScore instead of status
          const isSubmitted = Boolean(item?.__EvaluationIsSubmitted);
          const rawScore = item?.AverageScore;
          const scoreText = rawScore === null || rawScore === undefined ? '' : String(rawScore).trim();

          if (isSubmitted && scoreText !== '') {
            // Show score when submitted (even if 0/60)
            return scoreText;
          }

          // Otherwise show status
          const currentStatus = String(item?.EvaluatorStatus || '').trim();
          if (currentStatus !== '') {
            return currentStatus.replace(/[-\u00AD\u2010-\u2015\u2212\uFE63\uFF0D]/g, ' ');
          }

          // If no status but evaluator is assigned, show "Assigned"
          const evaluatorAssigned = (() => {
            const v = item?.EvaluatorIDId ?? item?.EvaluatorIdId ?? item?.EvaluatorID ?? item?.EvaluatorId ?? item?.Evaluator;
            if (typeof v === 'number') return Number.isFinite(v) && v > 0;
            if (typeof v === 'object' && v) {
              const id = Number((v as any).Id);
              return Number.isFinite(id) && id > 0;
            }
            const s = String(v || '').trim();
            const n = Number(s);
            if (Number.isFinite(n) && n > 0) return true;
            return s !== '';
          })();
          if (evaluatorAssigned) {
            return 'Assigned';
          }
        }
      }

      // Make AverageScore clickable (so templates don't need to be changed)
      if (String(fieldName || '').toLowerCase() === 'averagescore') {
        const raw = item?.AverageScore;
        const display = (raw === null || raw === undefined || String(raw).trim() === '') ? '0/60' : String(raw);
        // Only JobApplicants.aspx should open the score modal. Other pages should just display the score.
        const path = String(window.location.pathname || '').toLowerCase();
        const isJobApplicants = path.endsWith('/jobapplicants.aspx') || path.endsWith('jobapplicants.aspx');
        if (!isJobApplicants) {
          return display;
        }
        return `<a href="#" data-avgscore-details="1" data-item-id="${item?.Id}" style="text-decoration: underline; cursor: pointer;">${display}</a>`;
      }

      // Render applicants count as a Candidate button-style label by default in table templates.
      // This keeps templates unchanged even if they use {{Applicants}} or {{ApplicantsCount}}.
      if (
        String(fieldName || '').toLowerCase() === 'applicants' ||
        String(fieldName || '').toLowerCase() === 'applicantscount' ||
        String(fieldName || '').toLowerCase() === 'applicantsdisplay' ||
        String(fieldName || '').toLowerCase() === 'applicantscountbutton' ||
        String(fieldName || '').toLowerCase() === 'applicantscountlabel'
      ) {
        if (item?.__ApplicantCountStatus) {
          const pending = item.__ApplicantCountStatus === 'pending';
          const status = pending
            ? (this.state.isArabic ? '???? ????? ??? ????????' : 'Loading candidate count')
            : (this.state.isArabic ? '??? ???????? ??? ????' : 'Candidate count unavailable');
          if (isInClassAttribute(template, offset, match.length)) return '';
          if (String(fieldName || '').toLowerCase() === 'applicantscountlabel') return status;
          return `<span role="status" aria-label="${status}" title="${status}">${pending ? '?' : '?'}</span>`;
        }
        const rawCount = Number(item?.ApplicantsCount ?? item?.Applicants ?? 0);
        const count = Number.isFinite(rawCount) && rawCount > 0 ? rawCount : 0;
        const label = this.state.isArabic
          ? `${count} ${count === 1 ? 'مرشح' : 'مرشحين'}`
          : `${count} ${count === 1 ? 'Candidate' : 'Candidates'}`;

        // Never inject HTML into class attributes.
        if (isInClassAttribute(template, offset, match.length)) {
          return String(count);
        }

        if (String(fieldName || '').toLowerCase() === 'applicantscountlabel') {
          return label;
        }

        const url = String(item?.ApplicantsUrl || '').trim();
        if (count > 0 && url) {
          return `<a href="${this.escapeHtml(url)}" class="btn btn-sm btn-outline-primary dahc-applicants-count-btn dahc-applicants-count-btn-active" data-applicants-count-btn="1" data-item-id="${item?.Id}" title="${this.escapeHtml(label)}">${this.escapeHtml(label)}</a>`;
        }

        return `<button type="button" class="btn btn-sm btn-outline-secondary dahc-applicants-count-btn dahc-applicants-count-btn-disabled" data-applicants-count-btn="1" data-item-id="${item?.Id}" disabled title="${this.escapeHtml(label)}">${this.escapeHtml(label)}</button>`;
      }

      // Skip if already processed as date placeholder
      if (placeholders.some(p => p.startsWith(fieldName + '_'))) {
        return match; // Keep original placeholder if date variant was already processed
      }

      // Special boolean helper for checkbox attributes: {{IsActive_checked}} -> "checked" | ""
      if (String(fieldName || '').toLowerCase().endsWith('_checked')) {
        const baseField = String(fieldName).slice(0, -'_checked'.length);
        let raw = item?.[baseField];
        if (raw === undefined || raw === null) {
          const itemKeys = Object.keys(item || {});
          const matchingKey = itemKeys.find(k => k.toLowerCase() === String(baseField || '').toLowerCase());
          if (matchingKey) {
            raw = item[matchingKey];
          }
        }
        const isTrue = raw === true || raw === 1 || raw === '1' || String(raw).toLowerCase() === 'true' || String(raw).toLowerCase() === 'yes';
        return isTrue ? 'checked' : '';
      }

      // Special boolean helper for text: {{IsActive_text}} -> "Visible" | "Hidden"
      if (String(fieldName || '').toLowerCase().endsWith('_text')) {
        const baseField = String(fieldName).slice(0, -'_text'.length);
        let raw = item?.[baseField];
        if (raw === undefined || raw === null) {
          const itemKeys = Object.keys(item || {});
          const matchingKey = itemKeys.find(k => k.toLowerCase() === String(baseField || '').toLowerCase());
          if (matchingKey) {
            raw = item[matchingKey];
          }
        }

        // Special-case IsActive: if missing/null, treat it as false (Hidden)
        if ((raw === undefined || raw === null || raw === '') && String(baseField || '').toLowerCase() === 'isactive') {
          return 'Hidden';
        }

        const isTrue = raw === true || raw === 1 || raw === '1' || String(raw).toLowerCase() === 'true' || String(raw).toLowerCase() === 'yes';
        const isFalse = raw === false || raw === 0 || raw === '0' || String(raw).toLowerCase() === 'false' || String(raw).toLowerCase() === 'no';

        if (!isTrue && !isFalse) return '';

        if (String(baseField || '').toLowerCase() === 'isactive') {
          return isTrue ? 'Visible' : 'Hidden';
        }

        return isTrue ? (this.state.isArabic ? 'نعم' : 'Yes') : (this.state.isArabic ? 'لا' : 'No');
      }

      if (!placeholders.includes(fieldName)) {
        placeholders.push(fieldName);
      }

      let value = item[fieldName];

      // Case-insensitive field access (SharePoint can return different casing/internal names)
      if (value === undefined || value === null) {
        const itemKeys = Object.keys(item || {});
        const matchingKey = itemKeys.find((k) => k.toLowerCase() === String(fieldName || '').toLowerCase());
        if (matchingKey) {
          value = item[matchingKey];
        }
      }

      if (String(fieldName || '').toLowerCase() === 'hiringmanagerstatus') {
        console.log('[DynamicCRUD] HiringManagerStatus placeholder debug', {
          itemId: item?.Id,
          fieldName,
          resolvedType: typeof value,
          resolvedRaw: value,
          resolvedString: value === undefined || value === null ? '' : String(value),
          charCodes: typeof value === 'string' ? Array.from(value).map((ch) => ch.charCodeAt(0)) : []
        });
      }

      // Normalize status display (dashes -> spaces) as early as possible.
      // This ensures templates like {{HiringManagerStatus}} always render as "Shortlisted For Interview".
      if (typeof value === 'string' && String(fieldName || '').toLowerCase().includes('status')) {
        const before = value;
        const dashLike = /[-\u00AD\u2010-\u2015\u2212\uFE63\uFF0D]/g;
        if (dashLike.test(before)) {
          dashLike.lastIndex = 0;
          console.log('[DynamicCRUD] Status raw contains dash-like chars', {
            fieldName,
            itemId: item?.Id,
            raw: before,
            charCodes: Array.from(before).map((ch) => ch.charCodeAt(0))
          });
        }

        value = value.replace(dashLike, ' ');
      }

      // Handle nested properties (e.g., LookupField/Title)
      if (value === undefined || value === null) {
        // Try alternative field names
        const altNames = [
          `${fieldName}_x003a_Title`,
          `${fieldName}Title`,
          `${fieldName}_x0020_Title`
        ];
        for (const altName of altNames) {
          if (item[altName] !== undefined) {
            value = item[altName];
            break;
          }
        }
      }

      // Handle lookup fields (objects)
      if (value && typeof value === "object" && !Array.isArray(value)) {
        // Single lookup object
        value = value.lookupValue || value.Title || value.Name || value.Label || "";
      } else if (Array.isArray(value)) {
        // Preserve arrays of link objects so {{#each}} can render them
        if (value.length > 0 && typeof value[0] === 'object' && (value[0].url || value[0].name)) {
          return match;
        }
        // Multi-lookup field
        value = value.map((v: any) =>
          v.lookupValue || v.Title || v.Name || v.Label || ""
        ).join(", ");
      }

      // Format boolean (Yes/No) fields for table rendering
      if (typeof value === 'boolean') {
        value = value ? (this.state.isArabic ? 'نعم' : 'Yes') : (this.state.isArabic ? 'لا' : 'No');
      }

      // Format date fields (ISO format detection)
      if (value && typeof value === "string" && /\d{4}-\d{2}-\d{2}T/.test(value)) {
        const formatted = this.formatDateTimeUniversal(value);
        value = formatted.date; // Default to date format
      }

      // Convert to string and handle null/undefined
      if (value === undefined || value === null || value === '') {
        return '';
      }

      let stringValue = String(value);

      if (String(fieldName || '').toLowerCase().includes('status')) {
        stringValue = stringValue.replace(/[-\u00AD\u2010-\u2015\u2212\uFE63\uFF0D]/g, ' ');
      }

      // If placeholder is in a class attribute, replace spaces with hyphens (check original template for context)
      if (isInClassAttribute(template, offset, match.length)) {
        stringValue = sanitizeForClass(stringValue);
      }

      return stringValue;
    });

    console.log('[DynamicCRUD] Template placeholders replaced', {
      placeholdersCount: placeholders.length,
      resultLength: result.length
    });

    return result;
  };

  private fillEmptyTableCellsWithDash = (rowHtml: string): string => {
    if (!rowHtml) return rowHtml;

    // Convert only truly empty td cells (no tags and no text) to a dash.
    // This avoids modifying action cells or attribute values.
    return rowHtml.replace(/<td([^>]*)>([\s\S]*?)<\/td>/gi, (full: string, attrs: string, inner: string) => {
      const rawInner = String(inner || '');
      const normalized = rawInner
        .replace(/&nbsp;/gi, ' ')
        .trim();

      const hasHtmlTags = /<[^>]+>/.test(rawInner);
      if (!hasHtmlTags && normalized === '') {
        return `<td${attrs}>-</td>`;
      }

      return full;
    });
  };

  private openAverageScoreDetailsDirectly = async (jobId: number, employeeId: string): Promise<void> => {
    // Helper method for ApproverDetails.aspx - directly opens modal with jobId and employeeId
    // without needing to lookup Employee Job item first
    this.setState(
      {
        avgScoreDetailsOpen: true,
        avgScoreDetailsJobId: jobId,
        avgScoreDetailsEmployeeId: employeeId,
        avgScoreDetailsLoading: true,
        avgScoreDetailsError: null,
        avgScoreDetailsRows: [],
        avgScoreDetailsAverage: '0/60'
      },
      async () => {
        try {
          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const list = targetSP.web.lists.getByTitle('Evaluated Job');

          // Fetch evaluations for this job and employee
          const evalRows = await list.items
            .select('*')
            .filter(`JobIDId eq ${jobId} and EmployeeID eq '${employeeId.replace(/'/g, "''")}'`)();

          // Map and enrich rows (simplified version - reuse existing logic from openAverageScoreDetails)
          const enrichedRows = (evalRows || []).map((r: any) => ({
            Id: Number(r?.Id),
            EmployeeName: String(r?.EmployeeName || employeeId),
            EvaluatorName: String(r?.EvaluatorName || ''),
            Department: String(r?.Department || ''),
            Score: Number.isFinite(Number(r?.Score)) ? Number(r?.Score) : undefined,
            CanRevoke: false, // Always false for Approver context
            IsSubmitted: true
          }));

          const scored = enrichedRows.map(x => Number(x?.Score)).filter(n => Number.isFinite(n));
          const avg = scored.length > 0 ? (scored.reduce((s, n) => s + n, 0) / scored.length) : 0;
          const maxScore = 60;
          const avgText = `${Math.round(avg * 100) / 100}/${maxScore}`;

          this.setState({
            avgScoreDetailsRows: enrichedRows,
            avgScoreDetailsLoading: false,
            avgScoreDetailsAverage: avgText
          });
        } catch (e: any) {
          this.setState({
            avgScoreDetailsError: String(e?.message || e),
            avgScoreDetailsLoading: false
          });
        }
      }
    );
  };

  private openAverageScoreDetails = async (employeeJobItemId: number): Promise<void> => {
    this.setState(
      {
        avgScoreDetailsOpen: true,
        avgScoreDetailsJobId: null,
        avgScoreDetailsEmployeeId: null,
        avgScoreDetailsLoading: true,
        avgScoreDetailsError: null,
        avgScoreDetailsRows: [],
        avgScoreDetailsAverage: '0/60'
      },
      async () => {
        try {
          let isAdmin = false;
          try {
            if (!this.modalService) {
              await this.initializeModalService();
            }
            if (this.modalService) {
              // Use site-admin check here to avoid environments where the Department Staff list doesn't exist.
              isAdmin = await this.modalService.isUserSiteAdmin();
            }
          } catch {
            // ignore
          }

          const currentUserId = Number((this.props.context as any)?.pageContext?.legacyPageContext?.userId);
          const currentUserDisplayName = String((this.props.context as any)?.pageContext?.user?.displayName || '').trim();
          const currentUserEmail = String((this.props.context as any)?.pageContext?.user?.email || (this.props.context as any)?.pageContext?.user?.loginName || '').trim();
          const isApproverDetailsPage = /approverdetails\.aspx$/i.test(String(window.location.pathname || ''));
          const escapeOData = (s: string): string => String(s || '').replace(/'/g, "''");
          const findCurrentUserEvaluatorItemId = async (): Promise<number | null> => {
            const evalList = getSP(this.props.context, this.props.siteRoot).web.lists.getByTitle('Evaluators');

            if (currentUserDisplayName) {
              const matches: any[] = await evalList.items
                .select('Id', 'Title')
                .filter(`Title eq '${escapeOData(currentUserDisplayName)}'`)
                .top(1)();
              const id = Number(matches?.[0]?.Id);
              if (Number.isFinite(id) && id > 0) return id;
            }

            if (currentUserEmail && currentUserEmail.indexOf('@') >= 0) {
              const emailOnly = currentUserEmail.split('|').pop() || currentUserEmail;
              const emailCandidates = [emailOnly, emailOnly.toLowerCase()];
              for (const em of emailCandidates) {
                try {
                  const matches: any[] = await evalList.items
                    .select('Id', 'Title', 'Email')
                    .filter(`Email eq '${escapeOData(em)}'`)
                    .top(1)();
                  const id = Number(matches?.[0]?.Id);
                  if (Number.isFinite(id) && id > 0) return id;
                } catch {
                  // Email field might not exist
                }
              }
            }

            if (Number.isFinite(currentUserId) && currentUserId > 0) {
              const fields: any[] = await evalList.fields.select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString')();
              const normalize = (s: any): string => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
              const isUserType = (t: any): boolean => normalize(t).includes('user');
              const personField = (fields || []).find((f: any) => {
                if (!isUserType(f?.TypeAsString)) return false;
                const n1 = normalize(f?.InternalName);
                const n2 = normalize(f?.EntityPropertyName);
                const n3 = normalize(f?.Title);
                return n1 === 'user' || n2 === 'user' || n3 === 'user' || n1 === 'employee' || n3 === 'employee';
              });

              const personEntity = String(personField?.EntityPropertyName || personField?.InternalName || '').trim();
              if (personEntity) {
                const matches: any[] = await (evalList.items as any)
                  .select('Id', 'Title', `${personEntity}/Id`)
                  .expand(personEntity)
                  .filter(`${personEntity}/Id eq ${currentUserId}`)
                  .top(1)();
                const id = Number(matches?.[0]?.Id);
                if (Number.isFinite(id) && id > 0) return id;
              }
            }

            return null;
          };
          let currentUserEvaluatorItemId: number | null;
          try {
            currentUserEvaluatorItemId = await findCurrentUserEvaluatorItemId();
          } catch (error) {
            console.warn('[DynamicCRUD] Unable to resolve the current evaluator item.', error);
            currentUserEvaluatorItemId = null;
          }

          const initialRow = (this.state.allItems || this.state.items || []).find((x: any) => Number(x?.Id) === Number(employeeJobItemId));
          let fetchedRow: any;

          // JobApplicants.aspx sometimes renders items where needed fields are not present in state.
          // If we can't resolve JobID/EmployeeID from the state row, fetch the item by Id.
          if (!initialRow || (!initialRow?.EmployeeID && !initialRow?.EmployeeId && !initialRow?.JobIDId && !initialRow?.JobIdId && !initialRow?.JobID && !initialRow?.JobId)) {
            try {
              const itemsList = this.props.itemsList;
              if (itemsList) {
                const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
                // Fetch the item safely across environments by detecting lookup field internal names.
                // Avoid hardcoded select/expand because it causes OData 400 when columns differ.
                try {
                  const ejList = targetSP.web.lists.getByTitle(itemsList);
                  const ejFields = await ejList.fields
                    .select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString')();

                  const normalize = (s: any): string => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
                  const isLookupType = (t: any): boolean => normalize(t).includes('lookup');
                  const findEjField = (candidates: string[]): any => {
                    const set = new Set(candidates.map(normalize));
                    return (ejFields || []).find((f: any) => {
                      const n1 = normalize(f?.InternalName);
                      const n2 = normalize(f?.EntityPropertyName);
                      const n3 = normalize(f?.Title);
                      return set.has(n1) || set.has(n2) || set.has(n3);
                    });
                  };

                  const empField = findEjField(['EmployeeID', 'Employee', 'Employee Id']);
                  const evalField = findEjField(['EvaluatorID', 'Evaluator', 'Evaluator Id']);

                  const empEntity = String(empField?.EntityPropertyName || empField?.InternalName || '').trim();
                  const evalEntity = String(evalField?.EntityPropertyName || evalField?.InternalName || '').trim();

                  const sel: string[] = ['*'];
                  const exp: string[] = [];

                  if (empEntity) {
                    if (isLookupType(empField?.TypeAsString)) {
                      sel.push(`${empEntity}Id`, `${empEntity}/Title`);
                      exp.push(empEntity);
                    } else {
                      sel.push(empEntity);
                    }
                  }

                  if (evalEntity) {
                    if (isLookupType(evalField?.TypeAsString)) {
                      sel.push(`${evalEntity}Id`, `${evalEntity}/Title`);
                      exp.push(evalEntity);
                    } else {
                      sel.push(evalEntity);
                    }
                  }

                  let q = ejList.items.getById(employeeJobItemId).select(...Array.from(new Set(sel)));
                  if (exp.length > 0) {
                    q = (q as any).expand(...Array.from(new Set(exp)));
                  }
                  fetchedRow = await q();
                } catch {
                  fetchedRow = await targetSP.web.lists.getByTitle(itemsList).items.getById(employeeJobItemId).select('*')();
                }
              }
            } catch (error) {
              console.warn('[DynamicCRUD] Unable to load missing Employee Job row fields.', error);
            }
          }
          const row = fetchedRow || initialRow;

          const resolveJobId = (obj: any): number => {
            if (!obj) return NaN;
            const direct = Number(obj?.JobIDId ?? obj?.JobIdId ?? obj?.JobID ?? obj?.JobId ?? obj?.__JobLookupId);
            if (Number.isFinite(direct) && direct > 0) return direct;
            const keys = Object.keys(obj || {});
            const normalizeKey = (k: string): string => String(k || '').toLowerCase().replace(/[^a-z0-9]/g, '');
            const nkMap = new Map<string, string>();
            keys.forEach((k) => nkMap.set(normalizeKey(k), k));
            const candidates = ['jobid', 'jobidid', 'job'];
            for (const c of candidates) {
              const real = nkMap.get(c);
              if (real) {
                const v = obj?.[real];
                if (typeof v === 'number' && Number.isFinite(v) && v > 0) return v;
                if (typeof v === 'object' && v) {
                  const id = Number((v as any).Id);
                  if (Number.isFinite(id) && id > 0) return id;
                }
                const n = Number(v);
                if (Number.isFinite(n) && n > 0) return n;
              }
            }
            for (const k of keys) {
              const nk = normalizeKey(k);
              if (nk === 'id' || nk === 'itemid') continue;
              if (nk.includes('job') && nk.endsWith('id')) {
                const n = Number(obj?.[k]);
                if (Number.isFinite(n) && n > 0) return n;
              }
            }
            return NaN;
          };

          const jobId = resolveJobId(row);
          const extractedEmployeeId = this.getEmployeeIdFromObj(row);
          const employeeId = extractedEmployeeId === null || extractedEmployeeId === undefined ? '' : String(extractedEmployeeId).trim();

          // DEBUG: Log all keys on the Employee Job row so we can see lookup-derived fields
          try {
            const rowKeys = Object.keys(row || {});
            const interestingKeys: Record<string, any> = {};
            rowKeys.forEach((k) => {
              const nk = k.toLowerCase();
              if (nk.includes('employee') || nk.includes('emp') || nk.includes('evaluator') || nk.includes('eval')) {
                interestingKeys[k] = row?.[k];
              }
            });
            
          } catch { /* ignore */ }

          // Try to extract the actual SP lookup item ID for the employee from the Employee Job row.
          // The row may have fields like EmployeeIDId (if it were a lookup) or a secondary lookup
          // field like "Employee_x0020_ID_x003a__x0020_EmployeeName" whose Id suffix holds the real lookup Id.
          let employeeLookupIdFromRow: number | null = null;
          try {
            const rowKeys = Object.keys(row || {});
            for (const k of rowKeys) {
              const nk = k.toLowerCase().replace(/[^a-z0-9]/g, '');
              // Look for keys containing 'employee' that end with 'id' and hold a numeric value
              // but skip the plain 'employeeid' text field (which gives us '16')
              if (nk.includes('employee') && nk !== 'employeeid' && (nk.endsWith('id') || nk.endsWith('idid'))) {
                const v = Number(row?.[k]);
                if (Number.isFinite(v) && v > 0 && String(v) !== employeeId) {
                  employeeLookupIdFromRow = v;
                  break;
                }
              }
            }
            if (employeeLookupIdFromRow) {
              
            }
          } catch { /* ignore */ }

          const avgFromRow = (() => {
            const a = row?.AverageScore;
            const s = (a === null || a === undefined) ? '' : String(a).trim();
            return s ? s : '0/60';
          })();

          this.setState({ avgScoreDetailsJobId: Number.isFinite(jobId) ? jobId : null, avgScoreDetailsEmployeeId: employeeId || null, avgScoreDetailsAverage: avgFromRow });

          if (!Number.isFinite(jobId) || jobId <= 0 || !employeeId) {
            this.setState({ avgScoreDetailsLoading: false, avgScoreDetailsError: 'Missing JobID/EmployeeID for this row.' });
            return;
          }

          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const list = targetSP.web.lists.getByTitle('Evaluated Job');

          let evalRows: any[] = [];
          const employeeIdNum = Number(employeeId);
          const tryFilters: string[] = [];

          const fields = await list.fields
            .select('InternalName', 'EntityPropertyName', 'Title', 'TypeAsString', 'FieldTypeKind', 'LookupList')();

          const normalize = (s: any): string => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          const isLookupType = (t: string): boolean => {
            const tt = normalize(t);
            return tt.includes('lookup');
          };
          const isNumberType = (t: string): boolean => {
            const tt = normalize(t);
            return tt === 'number' || tt === 'integer' || tt.includes('int') || tt.includes('currency') || tt.includes('float') || tt.includes('double');
          };
          const isTextType = (t: string): boolean => {
            const tt = normalize(t);
            return tt === 'text' || tt === 'note' || tt.includes('string');
          };

          const findField = (candidates: string[]): any => {
            const set = new Set(candidates.map(normalize));
            return (fields || []).find((f: any) => {
              const n1 = normalize(f?.InternalName);
              const n2 = normalize(f?.EntityPropertyName);
              const n3 = normalize(f?.Title);
              return set.has(n1) || set.has(n2) || set.has(n3);
            });
          };

          const jobField = findField(['JobID', 'Job Id', 'Job', 'JobIDId', 'JobId']);
          const empField = findField(['EmployeeID', 'Employee Id', 'Employee', 'EmployeeIDId', 'EmployeeId']);

          const jobEntity = String(jobField?.EntityPropertyName || jobField?.InternalName || 'JobID').trim();
          const empEntity = String(empField?.EntityPropertyName || empField?.InternalName || 'EmployeeID').trim();
          const jobType = String(jobField?.TypeAsString || 'Lookup');
          const empType = String(empField?.TypeAsString || 'Text');

          try {
            console.log('[DynamicCRUD][AvgScore] Evaluated Job detected fields', {
              jobField: { internal: jobField?.InternalName, entity: jobField?.EntityPropertyName, title: jobField?.Title, type: jobField?.TypeAsString },
              empField: { internal: empField?.InternalName, entity: empField?.EntityPropertyName, title: empField?.Title, type: empField?.TypeAsString },
              jobEntity,
              empEntity,
              jobType,
              empType,
              jobId,
              employeeId
            });
          } catch {
            // ignore
          }

          const jobFilterField = isLookupType(jobType) ? `${jobEntity}Id` : jobEntity;
          const empFilterField = (() => {
            if (isLookupType(empType)) return `${empEntity}Id`;
            return empEntity;
          })();

          // If EmployeeID is a lookup but we only have an employee code/title (e.g. "16"), resolve lookup item Id from the lookup list.
          let resolvedEmployeeLookupId: number | null = employeeLookupIdFromRow;
          try {
            if (!resolvedEmployeeLookupId && isLookupType(empType) && employeeId) {
              const lookupListId = String(empField?.LookupList || '').trim();
              
              if (lookupListId) {
                // Try Title first
                let rows: any[] = await targetSP.web.lists
                  .getById(lookupListId)
                  .items.select('Id', 'Title')
                  .filter(`Title eq '${escapeOData(employeeId)}'`)
                  .top(1)();
                
                if (!rows || rows.length === 0) {
                  // Title didn't match — try EmployeeID field in the target list
                  try {
                    rows = await targetSP.web.lists
                      .getById(lookupListId)
                      .items.select('Id', 'Title')
                      .filter(`EmployeeID eq '${escapeOData(employeeId)}'`)
                      .top(1)();
                    
                  } catch { /* EmployeeID field may not exist */ }
                }
                if (!rows || rows.length === 0) {
                  // Also try as a number filter on Id directly (in case employeeId IS the SP item Id in a different list context)
                  const numId = Number(employeeId);
                  if (Number.isFinite(numId) && numId > 0) {
                    try {
                      rows = await targetSP.web.lists
                        .getById(lookupListId)
                        .items.select('Id', 'Title')
                        .filter(`Id eq ${numId}`)
                        .top(1)();
                      
                    } catch { /* ignore */ }
                  }
                }
                const id = Number(rows?.[0]?.Id);
                if (Number.isFinite(id) && id > 0) {
                  resolvedEmployeeLookupId = id;
                }
              }
            }
          } catch (resolveErr: any) {
            
          }

          try {
            
          } catch {
            // ignore
          }

          // DEBUG: Fetch ALL Evaluated Job items for this JobID (no employee filter) to see what EmployeeIDId values exist.
          try {
            const debugRows: any[] = await list.items
              .select('Id', 'EmployeeIDId', 'EvaluatorIDId', 'Score', 'FormType')
              .filter(`${jobFilterField} eq ${jobId}`)
              .top(50)();
            console.log('[DynamicCRUD][AvgScore] DEBUG: All Evaluated Job items for JobID=' + jobId, debugRows.map((r: any) => ({
              Id: r.Id, EmployeeIDId: r.EmployeeIDId, EvaluatorIDId: r.EvaluatorIDId, Score: r.Score, FormType: r.FormType
            })));
          } catch (debugErr: any) {
            
          }

          if (Number.isFinite(employeeIdNum)) {
            if (isLookupType(empType) || isNumberType(empType)) {
              tryFilters.push(`${jobFilterField} eq ${jobId} and ${empFilterField} eq ${employeeIdNum}`);
            }
          }

          // Some environments store employee number in the lookup target Title, not the lookup Id.
          if (isLookupType(empType) && employeeId) {
            tryFilters.push(`${jobFilterField} eq ${jobId} and ${empEntity}/Title eq '${escapeOData(employeeId)}'`);
            if (resolvedEmployeeLookupId) {
              tryFilters.push(`${jobFilterField} eq ${jobId} and ${empFilterField} eq ${resolvedEmployeeLookupId}`);
            }
          }
          if (isTextType(empType) || (!isLookupType(empType) && !isNumberType(empType))) {
            tryFilters.push(`${jobFilterField} eq ${jobId} and ${empFilterField} eq '${escapeOData(employeeId)}'`);
          }

          if (tryFilters.length === 0) {
            const jobFieldCandidates = ['JobIDId', 'JobIdId', 'JobID', 'JobId'];
            const employeeFieldCandidates = ['EmployeeIDId', 'EmployeeIdId', 'EmployeeID', 'EmployeeId'];
            jobFieldCandidates.forEach((jf) => {
              employeeFieldCandidates.forEach((ef) => {
                if (Number.isFinite(employeeIdNum)) {
                  tryFilters.push(`${jf} eq ${jobId} and ${ef} eq ${employeeIdNum}`);
                }
                tryFilters.push(`${jf} eq ${jobId} and ${ef} eq '${escapeOData(employeeId)}'`);
              });
            });
          }

          // LAST RESORT: filter by JobID only (no employee filter). We'll get all evaluated rows for this job.
          // This guarantees we find items even when the employee ID mapping between lists is unreliable.
          tryFilters.push(`${jobFilterField} eq ${jobId}`);

          const tryLoad = async (filterStr: string): Promise<any[]> => {
            const sel: string[] = ['Id', 'Score', 'FormType', 'IsSubmitted'];
            const exp: string[] = [];

            // Employee field selection
            if (empField) {
              if (isLookupType(empType)) {
                sel.push(`${empEntity}Id`, `${empEntity}/Title`);
                exp.push(empEntity);
              } else {
                sel.push(empEntity);
              }
            }

            // Evaluator field selection (common SharePoint pattern: lookup to User)
            const evaluatorField = findField(['EvaluatorID', 'Evaluator', 'Evaluator Id', 'Evaluator Name']);
            const evaluatorEntity = String(evaluatorField?.EntityPropertyName || evaluatorField?.InternalName || 'EvaluatorID').trim();
            const evaluatorType = String(evaluatorField?.TypeAsString || '');
            if (evaluatorField) {
              if (isLookupType(evaluatorType)) {
                sel.push(`${evaluatorEntity}Id`, `${evaluatorEntity}/Title`);
                exp.push(evaluatorEntity);
              } else {
                sel.push(evaluatorEntity);
              }
            }

            // Department is fetched from Evaluators list via EvaluatorID lookup (avoid selecting/expanding Department on Evaluated Job)

            // Remove duplicates
            const selectFields = Array.from(new Set(sel));
            const expandFields = Array.from(new Set(exp));

            try {
              let q = list.items.select(...selectFields);
              if (expandFields.length > 0) {
                q = (q as any).expand(...expandFields);
              }
              return await q.filter(filterStr).top(5000)();
            } catch {
              // Minimal fallback (still valid even if lookups are misconfigured)
              return await list.items
                .select('Id', 'Score', 'FormType', 'IsSubmitted')
                .filter(filterStr)
                .top(5000)();
            }
          };

          let loaded = false;
          for (const f of tryFilters) {
            try {
              try {
                
              } catch {
                // ignore
              }
              evalRows = await tryLoad(f);
              if (Array.isArray(evalRows) && evalRows.length > 0) {
                loaded = true;
                break;
              }
            } catch {
              // try next
            }
          }
          if (!loaded) {
            // No Evaluated Job item exists yet (not evaluated). Still show assignment details.
            const formTypeFromRow = String(row?.FormType || row?.EvaluationType || row?.Type || '').trim();
            const maxScore = formTypeFromRow === 'Physicians' ? 50 : (formTypeFromRow === 'Managerial' ? 60 : (formTypeFromRow ? 35 : 60));

            // When there is no Evaluated Job row, we cannot resolve Employee/Evaluator names from lookups.
            // Show a clear placeholder state.
            const finalEmpName = String(employeeId || '').trim() || 'Not evaluated yet';
            const finalEvalName = 'Not evaluated yet';
            const finalDept = 'Not evaluated yet';

            

            const fallbackRow: any = {
              Id: Number(employeeJobItemId),
              EmployeeName: finalEmpName,
              EvaluatorName: finalEvalName,
              Department: finalDept,
              Score: 0,
              CanRevoke: false,
              __source: 'EmployeeJob',
              __employeeJobItemId: Number(employeeJobItemId),
              __jobId: jobId,
              __employeeId: employeeId,
            };

            this.setState({
              avgScoreDetailsRows: [fallbackRow],
              avgScoreDetailsLoading: false,
              avgScoreDetailsError: null,
              avgScoreDetailsAverage: `0/${maxScore}`
            });
            return;
          }

          const formType = String((evalRows || [])?.[0]?.FormType || '').trim();
          const maxScore = formType === 'Physicians' ? 50 : (formType === 'Managerial' ? 60 : 35);

          const toLookupIdArray = (value: any): number[] => {
            if (value === null || value === undefined) return [];
            if (Array.isArray(value)) {
              return Array.from(
                new Set(
                  value
                    .map((entry: any) => {
                      if (entry === null || entry === undefined) return NaN;
                      if (typeof entry === 'number') return entry;
                      if (typeof entry === 'object') return Number(entry?.Id);
                      return Number(entry);
                    })
                    .filter((entry: number) => Number.isFinite(entry) && entry > 0)
                )
              );
            }
            if (typeof value === 'object') {
              const id = Number(value?.Id);
              return Number.isFinite(id) && id > 0 ? [id] : [];
            }
            const id = Number(value);
            return Number.isFinite(id) && id > 0 ? [id] : [];
          };

          // Fetch evaluator info (Title + Department) from Evaluators list using EvaluatorIDId.
          // This avoids fragile nested expands on Evaluated Job and works even when Evaluated Job doesn't have Department column.
          const evaluatorInfoById = new Map<number, { title: string; department: string }>();
          try {
            const evaluatorIds: number[] = Array.from(
              new Set<number>(
                (evalRows || [])
                  .reduce((acc: number[], r: any) => {
                    const rawIds = r?.EvaluatorIDId;
                    const nextIds = rawIds !== null && rawIds !== undefined ? toLookupIdArray(rawIds) : toLookupIdArray(r?.EvaluatorID);
                    return acc.concat(nextIds);
                  }, [])
                  .filter((n: number) => Number.isFinite(n) && n > 0)
              )
            );
            if (evaluatorIds.length > 0) {
              const evalList = targetSP.web.lists.getByTitle('Evaluators');
              const info: Array<{ id: number; title: string; department: string }> = await Promise.all(
                evaluatorIds.map(async (id) => {
                  try {
                    const it: any = await evalList.items
                      .getById(id)
                      .select('Id', 'Title', 'Department/Title')
                      .expand('Department')();
                    return {
                      id,
                      title: String(it?.Title || '').trim(),
                      department: String(it?.Department?.Title || '').trim()
                    };
                  } catch {
                    // If Department isn't expand-able (internal name mismatch), still return Title.
                    try {
                      const it: any = await evalList.items.getById(id).select('Id', 'Title')();
                      return { id, title: String(it?.Title || '').trim(), department: '' };
                    } catch {
                      return { id, title: '', department: '' };
                    }
                  }
                })
              );
              info.forEach((x) => evaluatorInfoById.set(x.id, { title: x.title, department: x.department }));
            }
          } catch {
            // ignore
          }

          // Helper: extract a display string from a SP lookup value (single or expanded object)
          const getLookupTitle = (v: any): string => {
            if (v === null || v === undefined) return '';
            if (Array.isArray(v)) {
              return v.map((item: any) => getLookupTitle(item)).filter(Boolean).join(', ');
            }
            if (typeof v === 'object') {
              const t = (v as any)?.Title;
              if (t !== null && t !== undefined && String(t).trim()) return String(t).trim();
              return '';
            }
            const s = String(v).trim();
            if (/^\d+$/.test(s)) return '';
            return s;
          };

          // One row per evaluator: each EvaluatedJob item is fanned out into N rows (one per evaluator ID).
          // When no evaluator ID can be resolved we still emit one row as a fallback.
          const mapped: any[] = [];
          (evalRows || []).forEach((r: any) => {
            // Employee display name
            const empFromEntity = empEntity ? getLookupTitle(r?.[empEntity]) : '';
            const empName =
              getLookupTitle(r?.EmployeeName) || getLookupTitle(r?.EmpName) ||
              empFromEntity ||
              getLookupTitle(r?.EmployeeID) ||
              getLookupTitle(r?.Employee) ||
              '';

            // Evaluator field detection
            const evaluatorField = findField(['EvaluatorID', 'Evaluator', 'Evaluator Id', 'Evaluator Name']);
            const evaluatorEntity = String(evaluatorField?.EntityPropertyName || evaluatorField?.InternalName || 'EvaluatorID').trim();
            const evalFromEntity = evaluatorEntity ? getLookupTitle(r?.[evaluatorEntity]) : '';

            // All evaluator lookup IDs present on this EvaluatedJob row
            const evaluatorLookupIds: number[] = Array.from(new Set<number>([
              ...toLookupIdArray(evaluatorEntity ? r?.[`${evaluatorEntity}Id`] : undefined),
              ...toLookupIdArray(r?.EvaluatorIDId),
              ...toLookupIdArray(r?.EvaluatorID),
              ...toLookupIdArray(r?.Evaluator),
            ]));

            // Department fallbacks not tied to a specific evaluator
            const deptField = findField(['Department', 'Dept', 'Department Name']);
            const deptEntity = String(deptField?.EntityPropertyName || deptField?.InternalName || 'Department').trim();
            const deptFromEntity = deptEntity ? getLookupTitle(r?.[deptEntity]) : '';
            const deptFromEmployee = (() => {
              const empObj = empEntity ? r?.[empEntity] : undefined;
              if (!empObj || typeof empObj !== 'object') return '';
              return getLookupTitle((empObj as any)?.Department) || getLookupTitle((empObj as any)?.Dept);
            })();

            // Expand into one row per evaluator; use [null] as sentinel when no IDs resolved
            const idsToProcess: Array<number | null> = evaluatorLookupIds.length > 0 ? evaluatorLookupIds : [null];

            idsToProcess.forEach((evalId, evalIdx) => {
              const isResolvedId = evalId !== null && Number.isFinite(evalId);
              const evaluatorInfo = isResolvedId ? evaluatorInfoById.get(evalId as number) : undefined;

              const evalNameForRow =
                (evaluatorInfo ? String(evaluatorInfo.title || '').trim() : '') ||
                (evalIdx === 0 ? (
                  getLookupTitle(r?.EvaluatorName) ||
                  evalFromEntity ||
                  getLookupTitle(r?.EvaluatorID) ||
                  getLookupTitle(r?.Evaluator)
                ) : '') ||
                '';

              const deptForRow =
                (evaluatorInfo ? String(evaluatorInfo.department || '').trim() : '') ||
                deptFromEntity || deptFromEmployee || '';

              const safeEvalId = isResolvedId ? (evalId as number) : NaN;
              const canRevoke = !isApproverDetailsPage && (
                isAdmin ||
                (
                  Number.isFinite(safeEvalId) &&
                  Number.isFinite(Number(currentUserEvaluatorItemId)) && Number(currentUserEvaluatorItemId) > 0 &&
                  safeEvalId === Number(currentUserEvaluatorItemId)
                ) ||
                (
                  Number.isFinite(currentUserId) && Number.isFinite(safeEvalId) && safeEvalId === currentUserId
                )
              );

              console.log('[DynamicCRUD][AvgScore] Row:', {
                evaluatedJobId: r?.Id, evalId, isAdmin,
                currentUserEvaluatorItemId, currentUserId, canRevoke,
                evaluatorName: evalNameForRow
              });

              mapped.push({
                Id: Number(r?.Id),
                __rowKey: `${r?.Id}-${evalId !== null ? evalId : evalIdx}`,
                EmployeeName: empName ? String(empName) : '',
                EvaluatorName: evalNameForRow ? String(evalNameForRow) : '',
                Department: deptForRow ? String(deptForRow) : '',
                Score: Number.isFinite(Number(r?.Score)) ? Number(r?.Score) : undefined,
                EmployeeID: empEntity ? (r?.[empEntity] ?? r?.EmployeeID) : r?.EmployeeID,
                EvaluatorID: evaluatorEntity ? (r?.[evaluatorEntity] ?? r?.EvaluatorID) : r?.EvaluatorID,
                CanRevoke: canRevoke,
                IsSubmitted: Boolean(r?.IsSubmitted)
              });
            });
          });

          const scored = (mapped || []).map(x => Number(x?.Score)).filter(n => Number.isFinite(n));
          const avg = scored.length > 0 ? (scored.reduce((s, n) => s + n, 0) / scored.length) : 0;
          const avgText = `${Math.round(avg * 100) / 100}/${maxScore}`;

          this.setState({ avgScoreDetailsRows: mapped, avgScoreDetailsLoading: false, avgScoreDetailsAverage: avgText });
        } catch (e: any) {
          this.setState({ avgScoreDetailsError: String(e?.message || e), avgScoreDetailsLoading: false });
        }
      }
    );
  };

  private closeAverageScoreDetails = (): void => {
    this.setState({
      avgScoreDetailsOpen: false,
      avgScoreDetailsJobId: null,
      avgScoreDetailsEmployeeId: null,
      avgScoreDetailsLoading: false,
      avgScoreDetailsError: null,
      avgScoreDetailsRows: [],
      avgScoreDetailsAverage: '0/60'
    });
  };

  private revokeEvaluatedJob = async (evaluatedJobItemId: number): Promise<void> => {
    const row = (this.state.avgScoreDetailsRows || []).find((x: any) => Number(x?.Id) === Number(evaluatedJobItemId));
    const jobId = this.state.avgScoreDetailsJobId;
    const employeeId = this.state.avgScoreDetailsEmployeeId;

    await new Promise<void>((resolve) => {
      this.setState({
        revokeConfirmOpen: false,
        revokeConfirmItemId: null,
        revokeConfirmMode: null,
        avgScoreDetailsOpen: false,
        avgScoreDetailsJobId: null,
        avgScoreDetailsEmployeeId: null,
        avgScoreDetailsLoading: false,
        avgScoreDetailsError: null,
        avgScoreDetailsRows: [],
        avgScoreDetailsAverage: '0/60'
      }, resolve);
    });

    if (!Number.isFinite(evaluatedJobItemId) || evaluatedJobItemId <= 0 || !row?.CanRevoke) return;

    try {
      // If this is a fallback row (no Evaluated Job item yet), revoke means unassign evaluator from Employee Job.
      if (row?.__source === 'EmployeeJob') {
        const employeeJobId = Number(row?.__employeeJobItemId ?? evaluatedJobItemId);
        if (!Number.isFinite(employeeJobId) || employeeJobId <= 0) return;

        const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
        const itemsList = this.props.itemsList;
        if (!itemsList) return;

        const tryUpdates: any[] = [
          { EvaluatorIDId: null, EvaluatorStatus: '' },
          { EvaluatorIdId: null, EvaluatorStatus: '' },
          { EvaluatorIDId: null },
          { EvaluatorIdId: null },
        ];

        let updated = false;
        for (const payload of tryUpdates) {
          try {
            await targetSP.web.lists.getByTitle(itemsList).items.getById(employeeJobId).update(payload);
            updated = true;
            break;
          } catch {
            // try next payload
          }
        }

        if (updated) {
          await this.loadItems(this.state.selectedTabId || undefined);
        }
        return;
      }
    } catch {
      return;
    }

    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const evalList = targetSP.web.lists.getByTitle('Evaluated Job');

      // Step 1: Discover BC/TC numeric field EntityPropertyNames from the list schema
      const evalFields: any[] = await evalList.fields
        .select('Title', 'InternalName', 'EntityPropertyName')
        .top(5000)();
      const bcTcClearPayload: Record<string, null> = {};
      const bcTitlePattern = /^(BC|TC)\d+$/i;
      const bcEncodedPattern = /^(_x0042_C|_x0054_C)\d+$/i; // B = U+0042, T = U+0054
      (evalFields || []).forEach((f: any) => {
        const title = String(f?.Title || '').trim();
        const internal = String(f?.InternalName || '').trim();
        const entity = String(f?.EntityPropertyName || internal || '').trim();
        if (entity && (bcTitlePattern.test(title) || bcEncodedPattern.test(internal))) {
          bcTcClearPayload[entity] = null;
        }
      });

      // Step 2: Reset EvaluatedJob item — clear Score/BC/TC fields and set IsSubmitted = false
      const clearPayload: Record<string, any> = {
        Score: null,
        IsSubmitted: false,
        ...bcTcClearPayload,
      };
      await evalList.items.getById(evaluatedJobItemId).update(clearPayload);

      // Step 3: Set EvaluatorStatus = 'Pending' on the corresponding EmployeeJob item
      const itemsList = this.props.itemsList;
      if (itemsList && Number.isFinite(jobId) && jobId && employeeId) {
        try {
          const empJobList = targetSP.web.lists.getByTitle(itemsList);
          const escapeOData = (s: string): string => String(s || '').replace(/'/g, "''");
          const filterCandidates = [
            `JobIDId eq ${jobId} and EmployeeID eq '${escapeOData(employeeId)}'`,
            `JobIdId eq ${jobId} and EmployeeID eq '${escapeOData(employeeId)}'`,
            `JobIDId eq ${jobId} and EmployeeId eq '${escapeOData(employeeId)}'`,
          ];
          let empJobItemId: number | null = null;
          for (const f of filterCandidates) {
            try {
              const matches: any[] = await empJobList.items.select('Id').filter(f).top(1)();
              const id = Number(matches?.[0]?.Id);
              if (Number.isFinite(id) && id > 0) { empJobItemId = id; break; }
            } catch { /* try next */ }
          }
          if (empJobItemId) {
            try {
              await empJobList.items.getById(empJobItemId).update({ EvaluatorStatus: 'Pending' });
            } catch { /* ignore if field name differs */ }
          }
        } catch { /* ignore */ }
      }
      await this.loadItems(this.state.selectedTabId || undefined);
    } catch (e: any) {
      this.setState({ error: String(e?.message || e) });
    }
  };

  private openRevokeConfirm = (evaluatedJobItemId: number): void => {
    if (!Number.isFinite(evaluatedJobItemId) || evaluatedJobItemId <= 0) return;
    const row = (this.state.avgScoreDetailsRows || []).find((x: any) => Number(x?.Id) === Number(evaluatedJobItemId));
    if (!row?.CanRevoke) return;

    this.setState({
      revokeConfirmOpen: true,
      revokeConfirmItemId: evaluatedJobItemId,
      revokeConfirmMode: row?.__source === 'EmployeeJob' ? 'assignment' : 'evaluation',
    });
  };

  private closeRevokeConfirm = (): void => {
    this.setState({ revokeConfirmOpen: false, revokeConfirmItemId: null, revokeConfirmMode: null });
  };

  private confirmRevoke = async (): Promise<void> => {
    const id = Number(this.state.revokeConfirmItemId);
    if (!Number.isFinite(id) || id <= 0) {
      this.closeRevokeConfirm();
      return;
    }

    await this.revokeEvaluatedJob(id);
  };

  private openEvaluatedJobDetails = async (evaluatedJobItemId: number): Promise<void> => {
    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const evalList = targetSP.web.lists.getByTitle('Evaluated Job');

      const openForm = (param: string, value: string | number, employeeJobId?: number): void => {
        try {
          const u = new URL(window.location.href);
          const parts = u.pathname.split('/').filter(Boolean);
          if (parts.length > 0) {
            parts[parts.length - 1] = 'EvaluationForm.aspx';
            u.pathname = `/${parts.join('/')}`;
          } else {
            u.pathname = '/EvaluationForm.aspx';
          }

          const currentPath = String(window.location.pathname || '').toLowerCase();
          const isJobApplicants = currentPath.endsWith('/jobapplicants.aspx') || currentPath.endsWith('jobapplicants.aspx');
          const currentJobId = new URLSearchParams(window.location.search).get('JobID');

          const params = new URLSearchParams();
          params.set(param, String(value));

          if (isJobApplicants && currentJobId) {
            params.set('JobApp', currentJobId);
          }
          if (employeeJobId) {
            params.set('EmpJobID', String(employeeJobId));
          }

          u.search = `?${params.toString()}`;
          u.hash = '';
          window.open(u.toString(), '_blank', 'noopener,noreferrer');
        } catch {
          // ignore
        }
      };

      const row = (this.state.avgScoreDetailsRows || []).find((x: any) => Number(x?.Id) === Number(evaluatedJobItemId));

      // When the row is a fallback "EmployeeJob" row, evaluatedJobItemId is NOT an Evaluated Job item id.
      // Resolve the correct Evaluated Job item (if any) by JobID + EmployeeID.
      if (row?.__source === 'EmployeeJob') {
        const jobId = Number(row?.__jobId);
        const employeeId = String(this.state.avgScoreDetailsEmployeeId || '').trim();
        const employeeJobId = Number(row?.__employeeJobItemId ?? evaluatedJobItemId);

        // Try to find an Evaluated Job row for this job+employee
        try {
          if (Number.isFinite(jobId) && jobId > 0 && employeeId) {
            const found: any[] = await evalList.items
              .select('Id', 'IsSubmitted', 'FormType')
              .filter(`JobIDId eq ${jobId} and EmployeeID eq '${employeeId.replace(/'/g, "''")}'`)
              .orderBy('Modified', false)
              .top(1)();

            const evalId = Number(found?.[0]?.Id);
            if (Number.isFinite(evalId) && evalId > 0) {
              openForm('FormID', evalId, employeeJobId);
              return;
            }

            // No Evaluated Job item found - don't open anything
            console.warn('[DynamicCRUD] No Evaluated Job item found for this employee');
            return;
          }
        } catch {
          // ignore
        }

        // Absolute fallback - only if evaluatedJobItemId is a valid number
        if (Number.isFinite(evaluatedJobItemId) && evaluatedJobItemId > 0) {
          openForm('FormID', evaluatedJobItemId, employeeJobId);
        }
        return;
      }

      // Normal case: evaluatedJobItemId is an Evaluated Job item id
      // Always use FormID parameter
      try {
        openForm('FormID', evaluatedJobItemId, undefined);
      } catch {
        // Fallback
        openForm('FormID', evaluatedJobItemId, undefined);
      }
    } catch {
      // ignore
    }
  };

  private renderAverageScoreDetailsModal = (): React.ReactNode => {
    return (
      <AverageScoreDetailsModal
        isOpen={this.state.avgScoreDetailsOpen}
        isArabic={this.state.isArabic}
        loading={this.state.avgScoreDetailsLoading}
        error={this.state.avgScoreDetailsError}
        rows={this.state.avgScoreDetailsRows}
        averageText={this.state.avgScoreDetailsAverage}
        onClose={this.closeAverageScoreDetails}
        onRevoke={this.openRevokeConfirm}
        onDetails={this.openEvaluatedJobDetails}
      />
    );
  };

  private renderRevokeConfirmModal = (): React.ReactNode => {
    if (!this.state.revokeConfirmOpen || !this.state.revokeConfirmItemId) return null;

    const isArabic = this.state.isArabic;
    const isAssignment = this.state.revokeConfirmMode === 'assignment';
    const title = isArabic ? 'تأكيد الإلغاء' : 'Confirm Revoke';
    const message = isAssignment
      ? (isArabic
        ? 'هل أنت متأكد من إلغاء هذا التعيين؟'
        : 'Are you sure you want to revoke this assignment?')
      : (isArabic
        ? 'هل أنت متأكد من إلغاء هذا التقييم؟ سيتم إعادة تعيين الدرجة وستعود الحالة إلى قيد الانتظار.'
        : 'Are you sure you want to revoke this evaluation? The score will be reset and the status will return to Pending.');

    return ReactDOM.createPortal(
      <div
        style={{
          position: 'fixed',
          inset: 0,
          background: 'rgba(0,0,0,0.4)',
          zIndex: 10095,
          display: 'flex',
          justifyContent: 'center',
          alignItems: 'center',
          padding: 16,
        }}
        role="dialog"
        aria-modal="true"
        /* Backdrop click disabled - modal closes only via explicit buttons */
      >
        <div
          style={{
            width: 560,
            maxWidth: '95vw',
            background: '#fff',
            borderRadius: 20,
            overflow: 'hidden',
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'flex-end', padding: '12px 12px 0 12px' }}>
            <button
              type="button"
              onClick={this.closeRevokeConfirm}
              style={{
                background: 'rgba(229, 235, 240, 1)',
                borderRadius: '999px',
                height: 28,
                width: 28,
                border: 'none',
                cursor: 'pointer',
                color: 'rgba(0, 47, 112, 1)',
                fontSize: 18,
                lineHeight: '28px',
              }}
              aria-label="Close"
            >
              ×
            </button>
          </div>

          <div style={{ textAlign: 'center', padding: '12px 24px 24px 24px' }}>
            <div style={{ marginTop: 8, fontSize: 22, fontWeight: 700, color: '#002F70' }}>{title}</div>
            <p style={{ margin: '6px 0 0 0', fontSize: 16, color: '#1A4775', fontWeight: 400 }}>{message}</p>

            <div style={{ marginTop: 18, display: 'flex', gap: 10, justifyContent: 'center', flexWrap: 'wrap' }}>
              <button
                type="button"
                className="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel"
                onClick={this.closeRevokeConfirm}
                style={{
                  height: 34,
                  padding: '0 14px',
                  borderRadius: 999,
                  border: '1px solid #002F70',
                  background: '#fff',
                  cursor: 'pointer',
                  color: '#002F70',
                  fontSize: 13,
                  fontWeight: 600,
                }}
              >
                {isArabic ? 'إلغاء' : 'Cancel'}
              </button>

              <button
                type="button"
                className="btn btn-danger dynamiccrud-btn dynamiccrud-btn--delete dynamiccrud-modal__btn dynamiccrud-modal__btn--delete"
                onClick={() => { void this.confirmRevoke(); }}
                style={{
                  height: 34,
                  padding: '0 18px',
                  borderRadius: 999,
                  border: '1px solid #dc3545',
                  background: '#fff',
                  cursor: 'pointer',
                  color: '#dc3545',
                  fontSize: 13,
                  fontWeight: 600,
                }}
              >
                {isArabic ? 'تأكيد' : 'Confirm'}
              </button>
            </div>
          </div>
        </div>
      </div>,
      document.body
    );
  };

  private renderVacancyStatusModal = (): React.ReactNode => {
    if (!this.state.vacancyStatusOpen || !this.state.vacancyStatusEmployeeJobId) return null;

    const { vacancyStatusLoading, vacancyStatusSaving, vacancyStatusError, vacancyStatusChoices, vacancyStatusSelected, vacancyStatusComments } = this.state;

    const body = (
      <div
        className="dynamiccrud-modal dynamiccrud-vacancy-status-modal"
        style={{
          position: 'fixed',
          zIndex: 10090,
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.55)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
        /* Backdrop click disabled - modal closes only via explicit buttons */
      >
        <div className="dynamiccrud-modal__content" style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '640px', padding: '16px' }}>
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{this.state.isArabic ? 'تحديث الحالة' : 'Update Status'}</h3>
            <button type="button" className="dynamiccrud-modal__close" role="button" aria-label="Close" onClick={this.closeVacancyStatusUpdate}>×</button>
          </div>

          {vacancyStatusLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px 0' }}>{this.state.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {vacancyStatusError && <div className="dynamiccrud-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{vacancyStatusError}</div>}

          {!vacancyStatusLoading && (
            <div className="dynamiccrud-modal__body" style={{ marginTop: '16px' }}>
              <div className="dynamiccrud-modal__field" style={{ marginBottom: '12px' }}>
                <label style={{ display: 'block', marginBottom: '4px', fontWeight: 600 }}>
                  {this.state.isArabic ? 'الحالة' : 'Status'}
                </label>
                <select
                  value={vacancyStatusSelected}
                  onChange={(e) => this.setState({ vacancyStatusSelected: (e.target as HTMLSelectElement).value, vacancyStatusError: null })}
                  style={{ width: '100%', padding: '8px', border: '1px solid #CCD6E0', borderRadius: '6px' }}
                  disabled={vacancyStatusSaving}
                >
                  {(vacancyStatusChoices || []).map((choice) => (
                    <option key={choice.Id} value={choice.Title}>
                      {choice.Title}
                    </option>
                  ))}
                </select>
              </div>

              <div className="dynamiccrud-modal__field" style={{ marginBottom: '12px' }}>
                <label style={{ display: 'block', marginBottom: '4px', fontWeight: 600 }}>
                  {this.state.isArabic ? 'تعليقات' : 'Comments'}
                </label>
                <textarea
                  value={vacancyStatusComments}
                  onChange={(e) => this.setState({ vacancyStatusComments: (e.target as HTMLTextAreaElement).value, vacancyStatusError: null })}
                  rows={4}
                  style={{ width: '100%', padding: '8px', border: '1px solid #CCD6E0', borderRadius: '6px', resize: 'vertical' }}
                  disabled={vacancyStatusSaving}
                />
              </div>

              <div className="dynamiccrud-modal__actions" style={{ display: 'flex', gap: '8px', justifyContent: 'flex-end' }}>
                <button type="button" className="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel" onClick={this.closeVacancyStatusUpdate} disabled={vacancyStatusSaving}>
                  {this.state.isArabic ? 'إلغاء' : 'Cancel'}
                </button>
                <button type="button" className="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit" onClick={() => void this.submitVacancyStatusUpdate()} disabled={vacancyStatusSaving}>
                  {vacancyStatusSaving ? (this.state.isArabic ? 'جاري الحفظ...' : 'Saving...') : (this.state.isArabic ? 'حفظ' : 'Save')}
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
    );

    return ReactDOM.createPortal(body, document.body);
  };

  private renderTableHeaderWithSorting = (template: string, sortableColumns: string[], sortColumn: string | null, sortDirection: 'asc' | 'desc', sortCriteria: Array<{ column: string; direction: 'asc' | 'desc' }>): string => {
    console.log('[DynamicCRUD] Rendering table header with sorting', {
      sortableColumns,
      currentSortColumn: sortColumn,
      sortDirection,
      sortCriteria
    });
    let result = template;

    // Add click handlers and sort indicators to sortable columns
    const sortableRegex = /(<th[^>]*data-sortable="([^"]+)"[^>]*>)(.*?)(<\/th>)/gi;
    sortableColumns.forEach(fieldName => {
      result = result.replace(sortableRegex, (match, openingTag, matchedFieldName, content, closingTag) => {
        if (String(matchedFieldName).toLowerCase() !== fieldName.toLowerCase()) return match;
        const sortInfo = sortCriteria.find(c => c.column === fieldName);
        const isActive = !!sortInfo;
        const currentDirection = sortInfo?.direction || null;

        // Single SVG with both arrows - tighter spacing
        const sortSvg = `<svg width="17" height="14" viewBox="0 0 17 14" fill="none" xmlns="http://www.w3.org/2000/svg" style="display: inline-block;">
          <path d="M1 4.33333L4.33333 1M4.33333 1L7.66667 4.33333M4.33333 1V12.6667" stroke="${isActive && currentDirection === 'asc' ? '#002F70' : '#99ADC2'}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" opacity="${isActive && currentDirection === 'asc' ? '1' : '0.5'}"/>
          <path d="M16 9.33333L12.6667 12.6667M12.6667 12.6667L9.33333 9.33333M12.6667 12.6667V1" stroke="${isActive && currentDirection === 'desc' ? '#002F70' : '#99ADC2'}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" opacity="${isActive && currentDirection === 'desc' ? '1' : '0.5'}"/>
        </svg>`;

        const sortIndicator = `
          <div class="d-flex align-items-center" style="gap: 8px; position: relative;">
            <span>${content.replace(/\{\{[^}]+\}\}/g, '').trim() || fieldName}</span>
            ${sortSvg}
          </div>
        `;
        return `${openingTag.replace('>', ` style="cursor: pointer; user-select: none; padding: 12px; text-align: left; position: relative;" onclick="window.dynamicCrudSort && window.dynamicCrudSort('${fieldName}', event)">`)}${sortIndicator}${closingTag}`;
      });
    });

    // Replace field placeholders in header (for display names)
    const placeholderRegex = /\{\{(\w+)\}\}/g;
    result = result.replace(placeholderRegex, (match, fieldName) => {
      // In header, just show the field name or remove placeholder if it's in a sortable th
      return fieldName;
    });

    return result;
  };// Inside DynamicCrud.tsx

  private renderDateFilter = () => {
    if (!this.props.enableDateFilter) return null;

    return (
      <div
        ref={this.dateFilterRef}
        className="date-filter-wrapper d-flex align-items-center"
        style={{ gap: '10px', padding: '10px 0' }}
      >
        <div className="date-input-group d-flex align-items-center">
          <label style={{ margin: '0 8px', fontWeight: 'bold', whiteSpace: 'nowrap' }}>
            {this.state.isArabic ? "من:" : "From:"}
          </label>
          <div className="date-input-wrapper" style={{ display: 'inline-block', width: '200px', position: 'relative' }}>
            <input
              type="text"
              name="FromDate"
              className="form-control form-control-sm"
              value={this.state.fromDate ? new Date(this.state.fromDate).toLocaleDateString('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric',
              }) : this.state.fromDate
              }
              readOnly
              style={{ paddingRight: '40px' }}
              onClick={(e) => this.openCalendar('from', e.currentTarget as HTMLElement)}
            />
            <div
              className="date-input-trigger"
              style={{ cursor: 'pointer', display: 'flex', alignItems: 'center', position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)' }}
              onClick={(e) => this.openCalendar('from', e.currentTarget as HTMLElement)}
            >
              <svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg" style={{ pointerEvents: 'none' }}>
                <path d="M7.16663 2.16669V5.50002" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M13.8334 2.16669V5.50002" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M3 8.83331H18" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </div>
            {this.state.showCalendar && this.state.activeCalendarTarget === 'from' && (
              <div
                ref={this.calendarRef}
                dir={this.state.isArabic ? 'rtl' : 'ltr'}
                style={{
                  position: 'absolute',
                  top: 'calc(100% + 4px)',
                  zIndex: 10000,
                  ...(this.state.isArabic ? { left: 0 } : { right: 0 })
                }}
              >
                <div className="dahc-calendar-wrapper" style={{ marginRight: 0 }}>
                  {this.renderCustomCalendar()}
                </div>
              </div>
            )}
          </div>
        </div>

        <div className="date-input-group d-flex align-items-center">
          <label style={{ margin: '0 8px', fontWeight: 'bold', whiteSpace: 'nowrap' }}>
            {this.state.isArabic ? "إلى:" : "To:"}
          </label>
          <div className="date-input-wrapper" style={{ display: 'inline-block', width: '200px', position: 'relative' }}>
            <input
              type="text"
              name="ToDate"
              className="form-control form-control-sm"
              value={this.state.toDate ? new Date(this.state.toDate).toLocaleDateString('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric',
              }) : this.state.toDate}
              readOnly
              style={{ paddingRight: '40px' }}
              onClick={(e) => this.openCalendar('to', e.currentTarget as HTMLElement)}
            />
            <div
              className="date-input-trigger"
              style={{ cursor: 'pointer', display: 'flex', alignItems: 'center', position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)' }}
              onClick={(e) => this.openCalendar('to', e.currentTarget as HTMLElement)}
            >
              <svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg" style={{ pointerEvents: 'none' }}>
                <path d="M7.16663 2.16669V5.50002" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M13.8334 2.16669V5.50002" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M3 8.83331H18" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </div>
            {this.state.showCalendar && this.state.activeCalendarTarget === 'to' && (
              <div
                ref={this.calendarRef}
                dir={this.state.isArabic ? 'rtl' : 'ltr'}
                style={{
                  position: 'absolute',
                  top: 'calc(100% + 4px)',
                  zIndex: 10000,
                  ...(this.state.isArabic ? { left: 0 } : { right: 0 })
                }}
              >
                <div className="dahc-calendar-wrapper" style={{ marginRight: 0 }}>
                  {this.renderCustomCalendar()}
                </div>
              </div>
            )}
          </div>
        </div>

        {(this.state.fromDate || this.state.toDate) && (
          <button
            className="btn btn-link btn-sm text-danger clear-date-filter"
            onClick={() =>
              this.setState({ fromDate: "", toDate: "" }, () => this.loadItems())
            }
          >
            {this.state.isArabic ? "إلغاء" : "Clear"}
          </button>
        )}

      </div>
    );
  };



  // private renderDateFilter = () => {
  //   if (!this.props.enableDateFilter) return null;

  //   return (
  //     <div className="date-filter-wrapper d-flex align-items-center" style={{ gap: '10px', padding: '10px 0' }}>
  //       <div className="date-input-group d-flex align-items-center">
  //         <label style={{ margin: '0 8px', fontWeight: 'bold', whiteSpace: 'nowrap' }}>
  //           {this.state.isArabic ? "من:" : "From:"}
  //         </label>
  //         <input
  //           type="date"
  //           className="form-control form-control-sm"
  //           value={this.state.fromDate}
  //           onChange={(e) => this.handleDateChange('from', e.target.value)}
  //         />
  //       </div>

  //       <div className="date-input-group d-flex align-items-center">
  //         <label style={{ margin: '0 8px', fontWeight: 'bold', whiteSpace: 'nowrap' }}>
  //           {this.state.isArabic ? "إلى:" : "To:"}
  //         </label>
  //         <input
  //           type="date"
  //           className="form-control form-control-sm "
  //           value={this.state.toDate}
  //           onChange={(e) => this.handleDateChange('to', e.target.value)}
  //         />
  //       </div>

  //       {(this.state.fromDate || this.state.toDate) && (
  //         <button
  //           className="btn btn-link btn-sm text-danger clear-date-filter"
  //           onClick={() => this.setState({ fromDate: "", toDate: "" }, () => this.loadItems())}
  //         >
  //           {this.state.isArabic ? "إلغاء" : "Clear"}
  //         </button>
  //       )}
  //     </div>
  //   );
  // }

  private renderHeaderTemplate = (template: string): React.ReactNode => {
    const { searchValue, isArabic } = this.state;
    const { AllowSearch } = this.props;
    const assetsUrl = `${this.props.context.pageContext.site.absoluteUrl}`;

    // Check if template has changed - if so, we need to re-render
    const currentTemplateKey = `${template}_${AllowSearch}_${isArabic}`;
    const shouldReRender = this.headerTemplateKey !== currentTemplateKey || !this.headerRendered;

    console.log('[DynamicCRUD] Rendering header template', {
      hasSearchBox: template.includes('{{SearchBox}}'),
      allowSearch: AllowSearch,
      templateLength: template.length,
      shouldReRender,
      previousKey: this.headerTemplateKey,
      currentKey: currentTemplateKey
    });

    // Set up global search handler - always update to ensure it has latest reference
    (window as any).dynamicCrudSearchHandler = (value: string) => {
      
      // Update state - the input maintains its own value, so we don't need to sync it
      this.handleSearchChange(value);
    };

    // Set up global handlers for buttons
    (window as any).dynamicCrudCreate = () => {
      
      this.handleCreate();
    };

    (window as any).dynamicCrudSort = (fieldName: string, event?: MouseEvent) => {
      this.handleSort(fieldName, event);
    };

    (window as any).dynamicCrudExport = () => {
      
      this.handleExport().catch((err) => {
        console.error('[DynamicCRUD] Export error:', err);
      });
    };

    const applyHeaderDynamicTokens = (rawTemplate: string): string => {
      if (!this.templateNeedsHeaderDynamicData(rawTemplate)) return rawTemplate;

      const { prefix } = this.getHeaderDynamicConfig();
      const tokenRe = /\{\{\s*([^:]+?)\s*:\s*([^}]+?)\s*\}\}/gi;

      const item = this.state.headerDynamicItem;
      const getValue = (field: string): string => {
        if (!item) return '';

        // Support nested paths like JobTitle.Title for lookup fields
        const fieldParts = field.split('.');
        let v: any = item;

        // Traverse the nested path
        for (const part of fieldParts) {
          if (v === null || v === undefined) break;
          v = this.getFieldValueCaseInsensitive(v, part);
        }

        // If we got an object after traversing the path, try to extract a display value
        if (v && typeof v === 'object') {
          const anyV = v as any;
          // Skip if this looks like field metadata (has TypeAsString property)
          if (anyV['odata.type'] || anyV.TypeAsString) {
            console.warn('[DynamicCRUD] Header dynamic: field appears to be metadata, not data:', field, anyV);
            v = '';
          } else if (anyV.Title !== undefined && anyV.Title !== null) {
            v = anyV.Title;
          } else if (anyV.lookupValue !== undefined && anyV.lookupValue !== null) {
            v = anyV.lookupValue;
          }
        }

        // Fallback logic for common fields
        if (v === null || v === undefined || String(v).trim() === '') {
          const fieldLower = String(fieldParts[0]).toLowerCase();
          if (fieldLower === 'title') {
            v = this.getFieldValueCaseInsensitive(item, 'JobTitle1') ?? this.getFieldValueCaseInsensitive(item, 'JobTitle');
            if (v && typeof v === 'object') {
              const anyV = v as any;
              if (anyV.Title !== undefined && anyV.Title !== null) {
                v = anyV.Title;
              }
            }
          }
          if (fieldLower === 'jobpurpose') {
            v = this.getFieldValueCaseInsensitive(item, 'JobPurpose0') ?? this.getFieldValueCaseInsensitive(item, 'Purpose');
          }
          if (fieldLower === 'location') {
            v = this.getFieldValueCaseInsensitive(item, 'Location0') ?? this.getFieldValueCaseInsensitive(item, 'JobLocation');
          }
        }

        // Rich text fields should be rendered as HTML in the header template
        if (String(fieldParts[0]).toLowerCase() === 'jobpurpose') {
          return String(v ?? '');
        }

        return this.escapeHtml(v ?? '');
      };

      return rawTemplate.replace(tokenRe, (m, tokenPrefix, fieldRaw) => {
        if (String(tokenPrefix || '').trim().toLowerCase() !== prefix.toLowerCase()) return m;
        // If the item wasn't loaded yet (or failed), keep tokens visible
        // so the user can tell replacement didn't occur.
        if (!item) return m;
        const field = String(fieldRaw || '').trim();
        return getValue(field);
      });
    };

    // Only re-render the template if it has changed, not on every searchValue change
    if (shouldReRender) {
      this.headerTemplateKey = currentTemplateKey;
      this.headerRendered = true;
      this.searchComponentRendered = false; // Reset search component flag when template changes


      // Check if template contains SearchBox placeholder
      if (template.includes('{{SearchBox}}')) {
        // Replace placeholder with search component HTML string
        const searchComponentHtml = AllowSearch !== false ? `
          <div class="search-section" style="position: relative;">
            <form class="search-form" style="display: flex; align-items: center; position: relative;" novalidate>
              <input 
                class="search-input" 
                type="search" 
                placeholder="${isArabic ? 'بحث...' : 'Search For...'}" 
                aria-label="${isArabic ? 'بحث...' : 'Search For...'}" 
                style="width: 100%; padding: 8px 40px 8px 12px; border: 1px solid #ccc; border-radius: 8px; font-size: 14px;"
              />
              <button 
                type="button" 
                class="search-button" 
                aria-label="Search" 
                style="position: absolute; right: auto; left: 8px; background: none; border: none; cursor: pointer; padding: 4px; display: flex; align-items: center;"
              >
                <img src="${assetsUrl}/Assets/DubaiHealth/images/search.svg" alt="Search" style="width: 18px; height: 18px;">
              </button>
            </form>
          </div>
        ` : '';

        // Replace placeholder in template
        let processedTemplate = template.replace('{{SearchBox}}', searchComponentHtml);
        processedTemplate = applyHeaderDynamicTokens(processedTemplate);

        // Use a span with display: contents to avoid adding a wrapper div
        // Use a stable key based on template so React reuses the element when only searchValue changes
        const result = <span key={this.headerTemplateKey} style={{ display: 'contents' }} dangerouslySetInnerHTML={{ __html: processedTemplate }} />;

        // Re-attach event listeners after a short delay to ensure DOM is ready
        setTimeout(() => {
          this.attachCrudEventListeners();
          this.attachTitleTooltips();
          // Set initial search input value only if it's empty (don't overwrite user input)
          const searchInput = document.querySelector('.search-input') as HTMLInputElement;
          if (searchInput) {
            if (!this.searchComponentRendered) {
              // First render - set initial value
              if (searchValue) {
                searchInput.value = searchValue;
              }
              this.searchComponentRendered = true;
            }
            // Don't update value after first render - let input maintain its own state (like dynamic listing)
          }
        }, 50);

        return result;
      }

      // No placeholders, but still process export buttons
      let processedTemplate = template;
      processedTemplate = applyHeaderDynamicTokens(processedTemplate);

      // Use a span with display: contents to avoid adding a wrapper div
      // Use a stable key based on template so React reuses the element
      const result = <span key={this.headerTemplateKey} style={{ display: 'contents' }} dangerouslySetInnerHTML={{ __html: processedTemplate }} />;

      // Re-attach event listeners after a short delay to ensure DOM is ready
      setTimeout(() => {
        this.attachCrudEventListeners();
        this.attachTitleTooltips();
      }, 50);

      return result;
    } else {
      // Template hasn't changed - same approach as dynamic listing
      // Don't re-render, just return the existing structure
      // The search input value stays in DOM while delegated listeners filter in place.

      // Return the same structure with a stable key so React reuses the DOM element
      // We need to return the cached template HTML to prevent React from unmounting
      let cachedTemplate = template;
      if (template.includes('{{SearchBox}}')) {
        const searchComponentHtml = AllowSearch !== false ? `
          <div class="search-section" style="position: relative;">
            <form class="search-form" style="display: flex; align-items: center; position: relative;" novalidate>
              <input 
                class="search-input" 
                type="search" 
                placeholder="${isArabic ? 'بحث...' : 'Search For...'}" 
                aria-label="${isArabic ? 'بحث...' : 'Search For...'}" 
                style="width: 100%; padding: 8px 40px 8px 12px; border: 1px solid #ccc; border-radius: 8px; font-size: 14px;"
              />
              <button 
                type="button" 
                class="search-button" 
                aria-label="Search" 
                style="position: absolute; right: auto; left: 8px; background: none; border: none; cursor: pointer; padding: 4px; display: flex; align-items: center;"
              >
                <img src="${assetsUrl}/Assets/DubaiHealth/images/search.svg" alt="Search" style="width: 18px; height: 18px;">
              </button>
            </form>
          </div>
        ` : '';
        cachedTemplate = template.replace('{{SearchBox}}', searchComponentHtml);
      } else {
        cachedTemplate = template;
      }

      cachedTemplate = applyHeaderDynamicTokens(cachedTemplate);

      // Like dynamic listing: don't update the input value - let it be uncontrolled
      // The input maintains its own state via the oninput handler

      // Re-attach event listeners in case innerHTML was updated (e.g. headerDynamicItem changed)
      setTimeout(() => {
        this.attachCrudEventListeners();
      }, 50);

      return <span key={this.headerTemplateKey} style={{ display: 'contents' }} dangerouslySetInnerHTML={{ __html: cachedTemplate }} />;
    }
  };

  render() {
    const {
      tabs,
      selectedTabId,
      items,
      loading,
      error,
      startupLoading,
      currentPage,
      searchValue,
      isArabic,
      isTabletOrBelow,
      sortColumn,
      sortDirection,
      sortCriteria,
      itemsPerPage,
      rowsPerPageDropdownOpen
    } = this.state;

    const {
      enablePagination,
      AllowSearch,
      tableHeaderTemplate,
      tableBodyTemplate,
      customCss
    } = this.props;

    const isFormOnly = this.props.formOnly === true;
    const showFormOnlyStartupLoader = isFormOnly && startupLoading;

    const mobileTemplate = this.props.mobileTemplate;
    const useCardView = !!(
      !isFormOnly &&
      isTabletOrBelow &&
      mobileTemplate &&
      mobileTemplate.trim().length > 0
    );

    const perPage = itemsPerPage;
    const enablePager = enablePagination !== false;

    const renderRowsPerPageControl = () => {
      if (!enablePager) return null;

      const rowsPerPageOptions = [10, 25, 50, 100, -1];
      const selectedLabel = itemsPerPage === -1 ? (isArabic ? 'الكل' : 'All') : String(itemsPerPage);

      return (
        <div className="dahc-items-per-page-wrapper dahc-rows-per-page-wrapper dahc-rows-per-page-custom-mode dahc-rows-per-page-custom-style">
          <label className="dahc-items-per-page-label dahc-rows-per-page-label">
            {isArabic ? "عدد الصفوف لكل صفحة:" : "Rows per page:"}
          </label>
          <div
            ref={this.rowsPerPageDropdownRef}
            className={`custom-dropdown dahc-rows-per-page-custom-dropdown ${rowsPerPageDropdownOpen ? 'custom-dropdown--open' : ''}`}
          >
            <button
              type="button"
              className="custom-dropdown__button"
              aria-haspopup="listbox"
              aria-expanded={rowsPerPageDropdownOpen}
              onClick={this.handleRowsPerPageToggle}
            >
              <span className="custom-dropdown__value">{selectedLabel}</span>
              <span className="custom-dropdown__arrow" aria-hidden="true">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M6 9L12 15L18 9" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </span>
            </button>
            {rowsPerPageDropdownOpen && (
              <div className="custom-dropdown__menu">
                <ul className="custom-dropdown__list" role="listbox">
                  {rowsPerPageOptions.map((option) => {
                    const optionLabel = option === -1 ? (isArabic ? 'الكل' : 'All') : String(option);
                    const isSelected = itemsPerPage === option;
                    return (
                      <li
                        key={option}
                        role="option"
                        aria-selected={isSelected}
                        className={`custom-dropdown__item ${isSelected ? 'custom-dropdown__item--selected' : ''}`}
                        onClick={() => this.handleRowsPerPageSelect(option)}
                      >
                        {optionLabel}
                      </li>
                    );
                  })}
                </ul>
              </div>
            )}
          </div>
        </div>
      );
    };

    // Filter and sort items
    let filteredItems = this.applySearch(items, searchValue);
    filteredItems = this.getSortedItems(filteredItems);

    // Pagination
    let pagedItems = filteredItems;
    let totalPages = 1;
    // Handle "All" option (-1)
    const effectivePerPage = perPage === -1 ? filteredItems.length : perPage;
    if (enablePager && effectivePerPage > 0) {
      if (perPage === -1) {
        // Show all items
        pagedItems = filteredItems;
        totalPages = 1;
      } else {
        totalPages = Math.ceil(filteredItems.length / effectivePerPage);
        const startIndex = (currentPage - 1) * effectivePerPage;
        pagedItems = filteredItems.slice(startIndex, startIndex + effectivePerPage);
      }
    }

    // Extract sortable columns from header template
    const sortableColumns = tableHeaderTemplate ? this.extractSortableColumns(tableHeaderTemplate) : [];

    const assetsUrl = `${this.props.context.pageContext.site.absoluteUrl}`;

    return (
      <div className={styles.dynamicCrud} ref={this.rootRef}>
        {customCss && <style dangerouslySetInnerHTML={{ __html: customCss }} />}

{!this.state.canDelete && (
  <style
    dangerouslySetInnerHTML={{
      __html: `
        .element-delete,
        [data-crud-action="delete"] {
          display: none !important;
        }
      `
    }}
  />
)}

        {showFormOnlyStartupLoader && <Loader isArabic={isArabic} />}

        <div style={showFormOnlyStartupLoader ? { display: 'none' } : undefined}>

          {/* Header */}
          {this.props.customHeader && this.props.headerTemplate && (
            this.renderHeaderTemplate(this.props.headerTemplate)
          )}

          {/* {this.props.enableDateFilter && (
          <div className="date-filter-container d-flex align-items-center mb-3" style={{ gap: '15px', padding: '10px' }}>
            <div className="date-input-group">
              <label style={{ marginRight: '8px', fontWeight: 'bold' }}>
                {this.state.isArabic ? "من:" : "From:"}
              </label>
              <input
                type="date"
                className="form-control"
                value={this.state.fromDate}
                onChange={(e) => this.handleDateChange('from', e.target.value)}
              />
            </div>

            <div className="date-input-group">
              <label style={{ marginRight: '8px', fontWeight: 'bold' }}>
                {this.state.isArabic ? "إلى:" : "To:"}
              </label>
              <input
                type="date"
                className="form-control"
                value={this.state.toDate}
                onChange={(e) => this.handleDateChange('to', e.target.value)}
              />
            </div>

            <button
              className="btn btn-secondary btn-sm"
              onClick={() => {
                this.setState({ fromDate: "", toDate: "" }, () => this.loadItems());
              }}
            >
              {this.state.isArabic ? "مسح" : "Clear"}
            </button>
          </div>
        )} */}
          {/* Tabs - Below Header */}
          {!isFormOnly && tabs.length > 0 && (
            <div className="d-flex justify-content-start mb-3">
              <div className="news-tabs d-flex flex-wrap" style={{ gap: "18px" }}>
                {tabs.map((tab) => (
                  <button
                    key={tab.Id}
                    className={`news-tab ${tab.Id === selectedTabId ? "active" : ""}`}
                    onClick={() => this.selectTab(tab.Id)}
                  >
                    {isArabic ? tab.ArabicTitle || tab.TitleText : tab.TitleText}
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Search - Only show if not in header template */}
          {!isFormOnly && AllowSearch !== false &&
            !(this.props.customHeader && this.props.headerTemplate && this.props.headerTemplate.includes('{{SearchBox}}')) && (
              <div className="mb-3" style={{ maxWidth: "300px" }}>
                <SearchComponent
                  searchValue={searchValue}
                  onSearchChange={this.handleSearchChange}
                  onSearchSubmit={(e) => e.preventDefault()}
                  isArabic={isArabic}
                  searchIconUrl={`${assetsUrl}/Assets/DubaiHealth/images/search.svg`}
                />
              </div>
            )}

          {/* Loading */}
          {loading && <Loader isArabic={isArabic} />}

          {/* Error */}
          {error && (
            <div style={{ color: "red", padding: "1rem" }}>{error}</div>
          )}

          {/* Table */}
          {!isFormOnly && !loading && !error && (
            <>
              <div className="table-wrapper" style={{ border: "1px solid #E5EBF0" }}>
                <div className="table-entries-info d-flex justify-content-between dahc-table-entries-info">
                  <span>
                    {filteredItems.length === 0 ? (
                      isArabic ? "عرض 0 إلى 0 من 0 إدخال" : "Showing 0 to 0 of 0 entries"
                    ) : (
                      (() => {
                        const effectivePerPage = perPage === -1 ? filteredItems.length : perPage;
                        const start = perPage === -1 ? 1 : (currentPage - 1) * effectivePerPage + 1;
                        const end = perPage === -1 ? filteredItems.length : Math.min(currentPage * effectivePerPage, filteredItems.length);
                        return isArabic
                          ? `عرض ${start} إلى ${end} من ${filteredItems.length} إدخال`
                          : `Showing ${start} to ${end} of ${filteredItems.length} entries`;
                      })()
                    )}
                  </span>
                  {this.props.enableDateFilter && this.renderDateFilter()}

                  {/* Items Per Page Dropdown */}
                  <div className="dahc-rows-per-page-top d-flex">
                    {this.props.allowRefreshBTNForm === "true" && this.renderRefreshButton()}
                    {renderRowsPerPageControl()}
                  </div>
                </div>

                <div style={{ overflowX: "auto" }}>
                  {useCardView ? (
                    <div className="dahc-cards" style={{ padding: "1rem", display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))", gap: "16px" }}>
                      {pagedItems.length === 0 ? (
                        <div style={{ padding: "2rem", textAlign: "center", color: "#666", gridColumn: "1 / -1" }}>
                          {this.props.noItemsHtml ? (
                            <div dangerouslySetInnerHTML={{ __html: this.props.noItemsHtml }} />
                          ) : (
                            isArabic ? "لا توجد عناصر" : "No items found"
                          )}
                        </div>
                      ) : (
                        pagedItems.map((item) => {
                          const description = item.Description || item.Description_x003a_ || '';
                          const statusValue = String(item.Status ?? item.status ?? item.ApplicationStatus ?? item.EvaluatorStatus ?? '').trim();
                          return (
                            <div
                              key={item.Id}
                              data-item-id={item.Id}
                              data-description={description}
                              data-status={statusValue}
                              dangerouslySetInnerHTML={{
                                __html: this.replaceTemplatePlaceholders(mobileTemplate as string, item)
                              }}
                            />
                          );
                        })
                      )}
                    </div>
                  ) : (
                    <>
                      {tableHeaderTemplate && tableBodyTemplate ? (
                        <table className="table" style={{ width: "100%", borderCollapse: "collapse" }}>
                          <thead>
                            <tr
                              style={{ borderBottom: "1px solid #CCD6E0" }}
                              dangerouslySetInnerHTML={{
                                __html: this.renderTableHeaderWithSorting(tableHeaderTemplate, sortableColumns, sortColumn, sortDirection, sortCriteria)
                              }}
                            />
                          </thead>
                          <tbody>
                            {pagedItems.length === 0 ? (
                              <tr>
                                <td colSpan={100} style={{ padding: "2rem", textAlign: "center", color: "#666" }}>
                                  {this.props.noItemsHtml ? (
                                    <div dangerouslySetInnerHTML={{ __html: this.props.noItemsHtml }} />
                                  ) : (
                                    isArabic ? "لا توجد عناصر" : "No items found"
                                  )}
                                </td>
                              </tr>
                            ) : (
                              pagedItems.map((item) => {
                                const description = item.Description || item.Description_x003a_ || '';
                                const statusValue = String(item.Status ?? item.status ?? item.ApplicationStatus ?? item.EvaluatorStatus ?? '').trim();
                                return (
                                  <tr
                                    key={item.Id}
                                    data-item-id={item.Id}
                                    data-description={description}
                                    data-status={statusValue}
                                    style={{ borderBottom: "1px solid #f0f0f0" }}
                                    dangerouslySetInnerHTML={{
                                      __html: this.fillEmptyTableCellsWithDash(this.replaceTemplatePlaceholders(tableBodyTemplate, item))
                                    }}
                                  />
                                );
                              })
                            )}
                          </tbody>
                        </table>
                      ) : (
                        <div style={{ padding: "2rem", textAlign: "center", color: "#666" }}>
                          {isArabic ? "يرجى تكوين قوالب الجدول" : "Please configure table templates"}
                        </div>
                      )}
                    </>
                  )}
                </div>
              </div>

              <div className="dahc-rows-per-page-bottom">
                {renderRowsPerPageControl()}
              </div>

              {/* Pagination */}
              {enablePager && totalPages > 1 && perPage !== -1 && (
                <div className="pagination-controls d-flex justify-content-between" style={{ borderTop: "1px solid #CCD6E0", marginTop: "3rem", paddingTop: "2rem" }}>
                  <button
                    className="btn mx-1"
                    aria-label={isArabic ? 'السابق' : 'Previous'}
                    disabled={currentPage === 1}
                    onClick={() => this.handlePagerStep(currentPage - 1, totalPages)}
                  >
                    <div className="hide-en d-flex align-items-center dl-pagination__btn dl-pagination__btn--prev" style={this.getPagerBtnStyle()}>
                      <svg style={this.isMobilePager() ? undefined : { marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                        <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                      </svg>
                      {!this.isMobilePager() && 'السابق'}
                    </div>
                    <div className="hide-ar d-flex align-items-center dl-pagination__btn dl-pagination__btn--prev" style={this.getPagerBtnStyle()}>
                      <svg style={this.isMobilePager() ? undefined : { marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                        <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                      </svg>
                      {!this.isMobilePager() && 'Previous'}
                    </div>
                  </button>

                  {this.isMobilePager() ? (
                    <div
                      className="d-flex align-items-center justify-content-center"
                      style={{ color: '#002F70', fontWeight: 700, fontSize: '16px', whiteSpace: 'nowrap', flex: '1 1 auto' }}
                    >
                      {isArabic ? `صفحة ${currentPage} من ${totalPages}` : `Page ${currentPage} of ${totalPages}`}
                    </div>
                  ) : (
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
                            onClick={() => this.handlePageChange(page, totalPages)}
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
                  )}

                  <button
                    className="btn mx-1"
                    aria-label={isArabic ? 'التالي' : 'Next'}
                    disabled={currentPage === totalPages}
                    onClick={() => this.handlePagerStep(currentPage + 1, totalPages)}
                  >
                    <div className="hide-ar d-flex align-items-center dl-pagination__btn dl-pagination__btn--next" style={this.getPagerBtnStyle()}>
                      {!this.isMobilePager() && 'Next'}
                      <svg style={this.isMobilePager() ? undefined : { marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                        <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                      </svg>
                    </div>
                    <div className="hide-en d-flex align-items-center dl-pagination__btn dl-pagination__btn--next" style={this.getPagerBtnStyle()}>
                      {!this.isMobilePager() && 'التالي'}
                      <svg style={this.isMobilePager() ? undefined : { marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                        <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                      </svg>
                    </div>
                  </button>
                </div>
              )}
            </>
          )}

          {isFormOnly && (
            <div ref={this.inlineFormHostRef} />
          )}

          {/* Modal Component */}
          {!isFormOnly && this.state.showModal && this.renderModal()}
          {!isFormOnly && this.renderPickerModal()}
          {this.renderStatusDetailsModal()}
          {this.renderUpdateStatusModal()}
          {this.renderHistoryModal()}
          {this.renderAverageScoreDetailsModal()}
          {this.renderRevokeConfirmModal()}
          {this.renderVacancyStatusModal()}

        </div>

      </div>
    );



  }


  private renderRefreshButton = () => {
    return (
      <button className="btn refresh-btn" title="Refresh" data-action="refresh" onClick={() => this.loadItems()} style={{ marginRight: '20px' }}>
        <img src={this.props.context.pageContext.site.serverRelativeUrl + '/Assets/DubaiHealth/images/RefreshIcon.svg'} style={{ width: '40px', height: '40px' }} alt="Refresh" />
      </button>
    );
  };
}
