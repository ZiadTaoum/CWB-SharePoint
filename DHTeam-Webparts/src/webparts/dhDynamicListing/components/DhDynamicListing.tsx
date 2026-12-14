import * as React from "react";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { IDhDynamicListingProps } from "./IDhDynamicListingProps";
import { getSP } from "../pnpjsConfig";
import { format } from "date-fns";
import SocialComponent from "./SocialComponent";
import SearchComponent from "./SearchComponent";
import * as ReactDOM from "react-dom";
import styles from "./DhDynamicListing.module.scss";
import { ERROR_MAP } from "./errors";
type CalendarValue = Date | [Date | null, Date | null] | null;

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
interface IDynamicListingState {
  tabs: ITabItem[];
  selectedTabId: number | null;
  masterItems: any[];   // 🔑 الأص
  allItems: IItem[];
  items: IItem[];
  loadingTabs: boolean;
  loadingItems: boolean;
  error: string | null;
  currentPage: number;
  searchValue: string;
  activeSlideIndex: number;
  isArabic: boolean;
  carouselViewportWidth?: number;
  isFiltersOpen?: boolean;
  carouselIsPaused?: boolean;
  selectedDay: Date | null;
  pickerValue: string;
  selectedLookupFilter: any | null;
  lookupOptions: { id: number; title: string }[];
  dropdownFilterTemplates?: string;
  showCalendar: boolean;
  calendarViewDate: Date;
  resolvedViewAllUrl?: string;
  urlCaseID?: number | null; // ✅ NEW: Store Case ID from URL
  urlFilterId?: number | null; // ✅ NEW: Store URL filter ID (e.g., CategoryId)
  ignoreUrlFilter?: boolean; // ✅ NEW: allow user interactions to override URL filter
}

// Simple Loader Component (commented out - can be restored if needed)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className={styles.loaderContainer}>
    <div className={styles.loader}></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);
const ALL_TAB_ID = -1;

export default class DahcNetwaysDynamicListing extends React.Component<
  IDhDynamicListingProps,
  IDynamicListingState
> {
  private autoSlideInterval: any = null;
  private carouselTransitionTimeout: any = null;
  private carouselItemsCount: number = 0;
  private carouselClonesCount: number = 0;
  private rootRef = React.createRef<HTMLDivElement>();
  private notificationClickBound: boolean = false;
  private carouselRenderCache?: {
    key: any;
    rowHtml: string;
    filteredItems: any[];
    totalPages: number;
  };
  private searchComponentRendered: boolean = false;
  private dateFilterRendered: boolean = false;
  private dateFilterContainer: HTMLElement | null = null;
  private searchTimeout: any = null;
  // private isTransitioning: boolean = false;
  // private isPaused: boolean = false;
  private calendarRef = React.createRef<HTMLDivElement>();
  private lookupArabicTitleFieldCache: Record<string, string | null> = {};

  private async getArabicTitleInternalNameForList(targetSP: SPFI, listId: string): Promise<string | null> {
    const key = String(listId || '').trim().toLowerCase();
    if (!key) return null;
    if (Object.prototype.hasOwnProperty.call(this.lookupArabicTitleFieldCache, key)) {
      return this.lookupArabicTitleFieldCache[key];
    }

    try {
      // NOTE: SharePoint fields collection is paged; if the list has many columns,
      // ArabicTitle might not appear in the first page.
      const fields = await targetSP.web.lists.getById(listId).fields.select('InternalName').top(5000)();
      const candidates = ['arabictitle', 'titlearabic', 'arabicname', 'arabic_title', 'arabic_name'];
      const foundExact = fields.find((f: any) => {
        const n = String(f?.InternalName || '').trim().toLowerCase();
        return candidates.includes(n);
      })?.InternalName;

      // Heuristic fallback for non-standard internal names.
      const foundHeuristic = (() => {
        try {
          const scored: Array<{ n: string; score: number }> = [];
          for (const f of fields as any[]) {
            const n = String(f?.InternalName || '').trim();
            const low = n.toLowerCase();
            if (!low) continue;

            const looksArabic = low.includes('arab') || low.includes('ara') || /(^|_)(ar)(_|$)/i.test(low);
            if (!looksArabic) continue;

            let score = 0;
            if (low.includes('arabic')) score += 4;
            if (low.includes('arab')) score += 2;
            if (low.includes('ara')) score += 1;
            if (low.includes('title')) score += 3;
            if (low.includes('name')) score += 2;
            if (low.endsWith('ar')) score += 1;
            scored.push({ n, score });
          }
          if (scored.length === 0) return null;
          scored.sort((a, b) => b.score - a.score);
          return scored[0].n || null;
        } catch {
          return null;
        }
      })();

      const resolved = foundExact ? String(foundExact) : (foundHeuristic ? String(foundHeuristic) : null);
      this.lookupArabicTitleFieldCache[key] = resolved;
      if (this.shouldDebugLog()) {
        // eslint-disable-next-line no-console
      }
      return resolved;
    } catch {
      this.lookupArabicTitleFieldCache[key] = null;
      if (this.shouldDebugLog()) {
        // eslint-disable-next-line no-console
      }
      return null;
    }
  }

  private getCurrentUserId(): number | null {
    try {
      const id = (this.props?.context as any)?.pageContext?.legacyPageContext?.userId;
      const n = Number(id);
      if (Number.isFinite(n) && n > 0) return n;
      return null;
    } catch {
      return null;
    }
  }

  private bindCareerNotificationClicks = (): void => {
    if (this.notificationClickBound) return;
    const root = this.rootRef.current;
    if (!root) return;

    root.addEventListener('click', this.onCareerNotificationClick as any);
    this.notificationClickBound = true;
  };

  private unbindCareerNotificationClicks = (): void => {
    const root = this.rootRef.current;
    if (!root) return;
    if (!this.notificationClickBound) return;
    root.removeEventListener('click', this.onCareerNotificationClick as any);
    this.notificationClickBound = false;
  };

  private getTargetListTitleForIsViewUpdate(): string {
    const { lists, itemsList, enableSingleList } = this.props;
    const targetList = enableSingleList === "true" ? lists : itemsList;
    return String(targetList || '').trim();
  }

  private async markNotificationIsView(notificationItemId: number): Promise<void> {
    const listTitle = this.getTargetListTitleForIsViewUpdate();
    if (!listTitle) return;

    try {
      const sp = getSP(this.props.context);
      await sp.web.lists.getByTitle(listTitle).items.getById(notificationItemId).update({
        IsView: true
      });
    } catch (e) {
      if (this.shouldDebugLog()) {
        console.warn('[DynamicListing] Failed to mark notification IsView', {
          notificationItemId,
          listTitle,
          e
        });
      }
    }
  }

  private onCareerNotificationClick = async (ev: MouseEvent): Promise<void> => {
    try {
      const target = ev.target as HTMLElement | null;
      if (!target) return;

      const card = target.closest('.career-notification-card') as HTMLElement | null;
      if (!card) return;

      const resolveRedirectHref = (): string => {
        // Prefer the actual <a href="..."> from the template so the HTML controls navigation.
        const fromTarget = target.closest('a') as HTMLAnchorElement | null;
        const fromCard = (card.querySelector('a[href]') as HTMLAnchorElement | null);
        const a = fromTarget || fromCard;
        const href = String(a?.getAttribute('href') || '').trim();
        if (!href) return '';
        try {
          return new URL(href, window.location.origin).toString();
        } catch {
          return href;
        }
      };

      const notificationIdRaw = card.getAttribute('data-notification-id') || '';
      const notificationItemId = Number(notificationIdRaw);
      const redirectHref = resolveRedirectHref();

      if (!Number.isFinite(notificationItemId) || notificationItemId <= 0 || !redirectHref) {
        if (this.shouldDebugLog()) {
          console.warn('[DynamicListing] Notification click missing identifiers. Ensure template includes data-notification-id={{Id}} and a link <a href="..."> for redirect', {
            notificationIdRaw,
            redirectHref
          });
        }
        return;
      }

      ev.preventDefault();
      ev.stopPropagation();

      // Optimistically mark as viewed in UI
      try {
        card.setAttribute('data-isview', 'true');
      } catch {
      }

      await this.markNotificationIsView(notificationItemId);

      window.location.href = redirectHref;
    } catch {
      // ignore
    }
  };

  private resolveFilterTokens(input: string): string {
    if (!input) return input;
    let out = input;
    const currentUserId = this.getCurrentUserId();
    if (currentUserId != null) {
      out = out.replace(/\{\{\s*CurrentUserId\s*\}\}/gi, String(currentUserId));
    }
    return out;
  }

  private toggleFiltersPanel = (): void => {
    this.setState((prev) => ({ isFiltersOpen: !prev.isFiltersOpen }));
  };

  private shouldDebugLog(): boolean {
    try {
      const isLocalhost = !!(this.props?.context as any)?.isServedFromLocalhost;
      const flag = (window as any)?.__DL_DEBUG__ === true;

      const storageFlag = (() => {
        try {
          const v1 = typeof window !== 'undefined' ? window.localStorage?.getItem('__DL_DEBUG__') : null;
          const v2 = typeof window !== 'undefined' ? window.sessionStorage?.getItem('__DL_DEBUG__') : null;
          const v = (v1 || v2 || '').toString().trim().toLowerCase();
          return v === 'true' || v === '1' || v === 'yes' || v === 'on';
        } catch {
          return false;
        }
      })();

      return isLocalhost || flag || storageFlag;
    } catch {
      return false;
    }
  }

  private handleCarouselResize = (): void => {
    const w = window.innerWidth;
    if (this.state.carouselViewportWidth !== w) {
      this.setState({ carouselViewportWidth: w });
    }
  };

  private extractHistoryActionId(item: any): string | null {
    try {
      const raw = item?.Logs;
      if (!raw || typeof raw !== 'string') return null;
      const parsed = JSON.parse(raw);
      const id = parsed?.actionId;
      if (id == null) return null;
      const s = String(id).trim();
      return s ? s : null;
    } catch {
      return null;
    }
  }

  private withRowLimit(viewXml: string, rowLimit: number): string {
    const safeLimit = Math.max(1, Math.floor(rowLimit));
    if (!viewXml) return viewXml;
    const rowLimitRegex = /<RowLimit[^>]*>.*?<\/RowLimit>/i;
    const newRowLimit = `<RowLimit Paged="TRUE">${safeLimit}</RowLimit>`;
    if (rowLimitRegex.test(viewXml)) {
      return viewXml.replace(rowLimitRegex, newRowLimit);
    }
    const viewEndRegex = /<\/View>\s*$/i;
    if (viewEndRegex.test(viewXml)) {
      return viewXml.replace(viewEndRegex, `${newRowLimit}</View>`);
    }
    return `${viewXml}${newRowLimit}`;
  }

  private groupCaseLogsForRender(items: any[], entityLabel?: 'case' | 'job'): any[] {
    if (!Array.isArray(items) || items.length === 0) return items;

    const groups: any[] = [];
    const makeFallbackKey = (it: any): string => {
      const created = String(it?.Created || it?.Modified || '').trim();
      const user = String(it?.UpdatedBy || it?.Editor?.Title || it?.Editor || '').trim();
      const status = String(it?.Status || '').trim();
      return [created, user, status].filter(Boolean).join('|') || String(it?.Id || Math.random());
    };

    for (const it of items) {
      const actionId = this.extractHistoryActionId(it);
      const key = actionId || makeFallbackKey(it);
      const last = groups.length > 0 ? groups[groups.length - 1] : null;
      if (last && last.__groupKey === key) {
        last.__items.push(it);
      } else {
        groups.push({ __groupKey: key, __items: [it] });
      }
    }

    return groups.map((g) => {
      const first = g.__items[0] || {};
      if (g.__items.length <= 1) {
        return first;
      }

      const status = String(first.Status || '').trim();
      const merged: any = { ...first };

      const label = (entityLabel || 'case').toLowerCase() === 'job'
        ? {
          created: this.state.isArabic ? 'تم إنشاء الوظيفة' : 'Job Created',
          deleted: this.state.isArabic ? 'تم حذف الوظيفة' : 'Job Deleted',
          comments: this.state.isArabic ? 'تم إضافة تعليق' : 'Comment Added',
          updated: this.state.isArabic ? 'تم تحديث الوظيفة' : 'Job Updated'
        }
        : {
          created: this.state.isArabic ? 'تم إنشاء الحالة' : 'Case Created',
          deleted: this.state.isArabic ? 'تم حذف الحالة' : 'Case Deleted',
          comments: this.state.isArabic ? 'تم إضافة تعليق' : 'Comment Added',
          updated: this.state.isArabic ? 'تم تحديث الحالة' : 'Case Updated'
        };

      if (status.toLowerCase() === 'created') {
        merged.ChangedField = label.created;
      } else if (status.toLowerCase() === 'deleted') {
        merged.ChangedField = label.deleted;
      } else if (status.toLowerCase() === 'comments') {
        merged.ChangedField = label.comments;
      } else {
        merged.ChangedField = label.updated;
      }

      const escapeHtml = (s: string): string => {
        return String(s)
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
          .replace(/"/g, '&quot;')
          .replace(/'/g, '&#39;');
      };

      const formatIfIsoDateTime = (v: string): string => {
        const s = String(v ?? '').trim();
        if (!s) return '';
        if (/^\d{4}-\d{2}-\d{2}T/.test(s)) {
          const { full } = this.formatDateTimeUniversal(s);
          return full || s;
        }
        return s;
      };

      const parts = g.__items
        .map((x: any) => {
          const rawField = String(x?.ChangedField || '').trim();
          const normalizedField = rawField.replace(/\s+(changed|added|made)\s*$/i, '').trim();
          const f = escapeHtml(normalizedField);
          const rawValue = String(x?.ChangedValue ?? '').trim();
          const v = formatIfIsoDateTime(rawValue);
          const vv = this.isHtmlContent(v) ? v : escapeHtml(v);
          return `<div class="history-subchange">
            <span class="history-subchange-field">${f}:</span>
            <span class="history-subchange-value">${vv}</span>
          </div>`;
        })
        .join('');

      merged.ChangedValue = `<div class="history-subchanges">${parts}</div>`;

      const mergedAttachments: any[] = [];
      const seen = new Set<string>();
      g.__items.forEach((x: any) => {
        const atts = x?.Attachments;
        if (Array.isArray(atts)) {
          atts.forEach((a: any) => {
            const key = String(a?.url || a?.Url || a?.ServerRelativeUrl || a?.name || a?.FileName || '').trim();
            if (!key) return;
            if (seen.has(key)) return;
            seen.add(key);
            mergedAttachments.push(a);
          });
        }
      });
      merged.Attachments = mergedAttachments;
      merged.AttachmentsCount = mergedAttachments.length;

      return merged;
    });
  }

  private getWebPartInstanceKey(): string {
    const raw = (this.props?.context as any)?.instanceId;
    if (!raw) return "unknown";
    return String(raw).replace(/[^a-zA-Z0-9_-]/g, "");
  }

  constructor(props: IDhDynamicListingProps) {
    super(props);
    this.state = {
      tabs: [],
      selectedTabId: null,
      allItems: [],
      items: [],
      masterItems: [],
      loadingTabs: false,
      loadingItems: false,
      error: null,
      currentPage: 1,
      searchValue: "",
      isArabic: false,
      activeSlideIndex: 0,
      carouselViewportWidth: window.innerWidth,
      isFiltersOpen: false,
      carouselIsPaused: false,
      selectedDay: null,
      pickerValue: new Date().toISOString().split("T")[0],
      selectedLookupFilter: {},
      lookupOptions: [],
      dropdownFilterTemplates: '',
      showCalendar: false,
      calendarViewDate: new Date(),
      resolvedViewAllUrl: undefined,
      ignoreUrlFilter: false
    };

  }

  async componentDidMount() {
    this.detectLanguage();

    // ✅ Extract Case ID from URL
    const urlCaseID = this.getCaseIDFromUrl();
    if (urlCaseID !== null) {
      this.setState({ urlCaseID });
      if (this.shouldDebugLog()) {
      }
    }

    // ✅ Extract URL Filter ID (e.g., CategoryId for Job Openings)
    // Always check for CategoryId by default (no property pane config needed)
    const urlFilterInfo = this.getUrlFilterIdInfo();
    if (urlFilterInfo.status === 'invalid') {
      this.redirectToErrorPage(2);
      return;
    }
    if (urlFilterInfo.status === 'ok' && urlFilterInfo.id != null) {
      const urlFilterId = urlFilterInfo.id;
      const urlFilterField = this.getUrlFilterFieldName();
      this.setState(prev => ({
        urlFilterId,
        ignoreUrlFilter: false,
        selectedLookupFilter: {
          ...(prev.selectedLookupFilter || {}),
          [urlFilterField]: [String(urlFilterId)]
        }
      }));
      // const paramName = this.getUrlFilterParamName() || 'CategoryId';
      if (this.shouldDebugLog()) {
      }
    }

    const afterLoad = () => {
      if (this.props.customScript) {
        this.injectCustomScript(this.props.customScript);
      }
      // Render search in target div if specified
      this.renderSearchComponent();
      this.renderCustomDateFilter();
    };

    if (this.props.enableGallery === "true") {
      this.loadGallery().then(afterLoad);
    } else if (this.props.enableSingleList === "true") {
      this.loadItems().then(afterLoad);
    } else {
      this.loadTabs().then(afterLoad);
    }
    if (this.props.enableFilterLookup === "true" && this.props.lookupSourceLists) {
      await this.loadLookupOptions();
    }

    // Resolve View All URL from Site Settings if needed
    const resolvedUrl = await this.resolveViewAllUrl();
    if (resolvedUrl) {
      this.setState({ resolvedViewAllUrl: resolvedUrl });
    }

    // if (this.props.enableCarousel === "true") {
    //   this.initCustomCarousel();
    // }

    // Add click outside handler for calendar
    document.addEventListener('click', this.handleClickOutside);

    // Close calendar on scroll
    window.addEventListener('scroll', this.handleScrollClose, true);

    // Close calendar on resize
    window.addEventListener('resize', this.handleScrollClose);

    window.addEventListener('resize', this.handleCarouselResize);

    // Close calendar on keyboard (Escape key)
    document.addEventListener('keydown', this.handleEscapeKey);

    document.addEventListener('click', this.handleCarouselDocumentClick, true);

    this.tryStartCarouselAutoPlay();

    this.bindCareerNotificationClicks();
  }

  componentWillUnmount() {
    if (this.autoSlideInterval) clearInterval(this.autoSlideInterval);
    if (this.carouselTransitionTimeout) clearTimeout(this.carouselTransitionTimeout);
    if (this.searchTimeout) clearTimeout(this.searchTimeout);
    document.removeEventListener('click', this.handleClickOutside);
    window.removeEventListener('scroll', this.handleScrollClose, true);
    window.removeEventListener('resize', this.handleScrollClose);
    window.removeEventListener('resize', this.handleCarouselResize);
    document.removeEventListener('keydown', this.handleEscapeKey);
    document.removeEventListener('click', this.handleCarouselDocumentClick, true);
    this.unbindCareerNotificationClicks();
    this.unmountCustomDateFilter();
  }

  private parsePositiveInt(val: any, fallback: number): number {
    const n = typeof val === 'string' ? parseInt(val, 10) : Number(val);
    if (!Number.isFinite(n) || n <= 0) return fallback;
    return Math.floor(n);
  }

  private isCarouselEnabled(): boolean {
    return this.props.enableCarousel === 'true';
  }

  private getResponsiveCarouselItemsToShow(defaultItemsToShow: number): number {
    const raw = this.props.carouselResponsive;
    if (!raw || typeof raw !== 'string' || raw.trim().length === 0) return defaultItemsToShow;

    let parsed: any;
    try {
      parsed = JSON.parse(raw);
    } catch {
      return defaultItemsToShow;
    }

    if (!parsed || typeof parsed !== 'object') return defaultItemsToShow;

    const width = this.state.carouselViewportWidth ?? window.innerWidth;
    const breakpoints = Object.keys(parsed)
      .map((k) => parseInt(k, 10))
      .filter((n) => Number.isFinite(n) && n >= 0)
      .sort((a, b) => a - b);

    if (breakpoints.length === 0) return defaultItemsToShow;

    let chosen = defaultItemsToShow;
    for (const bp of breakpoints) {
      if (bp <= width) {
        const cfg = parsed[String(bp)];
        const next = this.parsePositiveInt(cfg?.items, defaultItemsToShow);
        chosen = next;
      }
    }

    return chosen;
  }

  private getCarouselConfig() {
    const baseItemsToShow = this.parsePositiveInt(this.props.carouselItemsToShow, 1);
    const itemsToShow = this.getResponsiveCarouselItemsToShow(baseItemsToShow);
    const itemsToScroll = this.parsePositiveInt(this.props.carouselItemsToScroll, 1);
    const interval = this.parsePositiveInt(this.props.carouselInterval, 3000);
    const transitionSpeed = this.parsePositiveInt(this.props.carouselTransitionSpeed, 500);

    return {
      autoPlay: this.props.carouselAutoPlay === 'true',
      itemsToShow,
      itemsToScroll,
      interval,
      transitionSpeed,
      showArrows: this.props.carouselShowArrows !== 'false',
      showDots: this.props.carouselShowDots === 'true',
      pauseOnHover: this.props.carouselPauseOnHover !== 'false'
    };
  }
  private syncCarouselElements = (): void => {
    if (!this.isCarouselEnabled()) return;

    const instanceKey = this.getWebPartInstanceKey();
    const root = document.querySelector(`[data-dl-carousel-instance="${instanceKey}"]`) as HTMLElement | null;
    if (!root) return;

    // 1. Handle Dots
    this.moveElement(root, '.dl-carousel-dots', this.props.carouselDotsTargetSelector);

    // 2. Handle Arrows
    // We target the outer template div (.gallery-arrows-buttons) 
    // and move the generated navigation container into it.
    // const targetSelector = this.props.carouselArrowsTargetSelector || '.gallery-arrows-buttons';
    // this.moveElement(root, '.dl-carousel-navigation', targetSelector);

    // // 3. Attach existing buttons to the navigation container
    // const navContainer = document.querySelector(`${targetSelector} .dl-carousel-navigation`) as HTMLElement;
    // const prevBtn = document.getElementById('gallery-prevbutton');
    // const nextBtn = document.getElementById('gallery-nextbutton');

    // if (navContainer && prevBtn && nextBtn) {
    //   // Move your template buttons into the synced container
    //   navContainer.appendChild(prevBtn);
    //   navContainer.appendChild(nextBtn);

    //   // Ensure they have the data attributes needed for your click handler
    //   prevBtn.setAttribute('data-dl-carousel-action', 'prev');
    //   nextBtn.setAttribute('data-dl-carousel-action', 'next');
    // }
  };
  private moveElement = (root: HTMLElement, sourceSelector: string, targetSelector?: string): void => {
    if (!targetSelector || targetSelector.trim().length === 0) return;

    const elementToMove = root.querySelector(sourceSelector) as HTMLElement | null;
    const targetContainer = root.querySelector(targetSelector) as HTMLElement | null;

    if (elementToMove && targetContainer && elementToMove.getAttribute('data-dl-moved') !== 'true') {
      targetContainer.appendChild(elementToMove);
      elementToMove.setAttribute('data-dl-moved', 'true');
    }
  };

  private getCarouselItemWidthPercent(totalItems: number): number {
    const { itemsToShow } = this.getCarouselConfig();
    if (totalItems <= 0) return 100;
    return 100 / Math.min(itemsToShow, totalItems);
  }

  private getCarouselTotalPositions(totalItems: number): number {
    const { itemsToShow } = this.getCarouselConfig();
    if (totalItems <= 0) return 0;
    if (totalItems <= itemsToShow) return 1;

    // Seamless loop: allow starting at any item
    return totalItems;
  }

  private syncCarouselTransform = (): void => {
    if (!this.isCarouselEnabled()) return;

    const instanceKey = this.getWebPartInstanceKey();
    const root = document.querySelector(`[data-dl-carousel-instance="${instanceKey}"]`) as HTMLElement | null;
    if (!root) return;

    const track = root.querySelector('.dl-carousel-track') as HTMLElement | null;
    if (!track) return;

    const cfg = this.getCarouselConfig();
    const totalPositions = this.getCarouselTotalPositions(this.carouselItemsCount);
    const translateIndex = Math.max(0, this.state.activeSlideIndex);
    const dotIndex = totalPositions > 0 ? ((translateIndex % totalPositions) + totalPositions) % totalPositions : 0;
    const itemWidth = this.getCarouselItemWidthPercent(this.carouselItemsCount);
    const docDir = (document.documentElement && document.documentElement.getAttribute('dir')) || '';
    const isRtl = this.state.isArabic || docDir.toLowerCase() === 'rtl';
    const direction = isRtl ? 1 : -1;
    const translateX = direction * (translateIndex * itemWidth);

    track.style.transition = `transform ${cfg.transitionSpeed}ms ease-in-out`;
    track.style.transform = `translateX(${translateX}%)`;

    const dotsRoot = root.querySelector('.dl-carousel-dots') as HTMLElement | null;
    if (dotsRoot) {
      const dotButtons = Array.from(dotsRoot.querySelectorAll('button[data-dl-carousel-index]')) as HTMLButtonElement[];
      dotButtons.forEach((btn) => {
        const idxStr = btn.getAttribute('data-dl-carousel-index');
        const idx = idxStr ? parseInt(idxStr, 10) : -1;
        const isActive = idx === dotIndex;
        btn.style.background = isActive ? '#002F70' : '#CCD6E0';
        btn.setAttribute('aria-current', isActive ? 'true' : 'false');
      });
    }

    // Seamless loop snap-back: if we animated into the clone region, jump back without transition.
    if (this.carouselItemsCount > 0 && totalPositions > 0 && translateIndex >= totalPositions) {
      if (this.carouselTransitionTimeout) {
        clearTimeout(this.carouselTransitionTimeout);
        this.carouselTransitionTimeout = null;
      }

      this.carouselTransitionTimeout = setTimeout(() => {
        const snapTo = translateIndex - totalPositions;
        track.style.transition = 'none';
        track.style.transform = `translateX(${direction * (snapTo * itemWidth)}%)`;
        // Force reflow then restore transition for subsequent moves
        void track.offsetHeight;
        track.style.transition = `transform ${cfg.transitionSpeed}ms ease-in-out`;
        this.setState({ activeSlideIndex: snapTo });
      }, cfg.transitionSpeed);
    }
  };

  private getCarouselTotalSlides(totalItems: number): number {
    // Backward compatible name - now returns total positions for dots/nav
    return this.getCarouselTotalPositions(totalItems);
  }

  private stopCarouselAutoPlay(): void {
    if (this.autoSlideInterval) {
      clearInterval(this.autoSlideInterval);
      this.autoSlideInterval = null;
    }
  }

  private tryStartCarouselAutoPlay(): void {
    this.stopCarouselAutoPlay();
    if (!this.isCarouselEnabled()) return;

    const { autoPlay, interval } = this.getCarouselConfig();
    if (!autoPlay) return;
    if (this.state.carouselIsPaused) return;

    this.autoSlideInterval = setInterval(() => {
      if (!this.state.carouselIsPaused) {
        this.goToNextSlide();
      }
    }, interval);
  }

  private goToSlide = (slideIndex: number, totalSlidesOverride?: number): void => {
    const totalSlides = totalSlidesOverride ?? this.getCarouselTotalSlides(this.carouselItemsCount);
    if (totalSlides <= 0) return;
    const maxIndex = Math.max(0, (totalSlides - 1) + Math.max(0, this.carouselClonesCount));
    const next = Math.max(0, Math.min(slideIndex, maxIndex));
    this.setState({ activeSlideIndex: next });
  };

  private goToNextSlide = (): void => {
    if (!this.isCarouselEnabled()) return;
    const { itemsToScroll } = this.getCarouselConfig();
    const totalSlides = this.getCarouselTotalSlides(this.carouselItemsCount);
    if (totalSlides <= 1) return;

    const next = this.state.activeSlideIndex + itemsToScroll;
    this.goToSlide(next, totalSlides);
  };

  private goToPrevSlide = (): void => {
    if (!this.isCarouselEnabled()) return;
    const { itemsToScroll } = this.getCarouselConfig();
    const totalSlides = this.getCarouselTotalSlides(this.carouselItemsCount);
    if (totalSlides <= 1) return;

    const prev = this.state.activeSlideIndex - itemsToScroll;
    if (prev < 0) {
      return;
    }
    this.goToSlide(prev, totalSlides);
  };

  private handleCarouselMouseEnter = (): void => {
    if (!this.isCarouselEnabled()) return;
    if (!this.getCarouselConfig().pauseOnHover) return;
    if (!this.state.carouselIsPaused) {
      this.setState({ carouselIsPaused: true });
    }
  };

  private handleCarouselMouseLeave = (): void => {
    if (!this.isCarouselEnabled()) return;
    if (!this.getCarouselConfig().pauseOnHover) return;
    if (this.state.carouselIsPaused) {
      this.setState({ carouselIsPaused: false });
    }
  };

  private handleCarouselDocumentClick = (event: MouseEvent): void => {
    if (!this.isCarouselEnabled()) return;
    const target = event.target as HTMLElement | null;
    if (!target) return;

    const instanceKey = this.getWebPartInstanceKey();
    const root = target.closest(`[data-dl-carousel-instance="${instanceKey}"]`) as HTMLElement | null;
    if (!root) return;

    const prevBtn = target.closest('[data-dl-carousel-action="prev"]');
    const nextBtn = target.closest('[data-dl-carousel-action="next"]');
    const dotBtn = target.closest('[data-dl-carousel-action="dot"]') as HTMLElement | null;

    if (prevBtn) {
      event.preventDefault();
      this.goToPrevSlide();
      return;
    }
    if (nextBtn) {
      event.preventDefault();
      this.goToNextSlide();
      return;
    }
    if (dotBtn) {
      const idxRaw = dotBtn.getAttribute('data-dl-carousel-index');
      const idx = this.parsePositiveInt(idxRaw, 0);
      event.preventDefault();
      this.goToSlide(idx);
    }
  };

  private handleClickOutside = (event: MouseEvent): void => {
    if (!this.state.showCalendar) return;

    const target = event.target as HTMLElement;

    // Check if click is on the trigger element (don't close, let toggle handle it)
    const dateFilterContainer = target.closest(`.${styles.eventsDateFilter}`);
    if (dateFilterContainer) {
      return;
    }

    // Check if click is inside the calendar wrapper (which has pointer-events: auto)
    if (this.calendarRef.current) {
      const calendarWrapper = this.calendarRef.current.querySelector('.dahc-calendar-wrapper');
      if (calendarWrapper && calendarWrapper.contains(target)) {
        return; // Click is inside calendar, don't close
      }

      // Also check if click is on any calendar interactive element
      const isCalendarElement = target.closest('.dahc-calendar-day, .dahc-calendar-nav-btn, .dahc-custom-calendar-card, .dahc-calendar-header, .dahc-calendar-grid');
      if (isCalendarElement) {
        return; // Click is on calendar element, don't close
      }
    }

    // Click is outside calendar - close it
    this.setState({ showCalendar: false });
  };

  private handleScrollClose = (event?: Event): void => {
    try {
      const target = (event as any)?.target as HTMLElement | null;
      if (
        target &&
        (target.closest('.spPropertyPaneContainer') ||
          target.closest('.ms-Panel') ||
          target.closest('[data-automation-id="propertyPane"]'))
      ) {
        return;
      }
    } catch {
      // ignore
    }

    if (this.state.showCalendar) {
      this.setState({ showCalendar: false });
    }
  };

  private handleEscapeKey = (e: KeyboardEvent): void => {
    if (e.key === 'Escape' && this.state.showCalendar) {
      this.setState({ showCalendar: false });
    }
  };

  private updateCalendarPosition = (): void => {
    if (!this.calendarRef.current) return;

    const trigger =
      (document.querySelector('.dl-DatePicker') as HTMLElement | null) ||
      (document.querySelector(`.${styles.eventsDateFilter}`) as HTMLElement | null);
    if (!trigger) return;

    const rect = trigger.getBoundingClientRect();
    const calendar = this.calendarRef.current;

    // Get actual calendar dimensions (force reflow if dimensions are 0)
    let calendarWidth = calendar.offsetWidth;
    let calendarHeight = calendar.offsetHeight;

    // If dimensions are 0, force a reflow and try again
    if (calendarWidth === 0 || calendarHeight === 0) {
      calendar.style.display = 'block';
      calendar.offsetHeight; // Force reflow
      calendarWidth = calendar.offsetWidth || 350;
      calendarHeight = calendar.offsetHeight || 400;
    } else {
      calendarWidth = calendarWidth || 350;
      calendarHeight = calendarHeight || 400;
    }
    const gap = 10; // Reduced gap for closer positioning
    const padding = 16;

    // For position:fixed, use window.innerHeight (viewport height)
    const viewportHeight = window.innerHeight;
    const viewportWidth = window.innerWidth;

    const maxTop = viewportHeight - calendarHeight - padding;
    const maxLeft = viewportWidth - calendarWidth - padding;
    const minLeft = padding;

    // Prefer: below -> above. If neither fits vertically, try right/left.
    const spaceBelow = viewportHeight - rect.bottom - padding;
    const spaceAbove = rect.top - padding;
    const spaceRight = viewportWidth - rect.right - padding;
    const spaceLeft = rect.left - padding;

    const centerAlignedTop = rect.top + rect.height / 2 - calendarHeight / 2;
    let top = rect.bottom + gap;
    let left = rect.left + rect.width / 2 - calendarWidth / 2;

    if (spaceBelow >= calendarHeight) {
      // Render under trigger
      top = rect.bottom + gap;
      left = rect.left + rect.width / 2 - calendarWidth / 2;
    } else if (spaceAbove >= calendarHeight) {
      // Render above trigger
      top = rect.top - calendarHeight - gap;
      left = rect.left + rect.width / 2 - calendarWidth / 2;
    } else if (spaceRight >= calendarWidth) {
      // Render to the right
      top = centerAlignedTop;
      left = rect.right + gap;
    } else if (spaceLeft >= calendarWidth) {
      // Render to the left
      top = centerAlignedTop;
      left = rect.left - calendarWidth - gap;
    } else {
      // Fallback: clamp inside viewport
      top = rect.bottom + gap;
      left = rect.left + rect.width / 2 - calendarWidth / 2;
    }

    // Clamp to viewport
    top = Math.max(padding, Math.min(top, maxTop));
    left = Math.max(minLeft, Math.min(left, maxLeft));

    // Apply position
    calendar.style.top = `${Math.round(top)}px`;
    calendar.style.left = `${Math.round(left)}px`;
  };

  private toArabicNumerals(value: any): string {
    const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
    return value.toString().replace(/[0-9]/g, (d: any) => arabicDigits[parseInt(d)]);
  }

  /**
   * Check if a field should be excluded from Arabic numeral translation.
   * Prevents translation for IDs, colors, SVGs, and HTML/SVG content.
   */
  private shouldExcludeFromArabicTranslation(
    fieldName: string,
    fieldValue?: any
  ): boolean {
    if (!fieldName) return false;

    let excludedFields: string[] = [];
    const propValue: string[] | string | undefined =
      this.props.excludeFromArabicNumeralTranslation as any;

    // ----------------------------------------
    // Normalize excluded fields from props
    // ----------------------------------------
    if (Array.isArray(propValue)) {
      excludedFields = propValue;
    } else if (typeof propValue === "string") {
      excludedFields = propValue
        .split(",")
        .map((f) => f.trim())
        .filter(Boolean);
    }

    const normalizedField = fieldName.trim().toLowerCase();

    // ----------------------------------------
    // 🔥 ALWAYS EXCLUDE BY FIELD NAME
    // ----------------------------------------

    // Hardcoded exclusions
    if (normalizedField === "colorfolder") return true;

    // Any field name containing "svg"
    if (normalizedField.includes("svg")) return true;

    // Props-driven exclusions
    if (
      excludedFields.some(
        (excluded) =>
          normalizedField === String(excluded).trim().toLowerCase()
      )
    ) {
      return true;
    }
    // ----------------------------------------
    // 🔥 EXCLUDE BY FIELD VALUE (SVG / HTML)
    // ----------------------------------------
    if (typeof fieldValue === "string") {
      const value = fieldValue.toLowerCase();

      if (this.shouldDebugLog()) {
      }
      if (
        value.includes("<svg") ||
        value.includes("</svg") ||
        value.includes("<path") ||
        value.includes("<circle") ||
        value.includes("<rect") ||
        value.includes("<line") ||
        value.includes("<polygon") ||
        value.includes("<polyline")
      ) {
        return true;
      }
    }

    return false;
  }

  public componentDidUpdate(prevProps: IDhDynamicListingProps, prevState: IDynamicListingState) {
    if (this.props.enableGallery === "true") {
      if (prevProps.lists !== this.props.lists) {
        this.loadGallery();
      }
    }

    // When language flips (detectLanguage -> setState is async), refresh lookup filter options so their titles
    // are fetched in the correct language (ArabicTitle vs Title).
    if (
      this.props.enableFilterLookup === "true" &&
      this.state.isArabic !== prevState.isArabic
    ) {
      this.loadLookupOptions()
        .then(() => {
          try {
            this.renderLookupFilters();
          } catch {
            // ignore
          }
        })
        .catch(() => {
          // ignore
        });
    }

    else if (this.props.enableSingleList === "true") {
      // ...
      if (prevProps.lists !== this.props.lists) {
        this.loadItems();
      }
    } else if (this.props.tabsList && this.props.tabsField) {
      if (
        prevProps.tabsList !== this.props.tabsList ||
        prevProps.tabsField !== this.props.tabsField
      ) {
        this.loadTabs();
      }
    }
    if (this.props.customScript && prevProps.customScript !== this.props.customScript) {
      this.injectCustomScript(this.props.customScript);
    }

    // ✅ بعد أي تحديث في البيانات أو تغيير صفحة
    if (
      this.state.items !== prevState.items ||
      this.state.currentPage !== prevState.currentPage
    ) {
      this.injectCustomScript(this.props.customScript || "");
      this.renderSearchComponent();
    }

    // Re-bind after any render since HTML is injected via dangerouslySetInnerHTML
    this.bindCareerNotificationClicks();

    // Re-render search if searchValue changes or props change
    if (
      this.state.searchValue !== prevState.searchValue ||
      this.props.searchTargetDiv !== prevProps.searchTargetDiv
    ) {
      this.renderSearchComponent();
    }

    if (
      this.props.EnableDateFilter !== prevProps.EnableDateFilter ||
      this.props.dateFilterTargetDiv !== prevProps.dateFilterTargetDiv ||
      this.state.selectedDay !== prevState.selectedDay ||
      this.state.showCalendar !== prevState.showCalendar ||
      this.state.isArabic !== prevState.isArabic
    ) {
      this.renderCustomDateFilter();
    }

    // Recalculate calendar position when it opens with accurate dimensions
    if (this.state.showCalendar && !prevState.showCalendar) {
      // ✅ Position calendar with multiple passes to ensure accuracy before showing
      requestAnimationFrame(() => {
        // First positioning pass
        this.updateCalendarPosition();
        // Second positioning pass after layout settles - then make visible
        requestAnimationFrame(() => {
          this.updateCalendarPosition();
          // Final positioning pass and make visible
          requestAnimationFrame(() => {
            this.updateCalendarPosition();
            if (this.calendarRef.current) {
              this.calendarRef.current.style.opacity = '1';
            }
          });
        });
      });
    }

    // Resolve View All URL when relevant props change
    if (
      prevProps.viewAllUrl !== this.props.viewAllUrl ||
      prevProps.viewAllUrlSiteSettingsKey !== this.props.viewAllUrlSiteSettingsKey
    ) {
      void this.resolveViewAllUrl().then(resolvedUrl => {
        this.setState({ resolvedViewAllUrl: resolvedUrl });
      });
    }

    // Carousel: enable/disable or configuration change (opt-in)
    if (prevProps.enableCarousel !== this.props.enableCarousel) {
      this.stopCarouselAutoPlay();
      this.setState({ activeSlideIndex: 0 });
      this.tryStartCarouselAutoPlay();
    } else if (this.isCarouselEnabled()) {
      const configChanged =
        prevProps.carouselAutoPlay !== this.props.carouselAutoPlay ||
        prevProps.carouselInterval !== this.props.carouselInterval ||
        prevProps.carouselItemsToShow !== this.props.carouselItemsToShow ||
        prevProps.carouselResponsive !== this.props.carouselResponsive ||
        prevProps.carouselItemsToScroll !== this.props.carouselItemsToScroll ||
        prevProps.carouselShowArrows !== this.props.carouselShowArrows ||
        prevProps.carouselShowDots !== this.props.carouselShowDots ||
        prevProps.carouselPauseOnHover !== this.props.carouselPauseOnHover ||
        prevProps.carouselTransitionSpeed !== this.props.carouselTransitionSpeed;

      if (configChanged) {
        this.stopCarouselAutoPlay();
        this.setState({ activeSlideIndex: 0 });
        this.tryStartCarouselAutoPlay();
      }

      if (prevState.activeSlideIndex !== this.state.activeSlideIndex) {
        // Apply transform after the DOM has been updated
        requestAnimationFrame(() => this.syncCarouselTransform());
      }

      if (prevState.carouselIsPaused !== this.state.carouselIsPaused) {
        this.tryStartCarouselAutoPlay();
      }

      if (prevState.carouselViewportWidth !== this.state.carouselViewportWidth) {
        // Viewport breakpoint changed - resync and ensure index is within range
        requestAnimationFrame(() => this.syncCarouselTransform());
      }
    }
  }
  private injectCustomScript(scriptContent: string) {
    if (!scriptContent) return;
    const { lists, itemsList, enableSingleList } = this.props;
    const targetList = enableSingleList === "true" ? lists : itemsList;
    const instanceKey = this.getWebPartInstanceKey();
    const scriptId = "custom-script-" + targetList + "-" + instanceKey;
    // شيل أي نسخة قديمة من السكربت
    try {
      const existingAll = document.querySelectorAll(`#${CSS.escape(scriptId)}`);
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

        // CSP (nonce-based) support: reuse SharePoint page nonce so inline scripts are allowed.
        try {
          const getNonce = (): string => {
            // 1) Prefer Webpack nonce if present
            try {
              const wn = (window as any).__webpack_nonce__;
              if (typeof wn === 'string' && wn.trim()) return wn.trim();
            } catch {
              // ignore
            }

            // 2) Try any script[nonce] attribute/property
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

            // 3) Try CSP meta tag (if present) and extract nonce-xxxx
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

        script.text = raw;
        document.body.appendChild(script);
      } catch (e) {
        try {
          // eslint-disable-next-line no-console
          console.error('[DynamicListing] Failed to inject custom script', e);
        } catch {
          // ignore
        }
      }
    }, 0);
  }


  private handleSvgClick = () => {
    this.setState(prev => ({ showCalendar: !prev.showCalendar }));
  };

  private handleCalendarChange = (value: CalendarValue | Date) => {
    let safeDate: Date;

    if (value instanceof Date) {
      safeDate = value;
    } else if (Array.isArray(value)) {
      const firstValue = value.find((entry) => entry instanceof Date) as Date | undefined;
      safeDate = firstValue || new Date();
    } else if (value === null) {
      safeDate = new Date();
    } else {
      safeDate = new Date();
    }

    const pickerValue = safeDate.toISOString().split("T")[0];
    this.setState({
      selectedDay: safeDate,
      pickerValue,
      calendarViewDate: safeDate,
      currentPage: 1
    });
  };

  private handleCalendarDayClick = (value: Date) => {
    this.handleCalendarChange(value);
    this.setState({
      showCalendar: false,
      calendarViewDate: value
    });
  };

  // private handleCalendarMonthYearClick = (value: Date) => {
  //   this.handleCalendarChange(value);
  // };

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

  private renderCustomCalendar = () => {
    const { selectedDay, calendarViewDate, isArabic } = this.state;
    const viewDate = calendarViewDate || new Date();
    const selectedDate = selectedDay || new Date();

    // Get first day of month and number of days
    const year = viewDate.getFullYear();
    const month = viewDate.getMonth();
    const firstDay = new Date(year, month, 1);
    const lastDay = new Date(year, month + 1, 0);
    const daysInMonth = lastDay.getDate();
    const startingDayOfWeek = firstDay.getDay(); // 0 = Sunday, 1 = Monday, etc.

    // Adjust for Monday as first day (0 = Monday, 6 = Sunday)
    const adjustedStartingDay = startingDayOfWeek === 0 ? 6 : startingDayOfWeek - 1;

    // Get previous month's trailing days
    const prevMonth = new Date(year, month - 1, 0);
    const daysInPrevMonth = prevMonth.getDate();
    const trailingDays: number[] = [];
    for (let i = adjustedStartingDay - 1; i >= 0; i--) {
      trailingDays.push(daysInPrevMonth - i);
    }

    // Current month days
    const currentMonthDays: number[] = [];
    for (let i = 1; i <= daysInMonth; i++) {
      currentMonthDays.push(i);
    }

    // Next month's leading days
    const remainingCells = 42 - (trailingDays.length + currentMonthDays.length); // 6 rows * 7 days
    const leadingDays: number[] = [];
    for (let i = 1; i <= remainingCells; i++) {
      leadingDays.push(i);
    }

    // Day names
    const dayNames = isArabic
      ? ['الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت', 'الأحد']
      : ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sat', 'Su'];

    // Month names
    const monthNames = isArabic
      ? ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر']
      : ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

    const monthName = monthNames[month];
    const displayYear = isArabic ? this.toArabicNumerals(year) : year;

    // Check if a date is selected
    const isSelected = (day: number, isPrevMonth: boolean, isNextMonth: boolean): boolean => {
      if (isPrevMonth || isNextMonth) return false;
      const checkDate = new Date(year, month, day);
      return checkDate.toDateString() === selectedDate.toDateString();
    };

    // Check if a date is today
    const isToday = (day: number, isPrevMonth: boolean, isNextMonth: boolean): boolean => {
      if (isPrevMonth || isNextMonth) return false;
      const checkDate = new Date(year, month, day);
      const today = new Date();
      return checkDate.toDateString() === today.toDateString();
    };

    // Check if date has event (you can customize this logic)
    // const hasEvent = (day: number, isPrevMonth: boolean, isNextMonth: boolean): boolean => {
    //   // Event logic can be customized based on your data
    //   return false;
    // };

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
          <div className="dahc-calendar-month-year">
            {monthName} {displayYear}
          </div>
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
            <div key={index} className="dahc-calendar-weekday">
              {day}
            </div>
          ))}
        </div>

        <div className="dahc-calendar-grid">
          {/* Previous month days */}
          {trailingDays.map((day, index) => {
            const date = new Date(year, month - 1, day);
            return (
              <div
                key={`prev-${day}`}
                className="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-prev"
                onClick={() => this.handleCalendarChange(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
              </div>
            );
          })}

          {/* Current month days */}
          {currentMonthDays.map((day) => {
            const date = new Date(year, month, day);
            const selected = isSelected(day, false, false);
            const today = isToday(day, false, false);

            return (
              <div
                key={`current-${day}`}
                className={`dahc-calendar-day ${selected ? 'dahc-calendar-day-selected' : ''} ${today ? 'dahc-calendar-day-today' : ''}`}
                onClick={() => this.handleCalendarDayClick(date)}
              >
                <span className="dahc-calendar-day-number">
                  {isArabic ? this.toArabicNumerals(day) : day}
                </span>
                {today && <span className="dahc-calendar-day-today-dot"></span>}
              </div>
            );
          })}

          {/* Next month days */}
          {leadingDays.map((day, index) => {
            const date = new Date(year, month + 1, day);
            return (
              <div
                key={`next-${day}`}
                className="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-next"
                onClick={() => this.handleCalendarChange(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
              </div>
            );
          })}
        </div>
      </div>
    );
  };
  private formatSelectedDate = (date: Date | null) => {
    const targetDate = date || new Date(); // لو مافي تاريخ، استعمل اليوم

    if (this.state.isArabic) {
      const day = targetDate.getDate().toLocaleString("ar-EG", { useGrouping: false }); // يوم بالأرقام العربية
      const monthsAR = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];
      const monthName = monthsAR[targetDate.getMonth()];
      const year = targetDate.getFullYear().toLocaleString("ar-EG", { useGrouping: false }); // سنة بالأرقام العربية

      return `${day} ${monthName} ${year}`;
    } else {
      // صياغة التاريخ بالإنجليزي (حسب الفورمات)
      return format(targetDate, "dd MMM yyyy");
    }
  };



  private detectLanguage() {
    const pageUrl =
      this.props.context.pageContext.site.absoluteUrl +
      this.props.context.pageContext.site.serverRequestPath;


    const isArabic =
      pageUrl.toLowerCase().includes("/arabic") ||
      pageUrl.toLowerCase().includes("/ar/");


    if (this.state.isArabic !== isArabic) {
      this.setState({ isArabic });
    }
  }

  private redirectToErrorPage(errorId: number): void {
    try {
      const currentPath = window.location.pathname || '';
      if (currentPath.toLowerCase().includes('/sitepages/error.aspx')) {
        return;
      }

      const u = new URL(window.location.href);
      const segs = u.pathname.split('/').filter(Boolean);
      const langIdx = segs.findIndex((s) => {
        const ls = String(s).toLowerCase();
        return (
          ls === 'english' ||
          ls === 'en' ||
          ls === 'en-us' ||
          ls === 'arabic' ||
          ls === 'ar' ||
          ls === 'ar-sa'
        );
      });

      let langRoot = '';
      if (langIdx >= 0) {
        segs[langIdx] = this.state.isArabic ? 'Arabic' : 'English';
        langRoot = `${u.origin}/${segs.slice(0, langIdx + 1).join('/')}`;
      } else {
        try {
          const webAbs = (this.props.context as any)?.pageContext?.web?.absoluteUrl;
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

      const target = `${langRoot}/SitePages/Error.aspx?ErrorID=${encodeURIComponent(
        String(errorId)
      )}`;
      window.location.replace(target);
    } catch {
      return;
    }
  }

  private getCaseIdInfoFromUrl(): { status: 'ok' | 'missing' | 'invalid'; id?: number } {
    try {
      const getParamCaseInsensitive = (params: URLSearchParams, name: string): string | null => {
        const direct = params.get(name);
        if (direct != null) return direct;
        const lowerName = name.toLowerCase();
        let found: string | null = null;
        params.forEach((v, k) => {
          if (found != null) return;
          if (String(k).toLowerCase() === lowerName) {
            found = v;
          }
        });
        if (found != null) return found;
        return null;
      };

      const allParamNames = ['CustomID', 'CustomId', 'CaseID', 'CaseId'];
      const tryResolve = (p: URLSearchParams): string | null => {
        for (const key of allParamNames) {
          const raw = getParamCaseInsensitive(p, key);
          if (raw != null && String(raw).trim() !== '') return raw;
        }
        return null;
      };

      const searchParams = new URLSearchParams(window.location.search);
      const rawFromSearch = tryResolve(searchParams);
      if (rawFromSearch != null) {
        const n = Number(rawFromSearch);
        if (Number.isFinite(n) && n > 0) return { status: 'ok', id: n };
        return { status: 'invalid' };
      }

      const hash = window.location.hash.replace(/^#/, '');
      if (hash) {
        const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
        const rawFromHash = tryResolve(hashParams);
        if (rawFromHash != null) {
          const n = Number(rawFromHash);
          if (Number.isFinite(n) && n > 0) return { status: 'ok', id: n };
          return { status: 'invalid' };
        }
      }
    } catch {
      return { status: 'missing' };
    }

    return { status: 'missing' };
  }

  /**
   * Extract Case ID from URL parameters (supports CustomID or CaseID)
   */
  private getCaseIDFromUrl(): number | null {
    const info = this.getCaseIdInfoFromUrl();
    if (info.status === 'ok') return info.id || null;
    return null;
  }

  private getJobIDFromUrl(): number | null {
    try {
      const getId = (params: URLSearchParams): string | null => {
        return (
          params.get('JobID') ||
          params.get('JobId') ||
          params.get('VacancyID') ||
          params.get('VacancyId') ||
          params.get('CustomID') ||
          params.get('CustomId')
        );
      };

      const urlParams = new URLSearchParams(window.location.search);
      let raw = getId(urlParams);

      if (!raw) {
        const hash = window.location.hash.replace(/^#/, '');
        if (hash) {
          const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
          raw = getId(hashParams);
        }
      }

      const id = parseInt(String(raw || ''), 10);
      return !isNaN(id) && id > 0 ? id : null;
    } catch {
      return null;
    }
  }

  private getUrlFilterParamName(): string | null {
    try {
      const parseCandidate = (params: URLSearchParams): string | null => {
        // 1) Backward compatible default: prefer CategoryId if present
        const cat = params.get('CategoryId');
        if (cat && !isNaN(parseInt(cat, 10)) && parseInt(cat, 10) > 0) {
          return 'CategoryId';
        }

        // 2) Otherwise pick the first *Id param that looks numeric
        let detected: string | null = null;
        params.forEach((value, key) => {
          if (detected) return;
          if (!/Id$/i.test(key)) return;
          const n = parseInt(String(value), 10);
          if (!isNaN(n) && n > 0) {
            detected = key;
          }
        });
        if (detected) return detected;

        return null;
      };

      const searchParams = new URLSearchParams(window.location.search);
      const fromSearch = parseCandidate(searchParams);
      if (fromSearch) return fromSearch;

      const hash = window.location.hash.replace(/^#/, '');
      if (hash) {
        const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
        const fromHash = parseCandidate(hashParams);
        if (fromHash) return fromHash;
      }
    } catch (e) {
      console.warn('[DL] Error detecting URL filter param name:', e);
    }

    return null;
  }

  private getUrlFilterFieldName(): string {
    // Otherwise infer from param name: NationalityId -> Nationality
    // If urlFilterParam isn't configured, we infer from actual URL
    const paramName = (this.getUrlFilterParamName() || 'CategoryId').trim();
    if (/Id$/i.test(paramName)) {
      return paramName.replace(/Id$/i, '');
    }

    // Safe fallback
    return 'Category';
  }

  /**
   * Extract filter ID from URL parameters (generic method for any parameter name)
   * Supports: ?CategoryId=5, ?DepartmentId=3, etc.
   * Default: CategoryId (no property pane config needed)
   */
  private getUrlFilterIdInfo(): { status: 'ok' | 'missing' | 'invalid'; id?: number } {
    const paramName = this.getUrlFilterParamName() || 'CategoryId';

    const parse = (raw: string | null): { status: 'ok' | 'missing' | 'invalid'; id?: number } => {
      if (raw == null) return { status: 'missing' };
      const trimmed = String(raw).trim();
      if (trimmed === '') return { status: 'missing' };
      const n = Number(trimmed);
      if (Number.isFinite(n) && n > 0) return { status: 'ok', id: n };
      return { status: 'invalid' };
    };

    try {
      const urlParams = new URLSearchParams(window.location.search);
      const resFromSearch = parse(urlParams.get(paramName));
      if (resFromSearch.status !== 'missing') {
        if (resFromSearch.status === 'ok') {
          if (this.shouldDebugLog()) {
          }
        }
        return resFromSearch;
      }

      // Also check hash: #?CategoryId=5 or #CategoryId=5
      const hash = window.location.hash.replace(/^#/, '');
      if (hash) {
        const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
        const resFromHash = parse(hashParams.get(paramName));
        if (resFromHash.status !== 'missing') {
          if (resFromHash.status === 'ok') {
            if (this.shouldDebugLog()) {
            }
          }
          return resFromHash;
        }
      }
    } catch (e) {
      console.warn('[DL] Error parsing URL filter parameter:', e);
    }

    return { status: 'missing' };
  }

  private getUrlFilterId(): number | null {
    const info = this.getUrlFilterIdInfo();
    if (info.status === 'ok') return info.id || null;
    return null;
  }

  private async loadTabs() {
    const { tabsList, tabsField, siteRoot, context } = this.props;
    if (!tabsList || !tabsField) return;


    this.setState({
      loadingTabs: true,
      error: null,
      tabs: [],
      selectedTabId: null,
    });


    const targetSP: SPFI = getSP(context, siteRoot);


    try {
      // Try to fetch with Order0 and Show fields
      let items: any[] = [];
      let hasOrder0Field = false;
      let hasShowField = false;

      try {
        items = await targetSP.web.lists
          .getByTitle(tabsList)
          .items.select("Id", tabsField, "Order0", "Show")();

        // Check if Order0 and Show fields exist in the response
        if (items.length > 0) {
          hasOrder0Field = ('Order0' in items[0]) || ('Order' in items[0]);
          hasShowField = ('Show' in items[0]);
        }
      } catch (fieldError: any) {
        // If fields don't exist, fetch without them (fallback to original behavior)
        if (fieldError.status === 400 || fieldError.code === 400) {
          console.warn('Order0/Show fields not found, using fallback without these fields');
          items = await targetSP.web.lists
            .getByTitle(tabsList)
            .items.select("Id", tabsField)();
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

        return {
          Id: item.Id,
          TitleText: item[tabsField],
          Order0: hasOrder0Field ? (item.Order0 || item.Order || 999999) : undefined,
          Show: showFlag,
          ...item,
        } as ITabItem;
      });

      // Filter by Show flag only if Show field exists
      let realTabs: ITabItem[] = hasShowField
        ? mapped.filter((tab: ITabItem) => tab.Show === true)
        : mapped;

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

      const syntheticAll: ITabItem = {
        Id: ALL_TAB_ID,
        TitleText: this.state.isArabic ? "الكل" : "All",
      };

      const tabs: ITabItem[] = [syntheticAll, ...realTabs];


      this.setState(
        {
          tabs,
          loadingTabs: false,
          selectedTabId: tabs.length > 0 ? ALL_TAB_ID : null,
        },
        () => {
          if (this.state.selectedTabId) this.loadItems(this.state.selectedTabId);
        }
      );
    } catch (err: any) {

      try {
        const errorCode = err.status || err.code || "999";
        const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

        console.error(`[${errorCode}] ${errorInfo.en}`, err);
        // Log to SharePoint list WebPartLogs
        await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
          Title: `Error ${errorCode}`,
          LogType: "Error",
          WebPartName: "DahcNetwaysDynamicListing",
          Message: errorInfo.en,
          ArabicMessage: errorInfo.ar,
          StackTrace: err.stack || "No stack trace",
          PageUrl: {
            Url: window.location.href,
            Description: document.title
          },
          Timestamp: new Date(),
          Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
          SubmittedBy: "Unknown User",
          UserEmail: "N/A"
        });
      } catch (logErr) {
        console.warn("Failed to log error to WebPartLogs:", logErr);
      }
      console.error("Error loading tabs:", err);
      this.setState({ loadingTabs: false, error: err.message || String(err) });
    }
  }
  // Helper function to format file size
  private formatFileSize(bytes: number): string {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
  }

  // Normalize attachments from document library lookup fields (like GenericItemsDetails)
  private async normalizeAttachmentsFromLookup(
    targetSP: SPFI,
    rawItems: any[],
    attachmentsLookupField: string | null,
    documentLibraryName: string | null
  ): Promise<any[]> {
    if (!attachmentsLookupField || !documentLibraryName) {
      return rawItems;
    }

    if (this.shouldDebugLog()) {
      
    }

    try {
      const web = await (targetSP as any).web.select('Url')();
      const webUrl = web.Url;
      const webUrlObj = new URL(webUrl);
      const baseUrl = webUrlObj.origin;

      // Try multiple possible field name variations
      const possibleFieldNames = [
        attachmentsLookupField,
        `${attachmentsLookupField}Id`,
        attachmentsLookupField.replace(/\s/g, ''),
        attachmentsLookupField.replace(/\s/g, '_')
      ];

      // Process all items
      for (const item of rawItems) {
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

          // Collect attachment IDs
          const attachmentIds: number[] = [];
          attachments.forEach((att: any) => {
            if (att && att.Id) {
              attachmentIds.push(att.Id);
            }
          });

          // Fetch file details from document library in batches
          const attachmentFileMap = new Map<number, { Name: string; ServerRelativeUrl: string; Length: number }>();
          if (attachmentIds.length > 0) {
            const uniqueIds = Array.from(new Set(attachmentIds));
            const batchSize = 50;

            for (let i = 0; i < uniqueIds.length; i += batchSize) {
              const batch = uniqueIds.slice(i, i + batchSize);
              const filterConditions = batch.map(id => `Id eq ${id}`).join(' or ');

              try {
                const attachmentItems = await (targetSP as any).web.lists
                  .getByTitle(documentLibraryName)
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
                console.warn('[DL] Error fetching batch of attachments:', batchError);
              }
            }
          }

          // Map attachments with file details
          item.Attachments = attachments
            .filter((att: any) => att.Id)
            .map((att: any) => {
              const fileInfo = attachmentFileMap.get(att.Id);
              return {
                id: att.Id,
                name: fileInfo?.Name || att.Title || 'Unknown',
                url: fileInfo?.ServerRelativeUrl ? `${baseUrl}${fileInfo.ServerRelativeUrl}` : '',
                size: fileInfo?.Length || 0,
                sizeFormatted: this.formatFileSize(fileInfo?.Length || 0)
              };
            });

          item.AttachmentsCount = item.Attachments.length;

          if (item.AttachmentsCount > 0) {
            if (this.shouldDebugLog()) {
              
            }
          }
        } else {
          item.Attachments = [];
          item.AttachmentsCount = 0;
        }
      }
    } catch (normalizeError: any) {
      console.error('[DL] Error normalizing attachments:', normalizeError);
      // Don't fail the entire fetch - just set empty attachments for all items
      rawItems.forEach(item => {
        item.Attachments = [];
        item.AttachmentsCount = 0;
      });
    }

    return rawItems;
  }

  // private normalizeItemFields(item: any): any {
  //   const normalized: any = {};

  //   Object.keys(item).forEach(key => {
  //     let cleanKey = key;

  //     // 1️⃣ Remove trailing dot from fields like "Date."
  //     if (cleanKey.endsWith(".")) {
  //       cleanKey = cleanKey.slice(0, -1);
  //     }

  //     // 2️⃣ Normalize lookup fields
  //     if (Array.isArray(item[key])) {
  //       // Multi-lookup → convert to readable text
  //       normalized[cleanKey] = item[key].map((v: any) =>
  //         v.lookupValue || v.Title || v.Name || v.Label || ""
  //       ).join(", ");
  //     }
  //     else if (item[key] && typeof item[key] === "object") {
  //       // Check for hyperlink field (has Url property)
  //       if (item[key].Url) {
  //         normalized[cleanKey] = item[key].Url;
  //       }
  //       // Single lookup object
  //       else {
  //         normalized[cleanKey] =
  //           item[key].lookupValue ||
  //           item[key].Title ||
  //           item[key].Name ||
  //           item[key].Label ||
  //           "";
  //       }
  //     }
  //     else {
  //       // 3️⃣ Normal text / number / boolean / date
  //       normalized[cleanKey] = item[key];
  //     }

  //     // 4️⃣ Detect ISO dates (SharePoint date format)
  //     if (typeof normalized[cleanKey] === "string" && /\d{4}-\d{2}-\d{2}T/.test(normalized[cleanKey])) {
  //       try {
  //         const dateObj = new Date(normalized[cleanKey]);
  //         // Check if date is valid before calling toISOString()
  //         if (!isNaN(dateObj.getTime())) {
  //           normalized[cleanKey] = dateObj.toISOString();
  //         }
  //         // If invalid, keep the original value
  //       } catch (e) {
  //         // If conversion fails, keep the original value
  //         console.warn(`[normalizeItemFields] Invalid date value for field ${cleanKey}:`, normalized[cleanKey]);
  //       }
  //     }
  //   });
  //   // ✅ Auto-detect any field that contains fileName JSON (Photos, ImageJson, AttachPrimary, etc.)
  //   Object.keys(normalized).forEach(field => {
  //     const value = normalized[field];
  //     const baseUrl = `${this.props.context.pageContext.site.absoluteUrl}${this.props.siteRoot}`;
  //     // نحاول نقرأ JSON فقط إذا value نص يحتوي { و }
  //     if (typeof value === "string" && value.includes("{") && value.includes("fileName")) {
  //       try {
  //         const obj = JSON.parse(value); // { fileName, originalImageName }
  //         if (obj && obj.fileName) {
  //           const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;
  //           let result = listName;
  //           if (listName?.includes(' ')) {
  //             result = listName!.replace(/\s+/g, '');
  //           }
  //           // 🔹 Ensure Arabic page still uses English numerals in URLs
  //           const normalizeToEnglishDigits = (str: string) =>
  //             str.replace(/[٠-٩]/g, d => "0123456789"["٠١٢٣٤٥٦٧٨٩".indexOf(d)]);

  //           const fixedId = normalizeToEnglishDigits(item.Id.toString());
  //           const fixedFileName = normalizeToEnglishDigits(obj.fileName);

  //           normalized[field] = `${baseUrl}/Lists/${result}/Attachments/${fixedId}/${fixedFileName}`;
  //         }


  //       } catch (e) {
  //         // إذا ما قدرنا نفك JSON نتركو مثل ما هو
  //       }
  //     }
  //   });
  //   // Priority 1: Check for Photos field (Thumbnail type - string URL or object with Url)
  //   if (item.Photos) {
  //     if (typeof item.Photos === "string" && item.Photos.trim() !== "") {
  //       normalized["Photos"] = item.Photos;
  //     } else if (typeof item.Photos === "object" && item.Photos.Url) {
  //       normalized["Photos"] = item.Photos.Url;
  //     }
  //   }

  //   // Priority 2: If Photos not set, scan for any other hyperlink fields (dynamic)
  //   if (!normalized["Photos"]) {
  //     for (const key in item) {
  //       if (key !== "Photos" && item[key] && typeof item[key] === "object" && item[key].Url) {
  //         // Hyperlink column type (e.g., Images, imageUrl, etc.)
  //         normalized["Photos"] = item[key].Url;
  //         break;
  //       }
  //     }
  //   }

  //   // If no priority fields found, fallback to attachments
  //   if (!normalized["Photos"]) {
  //     try {
  //       const baseUrl = `${this.props.context.pageContext.site.absoluteUrl}${this.props.siteRoot}`;
  //       const listName = this.props.enableSingleList === "true"
  //         ? this.props.lists
  //         : this.props.itemsList;

  //       const id = item.ID || item.Id;

  //       // Attachments array exists and has files
  //       if (Array.isArray(item.Attachments) && item.Attachments.length > 0) {

  //         // pick first image attachment
  //         const imageAttachment = item.Attachments.find((a: any) =>
  //           /\.(png|jpg|jpeg|gif|webp)$/i.test(a.FileName)
  //         );

  //         if (imageAttachment) {
  //           normalized["Photos"] =
  //             `${baseUrl}/Lists/${listName}/Attachments/${id}/${imageAttachment.FileName}`;
  //         }
  //       }
  //     } catch (e) {
  //       console.warn("Failed to resolve Photos from attachments", e);
  //     }
  //   }

  //   return normalized;
  // }
  private normalizeItemFields(item: any): any {
    const normalized: any = {};

    // ✅ FIX: Define and use isViewMode to resolve the ts(6133) error
    const isViewMode = !!(this.props.viewName && this.props.viewName !== "");

    // --- STEP 1: Initial Normalization & Key Cleaning ---
    Object.keys(item).forEach(key => {
      let cleanKey = key;

      // 1️⃣ CASE 1: Handle View Mode
      // Only strip trailing dots if we are actually in View Mode 
      // (SharePoint view-based API calls often append a dot to internal names)
      if (isViewMode && cleanKey.endsWith(".")) {
        cleanKey = cleanKey.slice(0, -1);
      }

      // 2️⃣ Normalize lookup fields
      if (Array.isArray(item[key])) {
        normalized[cleanKey] = item[key].map((v: any) =>
          v.lookupValue || v.Title || v.Name || v.Label || ""
        ).join(", ");
      }
      else if (item[key] && typeof item[key] === "object") {
        // Check for hyperlink/picture field (has Url property)
        if (item[key].Url) {
          normalized[cleanKey] = item[key].Url;
        }
        // Single lookup object
        else {
          const obj = item[key];
          normalized[cleanKey] =
            obj.lookupValue ||
            obj.Title ||
            obj.Name ||
            obj.Label ||
            "";

          // Also expose nested properties so templates can use dot tokens like {{JobTitle.ArabicTitle}}.
          // This keeps backward compatibility with {{JobTitle}}.
          try {
            Object.keys(obj).forEach((k) => {
              if (!k) return;
              const v = obj[k];
              const t = typeof v;
              if (v === null || v === undefined) return;
              if (t === 'string' || t === 'number' || t === 'boolean') {
                normalized[`${cleanKey}.${k}`] = v;
              }
            });
          } catch {
            // ignore
          }
        }
      }
      else {
        // 3️⃣ Normal text / number / boolean / date
        normalized[cleanKey] = item[key];
      }

      // 4️⃣ Detect and format ISO dates
      if (typeof normalized[cleanKey] === "string" && /\d{4}-\d{2}-\d{2}T/.test(normalized[cleanKey])) {
        try {
          const dateObj = new Date(normalized[cleanKey]);
          if (!isNaN(dateObj.getTime())) {
            normalized[cleanKey] = dateObj.toISOString();
          }
        } catch (e) {
          console.warn(`[normalizeItemFields] Invalid date:`, normalized[cleanKey]);
        }
      }
    });

    // --- STEP 2: JSON Image Detection (Modern Image Columns) ---
    // ✅ This handles both View Mode and No View if the column is a modern "Image" type
    Object.keys(normalized).forEach(field => {
      const value = normalized[field];
      const baseUrl = `${this.props.context.pageContext.site.absoluteUrl}${this.props.siteRoot}`;

      if (typeof value === "string" && value.includes("{") && value.includes("fileName")) {
        try {
          const obj = JSON.parse(value);
          if (obj && obj.fileName) {
            const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;
            let listPath = listName?.includes(' ') ? listName.replace(/\s+/g, '') : listName;

            const normalizeToEnglishDigits = (str: string) =>
              str.replace(/[٠-٩]/g, d => "0123456789"["٠١٢٣٤٥٦٧٨٩".indexOf(d)]);

            const fixedId = normalizeToEnglishDigits((item.Id || item.ID).toString());
            const fixedFileName = normalizeToEnglishDigits(obj.fileName);

            // Update the field in normalized with the reconstructed attachment URL
            normalized[field] = `${baseUrl}/Lists/${listPath}/Attachments/${fixedId}/${fixedFileName}`;
          }
        } catch (e) { /* Not valid JSON */ }
      }
    });

    // --- STEP 3: Image Priority & Fallback Logic ---
    // CASE 3: If Photos not exist, check if we have ImageUrl and display it

    // 1. Check "Photos" (already normalized from string, object, or JSON)
    if (!normalized["Photos"] || normalized["Photos"] === "") {

      // 2. Fallback to "ImageUrl"
      if (normalized["ImageUrl"] && normalized["ImageUrl"] !== "") {
        normalized["Photos"] = normalized["ImageUrl"];
      }

      // 3. Fallback to any other hyperlink field
      else {
        for (const key in item) {
          const val = item[key];
          // Ensure we check the "clean" keys for hyperlink objects
          if (key !== "Photos" && key !== "ImageUrl" && val && typeof val === "object" && val.Url) {
            normalized["Photos"] = val.Url;
            break;
          }
        }
      }
    }

    // 4. Final Fallback: First image attachment
    if (!normalized["Photos"]) {
      try {
        const baseUrl = `${this.props.context.pageContext.site.absoluteUrl}${this.props.siteRoot}`;
        const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;
        const id = item.ID || item.Id;

        if (Array.isArray(item.Attachments) && item.Attachments.length > 0) {
          const imageAttachment = item.Attachments.find((a: any) =>
            /\.(png|jpg|jpeg|gif|webp)$/i.test(a.FileName || a.name)
          );
          if (imageAttachment) {
            normalized["Photos"] = `${baseUrl}/Lists/${listName}/Attachments/${id}/${imageAttachment.FileName || imageAttachment.name}`;
          }
        }
      } catch (e) {
        console.warn("Failed to resolve Photos from attachments", e);
      }
    }

    // --- STEP 4: Friendly Date Tokens ---
    // Many templates rely on {{Created_full}} (see Case Logs template).
    // Compute it from CommentTime (for comment logs) or fall back to Created/Modified.
    // Also expose {{HistoryDate_full}} as a single “timeline date” token (templates can't do `||`).
    try {
      const pickFirst = (objA: any, objB: any, keys: string[]): any => {
        for (const k of keys) {
          const a = objA ? objA[k] : undefined;
          if (a !== null && a !== undefined && String(a).trim()) return a;
          const b = objB ? objB[k] : undefined;
          if (b !== null && b !== undefined && String(b).trim()) return b;
        }
        return undefined;
      };

      // Support internal name variations in SharePoint (spaces -> _x0020_).
      const prefer = pickFirst(
        normalized,
        item,
        [
          'CommentTime',
          'Comment Time',
          'Comment_x0020_Time',
          'Comment_x0020_Time.',
          'CommentTime.',
          'CommentTime0',
          'Comment_x0020_Time0'
        ]
      );
      const created = normalized?.Created || (item as any)?.Created;
      const modified = normalized?.Modified || (item as any)?.Modified;
      const raw = prefer || created || modified;
      const rawToIso = (v: any): string => {
        if (!v) return '';
        if (v instanceof Date) {
          return isNaN(v.getTime()) ? '' : v.toISOString();
        }
        const s = String(v).trim();
        if (!s) return '';
        // If it's already ISO-ish, keep it.
        if (/^\d{4}-\d{2}-\d{2}T/.test(s)) return s;
        // Date-only
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return `${s}T00:00:00Z`;
        // Try parse any other date format
        const d = new Date(s);
        if (!isNaN(d.getTime())) return d.toISOString();
        return '';
      };

      const iso = rawToIso(raw);
      if (iso) {
        const { full } = this.formatDateTimeUniversal(iso);
        const formatted = full || iso;
        normalized.Created_full = formatted;
        normalized.HistoryDate_full = formatted;
      }
    } catch {
      // ignore
    }

    return normalized;
  }
  private async loadItems(tabId?: number) {
    const {
      itemsList, lookupField, expandLookupFields: expandLookupFieldsProp, siteRoot,
      context, enableSingleList, lists, viewName, scrollMode,
      enableServerDateFilter, serverDateField, MultiDateFilter, dateFields,
      isDocumentLibrary // ✅ New prop from IDhDynamicListingProps
    } = this.props;
    const { isArabic } = this.state;

    const expandLookupFields: string[] = Array.isArray(expandLookupFieldsProp)
      ? (expandLookupFieldsProp as any[]).map((x) => String(x || '').trim()).filter(Boolean)
      : [];

    const lookupTargetListIdByField: Record<string, string> = {};
    const lookupArabicTitleInternalNameByField: Record<string, string | null> = {};

    const targetList = enableSingleList === "true" ? lists : itemsList;
    if (!targetList) return;

    const caseIdInfo = this.getCaseIdInfoFromUrl();
    const urlCaseID = caseIdInfo.status === 'ok' ? (caseIdInfo.id as number) : null;
    const listLower = String(targetList).trim().toLowerCase();
    const isCaseLogsList = listLower === 'case logs';
    const isJobsLogsList = listLower === 'jobs logs';
    const urlJobID = isJobsLogsList ? this.getJobIDFromUrl() : null;

    if (isCaseLogsList && caseIdInfo.status === 'missing') {
      this.redirectToErrorPage(1);
      return;
    }
    if (isCaseLogsList && caseIdInfo.status === 'invalid') {
      this.redirectToErrorPage(2);
      return;
    }

    this.setState({ loadingItems: true, items: [], masterItems: [], allItems: [], currentPage: 1 });
    const targetSP: SPFI = getSP(context, siteRoot);

    try {
      let rawItems: any[] = [];

      const itemsToDisplay = this.props.itemsToDisplay;
      const shouldOverFetch = !!this.props.filterConditions && !!itemsToDisplay && itemsToDisplay > 0;
      const fetchLimit = shouldOverFetch
        ? Math.min(5000, Math.max(200, itemsToDisplay * 10))
        : 5000;

      // =========================================================
      // STEP 1: FETCH DATA (Strategy Pattern: View vs REST)
      // =========================================================

      // ✅ Handle Document Library Fetching specifically
      if (isDocumentLibrary === "true") {
        const rawDocs = await targetSP.web.lists
          .getByTitle(targetList)
          .items
          .select("Id", "*", "File/Name", "File/ServerRelativeUrl", "File/Length")
          .expand("File")();

        rawItems = rawDocs.map(item => ({
          ...item,
          // Map Document-specific properties so templates can use them easily
          FileName: item.File?.Name,
          FileUrl: item.File?.ServerRelativeUrl,
          Url: item.File?.ServerRelativeUrl,
          FileSize: item.File?.Length
        }));
      }
      // ✅ Standard View Strategy
      else if (!isCaseLogsList && !isJobsLogsList && viewName && viewName.trim() !== "") {
        try {
          const list = targetSP.web.lists.getByTitle(targetList);
          const view = await list.views.getByTitle(viewName)();
          const viewXml = shouldOverFetch ? this.withRowLimit(view.ListViewXml, fetchLimit) : view.ListViewXml;
          const result = await list.renderListDataAsStream({ ViewXml: viewXml });
          rawItems = result?.Row || [];
          console.info(`[DL] Loaded ${rawItems.length} items from view '${viewName}'`);

          // Arabic lookup titles in View mode:
          // RenderListDataAsStream returns lookup fields as flattened keys like:
          //   JobTitle: "JobTitle1", JobTitle.Id: 1, JobTitle.Title: "JobTitle1"
          // so the REST expand-based Arabic swap won't run. We resolve Arabic by IDs instead.
          if (isArabic && expandLookupFields && expandLookupFields.length > 0 && rawItems.length > 0) {
            try {
              const expandLookupFieldsLocal: string[] = Array.isArray(expandLookupFields)
                ? (expandLookupFields as any[]).map((x) => String(x || '').trim()).filter(Boolean)
                : [];

              const fields = await list.fields
                .filter("Hidden eq false and ReadOnlyField eq false")
                .select("InternalName", "TypeAsString", "LookupList", "LookupListId")();

              const lookupFieldsData = fields.filter((f: any) => {
                const type = f.TypeAsString?.toLowerCase() || '';
                return type.includes('lookup') || type === 'user' || type === 'usermulti';
              });

              const lookupTargetListIdByFieldView: Record<string, string> = {};
              const lookupArabicInternalByFieldView: Record<string, string> = {};

              for (const f of lookupFieldsData) {
                if (!expandLookupFieldsLocal.includes(f.InternalName)) continue;
                const anyF: any = f;
                const listId = String(anyF.LookupListId || anyF.LookupList || '').trim();
                if (!listId) continue;
                lookupTargetListIdByFieldView[f.InternalName] = listId;
                const arabicInternal = await this.getArabicTitleInternalNameForList(targetSP, listId);
                if (arabicInternal) lookupArabicInternalByFieldView[f.InternalName] = arabicInternal;
              }

              const getViewLookupId = (row: any, field: string): number | null => {
                const candidates = [
                  row?.[`${field}.Id`],
                  row?.[`${field}.ID`],
                  row?.[`${field}.LookupId`],
                  row?.[`${field}.LookupID`]
                ];
                for (const v of candidates) {
                  const n = Number(v);
                  if (Number.isFinite(n) && n > 0) return n;
                }
                return null;
              };

              const byList: Record<string, { ids: Set<number>; fieldNames: Set<string>; arabicInternal: string }> = {};
              for (const field of expandLookupFieldsLocal) {
                const listId = lookupTargetListIdByFieldView[field];
                const arabicInternal = lookupArabicInternalByFieldView[field];
                if (!listId || !arabicInternal) continue;
                if (!byList[listId]) byList[listId] = { ids: new Set<number>(), fieldNames: new Set<string>(), arabicInternal };
                byList[listId].fieldNames.add(field);
                for (const row of rawItems) {
                  const id = getViewLookupId(row, field);
                  if (id) byList[listId].ids.add(id);
                }
              }

              const lookupTextByListAndId: Record<string, Record<number, string>> = {};
              for (const listId of Object.keys(byList)) {
                const idsArr = Array.from(byList[listId].ids);
                const arabicInternal = byList[listId].arabicInternal;
                if (idsArr.length === 0) continue;
                const filter = idsArr.map((id) => `Id eq ${id}`).join(' or ');
                try {
                  const normalizeGuid = (s: string) => String(s || '').replace(/[{}]/g, '').trim();
                  const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
                  const listIdNormalized = normalizeGuid(listId);

                  const listRef = guidPattern.test(listIdNormalized)
                    ? targetSP.web.lists.getById(listIdNormalized)
                    : targetSP.web.lists.getByTitle(listId);

                  const rows = await listRef.items
                    .select('Id', 'Title', arabicInternal)
                    .filter(filter)
                    .top(Math.min(5000, idsArr.length))();
                  lookupTextByListAndId[listId] = lookupTextByListAndId[listId] || {};
                  for (const r of rows as any[]) {
                    const id = Number(r?.Id);
                    if (!Number.isFinite(id) || id <= 0) continue;
                    const ar = r?.[arabicInternal];
                    const t = ar ? String(ar) : (r?.Title ? String(r.Title) : '');
                    if (t) lookupTextByListAndId[listId][id] = t;
                  }
                } catch (e: any) {
                  if (this.shouldDebugLog()) {
                    // eslint-disable-next-line no-console
                    console.warn('[DL] Failed to resolve Arabic lookup titles (view mode)', { listId, arabicInternal, error: e?.message || e });
                  }
                }
              }

              for (const row of rawItems) {
                for (const field of expandLookupFieldsLocal) {
                  const listId = lookupTargetListIdByFieldView[field];
                  if (!listId) continue;
                  const id = getViewLookupId(row, field);
                  if (!id) continue;
                  const text = lookupTextByListAndId?.[listId]?.[id];
                  if (!text) continue;
                  // Keep both the display key (JobTitle) and the common flattened keys updated.
                  row[field] = text;
                  row[`${field}.Title`] = text;
                  row[`${field}.ArabicTitle`] = text;
                }
              }

              if (this.shouldDebugLog()) {
                // eslint-disable-next-line no-console
                
              }
            } catch {
              // ignore
            }
          }
        } catch (viewErr) {
          console.warn("⚠️ View fetch failed, falling back to REST", viewErr);
          throw viewErr;
        }
      }
      // ✅ Standard REST Strategy
      else {
        const selectFields = ["Id", "*"];
        const expandFields: string[] = [];

        // ✅ AUTO-DETECT DOCUMENT LIBRARY LOOKUPS: Detect which lookup fields point to document libraries
        const documentLibraryLookupFields = new Set<string>();
        if (expandLookupFields && expandLookupFields.length > 0) {
          try {
            const list = targetSP.web.lists.getByTitle(targetList);
            const fields = await list.fields
              .filter("Hidden eq false and ReadOnlyField eq false")
              .select("InternalName", "TypeAsString", "LookupList", "LookupListId")();

            const lookupFieldsData = fields.filter((f: any) => {
              const type = f.TypeAsString?.toLowerCase() || '';
              return type.includes('lookup') || type === 'user' || type === 'usermulti';
            });

            // Check each lookup field to see if it points to a document library
            for (const field of lookupFieldsData) {
              // Only check fields that are in expandLookupFields
              if (!expandLookupFields.includes(field.InternalName)) {
                continue;
              }

              // Cast to any to access LookupListId and LookupList properties
              const fieldAny = field as any;
              let targetListId: string | null = null;

              if (fieldAny.LookupListId) {
                targetListId = fieldAny.LookupListId;
              } else if (fieldAny.LookupList) {
                // Check if LookupList is a GUID
                const normalizeGuid = (s: string) => s.replace(/[{}]/g, "").trim();
                const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
                const lookupListRaw = String(fieldAny.LookupList);
                const lookupListNormalized = normalizeGuid(lookupListRaw);
                if (guidPattern.test(lookupListNormalized)) {
                  targetListId = lookupListNormalized;
                } else {
                  // It's a list name, try to get its ID
                  try {
                    const listInfo = await targetSP.web.lists.getByTitle(fieldAny.LookupList)
                      .select("Id")();
                    targetListId = listInfo.Id;
                  } catch (e: any) {
                    console.warn(`[DL] Could not get list ID for ${fieldAny.LookupList}:`, e.message);
                  }
                }
              }

              if (targetListId) {
                lookupTargetListIdByField[field.InternalName] = targetListId;
                if (isArabic) {
                  lookupArabicTitleInternalNameByField[field.InternalName] = await this.getArabicTitleInternalNameForList(targetSP, targetListId);
                }
                try {
                  // Check if the lookup target is a document library (BaseTemplate = 101)
                  const targetList = await targetSP.web.lists.getById(targetListId)
                    .select("BaseTemplate", "Title")();

                  if (targetList.BaseTemplate === 101) {
                    // Found a document library!
                    documentLibraryLookupFields.add(field.InternalName);
                    if (this.shouldDebugLog()) {
                     
                    }
                  }
                } catch (listCheckError: any) {
                  console.warn(`[DL] Could not check lookup target for ${field.InternalName}:`, listCheckError.message);
                }
              }
            }
          } catch (fieldsError: any) {
            console.warn('[DL] Could not auto-detect document library lookups:', fieldsError.message);
          }
        }

        if (enableSingleList !== "true" && lookupField) {
          selectFields.push(`${lookupField}/Id`);
          expandFields.push(lookupField);
        }

        if (expandLookupFields && expandLookupFields.length > 0) {
          expandLookupFields.forEach((field: string) => {
            if (field) {
              // Always add Id (required by SharePoint)
              selectFields.push(`${field}/Id`);
              expandFields.push(field);

              // Only add Title for non-document-library lookups
              // Document library lookups don't support Title projection
              const isDocumentLibraryLookup = documentLibraryLookupFields.has(field) ||
                field.toLowerCase().includes('attachment') ||
                field.toLowerCase().includes('document') ||
                field.toLowerCase().includes('file');

              if (!isDocumentLibraryLookup) {
                selectFields.push(`${field}/Title`);
                const arabicInternal = lookupArabicTitleInternalNameByField[field];
                if (arabicInternal) {
                  selectFields.push(`${field}/${arabicInternal}`);
                }
              } else {
                if (this.shouldDebugLog()) {
                }
              }
            }
          });
        }

        let request = targetSP.web.lists.getByTitle(targetList).items
          .select(...selectFields)
          .expand(...expandFields);

        request = request.top(fetchLimit);

        // ✅ If this is Case Logs and the page has CaseID in URL, apply server-side filter.
        // Client-side filtering can fail due to row limits if the list is large.
        if (isCaseLogsList && urlCaseID !== null) {
          try {
            const fields = await targetSP.web.lists.getByTitle(targetList)
              .fields
              .select('InternalName', 'Title')();

            const lower = (s: any) => String(s || '').toLowerCase();
            const caseIdField = fields.find((f: any) => lower(f.Title) === 'case id')
              || fields.find((f: any) => lower(f.InternalName) === 'caseid')
              || fields.find((f: any) => lower(f.InternalName).includes('caseid'));

            const caseIdInternal = caseIdField?.InternalName || 'CaseID';
            request = request.filter(`${caseIdInternal} eq '${urlCaseID}'`);
            if (this.shouldDebugLog()) {
            }
          } catch (e: any) {
            console.warn('[DL] Could not apply server-side Case Logs filter (falling back to client-side)', e?.message || e);
          }
        }

        if (isJobsLogsList && urlJobID !== null) {
          try {
            const fields = await targetSP.web.lists.getByTitle(targetList)
              .fields
              .select('InternalName', 'Title')();

            const lower = (s: any) => String(s || '').toLowerCase();
            const jobIdField = fields.find((f: any) => lower(f.Title) === 'job id')
              || fields.find((f: any) => lower(f.InternalName) === 'jobid')
              || fields.find((f: any) => lower(f.InternalName).includes('jobid'));

            const jobIdInternal = jobIdField?.InternalName || 'JobID';
            request = request.filter(`${jobIdInternal} eq '${urlJobID}'`);
          } catch (e: any) {
            console.warn('[DL] Could not apply server-side Jobs Logs filter (falling back to client-side)', e?.message || e);
          }
        }

        // Apply Date Filter (Server Side)
        if (enableServerDateFilter === "true") {
          const dateField = serverDateField || MultiDateFilter || dateFields;
          const periodDays = await this.resolvePeriodDays();
          if (dateField && periodDays) {
            const cutoff = new Date();
            cutoff.setDate(cutoff.getDate() - periodDays);
            request = request.filter(`${dateField} ge datetime'${cutoff.toISOString()}'`);
          }
        }

        rawItems = await request();
      }

      // =========================================================
      // STEP 2: NORMALIZE & ENRICH
      // =========================================================

      // ✅ NORMALIZE ATTACHMENTS FROM DOCUMENT LIBRARY LOOKUP (like GenericItemsDetails)
      // Auto-detect document library lookup fields and normalize attachments
      let attachmentsLookupField: string | null = null;
      let documentLibraryName: string | null = null;

      if (this.shouldDebugLog()) {
       
      }

      if (expandLookupFields && expandLookupFields.length > 0 && rawItems.length > 0) {
        try {
          const list = targetSP.web.lists.getByTitle(targetList);
          const fields = await list.fields
            .filter("Hidden eq false and ReadOnlyField eq false")
            .select("InternalName", "TypeAsString", "LookupList", "LookupListId")();

          const lookupFieldsData = fields.filter((f: any) => {
            const type = f.TypeAsString?.toLowerCase() || '';
            return type.includes('lookup') || type === 'user' || type === 'usermulti';
          });

          // Find the first document library lookup field (prioritize CaseAttachments if present)
          for (const field of lookupFieldsData) {
            if (!expandLookupFields.includes(field.InternalName)) {
              continue;
            }

            const fieldAny: any = field;
            let targetListId: string | null = null;

            if (fieldAny.LookupListId) {
              targetListId = fieldAny.LookupListId;
            } else if (fieldAny.LookupList) {
              const normalizeGuid = (s: string) => s.replace(/[{}]/g, "").trim();
              const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
              const lookupListRaw = String(fieldAny.LookupList);
              const lookupListNormalized = normalizeGuid(lookupListRaw);
              if (guidPattern.test(lookupListNormalized)) {
                targetListId = lookupListNormalized;
              } else {
                try {
                  const listInfo = await targetSP.web.lists.getByTitle(fieldAny.LookupList)
                    .select("Id")();
                  targetListId = listInfo.Id;
                } catch (e: any) {
                  console.warn(`[DL] Could not get list ID for ${fieldAny.LookupList}:`, e.message);
                }
              }
            }

            if (targetListId) {
              try {
                const targetListInfo = await targetSP.web.lists.getById(targetListId)
                  .select("BaseTemplate", "Title")();

                if (targetListInfo.BaseTemplate === 101) {
                  // Found a document library!
                  if (!attachmentsLookupField || field.InternalName.toLowerCase().includes('attachment')) {
                    attachmentsLookupField = field.InternalName;
                    documentLibraryName = targetListInfo.Title;
                    if (this.shouldDebugLog()) {
                      
                    }
                  }
                }
              } catch (listCheckError: any) {
                console.warn(`[DL] Could not check lookup target for ${field.InternalName}:`, listCheckError.message);
              }
            }
          }
        } catch (fieldsError: any) {
          console.warn('[DL] Could not auto-detect attachments lookup field:', fieldsError.message);
        }
      }

      // Normalize attachments from lookup field
      if (attachmentsLookupField && documentLibraryName) {
        if (this.shouldDebugLog()) {
        }
        rawItems = await this.normalizeAttachmentsFromLookup(
          targetSP,
          rawItems,
          attachmentsLookupField,
          documentLibraryName
        );
        if (this.shouldDebugLog()) {
        }
      } else {
        if (this.shouldDebugLog()) {
        
        }
        // Set empty attachments for all items if no lookup field detected
        rawItems.forEach(item => {
          item.Attachments = [];
          item.AttachmentsCount = 0;
        });
      }

      if (isArabic && expandLookupFields && expandLookupFields.length > 0) {
        // If lookup values are not expanded objects (but plain strings), we can still
        // resolve Arabic titles by using the <Field>Id values to fetch from the lookup list.
        try {
          const getLookupIdsFromRow = (row: any, fieldName: string): number[] => {
            const base = fieldName.endsWith('Id') ? fieldName.slice(0, -2) : fieldName;
            const candidates = [
              row?.[`${base}Id`],
              row?.[`${base}ID`],
              row?.[`${base}_x003a_Id`],
              row?.[`${base}_x003a_ID`],
              row?.[`${base}_x003a__x0020_ID`],
              row?.[`${base}_x003a_LookupId`]
            ];

            for (const v of candidates) {
              if (v == null) continue;
              if (Array.isArray(v)) {
                return v.map((x) => Number(x)).filter((n) => Number.isFinite(n) && n > 0);
              }
              const n = Number(v);
              if (Number.isFinite(n) && n > 0) return [n];
            }
            return [];
          };

          const byList: Record<string, { ids: Set<number>; fieldNames: Set<string>; arabicInternal: string }> = {};

          for (const field of expandLookupFields) {
            if (!field) continue;
            const listId = lookupTargetListIdByField[field];
            const arabicInternal = lookupArabicTitleInternalNameByField[field] || '';
            if (!listId || !arabicInternal) continue;

            if (!byList[listId]) {
              byList[listId] = { ids: new Set<number>(), fieldNames: new Set<string>(), arabicInternal };
            }
            byList[listId].fieldNames.add(field);

            for (const row of rawItems) {
              const val = (row as any)?.[field];
              if (val && typeof val === 'object') continue; // handled by the expanded-object swap below
              const ids = getLookupIdsFromRow(row, field);
              ids.forEach((id) => byList[listId].ids.add(id));
            }
          }

          const lookupTextByListAndId: Record<string, Record<number, string>> = {};

          for (const listId of Object.keys(byList)) {
            const idsArr = Array.from(byList[listId].ids).filter((n) => Number.isFinite(n) && n > 0);
            const arabicInternal = byList[listId].arabicInternal;
            if (idsArr.length === 0) continue;

            // Build an OData filter: (Id eq 1 or Id eq 2 or ...)
            const filter = idsArr.map((id) => `Id eq ${id}`).join(' or ');
            try {
              const rows = await targetSP.web.lists.getById(listId).items
                .select('Id', 'Title', arabicInternal)
                .filter(filter)
                .top(Math.min(5000, idsArr.length))();

              lookupTextByListAndId[listId] = lookupTextByListAndId[listId] || {};
              for (const r of rows as any[]) {
                const id = Number(r?.Id);
                if (!Number.isFinite(id) || id <= 0) continue;
                const ar = r?.[arabicInternal];
                const t = ar ? String(ar) : (r?.Title ? String(r.Title) : '');
                if (t) lookupTextByListAndId[listId][id] = t;
              }
            } catch (e: any) {
              if (this.shouldDebugLog()) {
                // eslint-disable-next-line no-console
                console.warn('[DL] Failed to resolve Arabic lookup titles (string mode)', { listId, arabicInternal, error: e?.message || e });
              }
            }
          }

          // Apply resolved Arabic titles back onto rawItems when the lookup field is a string.
          for (const row of rawItems) {
            for (const field of expandLookupFields) {
              if (!field) continue;
              const val = (row as any)?.[field];
              if (!val || typeof val === 'object') continue;
              const listId = lookupTargetListIdByField[field];
              if (!listId) continue;
              const ids = getLookupIdsFromRow(row, field);
              if (ids.length === 0) continue;
              const text = lookupTextByListAndId?.[listId]?.[ids[0]];
              if (text) {
                try {
                  (row as any)[field] = text;
                } catch {
                  // ignore
                }
              }
            }
          }
        } catch {
          // ignore
        }

        for (const row of rawItems) {
          for (const field of expandLookupFields) {
            if (!field) continue;
            const lookupVal = (row as any)?.[field];
            if (!lookupVal || typeof lookupVal !== 'object') continue;
            const internalName = lookupArabicTitleInternalNameByField[field] || null;
            const ar = internalName ? lookupVal[internalName] : null;
            if (ar) {
              try {
                lookupVal.Title = ar;
              } catch {
              }
            }
          }
        }
      }

      let allItems: any[] = rawItems.map((row, index) => {
        let item = this.normalizeItemFields(row);

        // Preserve Attachments array (normalizeItemFields might convert it, so restore it)
        if (row.Attachments && Array.isArray(row.Attachments)) {
          item.Attachments = row.Attachments;
          item.AttachmentsCount = row.AttachmentsCount || row.Attachments.length;
        } else if (!item.Attachments) {
          item.Attachments = [];
          item.AttachmentsCount = 0;
        }

        // Ensure Numeric ID exists
        item.Id = item.Id || item.ID || Number(item.ID) || Number(item.Id);

        // Fix Image Fields (String URL -> Object)
        Object.keys(item).forEach(key => {
          if (key.toLowerCase().includes("image") && typeof item[key] === "string") {
            item[key] = { Url: item[key] };
          }
        });
        return item;
      });

      // 1. Fetch Attachments (Only for Lists, Libraries don't use typical attachments)
      if (isDocumentLibrary !== "true") {
        allItems = await this.enrichWithAttachments(targetSP, targetList, allItems);
      }

      // 2. Arabic Title Swap is applied before normalization.

      // =========================================================
      // STEP 3: FILTER & PAGINATION
      // =========================================================
      let items = allItems;

      // ✅ URL Parameter Filter (e.g., CategoryId for Job Openings)
      // Default: CategoryId -> Category field (no property pane config needed)
      const urlFilterField = this.getUrlFilterFieldName();
      // Get URL filter ID directly (state may not be set yet on first load)
      const urlFilterId = this.state.urlFilterId ?? this.getUrlFilterId();

      if (!this.state.ignoreUrlFilter && urlFilterField && urlFilterId) {
        if (this.shouldDebugLog()) {
        }
        items = items.filter(item => {
          const itemIds = this.getLookupId(item, urlFilterField);
          return itemIds.includes(Number(urlFilterId));
        });
        if (this.shouldDebugLog()) {
        }
      }

      // Tab-based filter (existing logic)
      const shouldFilter = scrollMode !== "true" &&
        enableSingleList !== "true" &&
        tabId != null &&
        tabId !== ALL_TAB_ID &&
        lookupField;

      if (shouldFilter) {
        items = items.filter(item => {
          const itemIds = this.getLookupId(item, lookupField!);
          return itemIds.includes(Number(tabId));
        });
      }

      const masterItems = items;

      if (isCaseLogsList && urlCaseID !== null && masterItems.length === 0) {
        this.redirectToErrorPage(3);
        return;
      }

      this.setState({
        items,
        allItems,
        masterItems,
        loadingItems: false
      });

    } catch (err: any) {
      void this.submitError(err);
      console.error("Error loading items:", err);
      this.setState({ loadingItems: false, error: err.message });
    }
  }
  /**
   * Safely extracts a Lookup ID from an item, regardless of whether it came
   * from a View (CamelCase_x003a_Id) or REST (FieldId).
   */
  private getLookupId(item: any, fieldName: string): number[] {
    const base = fieldName.endsWith("Id")
      ? fieldName.slice(0, -2)
      : fieldName;

    const candidates = [
      item[`${base}Id`],
      item[`${base}ID`],
      item[`${base}_x003a_Id`],
      item[`${base}_x003a_ID`],
      item[`${base}_x003a__x0020_ID`],
      item[`${base}_x003a_LookupId`]
    ];

    for (const value of candidates) {
      if (value != null) {
        if (Array.isArray(value)) {
          return value.map(v => Number(v)).filter(Boolean);
        }
        if (!isNaN(Number(value))) {
          return [Number(value)];
        }
      }
    }

    // Expanded lookup object
    const lookup = item[base];
    if (lookup) {
      if (Array.isArray(lookup)) {
        return lookup.map(l => Number(l?.Id || l?.ID)).filter(Boolean);
      }
      if (lookup.Id || lookup.ID) {
        return [Number(lookup.Id || lookup.ID)];
      }
    }

    return [];
  }



  /**
   * Fetches attachments for the current batch of items to find the first photo.
   */
  private async enrichWithAttachments(targetSP: SPFI, listName: string, items: any[]): Promise<any[]> {
    if (!items || items.length === 0) return items;

    try {
      // efficient: we fetch attachment info for the list, then match in memory
      // (Note: For very large lists, you might want to filter this query by IDs, but for pagination this is fine)
      const attachmentFetch = await targetSP.web.lists.getByTitle(listName)
        .items.select("Id", "AttachmentFiles")
        .expand("AttachmentFiles")();

      return items.map(item => {
        const match = attachmentFetch.find(a => a.Id == item.Id);
        // Only set Photos from attachments if it is missing.
        // Otherwise we risk overwriting an actual image field value (causing URL changes / duplicates).
        if ((!item.Photos || item.Photos === "") && match?.AttachmentFiles?.length > 0) {
          item.Photos = match.AttachmentFiles[0].ServerRelativeUrl;
        }
        return item;
      });
    } catch (e) {
      console.warn("Failed to enrich attachments", e);
      return items; // Fail safe: return items without photos
    }
  }
  // Resolve period days with priority: manual > SiteSettings > default 14
  private async resolvePeriodDays(): Promise<number> {
    // Manual override
    const manual = Number(this.props.periodDaysManual);
    if (!isNaN(manual) && manual > 0) {
      console.info("[DL][DateFilter] Using manual period (days):", manual);
      return manual;
    }

    // Try SiteSettings (English subsite)
    try {
      const key = (this.props.siteSettingsKey && this.props.siteSettingsKey.trim()) || "NewJoinerPeriod";
      const englishUrl = this.getEnglishSiteUrl();
      const url = `${englishUrl}/_api/web/lists/getByTitle('Site Settings')/items?$select=Value&$filter=Key eq '${key}'`;
      console.info("[DL][DateFilter] Reading SiteSettings:", { englishUrl, key, url });
      const res = await fetch(url, { headers: { Accept: "application/json;odata=nometadata" }, credentials: "include" });
      const data = await res.json();
      const value = data && data.value && data.value.length > 0 ? Number(data.value[0].Value) : NaN;
      console.info("[DL][DateFilter] SiteSettings value (days):", value);
      if (!isNaN(value) && value > 0) return value;
    } catch (e) {
      console.warn("Failed to read SiteSettings period:", e);
    }

    // Default
    console.info("[DL][DateFilter] Using default period (days): 14");
    return 14;
  }

  // Resolve View All URL with priority: manual > SiteSettings > undefined
  private async resolveViewAllUrl(): Promise<string | undefined> {
    // Manual override (highest priority)
    if (this.props.viewAllUrl && this.props.viewAllUrl.trim()) {
      console.info("[DL][ViewAll] Using manual View All URL:", this.props.viewAllUrl);
      return this.props.viewAllUrl.trim();
    }

    // Try SiteSettings (English subsite)
    if (this.props.viewAllUrlSiteSettingsKey && this.props.viewAllUrlSiteSettingsKey.trim()) {
      try {
        const key = this.props.viewAllUrlSiteSettingsKey.trim();
        const englishUrl = this.getEnglishSiteUrl();
        const url = `${englishUrl}/_api/web/lists/getByTitle('Site Settings')/items?$select=Value&$filter=Key eq '${key}'`;
        console.info("[DL][ViewAll] Reading SiteSettings:", { englishUrl, key, url });
        const res = await fetch(url, { headers: { Accept: "application/json;odata=nometadata" }, credentials: "include" });
        const data = await res.json();
        const value = data && data.value && data.value.length > 0 ? data.value[0].Value : null;
        if (value && typeof value === "string" && value.trim()) {
          console.info("[DL][ViewAll] SiteSettings value:", value);
          return value.trim();
        }
      } catch (e) {
        console.warn("Failed to read SiteSettings View All URL:", e);
      }
    }

    // No URL found
    console.info("[DL][ViewAll] No View All URL configured");
    return undefined;
  }

  private async submitError(err: any) {
    const { siteRoot, context } = this.props;

    const targetSP: SPFI = getSP(context, siteRoot);

    try {
      const errorCode = err.status || err.code || "999";
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      console.error(`[${errorCode}] ${errorInfo.en}`, err);
      // Log to SharePoint list WebPartLogs
      await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "DahcNetwaysDynamicListing",
        Message: errorInfo.en,
        ArabicMessage: errorInfo.ar,
        StackTrace: err.stack || "No stack trace",
        PageUrl: {
          Url: window.location.href,
          Description: document.title
        },
        Timestamp: new Date(),
        Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
        SubmittedBy: "Unknown User",
        UserEmail: "N/A"
      });
    } catch (logErr) {
      console.warn("Failed to log error to WebPartLogs:", logErr);
    }
  }

  private stripHtmlTags(html: string): string {
    if (!html || typeof html !== "string") return html;

    // Check if the string contains HTML tags or entities
    const hasHtmlContent = /<[^>]*>/g.test(html) || /&[#\w]+;/g.test(html);
    if (!hasHtmlContent) return html;

    // Create a temporary div element to parse HTML and decode entities
    const tempDiv = document.createElement("div");
    tempDiv.innerHTML = html;

    // Get plain text content (this automatically decodes HTML entities like &nbsp;, &amp;, etc.)
    return tempDiv.textContent || tempDiv.innerText || "";
  }


  private mapFields(item: any, template: string) {
    const regex = /{{(.*?)}}/g;
    let match;
    const mapped: any = {};
    const DEFAULT_IMAGE = "../../Assets/DubaiHealth/images/default-thumb.png";
    const isArabic = !!this.state.isArabic;

    while ((match = regex.exec(template)) !== null) {
      const field = match[1];
      let val = item[field];

      if (isArabic && (val === null || val === undefined || String(val).trim() === '')) {
        const f = String(field || '').trim();
        if (f) {
          const candidates = [
            `Arabic${f}`,
            `Arabic_${f}`,
            `${f}Arabic`,
            `${f}_Arabic`
          ];
          for (const c of candidates) {
            const v = item[c];
            if (v !== null && v !== undefined && String(v).trim() !== '') {
              val = v;
              break;
            }
          }
        }
      }

      // لو الحقل من نوع URL object (زي CoverImage)
      if (val && typeof val === "object" && val.Url) {
        val = val.Url;
      }

      // Fallbacks
      if (field.toLowerCase() === "coverimage" && (!val || val === "")) {
        val = DEFAULT_IMAGE;
      }
      if ((field.toLowerCase() === "englishname" || field.toLowerCase() === "arabicname") && (!val || val === "")) {
        val = "test"; // نص افتراضي بدل الفراغ
      }

      mapped[field] = val ?? "";
    }

    return mapped;
  }


  private async loadGallery() {
    const { lists, siteRoot } = this.props;
    if (!lists) return;

    this.setState({ loadingItems: true, items: [], allItems: [], currentPage: 1 });
    // const galleryName = lists.replace(/\s+/g, '');
    try {
      // const siteUrl = siteRoot ? siteRoot : context.pageContext.web.absoluteUrl;

      // 2. Dynamically fetch the Internal Path (ServerRelativeUrl) of the selected List
      const listInfoRes = await fetch(`${this.baseSiteUrl}${siteRoot}/_api/web/lists/getByTitle('${lists}')/RootFolder?$select=ServerRelativeUrl`, {
        headers: { Accept: "application/json;odata=verbose" },
        credentials: "include",
      });
      const listInfoData = await listInfoRes.json();
      const internalPath = listInfoData.d.ServerRelativeUrl; // This gives you '/sites/.../PhotoGallery'

      // 3. Construct the API URLs using the dynamic internal path
      const foldersApiUrl = `${this.baseSiteUrl}${siteRoot}/_api/web/getFolderByServerRelativePath(decodedUrl='${internalPath}')/folders?$expand=ListItemAllFields`;
      const colorsApiUrl = `${this.baseSiteUrl}${siteRoot}/_api/web/GetFolderByServerRelativePath(decodedUrl='${internalPath}')/folders?$expand=Properties`;

      // 🎨 Define numeric color palette (as per your existing code)
      const colorPalette: Record<number, string> = {
        0: "#FFD700", 1: "#FF5733", 2: "#33FF57", 3: "#3357FF", 4: "#8E44AD",
        5: "#E67E22", 6: "#1ABC9C", 7: "#2ECC71", 8: "#3498DB", 9: "#9B59B6",
        10: "#F1C40F", 11: "#E74C3C", 12: "#16A085", 13: "#2980B9", 14: "#C0392B", 15: "#7F8C8D"
      };

      // 4. Fetch folders
      const foldersRes = await fetch(foldersApiUrl, {
        headers: { Accept: "application/json;odata=verbose" },
        credentials: "include",
      });
      const foldersData = await foldersRes.json();
      const folders = foldersData.d.results.filter(
        (f: any) => f.Name && !/^(_|Forms)/.test(f.Name)
      );

      // 2️⃣ Fetch folder colors
      const colorsRes = await fetch(colorsApiUrl, {
        headers: { Accept: "application/json;odata=verbose" },
        credentials: "include",
      });
      const colorsData = await colorsRes.json();
      if (this.shouldDebugLog()) {
      }
      // 🗺️ Build color map
      const colorMap: Record<string, string> = {};
      colorsData.d.results.forEach((f: any) => {
        const name = f.Name;
        const colorVal = f?.Properties?.vti_x005f_colorhex;
        if (name && colorVal) {
          const numeric = parseInt(colorVal, 10);
          const mappedHex = colorPalette[numeric] || "#002F70";
          colorMap[name] = mappedHex;
        }
      });
      if (this.shouldDebugLog()) {
        

        
      }

      // 3️⃣ Render gallery HTML
      let galleryItems = folders.map((folder: any) => {

        const props = folder.Properties || {};
        const listFields = folder.ListItemAllFields || {};

        const itemFields: any = {
          ...props,
          ...listFields,
          Name: folder.Name
        };
        if (this.shouldDebugLog()) {
          
        }
        itemFields.EnglishName =
          props.EnglishName ||
          listFields.Title ||
          props.vti_x005f_title ||
          folder.Name;

        // ✅ Correct ArabicName extraction
        itemFields.ArabicName =
          props.ArabicName ||               // 🔥 Correct field
          listFields.ArabicName ||
          props.TitleArabic ||
          listFields.TitleArabic ||
          "";

        if (props.CoverImage && typeof props.CoverImage === "string") {
          itemFields.CoverImage = props.CoverImage.split(",")[0].trim();
        }

        itemFields.ColorHex =
          colorMap[folder.Name] ||
          listFields._ColorHex ||
          listFields.ColorCode ||
          "#002F70";

        let cleanTemplate = (this.props.htmlTemplate || "")
          .replace(/&lt;/g, "<")
          .replace(/&gt;/g, ">")
          .replace(/&amp;/g, "&");

        let rendered = this.mapFields(itemFields, cleanTemplate);

        if (typeof rendered === "string") {
          rendered = rendered.replace(/{{ColorHex}}/g, itemFields.ColorHex);
        }

        return rendered;
      });

      // 4️⃣ Limit items to display
      this.setState({
        items: galleryItems,
        allItems: galleryItems,
        masterItems: galleryItems,
        loadingItems: false,
        currentPage: 1,
      });
    } catch (err: any) {
      void this.submitError(err);
      console.error("❌ Error loading gallery with folder colors:", err);
      this.setState({
        loadingItems: false,
        error: err.message || String(err),
      });
    }
  }








  private async loadLookupOptions(): Promise<void> {
    try {
      const { lookupSourceLists, siteRoot, context } = this.props;
      const { isArabic } = this.state;

      if (!lookupSourceLists || lookupSourceLists.length === 0 || !context) {
        console.warn("⏳ Lookup lists or context not ready yet, retrying...");
        setTimeout(() => this.loadLookupOptions(), 1000);
        return;
      }

      const targetSP: SPFI = getSP(context, siteRoot);
      let combinedOptions: { id: number; title: string; source: string }[] = [];

      for (const listName of lookupSourceLists) {
        try {
          // 

          const normalizeGuid = (s: string) => s.replace(/[{}]/g, "").trim();
          const isGuid = (s: string) => /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(normalizeGuid(s));

          const listRef = isGuid(listName)
            ? targetSP.web.lists.getById(normalizeGuid(listName))
            : targetSP.web.lists.getByTitle(listName);

          // Detect Arabic title field reliably (fields() is paged in some cases)
          let arabicField: string | null = null;
          try {
            const listInfo = await listRef.select('Id')();
            arabicField = listInfo?.Id ? await this.getArabicTitleInternalNameForList(targetSP, String(listInfo.Id)) : null;
          } catch {
            arabicField = null;
          }

          const selectFields = ["Id", "Title"];
          if (arabicField) selectFields.push(arabicField);

          const items = await listRef.items.select(...selectFields)();

          const mapped = items.map((i: any) => ({
            id: i.Id,
            title: isArabic
              ? (arabicField ? (i?.[arabicField] || i.Title) : i.Title)
              : i.Title,
            source: listName,
          }));

          combinedOptions.push(...mapped);
        } catch (innerErr) {
          console.warn(`⚠️ Failed to load lookup options from '${listName}':`, innerErr);
        }
      }

      const uniqueOptions = combinedOptions.filter(
        (v, i, self) =>
          i === self.findIndex((t) => t.id === v.id && t.source === v.source)
      );

      // 
      this.setState({ lookupOptions: uniqueOptions });
      this.renderLookupFilters();
    } catch (error) {
      console.error("❌ Error loading lookup options:", error);
    }
  }






  private selectTab = async (tabId: number) => {
    this.setState({ selectedTabId: tabId, currentPage: 1 });

    // 🔸 Scroll Mode: لا تعمل reload
    if (this.props.scrollMode === "true") {
      setTimeout(() => {
        const section = document.getElementById(`tab-${tabId}`);
        if (section) {
          section.scrollIntoView({ behavior: "smooth", block: "start" });
        }
      }, 200);
      return; // ⛔ STOP HERE
    }

    // 🔹 Normal Behavior
    if (this.props.enableSingleList !== "true") {
      await this.loadItems(tabId);
    }

    if (this.props.enableFilterLookup === "true") {
      if (!this.state.lookupOptions?.length) {
        await this.loadLookupOptions();
      }
      setTimeout(() => this.renderLookupFilters(), 400);
    }
  };



  private handlePageChange = (page: number, maxPages: number) => {
    if (page < 1 || page > maxPages) return;
    this.setState({ currentPage: page });
  };

  private getPaginationWindowSize(): number {
    const width = this.state.carouselViewportWidth ?? window.innerWidth;
    return width <= 768 ? 3 : 10;
  }

  private getPaginationWindow(currentPage: number, totalPages: number, windowSize: number): {
    pages: number[];
    hasPrevEllipsis: boolean;
    hasNextEllipsis: boolean;
    prevWindowPage: number;
    nextWindowPage: number;
  } {
    const safeTotal = Math.max(1, Math.floor(totalPages));
    const safeWindow = Math.max(1, Math.floor(windowSize));
    const safeCurrent = Math.min(Math.max(1, Math.floor(currentPage)), safeTotal);

    const windowIndex = Math.floor((safeCurrent - 1) / safeWindow);
    const start = (windowIndex * safeWindow) + 1;
    const end = Math.min(safeTotal, start + safeWindow - 1);

    const pages: number[] = [];
    for (let p = start; p <= end; p++) pages.push(p);

    const hasPrevEllipsis = start > 1;
    const hasNextEllipsis = end < safeTotal;
    const prevWindowPage = Math.max(1, start - safeWindow);
    const nextWindowPage = Math.min(safeTotal, end + 1);

    return {
      pages,
      hasPrevEllipsis,
      hasNextEllipsis,
      prevWindowPage,
      nextWindowPage
    };
  }

  private handleSearchSubmit = (e: React.FormEvent) => {
    e.preventDefault();
  };
  private handleSearchChange = (value: string) => {
    if (this.searchTimeout) {
      clearTimeout(this.searchTimeout);
    }

    this.setState({ searchValue: value, currentPage: 1 });

  };
  private applySearch(items: any[], searchValue: string): any[] {
    if (!searchValue || !items?.length) return items;

    // Normalize search text (Arabic digits → English)
    const search = this.toEnglishDigits(searchValue).toLowerCase();

    return items.filter(item => {
      return Object.values(item).some(val => {
        const text = this.normalizeToSearchText(val);
        if (!text) return false;

        const normalized = this.toEnglishDigits(text).toLowerCase();

        return normalized.includes(search);
      });
    });
  }

  private normalizeToSearchText(val: any): string {
    if (!val) return "";

    // Array (multi lookup, multi choice, etc.)
    if (Array.isArray(val)) {
      return val.map(v => this.normalizeToSearchText(v)).join(" ");
    }

    // Date object
    if (val instanceof Date) {
      return val.toISOString() + " " + val.toLocaleDateString("ar-EG");
    }

    // Date string
    if (typeof val === "string" && !isNaN(Date.parse(val))) {
      const d = new Date(val);
      return (
        val +
        " " +
        d.toLocaleDateString("en-GB") +
        " " +
        d.toLocaleDateString("ar-EG")
      );
    }

    // Lookup / Image / Complex object
    if (typeof val === "object") {
      const possibleKeys = [
        "Title",
        "ArabicTitle",
        "Arabic_Title",
        "TitleArabic",
        "Name",
        "Url",
        "Description",
        "Value"
      ];

      let text = "";

      possibleKeys.forEach(k => {
        if (val[k]) text += " " + val[k];
      });

      // Fallback: stringify primitive values inside object
      if (!text) {
        try {
          text = Object.values(val)
            .map(v => (typeof v === "string" || typeof v === "number" ? v : ""))
            .join(" ");
        } catch { }
      }

      return text;
    }

    // String / Number
    return val.toString();
  }

  // Render search component in target div (similar to SocialComponent pattern)
  private renderSearchComponent = () => {
    const { searchTargetDiv, AllowSearch, searchVariant } = this.props;

    // Only render if search is enabled and target div is specified
    if (AllowSearch !== "true" || !searchTargetDiv) return;

    // Use requestAnimationFrame for better performance
    requestAnimationFrame(() => {
      const container = document.getElementById(searchTargetDiv);
      if (container) {
        const assetsUrl = `${this.baseSiteUrl}`;
        const searchIconUrl = `${assetsUrl}/Assets/DubaiHealth/images/search.svg`;

        // Only re-render if the container is empty or if it's the first render
        if (!container.hasChildNodes() || !this.searchComponentRendered) {
          ReactDOM.render(
            <SearchComponent
              searchValue={this.state.searchValue}
              onSearchChange={this.handleSearchChange}
              onSearchSubmit={this.handleSearchSubmit}
              isArabic={this.state.isArabic}
              searchIconUrl={searchIconUrl}
              variant={searchVariant || 'default'}
            />,
            container
          );
          this.searchComponentRendered = true;
        } else {
          // Update existing search component without full re-render
          const searchInput = container.querySelector('input[type="search"]') as HTMLInputElement;
          if (searchInput && searchInput.value !== this.state.searchValue) {
            searchInput.value = this.state.searchValue;
          }
        }
      } else {
        console.warn(`Search container with ID '${searchTargetDiv}' not found in DOM`);
      }
    });
  };

  private renderDateFilterElement = () => {
    const { selectedDay, showCalendar, isArabic } = this.state;

    // Calculate calendar position with boundary checking (same logic as updateCalendarPosition)
    const getCalendarPosition = () => {
      const trigger =
        (document.querySelector('.dl-DatePicker') as HTMLElement | null) ||
        (document.querySelector(`.${styles.eventsDateFilter}`) as HTMLElement | null);
      if (trigger) {
        const rect = trigger.getBoundingClientRect();
        const estimatedCalendarHeight = 400; // Estimated height (will be refined by updateCalendarPosition)
        const estimatedCalendarWidth = 350;
        const gap = 10; // Reduced gap for closer positioning
        const padding = 16;

        // For position:fixed, use window.innerHeight (viewport height)
        const viewportHeight = window.innerHeight;
        const viewportWidth = window.innerWidth;

        const maxTop = viewportHeight - estimatedCalendarHeight - padding;
        const maxLeft = viewportWidth - estimatedCalendarWidth - padding;
        const minLeft = padding;

        const spaceBelow = viewportHeight - rect.bottom - padding;
        const spaceAbove = rect.top - padding;
        const spaceRight = viewportWidth - rect.right - padding;
        const spaceLeft = rect.left - padding;

        const centerAlignedTop = rect.top + rect.height / 2 - estimatedCalendarHeight / 2;
        let top = rect.bottom + gap;
        let left = rect.left + rect.width / 2 - estimatedCalendarWidth / 2;

        if (spaceBelow >= estimatedCalendarHeight) {
          top = rect.bottom + gap;
          left = rect.left + rect.width / 2 - estimatedCalendarWidth / 2;
        } else if (spaceAbove >= estimatedCalendarHeight) {
          top = rect.top - estimatedCalendarHeight - gap;
          left = rect.left + rect.width / 2 - estimatedCalendarWidth / 2;
        } else if (spaceRight >= estimatedCalendarWidth) {
          top = centerAlignedTop;
          left = rect.right + gap;
        } else if (spaceLeft >= estimatedCalendarWidth) {
          top = centerAlignedTop;
          left = rect.left - estimatedCalendarWidth - gap;
        } else {
          top = rect.bottom + gap;
          left = rect.left + rect.width / 2 - estimatedCalendarWidth / 2;
        }

        top = Math.max(padding, Math.min(top, maxTop));
        left = Math.max(minLeft, Math.min(left, maxLeft));

        return { top: Math.round(top), left: Math.round(left) };
      }
      return { top: 0, left: 0 };
    };

    const position = showCalendar ? getCalendarPosition() : { top: 0, left: 0 };

    return (
      <div style={{ position: "relative", marginBottom: "16px" }}>
        <div className={`eventsDateFilter ${styles.eventsDateFilter}`} style={{ color: "#1e3a8a", fontWeight: 600 }}>
          <svg
            width="21"
            height="21"
            viewBox="0 0 21 21"
            fill="none"
            xmlns="http://www.w3.org/2000/svg"
            onClick={this.handleSvgClick}
            style={{ cursor: "pointer", marginRight: "8px" }}
          >
            <path d="M7.16663 2.16669V5.50002" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M13.8334 2.16669V5.50002" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
            <path
              d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z"
              stroke="#002F70"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
            <path d="M3 8.83331H18" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
          </svg>

          <span className="dl-DatePicker"
            onClick={this.handleSvgClick}
            style={{ cursor: "pointer", color: "#002F70", fontWeight: 600, fontSize: "14px" }}
          >
            {this.formatSelectedDate(selectedDay)}
            <i
              className="fa fa-chevron-down"
              style={{
                fontSize: "12px",
                marginLeft: isArabic ? "0" : "6px",
                marginRight: isArabic ? "6px" : "0",
              }}
            />
          </span>
        </div>

        {/* Render calendar to document.body using Portal - allows scrolling and prevents clipping */}
        {showCalendar && ReactDOM.createPortal(
          <div
            ref={this.calendarRef}
            className="dahc-calendar-container"
            style={{
              position: 'fixed',
              top: `${position.top}px`,
              left: `${position.left}px`,
              zIndex: 10000,
              pointerEvents: 'none', // Allow scrolling through container
              opacity: 0 // Hide initially until position is calculated to prevent "jump"
            }}
          >
            <div
              dir={isArabic ? "rtl" : "ltr"}
              className="dahc-calendar-wrapper"
              style={{
                pointerEvents: 'auto' // Make calendar itself interactive
              }}
            >
              {this.renderCustomCalendar()}
            </div>
          </div>,
          document.body
        )}
      </div>
    );
  };

  private unmountCustomDateFilter = () => {
    if (this.dateFilterContainer && this.dateFilterRendered) {
      ReactDOM.unmountComponentAtNode(this.dateFilterContainer);
      this.dateFilterRendered = false;
    }
    this.dateFilterContainer = null;
  };

  private renderCustomDateFilter = () => {
    const { dateFilterTargetDiv, EnableDateFilter } = this.props;

    if (EnableDateFilter !== "true" || !dateFilterTargetDiv) {
      this.unmountCustomDateFilter();
      return;
    }

    requestAnimationFrame(() => {
      const container = document.getElementById(dateFilterTargetDiv);
      if (container) {
        this.dateFilterContainer = container;
        ReactDOM.render(this.renderDateFilterElement(), container);
        this.dateFilterRendered = true;
      } else {
        console.warn(`Date filter container with ID '${dateFilterTargetDiv}' not found in DOM`);
        this.unmountCustomDateFilter();
      }
    });
  };



  private resolveImageUrl(item: any, fieldName: string): string {
    const baseUrl = `${this.props.context.pageContext.site.absoluteUrl}${this.props.siteRoot}`;
    const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;

    let value = item[fieldName];
    if (!value) return "";
    if (fieldName.includes(".")) return "";

    // 1) إذا كان JSON مثل RenderListDataAsStream (Photos, Customized…)
    if (typeof value === "object" && value.fileName) {
      const id = item.ID || item.Id;
      return `${baseUrl}/Lists/${listName}/Attachments/${id}/${value.fileName}`;
    }

    // 2) إذا كان JSON محفوظ داخل النص
    if (typeof value === "string" && value.includes("{") && value.includes("fileName")) {
      try {
        const obj = JSON.parse(value);
        if (obj.fileName) {
          const id = item.ID || item.Id;
          return `${baseUrl}/Lists/${listName}/Attachments/${id}/${obj.fileName}`;
        }
      } catch { }
    }

    // 3) إذا كان من نوع URL Field (Object)
    if (typeof value === "object" && value.Url) {
      return value.Url;
    }

    // 4) إذا كان نص URL جاهز
    if (typeof value === "string" && value.startsWith("http")) {
      return value;
    }
    if (typeof value === "string") {
      return value;
    }

    return "";
  }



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
    // const monthsLongEN = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    const monthsAR = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];

    const day = dt.getDate();
    const month = dt.getMonth();
    const year = dt.getFullYear();
    const day2 = two(day);
    const month2 = two(month + 1);

    let hours = dt.getHours();
    const minutes = two(dt.getMinutes());
    const ampm = hours >= 12 ? "PM" : "AM";
    const ampmAr = hours >= 12 ? "م" : "ص";
    const hour12 = hours % 12 || 12;
    const hour12_2 = two(hour12);

    // Base outputs
    let outDate = "";
    let outTime = "";
    let outFull = "";

    const f = this.props.dateFormat || "dd-MM-yyyy";

    // ----------- FORMAT HANDLING -----------
    switch (f) {

      case "dd-MM-yyyy": {
        outDate = `${day2}-${month2}-${year}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }

      case "MM/dd/yyyy": {
        outDate = `${month2}/${day2}/${year}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }

      case "yyyy-MM-dd": {
        outDate = `${year}-${month2}-${day2}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }

      case "dd-MON-YYYY": {
        const monthName = isArabic ? monthsAR[month] : monthsShortEN[month];
        outDate = `${day} ${monthName} ${year}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }

      case "MMM d, yyyy": {
        const monthName = isArabic ? monthsAR[month] : monthsShortEN[month];
        outDate = `${monthName} ${day}, ${year}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }

      case "dd-MMM-yyyy hh:mm a":
      case "dd-MMM-yyyy hh:mm a (single)": {
        const monthName = isArabic ? monthsAR[month] : monthsShortEN[month];
        outFull = `${day} ${monthName} ${year} ${hour12}:${minutes} ${isArabic ? ampmAr : ampm}`;

        // If "(single)" → return everything inside date only
        if (f.includes("(single)")) {
          if (isArabic) outFull = toArabic(outFull);
          return { date: outFull, time: "", full: outFull };
        }

        outDate = `${day} ${monthName} ${year}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }

      default: {
        // fallback (dd-MM-yyyy)
        outDate = `${day2}-${month2}-${year}`;
        outTime = `${hour12_2}:${minutes} ${isArabic ? ampmAr : ampm}`;
        break;
      }
    }

    // ----------- FULL FORMAT (date + time) -----------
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
  private isHtmlContent(value: any): boolean {
    if (typeof value !== "string") return false;

    // Detect real HTML tags (ul, li, p, div, br, etc.)
    return /<\/?[a-z][\s\S]*>/i.test(value);
  }

  private translateFilterLabel(label: string): string {
    const raw = String(label || '').trim();
    if (!raw) return raw;
    const isArabic = !!this.state.isArabic;
    if (!isArabic) return raw;

    const key = raw.toLowerCase();
    const map: Record<string, string> = {
      qualification: 'المؤهل',
      sector: 'القطاع',
      evaluation: 'التقييم',
      category: 'الفئة',
      department: 'الإدارة',
      grade: 'الدرجة',
      nationality: 'الجنسية',
      jobtitle: 'المسمى الوظيفي'
    };

    return map[key] || raw;
  }


  private renderTemplate(template: string, item: any): string {
    const excludedFields = ["Photos", "Image", "CoverImage", "ImageUrl", "photo", "image", "coverimage"];

    if (!template) return "";
    let output = template;

    // ✅ Handle {{#each FieldName}} loops for array fields (e.g., {{#each Attachments}})
    // This must run before field replacement so that nested {{field}} placeholders work correctly
    output = output.replace(
      /\{\{#each\s+(\w+)\}\}([\s\S]*?)\{\{\/each\}\}/g,
      (_m, fieldName, inner) => {
        // Get the field value from item
        const fieldValue = item[fieldName];

        // If field is an array, loop through it
        if (Array.isArray(fieldValue) && fieldValue.length > 0) {
          const itemsHtml = fieldValue
            .map((arrayItem: any) => {
              // For each item in the array, recursively render the inner template
              // This allows nested {{field}} placeholders to work
              return this.renderTemplate(inner, arrayItem);
            })
            .join("");
          return itemsHtml;
        }

        // If field doesn't exist or is empty, return empty string
        return "";
      }
    );

    // ✅ Handle {{#if FieldName}} conditionals
    output = output.replace(
      /\{\{#if\s+([^}]+)\}\}([\s\S]*?)\{\{\/if\}\}/g,
      (_m, cond, inner) => {
        // Check if condition field exists and is truthy
        const fieldValue = item[cond.trim()];
        const isTruthy = fieldValue !== null &&
          fieldValue !== undefined &&
          fieldValue !== "" &&
          fieldValue !== false &&
          !(Array.isArray(fieldValue) && fieldValue.length === 0);
        return isTruthy ? inner : "";
      }
    );
    const assetsUrl = `${this.baseSiteUrl}`;

    const normalizeImageValueToUrl = (imgValue: any): string => {
      if (!imgValue) return "";

      // If Modern Image JSON stored as string
      if (typeof imgValue === "string" && imgValue.includes("serverRelativeUrl")) {
        try {
          const img = JSON.parse(imgValue);
          if (img?.serverUrl && img?.serverRelativeUrl) {
            return img.serverUrl + img.serverRelativeUrl;
          }
        } catch (e) { }
      }

      // Absolute for server-relative URL
      if (typeof imgValue === "string" && imgValue.startsWith("/")) {
        return `${window.location.origin}${imgValue}`;
      }

      return typeof imgValue === "string" ? imgValue : "";
    };

    const normalizedPhotosUrl = normalizeImageValueToUrl(item?.Photos || item?.Customize);

    Object.keys(item).forEach((key) => {
      let value: any = item[key];

      const escapedKey = key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const keyVariations = [
        key,
        key.replace(/ /g, "_"),
        key.replace(/ /g, ""),
        key.replace(/_x0020_/gi, "_"),
        key.replace(/_x0020_/gi, ""),
        key.replace(/\//g, "_x002f_"),
        key.replace(/-/g, "_x002d_"),
        key.replace(/\./g, "_x002e_")
      ];

      // Default text if empty
      if (value === null || value === undefined || value === "") {
        value = this.props.defaultFieldText || (this.state.isArabic ? "لا يوجد بيانات" : "N/A");
      }

      // Support template tokens with simple filters: {{Field|raw}} and {{Field|text}}
      // - raw: keep html as-is
      // - text: strip html
      const replaceWithFilters = (v: any): void => {
        const rawString = v == null ? '' : String(v);
        const asRaw = rawString;
        const asText = this.stripHtmlTags(rawString);

        keyVariations.forEach(kv => {
          const esc = kv.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          output = output.replace(new RegExp(`{{${esc}\\|raw}}`, 'g'), asRaw);
          output = output.replace(new RegExp(`{{${esc}\\|text}}`, 'g'), asText);
        });
      };
      if (value && typeof value === "string") {
        // ISO format (2025-10-27T...)
        // -------------------------
        // DATE + TIME HANDLING
        // -------------------------
        if (value && typeof value === "string" && /\d{4}-\d{2}-\d{2}T/.test(value)) {
          const { date, time, full } = this.formatDateTimeUniversal(value);

          keyVariations.forEach(v => {
            const esc = v.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

            output = output.replace(new RegExp(`{{${esc}_date}}`, "g"), date);
            output = output.replace(new RegExp(`{{${esc}_time}}`, "g"), time);
            output = output.replace(new RegExp(`{{${esc}_full}}`, "g"), full);
            // Also replace the base token (e.g. {{CommentTime}}) so templates don't show the raw placeholder.
            output = output.replace(new RegExp(`{{${esc}}}`, "g"), full);
          });

          return;
        }


        // Short format like 08-10-2025 or 8/10/2025
        if (/^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$/.test(value)) {
          if (this.state.isArabic && !this.shouldExcludeFromArabicTranslation(key, value) && !this.isHtmlContent(value) && !excludedFields.includes(key)) {

            value = this.toArabicNumerals(value);
          }
        }
      }

      // Handle Image fields
      if (value && typeof value === "object" && value.Url) {
        // Use the actual URL
        const imgUrl = value.Url || assetsUrl + "/Assets/DubaiHealth/images/default-thumb.png";
        output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), imgUrl);
        return;
      }


      if (typeof value === "object" && value !== null) {
        if (Array.isArray(value)) {
          // Multi-lookup field
          value = value.map(v => v?.Title || v?.Name || v?.Label || v?.Id || "").join(", ");
        }
        // Check for hyperlink field (has Url property)
        else if (value.Url) {
          value = value.Url;
        }
        else if (value?.Title) {
          // Regular lookup field (Arabic or English)
          const arabicVal =
            value.ArabicTitle ||
            value.Arabic_Title ||
            value.TitleArabic ||
            value.ArabicName ||
            value.Arabic_Name;

          value = this.state.isArabic && arabicVal ? arabicVal : value.Title;
        } else if (value?.Id && item[key + "Id"]) {
          // Fallback: maybe only Id came through
          const relatedTitle = item[key + "Title"] || ""; // SharePoint sometimes gives extra property
          value = relatedTitle || value.Id.toString();
        } else {
          value = "";
        }
      }


      // -------------------------
      // 🔥 SMART RICH TEXT HANDLING (FIXED)
      // -------------------------
      if (typeof value === "string" && value) {

        const isRichTextEnabled = this.props.enableRichText === "true";
        const richTextFields = this.props.richTextFields || [];

        const isExplicitRichText =
          richTextFields.length > 0 && richTextFields.includes(key);

        const containsHtml = this.isHtmlContent(value);

        // ✅ KEEP HTML
        if ((isRichTextEnabled && isExplicitRichText) || containsHtml) {
          const tempDiv = document.createElement("div");
          tempDiv.innerHTML = value;
          value = tempDiv.innerHTML; // keep tags
        }
        // ❌ STRIP HTML
        else {
          value = this.stripHtmlTags(value);
        }
      }

      // Replace filtered tokens after we've normalized rich text handling for this key.
      replaceWithFilters(value);


      if (/^(image|photo|customized|cover|photos)/i.test(key)) {
        // Use pre-normalized photo/customize value without mutating the item.
        if ((key === "Photos" || key === "Customize") && normalizedPhotosUrl) {
          output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), normalizedPhotosUrl);
          return;
        }
        const imgUrl = this.resolveImageUrl(item, key) || `${assetsUrl}/Assets/DubaiHealth/images/default-thumb.png`;
        output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), imgUrl);
        return;
      }


      // If image field is empty or null
      if (key.toLowerCase().includes("image")) {
        const defaultImg = value ? value : assetsUrl + "/Assets/DubaiHealth/images/default-thumb.png";
        output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), defaultImg);
        return;
      }
      // ✅ Convert numeric values to Arabic numerals if in Arabic mode
      // ✅ Convert numeric and date-like values to Arabic numerals when in Arabic mode
      // ✅ Skip translation for excluded fields (like IDs used in URLs)
      if (this.state.isArabic && !this.shouldExcludeFromArabicTranslation(key, value) && !this.isHtmlContent(value)) {
        if (typeof value === "number" || /^[0-9]+(\.[0-9]+)?$/.test(value)) {
          // Pure number
          value = this.toArabicNumerals(value);
        } else if (typeof value === "string") {
          // Check if it looks like a date: dd-mm-yyyy or yyyy-mm-dd
          if (/^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$/.test(value.trim())) {
            value = this.toArabicNumerals(value);
          } else {
            // Mixed string containing numbers (like "Room 12" or "Oct 08, 2025")
            value = value.replace(/[0-9]/g, d => this.toArabicNumerals(d));
          }
        }
      }

      // Default replacement
      output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), value ?? "");

      // Default replacement
      // output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), value ?? "");
    });
    // ✅ Add this before "return output;" in renderTemplate()
    if (this.props.enableBlankTarget === "true" && this.props.blankTargetField) {
      const fieldName = this.props.blankTargetField;

      try {
        // Check if field value is truthy (true, 'true', 1, etc.)
        const isExternal = item[fieldName] === true ||
          item[fieldName] === "true" ||
          item[fieldName] === 1 ||
          item[fieldName] === "Yes";

        if (isExternal) {
          // Add target="_blank" and rel="noopener noreferrer" to all <a> tags
          output = output.replace(
            /<a\s+(?![^>]*\btarget=)[^>]*>/gi,
            (match) => match.replace(">", ' target="_blank" rel="noopener noreferrer">')
          );
        }
      } catch (err) {
        console.warn(`Error handling blankTarget for field '${fieldName}':`, err);
      }
    }

    const replaceLooseToken = (token: string, v: any): void => {
      const value = (v === null || v === undefined) ? "" : String(v);
      const escaped = token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      output = output.replace(new RegExp(`\\{\\{\\s*${escaped}\\s*\\}\\}`, "g"), value);
    };

    replaceLooseToken("ChangedValue", item?.ChangedValue);
    replaceLooseToken("ChangedField", item?.ChangedField);
    replaceLooseToken("UpdatedBy", item?.UpdatedBy);
    replaceLooseToken("Created_full", item?.Created_full);
    replaceLooseToken("HistoryDate_full", item?.HistoryDate_full);

    // Arabic token fallbacks for patterns like {{Field.ArabicTitle}} even when the data isn't a lookup object.
    if (this.state.isArabic) {
      const getArabicAliases = (): Record<string, string> => {
        try {
          const raw = String((this.props as any)?.arabicFieldAliasesJson || '').trim();
          if (!raw) return {};
          const parsed = JSON.parse(raw);
          if (!parsed || typeof parsed !== 'object') return {};
          const out: Record<string, string> = {};
          Object.keys(parsed).forEach((k) => {
            const key = String(k || '').trim();
            const v = (parsed as any)[k];
            const val = String(v || '').trim();
            if (key && val) out[key] = val;
          });
          return out;
        } catch {
          return {};
        }
      };

      const arabicAliases = getArabicAliases();
      const resolveArabicToken = (baseField: string): string => {
        const f = String(baseField || '').trim();
        if (!f) return '';

        // 0) Explicit alias mapping (clean field -> real Arabic internal name)
        try {
          const aliasKeyCandidates = [f, f.toLowerCase()];
          for (const ak of aliasKeyCandidates) {
            const mapped = arabicAliases?.[ak] || arabicAliases?.[String(ak).toUpperCase?.() as any];
            if (mapped) {
              const v = item?.[mapped];
              if (v !== null && v !== undefined && String(v).trim() !== '') return String(v);
            }
          }
        } catch {
          // ignore
        }

        // 0.5) Heuristic: try to find an Arabic field in the item whose internal name is encoded
        // (e.g. Job_x0020_Title_x003a__x0020_Ara) and relates to the base field.
        try {
          const normalizeForMatch = (s: string): string => {
            return String(s || '')
              .replace(/_x[0-9a-f]{4}_/gi, '_')
              .replace(/[^a-z0-9]+/gi, '_')
              .replace(/_+/g, '_')
              .toLowerCase()
              .trim();
          };

          const baseNorm = normalizeForMatch(f);
          const baseParts = baseNorm.split('_').filter(Boolean);

          const keys = Object.keys(item || {});
          const scored: Array<{ key: string; score: number; val: any }> = [];

          for (const k of keys) {
            const v = item?.[k];
            if (v === null || v === undefined || String(v).trim() === '') continue;
            const kn = normalizeForMatch(k);

            // must look like an Arabic field
            const looksArabic = /(^|_)(ara|arab|ar)(_|$)/i.test(kn);
            if (!looksArabic) continue;

            // score based on how many base parts are present
            let score = 0;
            let matchedParts = 0;
            for (const p of baseParts) {
              if (p && kn.includes(p)) {
                matchedParts += 1;
                score += 2;
              }
            }

            // If nothing matched the base field at all, don't consider this key.
            if (matchedParts === 0) continue;

            // bonus for explicit "arabic" substring
            if (kn.includes('arabic')) score += 3;
            // bonus if key contains title-ish
            if (kn.includes('title')) score += 1;

            if (score > 0) scored.push({ key: k, score, val: v });
          }

          if (scored.length > 0) {
            scored.sort((a, b) => b.score - a.score);
            return String(scored[0].val);
          }
        } catch {
          // ignore
        }

        const candidates = [
          `${f}.ArabicTitle`,
          `${f}.Arabic_Title`,
          `${f}.TitleArabic`,
          `${f}.ArabicName`,
          `${f}.Arabic_Name`,
          `Arabic${f}`,
          `Arabic_${f}`,
          `${f}Arabic`,
          `${f}_Arabic`
        ];
        for (const c of candidates) {
          const v = item?.[c];
          if (v !== null && v !== undefined && String(v).trim() !== '') return String(v);
        }
        return '';
      };

      output = output.replace(/\{\{\s*([A-Za-z0-9_]+)\.(ArabicTitle|Arabic_Title|TitleArabic|ArabicName|Arabic_Name)\s*\}\}/g, (_m, base) => {
        const v = resolveArabicToken(String(base || ''));
        return v;
      });
    }

    // Avoid rendering unresolved {{...}} tokens literally.
    output = output.replace(/\{\{[^}]+\}\}/g, "");

    return output;
  }

  private get baseSiteUrl(): string {
    const currentUrl = this.props.context.pageContext.site.absoluteUrl;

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
      // console.log(`${url.origin}${basePath}`)
      // Return origin + basePath
      return `${url.origin}${basePath}`;
    } catch (error) {
      console.error('[baseSiteUrl] Error parsing URL:', error);

      // Fallback: manually strip /English or /Arabic and everything after
      // We use regex to strip case-insensitive
      return currentUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
    }
  }

  // Helper function to get English site URL from current site URL
  private getEnglishSiteUrl(): string {
    // Use web.absoluteUrl to get the current subsite, not the site collection root
    const currentUrl = this.props.context.pageContext.web.absoluteUrl;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex === -1) {
        // No language segment found, append /English
        return `${url.origin}/${pathSegments.join('/')}/English`;
      }

      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';

      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[DahcNetwaysDynamicListing] Error parsing URL:', error);
      // Fallback: replace /Arabic with /English
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }
  private handleLookupChange = (field: string, value: string) => {
    this.setState(prev => ({
      ignoreUrlFilter: true,
      selectedLookupFilter: {
        ...prev.selectedLookupFilter,
        [field]: value
      },
      currentPage: 1
    }));
  };


  private renderLookupFilters() {
    const { lookupFieldFilters, lookupSourceLists } = this.props;
    const { lookupOptions, selectedLookupFilter, isArabic } = this.state;

    if (!lookupFieldFilters || lookupFieldFilters.length === 0) return null;

    // --- Group lookup options by source ---
    let groupedOptions: any = {};
    if (!Array.isArray(lookupOptions)) {
      groupedOptions = lookupOptions;
    } else {
      groupedOptions = lookupFieldFilters.reduce((acc: any, field, index) => {
        const sourceList = lookupSourceLists?.[index];
        const matchedItems = lookupOptions.filter(
          (opt: any) => opt.source?.toLowerCase() === sourceList?.toLowerCase()
        );
        acc[field] = matchedItems;
        return acc;
      }, {});
    }
    const useCardFiltersTemplate =
      this.normalizeBool(this.props.manyDropDownInOne) ||
      this.normalizeBool(this.props.useFiltersSidebarLayout);

    if (useCardFiltersTemplate) {
      const instanceKey = this.getWebPartInstanceKey();

      let html = `
  <div class="dl-filters-card" id="dl-filters-${instanceKey}">
    <div class="dl-filters-header">

      <div class="dl-filters-title">
        <span class="dl-filters-icon">      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
<path d="M21.25 12.0018H8.895M4.534 12.0018H2.75M4.534 12.0018C4.534 11.4237 4.76368 10.8692 5.17251 10.4604C5.58134 10.0515 6.13583 9.82184 6.714 9.82184C7.29217 9.82184 7.84666 10.0515 8.25549 10.4604C8.66432 10.8692 8.894 11.4237 8.894 12.0018C8.894 12.58 8.66432 13.1345 8.25549 13.5433C7.84666 13.9522 7.29217 14.1818 6.714 14.1818C6.13583 14.1818 5.58134 13.9522 5.17251 13.5433C4.76368 13.1345 4.534 12.58 4.534 12.0018ZM21.25 18.6088H15.502M15.502 18.6088C15.502 19.1871 15.2718 19.7423 14.8628 20.1512C14.4539 20.5601 13.8993 20.7898 13.321 20.7898C12.7428 20.7898 12.1883 20.5592 11.7795 20.1503C11.3707 19.7415 11.141 19.187 11.141 18.6088M15.502 18.6088C15.502 18.0305 15.2718 17.4764 14.8628 17.0675C14.4539 16.6586 13.8993 16.4288 13.321 16.4288C12.7428 16.4288 12.1883 16.6585 11.7795 17.0674C11.3707 17.4762 11.141 18.0307 11.141 18.6088M11.141 18.6088H2.75M21.25 5.39484H18.145M13.784 5.39484H2.75M13.784 5.39484C13.784 4.81667 14.0137 4.26218 14.4225 3.85335C14.8313 3.44452 15.3858 3.21484 15.964 3.21484C16.2503 3.21484 16.5338 3.27123 16.7983 3.38079C17.0627 3.49034 17.3031 3.65092 17.5055 3.85335C17.7079 4.05578 17.8685 4.2961 17.9781 4.56059C18.0876 4.82508 18.144 5.10856 18.144 5.39484C18.144 5.68113 18.0876 5.9646 17.9781 6.22909C17.8685 6.49358 17.7079 6.7339 17.5055 6.93634C17.3031 7.13877 17.0627 7.29935 16.7983 7.4089C16.5338 7.51846 16.2503 7.57484 15.964 7.57484C15.3858 7.57484 14.8313 7.34517 14.4225 6.93634C14.0137 6.52751 13.784 5.97302 13.784 5.39484Z" stroke="#002F70" stroke-width="1.5" stroke-miterlimit="10" stroke-linecap="round"/>
</svg></span>
        <span>${isArabic ? 'الفلاتر' : 'Filters'}</span>
      </div>
      <button type="button" class="dl-filters-clear-all" id="dl-filters-clear-${instanceKey}">${isArabic ? 'مسح الكل' : 'Clear All'}</button>
    </div>
    <div class="dl-filters-body">
  `;

      lookupFieldFilters.forEach((field) => {
        const sectionId = field.replace(/\s+/g, '');
        const options = groupedOptions[field] || [];
        const displayFieldName = this.translateFilterLabel(field);

        const selectedRaw = selectedLookupFilter?.[field];
        const selectedSet = new Set(
          (Array.isArray(selectedRaw) ? selectedRaw : selectedRaw ? [selectedRaw] : [])
            .map((v: any) => String(v))
        );

        const isOpenByDefault = selectedSet.size > 0;

        html += `
      <div class="dl-filter-section" data-field="${field}">
        <button type="button" class="dl-filter-section-toggle" data-section="${sectionId}" aria-expanded="${isOpenByDefault ? 'true' : 'false'}">
          <span class="dl-filter-section-title">${displayFieldName}</span>
          <span class="dl-filter-section-chevron"></span>
        </button>
        <div class="dl-filter-section-content" id="dl-filter-${instanceKey}-${sectionId}" style="display:${isOpenByDefault ? 'block' : 'none'};">
          <div class="dl-filter-options">
            ${options.map((opt: any) => `
              <label class="dl-filter-option">
                <input type="checkbox" value="${opt.id}" class="dl-filter-checkbox" data-field="${field}" ${selectedSet.has(String(opt.id)) ? 'checked' : ''}>
                <span class="dl-filter-option-text">${opt.title}</span>
              </label>
            `).join('')}
          </div>
        </div>
      </div>
        `;
      });

      html += `
    </div>
  </div>
      `;

      this.setState({ dropdownFilterTemplates: html }, () => {
        setTimeout(() => {
          const wrappers = Array.from(document.querySelectorAll(`#dl-filters-${instanceKey}`)) as HTMLElement[];
          if (!wrappers || wrappers.length === 0) return;

          wrappers.forEach((wrapper) => {
            if (wrapper.getAttribute('data-bound') === 'true') return;
            wrapper.setAttribute('data-bound', 'true');

            wrapper.addEventListener('click', (e: any) => {
              const target = e.target as HTMLElement;

              const toggleBtn = target.closest('.dl-filter-section-toggle') as HTMLElement | null;
              if (toggleBtn) {
                const section = toggleBtn.getAttribute('data-section');
                if (!section) return;
                const contentEl = wrapper.querySelector(`#dl-filter-${instanceKey}-${section}`) as HTMLElement | null;
                if (!contentEl) return;

                const currentDisplay = window.getComputedStyle(contentEl).display;
                const isVisible = currentDisplay !== 'none';
                contentEl.style.display = isVisible ? 'none' : 'block';
                toggleBtn.setAttribute('aria-expanded', isVisible ? 'false' : 'true');
                return;
              }
            });

            const clearAllBtn = wrapper.querySelector(`#dl-filters-clear-${instanceKey}`) as HTMLElement | null;
            if (clearAllBtn) {
              clearAllBtn.addEventListener('click', () => {
                wrapper.querySelectorAll('.dl-filter-checkbox').forEach((el: any) => {
                  (el as HTMLInputElement).checked = false;
                });
                this.setState({ ignoreUrlFilter: true, selectedLookupFilter: {}, currentPage: 1 }, () => {
                  this.loadItems?.();
                });
              });
            }

            wrapper.addEventListener('change', (e: any) => {
              const target = e.target as HTMLElement;
              if (!(target instanceof HTMLInputElement)) return;
              if (!target.classList.contains('dl-filter-checkbox')) return;

              const field = target.getAttribute('data-field');
              if (!field) return;

              const selectedValues = Array.from(
                wrapper.querySelectorAll(`.dl-filter-checkbox[data-field="${field}"]:checked`)
              ).map((el: any) => String((el as HTMLInputElement).value));

              this.setState(prev => ({
                ignoreUrlFilter: true,
                selectedLookupFilter: {
                  ...(prev.selectedLookupFilter || {}),
                  [field]: selectedValues.length > 0 ? selectedValues : []
                },
                currentPage: 1
              }), () => {
                this.loadItems?.();
              });
            });
          });
        }, 100);
      });

      return;
    }

    // --- Build pure HTML string ---
    let html = `<div class="lookup-filters row">`;

    lookupFieldFilters.forEach(field => {
      const safeFieldId = String(field).replace(/[^a-zA-Z0-9_-]/g, "");
      const displayFieldName = this.translateFilterLabel(field);
      html += `
      <div class="lookup-filter-group col-md-4" style="margin-bottom:10px;">
        <label for="lookup-${safeFieldId}" style="display:block;font-weight:600;margin-bottom:4px;font-size:14px;color:#002F70;">
          ${isArabic ? `تصفية حسب ${displayFieldName}` : `Filter by ${field}`}
        </label>
        <select 
          id="lookup-${safeFieldId}" 
          class="lookup-select" 
          data-field="${field}"
          style="width:100%;padding:6px 8px;border-radius:12px;border:1px solid #ccc;"
        >
          <option value="">${isArabic ? "الكل" : "All"}</option>
          ${groupedOptions[field]?.map((opt: any) =>
        `<option value="${opt.id}" ${selectedLookupFilter?.[field] == opt.id ? "selected" : ""}>${opt.title.trim()}</option>`
      ).join("")}
        </select>
      </div>`;
    });

    html += `</div>`;

    // --- Save HTML and attach events ---
    this.setState({ dropdownFilterTemplates: html }, () => {
      setTimeout(() => {
        lookupFieldFilters.forEach(field => {
          const safeFieldId = String(field).replace(/[^a-zA-Z0-9_-]/g, "");
          const selectEl = document.getElementById(`lookup-${safeFieldId}`) as HTMLSelectElement;
          if (selectEl) {
            selectEl.addEventListener("change", (e: any) => {
              this.handleLookupChange(field, e.target.value);
            });
          }
        });
      }, 100); // slight delay to ensure DOM is ready
    });
  }
  private parseDateValue(val: string): Date {
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    val = val.trim();

    if (/^today$/i.test(val)) return today;

    const match = val.match(/^(?:today)?\s*([+-]\d+)$/i);
    if (match) {
      const offset = parseInt(match[1], 10);
      const d = new Date(today);
      d.setDate(today.getDate() + offset);
      return d;
    }

    // ISO date or datetime
    if (/^\d{4}-\d{2}-\d{2}(T.*)?$/.test(val)) {
      const d = new Date(val);
      d.setHours(0, 0, 0, 0);
      return d;
    }

    return today;
  }



  private normalizeBool(val: any): boolean {
    if (typeof val === "string") {
      return val.toLowerCase() === "true";
    }
    return !!val;
  }
  private parseFilterLine(line: string): { field: string, value: string, op: string } {
    const OP_MAP = [
      { regex: />=/, op: ">=" },
      { regex: /<=/, op: "<=" },
      { regex: /!=/, op: "!=" },
      { regex: /\bnot contains\b/i, op: "not contains" },
      { regex: /\bcontains\b/i, op: "contains" },
      { regex: /\bbetween\b/i, op: "between" },
      { regex: />/, op: ">" },
      { regex: /</, op: "<" },
      { regex: /=/, op: "=" }
    ];

    for (const rule of OP_MAP) {
      if (rule.regex.test(line)) {
        const [field, value] = line.split(rule.regex);
        return {
          field: field.trim(),
          value: value.trim(),
          op: rule.op
        };
      }
    }

    return { field: "", value: "", op: "" };
  }
  private normalizeValue(val: any): any {

    if (val == null || val === "") return null;

    // ----- NEW: handle Today, Today+X, Today-X -----
    if (typeof val === "string") {
      const lower = val.toLowerCase();

      // Case 1: exactly "today"
      if (lower === "today") {
        return this.parseDateValue("today");
      }

      // Case 2: today +7 , today-3 …
      const match = lower.match(/^today\s*([+-]\d+)$/);
      if (match) {
        return this.parseDateValue(match[0]);
      }
    }

    // SharePoint object formats
    if (typeof val === "object" && val.dateTime) return new Date(val.dateTime);
    if (typeof val === "object" && val.value) return new Date(val.value);

    // SharePoint "1;#date"
    if (typeof val === "string" && val.includes(";#"))
      val = val.split(";#")[1];

    // ISO Date
    if (typeof val === "string" && /^\d{4}-\d{2}-\d{2}/.test(val)) {
      const d = new Date(val);
      d.setHours(0, 0, 0, 0);
      return d;
    }

    // Number
    if (!isNaN(Number(val))) return Number(val);

    // Normal string
    return val.toString().trim().toLowerCase();
  }

  private compareValues(itemVal: any, filterVal: any, op: string): boolean {

    switch (op) {
      case "=":
        return itemVal == filterVal;

      case "!=":
        return itemVal != filterVal;

      case "contains":
        return itemVal?.toString().includes(filterVal);

      case "not contains":
        return !itemVal?.toString().includes(filterVal);

      case ">":
        return itemVal > filterVal;

      case "<":
        return itemVal < filterVal;

      case ">=":
        return itemVal >= filterVal;

      case "<=":
        return itemVal <= filterVal;

      case "between":
        return itemVal >= filterVal[0] && itemVal <= filterVal[1];

      default:
        return true;
    }
  }
  private applyDynamicFilters(items: any[], listNameLower?: string): any[] {
    let filtered = items;

    const ln = String(listNameLower || '').trim().toLowerCase();

    // Apply Case Logs URL filter only when rendering Case Logs
    const urlCaseID = ln === 'case logs' ? this.getCaseIDFromUrl() : null;
    if (urlCaseID !== null) {
      filtered = filtered.filter(item => {
        // Support multiple field name variations
        let itemCaseID =
          item.CaseID || item.CaseId || item.caseID || item.caseId ||
          item.CaseIdId || item.CaseIDId || item.caseIdId || item.caseIDId ||
          item.CustomID || item.CustomId || item.customID || item.customId ||
          item.CaseId?.Id || item.CaseID?.Id || item.caseId?.Id || item.caseID?.Id ||
          item.CustomId?.Id || item.CustomID?.Id || item.customId?.Id || item.customID?.Id;

        if (itemCaseID == null) {
          const keys = Object.keys(item || {});
          const candidateKey = keys.find(k => {
            const lk = String(k).toLowerCase();
            return lk.includes('caseid') || lk.includes('customid');
          });
          if (candidateKey) {
            itemCaseID = (item as any)[candidateKey];
          }
        }

        const itemStr = itemCaseID == null ? '' : String(itemCaseID).trim();
        const itemNum = Number(itemStr);
        if (!Number.isNaN(itemNum) && itemNum === urlCaseID) return true;
        if (itemStr === String(urlCaseID)) return true;
        if (itemStr.includes(String(urlCaseID))) return true;
        return false;
      });
      if (this.shouldDebugLog()) {
        
      }
    }

    // Apply Jobs Logs URL filter only when rendering Jobs Logs
    const urlJobID = ln === 'jobs logs' ? this.getJobIDFromUrl() : null;
    if (urlJobID !== null) {
      filtered = filtered.filter(item => {
        let itemJobID =
          item.JobID || item.JobId || item.jobID || item.jobId ||
          item.JobIDId || item.JobIdId || item.jobIDId || item.jobIdId ||
          item.JobID?.Id || item.JobId?.Id || item.jobID?.Id || item.jobId?.Id;

        if (itemJobID == null) {
          const keys = Object.keys(item || {});
          const candidateKey = keys.find(k => String(k).toLowerCase().includes('jobid'));
          if (candidateKey) {
            itemJobID = (item as any)[candidateKey];
          }
        }

        const itemStr = itemJobID == null ? '' : String(itemJobID).trim();
        const itemNum = Number(itemStr);
        if (!Number.isNaN(itemNum) && itemNum === urlJobID) return true;
        if (itemStr === String(urlJobID)) return true;
        if (itemStr.includes(String(urlJobID))) return true;
        return false;
      });
    }

    // ✅ THEN: Apply filterConditions from props (if any)
    if (!this.props.filterConditions) return filtered;

    const resolvedConditions = this.resolveFilterTokens(this.props.filterConditions);

    const lines = resolvedConditions
      .split("\n")
      .map(l => l.trim())
      .filter(l => l.length > 0);

    const operator = this.props.filterOperator || "AND";

    return filtered.filter(item => {

      const results = lines.map(line => {

        const parsed = this.parseFilterLine(line);
        let itemVal = this.normalizeValue(item[parsed.field]);
        let filterVal = parsed.value;

        if (parsed.op === "between") {
          const parts = filterVal.split(",").map(v => this.normalizeValue(v.trim()));
          return this.compareValues(itemVal, parts, "between");
        }

        filterVal = this.normalizeValue(filterVal);
        return this.compareValues(itemVal, filterVal, parsed.op);
      });

      return operator === "AND"
        ? results.every(Boolean)
        : results.some(Boolean);
    });
  }

  private toEnglishDigits(str: string): string {
    if (!str) return str;
    const ar = '٠١٢٣٤٥٦٧٨٩';
    const en = '0123456789';
    return str.replace(/[\u0660-\u0669]/g, (d) => en[ar.indexOf(d)]);
  }
  render() {
    const {
      tabs,
      selectedTabId,
      // items,
      loadingTabs,
      error,
      currentPage,
      isArabic,
      // selectedDay,
      // pickerValue,
    } = this.state;
    // const getTodayDate = () => {
    //   return new Date().toISOString().split('T')[0]; // Returns 'YYYY-MM-DD'
    // };
    const {
      enableFilterLookup,
      htmlTemplate,
      rowTemplate,
      enableSingleList,
      customCss,
      itemsPerPage,
      enablePagination,
      orderByField,
      orderByAsc,
      // siteRoot
    } = this.props;

    const targetListForRender = enableSingleList === "true" ? this.props.lists : this.props.itemsList;
    const listNameLower = String(targetListForRender || '').trim().toLowerCase();
    const isCaseLogsListForRender = listNameLower === 'case logs' || listNameLower === 'jobs logs';
    const historyEntityLabel: 'case' | 'job' = listNameLower === 'jobs logs' ? 'job' : 'case';

    const perPage = itemsPerPage ? parseInt(itemsPerPage.toString(), 10) : 0;
    const enablePager = enablePagination === "true";
    const enableDateFilter = this.normalizeBool(this.props.EnableDateFilter);
    const assetsUrl = `${this.baseSiteUrl}`;
    const isCarouselMode =
      this.isCarouselEnabled() &&
      this.props.scrollMode !== 'true' &&
      !this.props.otherConditonTemplate;

    const enableLikes = this.normalizeBool(this.props.enableLikes);
    const enableComments = this.normalizeBool(this.props.enableComments);

    const itemsToDisplay = this.props.itemsToDisplay;

    const cacheKey = isCarouselMode ? {
      allItemsRef: this.state.allItems,
      masterItemsRef: this.state.masterItems,
      tabsRef: this.state.tabs,
      selectedTabId: this.state.selectedTabId,
      currentPage: this.state.currentPage,
      searchValue: this.state.searchValue,
      selectedDayTime: (this.state.selectedDay instanceof Date) ? this.state.selectedDay.getTime() : this.state.selectedDay,
      selectedLookupFilterRef: this.state.selectedLookupFilter,
      ignoreUrlFilter: this.state.ignoreUrlFilter,

      enableSingleList: enableSingleList,
      targetListForRender: targetListForRender,
      enableFilterLookup: enableFilterLookup,
      enablePagination: enablePagination,
      itemsPerPage: itemsPerPage,
      itemsToDisplay: itemsToDisplay,
      orderByField: orderByField,
      orderByAsc: orderByAsc,
      EnableDateFilter: this.props.EnableDateFilter,
      MultiDateFilter: this.props.MultiDateFilter,
      filterConditions: this.props.filterConditions,
      filterOperator: this.props.filterOperator,
      lookupFieldFilters: this.props.lookupFieldFilters,
      scrollMode: this.props.scrollMode,
      otherConditonTemplate: this.props.otherConditonTemplate,

      htmlTemplate: htmlTemplate,
      rowTemplate: rowTemplate,
      noItemsHtml: this.props.noItemsHtml,
      viewAllUrl: this.props.viewAllUrl,
      filterInUrl: this.props.filterInUrl,
      resolvedViewAllUrl: this.state.resolvedViewAllUrl,
      enableLikes: enableLikes,
      enableComments: enableComments,
    } : undefined;

    const cacheHit =
      isCarouselMode &&
      this.carouselRenderCache &&
      cacheKey &&
      this.carouselRenderCache.key.allItemsRef === (cacheKey as any).allItemsRef &&
      this.carouselRenderCache.key.masterItemsRef === (cacheKey as any).masterItemsRef &&
      this.carouselRenderCache.key.tabsRef === (cacheKey as any).tabsRef &&
      this.carouselRenderCache.key.selectedTabId === (cacheKey as any).selectedTabId &&
      this.carouselRenderCache.key.currentPage === (cacheKey as any).currentPage &&
      this.carouselRenderCache.key.searchValue === (cacheKey as any).searchValue &&
      this.carouselRenderCache.key.selectedDayTime === (cacheKey as any).selectedDayTime &&
      this.carouselRenderCache.key.selectedLookupFilterRef === (cacheKey as any).selectedLookupFilterRef &&
      this.carouselRenderCache.key.ignoreUrlFilter === (cacheKey as any).ignoreUrlFilter &&
      this.carouselRenderCache.key.enableSingleList === (cacheKey as any).enableSingleList &&
      this.carouselRenderCache.key.targetListForRender === (cacheKey as any).targetListForRender &&
      this.carouselRenderCache.key.enableFilterLookup === (cacheKey as any).enableFilterLookup &&
      this.carouselRenderCache.key.enablePagination === (cacheKey as any).enablePagination &&
      this.carouselRenderCache.key.itemsPerPage === (cacheKey as any).itemsPerPage &&
      this.carouselRenderCache.key.itemsToDisplay === (cacheKey as any).itemsToDisplay &&
      this.carouselRenderCache.key.orderByField === (cacheKey as any).orderByField &&
      this.carouselRenderCache.key.orderByAsc === (cacheKey as any).orderByAsc &&
      this.carouselRenderCache.key.EnableDateFilter === (cacheKey as any).EnableDateFilter &&
      this.carouselRenderCache.key.MultiDateFilter === (cacheKey as any).MultiDateFilter &&
      this.carouselRenderCache.key.filterConditions === (cacheKey as any).filterConditions &&
      this.carouselRenderCache.key.filterOperator === (cacheKey as any).filterOperator &&
      this.carouselRenderCache.key.lookupFieldFilters === (cacheKey as any).lookupFieldFilters &&
      this.carouselRenderCache.key.scrollMode === (cacheKey as any).scrollMode &&
      this.carouselRenderCache.key.otherConditonTemplate === (cacheKey as any).otherConditonTemplate &&
      this.carouselRenderCache.key.htmlTemplate === (cacheKey as any).htmlTemplate &&
      this.carouselRenderCache.key.rowTemplate === (cacheKey as any).rowTemplate &&
      this.carouselRenderCache.key.noItemsHtml === (cacheKey as any).noItemsHtml &&
      this.carouselRenderCache.key.viewAllUrl === (cacheKey as any).viewAllUrl &&
      this.carouselRenderCache.key.filterInUrl === (cacheKey as any).filterInUrl &&
      this.carouselRenderCache.key.resolvedViewAllUrl === (cacheKey as any).resolvedViewAllUrl &&
      this.carouselRenderCache.key.enableLikes === (cacheKey as any).enableLikes &&
      this.carouselRenderCache.key.enableComments === (cacheKey as any).enableComments;

    let filteredItems: any[];
    let pagedItems: any[];
    let totalPages = 1;
    let rowHtml = '';

    if (cacheHit) {
      filteredItems = this.carouselRenderCache!.filteredItems;
      totalPages = this.carouselRenderCache!.totalPages;
      rowHtml = this.carouselRenderCache!.rowHtml;
      pagedItems = filteredItems;
    } else {
      filteredItems = [...this.state.allItems];
      // ----------------------------
      // Apply search filter (search in all fields)
      // ----------------------------
      if (this.props.scrollMode == "true") {
        filteredItems = [...this.state.allItems];
      } else {
        filteredItems = [...this.state.masterItems]
      }


      // if (this.state.searchValue) {


      // }
      if (this.shouldDebugLog()) {
        
      }
      // ----------------------------
      // Apply dynamic filter conditions (user-friendly DSL)
      // ----------------------------
      // ----------------------------
      // Apply dynamic filter conditions (ALWAYS call to apply URL Case ID filtering)
      // ----------------------------
      filteredItems = this.applyDynamicFilters(filteredItems, listNameLower);

      if (this.shouldDebugLog()) {
        
      }

      // ----------------------------
      // Order by
      // ----------------------------
      // ----------------------------
      // Order by (Fixed) - Priority: Order0 > orderByField > alphabetical
      // ----------------------------
      // Check if Order0 field exists in items
      const hasOrder0Field = filteredItems.length > 0 && ('Order0' in filteredItems[0] || 'Order' in filteredItems[0]);

      // Apply Order0/Order priority only when explicitly sorting by it (or no orderByField selected)
      const shouldUseOrderPriority = hasOrder0Field && (!orderByField || orderByField === 'Order0' || orderByField === 'Order');

      if (hasOrder0Field || orderByField) {
        filteredItems.sort((a, b) => {
          // Priority 1: Sort by Order0 if it exists
          if (shouldUseOrderPriority) {
            const orderA = Number((a.Order0 ?? a.Order ?? Number.POSITIVE_INFINITY));
            const orderB = Number((b.Order0 ?? b.Order ?? Number.POSITIVE_INFINITY));

            if (orderA !== orderB) {
              return orderA - orderB; // Always ascending for Order0
            }
          }

          // Priority 2: Sort by orderByField from property pane if specified
          if (orderByField) {
            let valA = a[orderByField];
            let valB = b[orderByField];

            // Normalize undefined/null
            if (valA == null) valA = "";
            if (valB == null) valB = "";

            // ✅ Handle date fields (Modified, Created, etc.) - check for Date objects or ISO date strings
            const isDateA = valA instanceof Date || (typeof valA === "string" && /\d{4}-\d{2}-\d{2}T/.test(valA));
            const isDateB = valB instanceof Date || (typeof valB === "string" && /\d{4}-\d{2}-\d{2}T/.test(valB));

            if (isDateA || isDateB) {
              try {
                const dateA = valA instanceof Date ? valA : (valA ? new Date(valA) : new Date(0));
                const dateB = valB instanceof Date ? valB : (valB ? new Date(valB) : new Date(0));

                if (!isNaN(dateA.getTime()) && !isNaN(dateB.getTime())) {
                  const dateResult = orderByAsc == "true"
                    ? dateA.getTime() - dateB.getTime()
                    : dateB.getTime() - dateA.getTime();

                  if (dateResult !== 0) {
                    return dateResult;
                  }
                }
              } catch (e) {
                // If date parsing fails, fall through to text comparison
                console.warn(`[OrderBy] Failed to parse date for field ${orderByField}:`, e);
              }
            }

            // Normalize lookup objects (skip if already handled as date)
            if (!isDateA && !isDateB) {
              if (typeof valA === "object" && valA !== null) valA = valA.Title || valA.Name || valA.Id || "";
              if (typeof valB === "object" && valB !== null) valB = valB.Title || valB.Name || valB.Id || "";
            }

            // If numeric → compare as numbers
            if (!isDateA && !isDateB && !isNaN(Number(valA)) && !isNaN(Number(valB))) {
              const numericResult = orderByAsc == "true"
                ? Number(valA) - Number(valB)
                : Number(valB) - Number(valA);

              if (numericResult !== 0) {
                return numericResult;
              }
            } else if (!isDateA && !isDateB) {
              // Otherwise → compare as text
              const textResult = orderByAsc == "true"
                ? String(valA).localeCompare(String(valB))
                : String(valB).localeCompare(String(valA));

              if (textResult !== 0) {
                return textResult;
              }
            }
          }

          // Priority 3: If Order0 and orderByField are the same, sort alphabetically by first available text field
          // Try to find a title-like field for alphabetical sorting
          const titleField = a.Title || a.EnglishTitle || a.ArabicTitle || a.Name || '';
          const titleFieldB = b.Title || b.EnglishTitle || b.ArabicTitle || b.Name || '';

          if (titleField && titleFieldB) {
            return titleField.localeCompare(titleFieldB);
          }

          // Final fallback: sort by ID
          return (a.Id || 0) - (b.Id || 0);
        });
      }
      if (this.shouldDebugLog()) {
        
      }


      if (enableDateFilter) {

        const selectedFields: string[] =
          Array.isArray(this.props.MultiDateFilter) &&
            this.props.MultiDateFilter.length > 0
            ? this.props.MultiDateFilter.map(f => f.trim()).filter(f => f.length > 0)
            : [];

        if (selectedFields.length === 0) {
          console.warn("[DL] MultiDateFilter enabled but array is empty.");
        } else {
          const filterDate = this.state.selectedDay || new Date();

          filteredItems = filteredItems.filter((item) => {
            const validDates: Date[] = [];

            // Collect all valid date values from selected fields
            selectedFields.forEach(field => {
              const raw = item[field];
              if (!raw) return;

              const d = new Date(raw);
              if (!isNaN(d.getTime())) validDates.push(d);
            });

            if (validDates.length === 0) return false;

            // ---------------------------------------
            // Case 1: Only ONE date field → Exact Match
            // ---------------------------------------
            if (validDates.length === 1) {
              return validDates[0].toDateString() === filterDate.toDateString();
            }
            // ---------------------------------------
            // Case 2: TWO date fields → treat as Start/End range
            // ---------------------------------------
            if (validDates.length === 2) {
              const sorted = validDates.sort((a, b) => a.getTime() - b.getTime());
              const start = sorted[0];
              const end = sorted[1];

              return filterDate >= start && filterDate <= end;
            }
            // ---------------------------------------
            // Case 3: More than 2 → OR match for any date
            // ---------------------------------------
            return validDates.some(d => d.toDateString() === filterDate.toDateString());
          });
        }
      }

      if (this.shouldDebugLog()) {
        
      }

      if (
        this.props.enableFilterLookup === "true" &&
        Array.isArray(this.props.lookupFieldFilters) &&
        this.props.lookupFieldFilters.length > 0
      ) {
        filteredItems = filteredItems.filter(item => {
          return this.props.lookupFieldFilters!.every(field => {
            const selectedId = this.state.selectedLookupFilter?.[field];
            if (!selectedId) return true; // no filter applied on this field

            const val = item[field + "Id"];
            if (!val) return false;

            // Support multi-select (checkboxes): selectedId can be string[]
            const selectedIds: number[] = Array.isArray(selectedId)
              ? selectedId.map((v: any) => parseInt(String(v), 10)).filter((n: any) => !isNaN(n))
              : [parseInt(String(selectedId), 10)].filter((n: any) => !isNaN(n));

            // If selectedIds is empty, treat as no filter
            if (selectedIds.length === 0) return true;

            // Item value can be multi-lookup array OR single ID
            if (Array.isArray(val)) {
              const itemIds = val.map((v: any) => parseInt(String(v), 10)).filter((n: any) => !isNaN(n));
              return itemIds.some(id => selectedIds.includes(id));
            }

            const itemId = parseInt(String(val), 10);
            if (isNaN(itemId)) return false;
            return selectedIds.includes(itemId);
          });
        });
      }

      filteredItems = this.applySearch(filteredItems, this.state.searchValue);

      if (itemsToDisplay && itemsToDisplay > 0) {
        filteredItems = filteredItems.slice(0, itemsToDisplay);
      }

      // ----------------------------
      // Pagination
      // ----------------------------
      pagedItems = filteredItems;
      if (this.shouldDebugLog()) {
        
      }

      if (!isCarouselMode && enablePager && perPage > 0) {
        totalPages = Math.ceil(filteredItems.length / perPage);
        const startIndex = (currentPage - 1) * perPage;
        pagedItems = filteredItems.slice(startIndex, startIndex + perPage);
      }
      let carouselTotalItems = 0;
      this.carouselItemsCount = 0;

      // ----------------------------
      // Items HTML
      // ----------------------------
      let itemsHtml = "";
      // Loading UI commented out - can be restored if needed
      if (loadingTabs || this.state.loadingItems) {
        // itemsHtml = `<div style="text-align:center; padding:2rem;"><strong>${isArabic ? 'جاري التحميل...' : 'Loading...'}</strong></div>`;
        rowHtml = itemsHtml;
      }
      else
        if (pagedItems.length === 0) {
          // itemsHtml = this.props.noItemsHtml || `<div style="text-align:center; padding:2rem; color:#666;">${isArabic ? 'لا توجد عناصر' : 'No items found'}</div>`;
          // rowHtml = itemsHtml;
        }
        else {

          // ==================================================
          // 📌 Group Mode when scrollMode === "true"
          // ==================================================
          if (this.props.scrollMode === "true") {
            const lookupField = this.props.lookupField;
            if (this.shouldDebugLog()) {
              
            }
            itemsHtml = this.state.tabs
              .filter(tab => tab.Id !== ALL_TAB_ID)
              .map(tab => {
                if (!lookupField) return null; // Fix: Ensure lookupField is defined before using
                const groupItems = filteredItems.filter(item => {
                  const baseField = lookupField.trim();

                  // Possible field name variations
                  const keyId = baseField + "Id";
                  const keyText = baseField;

                  let itemValue = item[keyId] ?? item[keyText];

                  if (!itemValue) return false;

                  // Normalize for comparisons
                  const normalize = (v: any) => typeof v === "string" ? v.trim().toLowerCase() : v;

                  // If array field → check inclusion by ID
                  if (Array.isArray(itemValue)) {
                    return itemValue.includes(tab.Id);
                  }

                  // If numeric → compare with tab.Id
                  if (!isNaN(itemValue)) {
                    return normalize(itemValue) == normalize(tab.Id);
                  }

                  // Otherwise → compare text vs tab title
                  return (
                    normalize(itemValue) === normalize(tab.TitleText) ||
                    normalize(itemValue) === normalize(tab.ArabicTitle)
                  );
                });

                if (this.shouldDebugLog()) {
                  
                }

                const itemsForGroup = groupItems
                  .map(item => {
                    let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);

                    if (templateHtml.includes("{{socialComponent}}")) {
                      const socialHtml = `<div id="social-${item.Id}"></div>`;
                      templateHtml = templateHtml.replace("{{socialComponent}}", socialHtml);

                      setTimeout(() => {
                        const container = document.getElementById(`social-${item.Id}`);
                        if (container && (enableLikes || enableComments)) {
                          const newsWebUrl = this.getEnglishSiteUrl();
                          ReactDOM.render(
                            <SocialComponent
                              context={this.props.context}
                              listName="News"
                              itemId={item.Id}
                              enableLikes={enableLikes}
                              enableComments={enableComments}
                              newsWebUrl={newsWebUrl}
                            />,
                            container
                          );
                        }
                      }, 0);
                    }

                    return templateHtml;
                  })
                  .join("");

                // -----------------------------
                // Wrap items in row template
                // -----------------------------
                let finalRowTemplate = rowTemplate || "<div class='row'>{{items}}</div>";
                if (!finalRowTemplate.includes("{{items}}")) {
                  finalRowTemplate = finalRowTemplate.trim() + "{{items}}";
                }
                const groupWrapper = finalRowTemplate.replace(/\{\{items\}\}/gi, itemsForGroup);
                if (this.shouldDebugLog()) {
                  
                }
                return `
                <div class="items-group" id="tab-${tab.Id}">
           
                  ${groupWrapper}
                </div>
              `;
              })
              .join("");

            rowHtml = itemsHtml;
          }

          else {

            // ==================================================
            // 📌 NORMAL MODE (your original code remains intact)
            // ==================================================
            // itemsHtml = pagedItems
            //   .map((item) => {
            //     let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);

            //     if (templateHtml.includes("{{socialComponent}}")) {
            //       const socialHtml = `<div id="social-${item.Id}"></div>`;
            //       templateHtml = templateHtml.replace("{{socialComponent}}", socialHtml);

            //       setTimeout(() => {
            //         const container = document.getElementById(`social-${item.Id}`);
            //         if (container && (enableLikes || enableComments)) {
            //           const newsWebUrl = this.getEnglishSiteUrl();
            //           ReactDOM.render(
            //             <SocialComponent
            //               context={this.props.context}
            //               listName="News"
            //               itemId={item.Id}
            //               enableLikes={enableLikes}
            //               enableComments={enableComments}
            //               newsWebUrl={newsWebUrl}
            //             />,
            //             container
            //           );
            //         }
            //       }, 0);
            //     }

            //     return templateHtml;
            //   })
            //   .join("");

            // var rowtmp = rowTemplate;
            // if (rowTemplate?.includes('{{viewAll}}')) {
            //   let viewAllHtml = '';
            //   if (this.props.viewAllUrl) {
            //     const baseUrl = this.props.viewAllUrl;
            //     let finalUrl = baseUrl;
            //     const queryParams = new URLSearchParams();
            //     if (this.props.filterInUrl) {
            //       try {
            //         const parsed = typeof this.props.filterInUrl === "string"
            //           ? JSON.parse(this.props.filterInUrl)
            //           : this.props.filterInUrl;
            //         if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
            //           Object.entries(parsed).forEach(([key, value]) => {
            //             if (value !== undefined && value !== null) {
            //               queryParams.append(key, String(value));
            //             }
            //           });
            //         }
            //       } catch (_) { }
            //     }
            //     if (queryParams.toString()) {
            //       finalUrl += (baseUrl?.includes("?") ? "&" : "?") + queryParams;
            //     }
            //     const label = this.state.isArabic
            //       ? this.props.defaultViewAllText || "عرض الكل"
            //       : this.props.defaultViewAllText || "View All";
            //     viewAllHtml = `
            //     <div class="">
            //       <a href="${finalUrl}" class="WN-browse">
            //         ${label}
            //         <img src="${assetsUrl}/Assets/DubaiHealth/images/white-arrow.svg" alt="" />
            //       </a>
            //     </div>`;
            //   }
            //   rowtmp = rowTemplate.replace('{{viewAll}}', viewAllHtml);
            // }
            // rowHtml = (rowtmp || "<div class='items-row'>{{items}}</div>").replace("{{items}}", itemsHtml);
            const itemsToRender = isCaseLogsListForRender ? this.groupCaseLogsForRender(pagedItems, historyEntityLabel) : pagedItems;
            carouselTotalItems = itemsToRender.length;
            this.carouselItemsCount = carouselTotalItems;
            itemsHtml = itemsToRender
              .map((item) => {
                if (isCaseLogsListForRender && this.shouldDebugLog()) {
                  console.log('[DynamicListing] History item for render', {
                    listName: targetListForRender,
                    itemId: item?.Id,
                    status: item?.Status,
                    changedField: item?.ChangedField,
                    changedValueType: typeof item?.ChangedValue,
                    changedValue: item?.ChangedValue,
                    hasLogs: !!item?.Logs,
                    actionId: this.extractHistoryActionId(item)
                  });
                }

                let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);

                if (templateHtml.includes("{{socialComponent}}")) {
                  const socialHtml = `<div id="social-${item.Id}"></div>`;
                  templateHtml = templateHtml.replace("{{socialComponent}}", socialHtml);

                  setTimeout(() => {
                    const container = document.getElementById(`social-${item.Id}`);
                    if (container && (enableLikes || enableComments)) {
                      const newsWebUrl = this.getEnglishSiteUrl();
                      ReactDOM.render(
                        <SocialComponent
                          context={this.props.context}
                          listName="News"
                          itemId={item.Id}
                          enableLikes={enableLikes}
                          enableComments={enableComments}
                          newsWebUrl={newsWebUrl}
                        />,
                        container
                      );
                    }
                  }, 0);
                }

                return templateHtml;
              })
              .join("");

            var rowtmp = rowTemplate;
            if (rowTemplate?.includes('{{viewAll}}')) {
              let viewAllHtml = '';

              // Use resolved URL from state (manual or from Site Settings)
              const viewAllUrl = this.state.resolvedViewAllUrl || this.props.viewAllUrl;
              if (viewAllUrl) {
                const baseUrl = viewAllUrl;
                let finalUrl = baseUrl;

                const queryParams = new URLSearchParams();

                if (this.props.filterInUrl) {
                  try {
                    const parsed = typeof this.props.filterInUrl === "string"
                      ? JSON.parse(this.props.filterInUrl)
                      : this.props.filterInUrl;

                    if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
                      Object.entries(parsed as Record<string, any>).forEach(([key, value]) => {
                        if (value !== undefined && value !== null) {
                          queryParams.append(key, String(value));
                        }
                      });
                    } else {
                      console.warn("filterInUrl is not a valid object");
                    }
                  } catch (err) {
                    console.warn("Invalid filterInUrl format", err);
                  }
                }

                if (queryParams.toString()) {
                  finalUrl += (baseUrl?.includes("?") ? "&" : "?") + queryParams.toString();
                }

                // ✅ Build pure HTML string for View All
                const label = this.state.isArabic
                  ? this.props.defaultViewAllText || "عرض الكل"
                  : this.props.defaultViewAllText || "View All";

                viewAllHtml = `
      <div class="">
        <a href="${finalUrl}" class="WN-browse">
          ${label}
          <img src="${assetsUrl}/Assets/DubaiHealth/images/white-arrow.svg" alt="" />
        </a>
      </div>
    `;
              }

              // ✅ Replace placeholder in rowTemplate
              rowtmp = rowTemplate.replace('{{viewAll}}', viewAllHtml);
            }
            rowHtml = (rowtmp || "<div class='items-row'>{{items}}</div>").replace("{{items}}", itemsHtml);

            if (
              this.isCarouselEnabled() &&
              this.props.scrollMode !== 'true' &&
              !this.props.otherConditonTemplate &&
              carouselTotalItems > 0
            ) {
              const instanceKey = this.getWebPartInstanceKey();
              const cfg = this.getCarouselConfig();

              // If we don't have enough items to actually slide, keep the normal (non-carousel) rendering.
              if (carouselTotalItems <= cfg.itemsToShow) {
                // rowHtml is already set above using the normal itemsHtml.
              } else {
                const totalPositions = this.getCarouselTotalPositions(carouselTotalItems);
                const itemWidth = this.getCarouselItemWidthPercent(carouselTotalItems);

                // Build track items (item-based scrolling)
                const renderItems: any[] = [...itemsToRender];

                // Seamless forward loop: append a small clone buffer at the end.
                // This allows us to animate into clones and then snap back without a visible restart.
                const clonesCount = Math.max(0, Math.min(Math.max(cfg.itemsToShow, cfg.itemsToScroll), itemsToRender.length));
                this.carouselClonesCount = clonesCount;
                if (clonesCount > 0 && itemsToRender.length > 0) {
                  for (let i = 0; i < clonesCount; i++) {
                    renderItems.push(itemsToRender[i % itemsToRender.length]);
                  }
                }

                const trackItemsHtml = renderItems
                  .map((item, idx) => {
                    let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);

                    if (templateHtml.includes("{{socialComponent}}")) {
                      const socialElementId = `social-${item.Id}-${instanceKey}-${idx}`;
                      const socialHtml = `<div id="${socialElementId}"></div>`;
                      templateHtml = templateHtml.replace("{{socialComponent}}", socialHtml);

                      setTimeout(() => {
                        const container = document.getElementById(socialElementId);
                        if (container && (enableLikes || enableComments)) {
                          const itemId = item.Id || item.ID || item["ID"];
                          const newsWebUrl = `${this.props.context.pageContext.site.absoluteUrl}/English`;
                          ReactDOM.render(
                            <SocialComponent
                              context={this.props.context}
                              listName="News"
                              itemId={itemId}
                              enableLikes={enableLikes}
                              enableComments={enableComments}
                              newsWebUrl={newsWebUrl}
                            />,
                            container
                          );
                        }
                      }, 0);
                    }

                    return `<div class="dl-carousel-item" style="flex: 0 0 ${itemWidth}%; max-width:${itemWidth}%; box-sizing:border-box;">
                  <div class="dl-carousel-item-inner" style="width:100%; max-width:100%;">${templateHtml}</div>
                </div>`;
                  })
                  .join('');

                const dotsHtml = cfg.showDots
                  ? `<div class="dl-carousel-dots" style="display:flex; justify-content:center; gap:8px;">${Array.from({ length: totalPositions }, (_, i) => {
                    return `<button type="button" data-dl-carousel-action="dot" data-dl-carousel-index="${i}" style="width:10px; height:10px; border-radius:999px; border:0; padding:0; background:#CCD6E0;"></button>`;
                  }).join('')}</div>`
                  : '';

                const PrefArrow = cfg.showArrows
                  ? `
       <button type="button" data-dl-carousel-action="prev" id="gallery-prevbutton" class="event-gallery-arrow event-gallery-arrow--left" style="position:absolute !important; left:10px !important; top:50% !important; transform:translateY(-50%) !important; z-index:999 !important; display:flex !important;">
         ${isArabic ? `  <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#99ADC2" />
                <path d="M20 11.5L14 17.5L20 23.5" stroke="#99ADC2" stroke-width="2" stroke-linecap="round"
                    stroke-linejoin="round" />
            </svg>
` : `   <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#1B4778" />
                <path d="M14 11.5L20 17.5L14 23.5" stroke="#1B4778" stroke-width="2" stroke-linecap="round"
                    stroke-linejoin="round" />
            </svg>
`}
       </button>`: '';
                const nextArrow = cfg.showArrows ? `
       <button type="button" data-dl-carousel-action="next"  id="gallery-nextbutton" class="event-gallery-arrow event-gallery-arrow--right" style="position:absolute !important; right:10px !important; top:50% !important; transform:translateY(-50%) !important; z-index:999 !important; display:flex !important;">
         ${isArabic ? `   <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#1B4778" />
                <path d="M14 11.5L20 17.5L14 23.5" stroke="#1B4778" stroke-width="2" stroke-linecap="round"
                    stroke-linejoin="round" />
            </svg>
` : `    <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#99ADC2" />
                <path d="M20 11.5L14 17.5L20 23.5" stroke="#99ADC2" stroke-width="2" stroke-linecap="round"
                    stroke-linejoin="round" />
            </svg>
`}
       </button>
    `
                  : '';

                const carouselItemsHtml = `
              <div data-dl-carousel-instance="${instanceKey}" class="dl-carousel" style="position:relative; width:100%; overflow:hidden;">
                <style>
                  [data-dl-carousel-instance="${instanceKey}"] .dl-carousel-item-inner > [class*="col-"] {
                    flex: 0 0 100% !important;
                    max-width: 100% !important;
                    width: 100% !important;
                  }
                </style>
                
              ${PrefArrow ??''}
              
                <div class="dl-carousel-viewport" style="overflow:hidden; width:100%;">
                  <div class="dl-carousel-track" style="display:flex; will-change: transform; transform: translateX(0%); transition: transform ${cfg.transitionSpeed}ms ease-in-out;">
                    ${trackItemsHtml}
                  </div>
                </div>
              ${nextArrow ?? ''}
                ${dotsHtml}
              </div>
            `;

                // Preserve the rowTemplate layout by injecting the carousel into {{items}}
                rowHtml = (rowtmp || "<div class='items-row'>{{items}}</div>").replace("{{items}}", carouselItemsHtml);

                // Ensure initial position is applied after the HTML is in the DOM
                setTimeout(() => {
                  this.syncCarouselTransform();
                  this.syncCarouselElements();
                }, 0);

                this.carouselTransitionTimeout = setTimeout(() => {
                  const totalSlidesNow = this.getCarouselTotalSlides(carouselTotalItems);
                  if (this.state.activeSlideIndex >= totalSlidesNow) {
                    this.setState({ activeSlideIndex: Math.max(0, totalSlidesNow - 1) });
                  }
                }, cfg.transitionSpeed);
              }
            }

            if (this.props.otherConditonTemplate) {
              const matchedItems: any[] = [];
              const unmatchedItems: any[] = [];
              // 


              this.state.items.forEach((item) => {

                // 👇 هل العنصر موجود في filteredItems؟ (يعني حقق الشرط Position=List مثلاً)
                if (pagedItems!.includes(item)) {
                  unmatchedItems.push(item);
                } else {
                  matchedItems.push(item);
                }
              });
              let matchedHtml = matchedItems
                .map((item) => {
                  let templateHtml = this.renderTemplate(this.props.htmlTemplate || "<div>{{Title}}</div>", item);

                  // Social component placeholder
                  if (templateHtml.includes("{{socialComponent}}")) {
                    const socialHtml = `<div id="social-${item.Id}"></div>`;
                    templateHtml = templateHtml.replace("{{socialComponent}}", socialHtml);

                    setTimeout(() => {
                      const container = document.getElementById(`social-${item.Id}`);
                      if (container && (enableLikes || enableComments)) {
                        const itemId = item.Id || item.ID || item["ID"];

                        const newsWebUrl = `${this.props.context.pageContext.site.absoluteUrl}/English`;
                        ReactDOM.render(
                          <SocialComponent
                            context={this.props.context}
                            listName="News"
                            itemId={itemId}
                            enableLikes={enableLikes}
                            enableComments={enableComments}
                            newsWebUrl={newsWebUrl}
                          />,
                          container
                        );
                      }
                    }, 0);
                  }
                  return templateHtml;
                })
                .join("");

              let unmatchedHtml = "";
              if (this.props.otherConditonTemplate) {
                unmatchedHtml = unmatchedItems
                  .map((item) => {
                    let templateHtml = this.renderTemplate(this.props.otherConditonTemplate || "<div>{{Title}}</div>", item);

                    // Social component placeholder
                    if (templateHtml.includes("{{socialComponent}}")) {
                      const socialHtml = `<div id="social-${item.Id}"></div>`;
                      templateHtml = templateHtml.replace("{{socialComponent}}", socialHtml);

                      setTimeout(() => {
                        const container = document.getElementById(`social-${item.Id}`);
                        if (container && (enableLikes || enableComments)) {
                          const itemId = item.Id || item.ID || item["ID"];

                          const newsWebUrl = `${this.props.context.pageContext.site.absoluteUrl}/English`;
                          ReactDOM.render(
                            <SocialComponent
                              context={this.props.context}
                              listName="News"
                              itemId={itemId}
                              enableLikes={enableLikes}
                              enableComments={enableComments}
                              newsWebUrl={newsWebUrl}
                            />,
                            container
                          );
                        }
                      }, 0);
                    }
                    return templateHtml;
                  })
                  .join("");
              }

              // دمج النتيجة
              itemsHtml = matchedHtml + unmatchedHtml;
              // ✅ استبدل داخل نفس rowTemplate
              rowHtml = (rowtmp || "<div class='items-row'>{{items}}{{secondItems}}</div>")
                .replace("{{items}}", matchedHtml)
                .replace("{{secondItems}}", unmatchedHtml);

            } // ✨ قسم العناصر إلى matched و unmatched



          }
        }

      //    else {

      //   }




      // ----------------------------
      // Render JSX
      // ----------------------------
    }

    if (isCarouselMode && !cacheHit && cacheKey) {
      this.carouselRenderCache = {
        key: cacheKey as any,
        rowHtml,
        filteredItems,
        totalPages,
      };
    }
    const totalForShowingInfo = filteredItems.length;
    let showingStart = 0;
    let showingEnd = 0;
    if (totalForShowingInfo > 0) {
      if (enablePager && perPage > 0) {
        showingStart = (currentPage - 1) * perPage + 1;
        showingEnd = Math.min(currentPage * perPage, totalForShowingInfo);
      } else {
        showingStart = 1;
        showingEnd = totalForShowingInfo;
      }
    }
    const showingInfo = this.state.isArabic
      ? `عرض ${this.toArabicNumerals(showingStart)} إلى ${this.toArabicNumerals(showingEnd)} من ${this.toArabicNumerals(totalForShowingInfo)} إدخال`
      : `Showing ${showingStart} to ${showingEnd} of ${totalForShowingInfo} entries`;
    const showingInfoHtml = `<span class="dl-pagination__showing-info">${showingInfo}</span>`;

    if (rowHtml && rowHtml.includes("{{ShowingInfo}}")) {
      rowHtml = rowHtml.replace(/\{\{ShowingInfo\}\}/g, showingInfo);
    }

    if (rowHtml && rowHtml.includes("{{ShowingInfoHtml}}")) {
      rowHtml = rowHtml.replace(/\{\{ShowingInfoHtml\}\}/g, showingInfoHtml);
    }

    let headerTemplateHtml = (this.props.headerTemplate || '');
    if (headerTemplateHtml.includes("{{ShowingInfo}}")) {
      headerTemplateHtml = headerTemplateHtml.replace(/\{\{ShowingInfo\}\}/g, showingInfo);
    }
    if (headerTemplateHtml.includes("{{ShowingInfoHtml}}")) {
      headerTemplateHtml = headerTemplateHtml.replace(/\{\{ShowingInfoHtml\}\}/g, showingInfoHtml);
    }

    const inlineDateFilter = enableDateFilter
      && this.normalizeBool(this.props.renderDateFilterWithItems)
      && !this.props.dateFilterTargetDiv;
    const targetList = enableSingleList === "true" ? this.props.lists : this.props.itemsList;
    const targetListClassSafe = (targetList || "").replace(
      /-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i,
      ""
    );

    const showFiltersSidebarLayout =
      enableFilterLookup == "true" &&
      Boolean(this.props.useFiltersSidebarLayout);

    const mainContent = (
      <>
        <div className="custom_webpart_header">
          <div className="news-header w-100">
            {this.props.customHeader ? (
              <div dangerouslySetInnerHTML={{ __html: headerTemplateHtml }}></div>
            ) : (
              <div className="d-flex flex-column">
                <div className="section-title w-100" style={{ marginTop: "0px" }}>
                  {this.props.webPartTitle && (
                    <div className="main-title">
                      <h1 className="">{this.props.webPartTitle}</h1>
                      <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
                      </svg>
                    </div>
                  )}
                  <div className="events-header d-flex justify-content-between w-100 align-items-start">
                    {this.props.webPartSubTitle && (<p style={{ textAlign: 'start' }}>{this.props.webPartSubTitle}</p>)}
                  </div>
                </div>
              </div>
            )}
          </div>

          {this.props.AllowSearch === "true" && !this.props.searchTargetDiv ? (
            <SearchComponent
              searchValue={this.state.searchValue}
              onSearchChange={this.handleSearchChange}
              onSearchSubmit={this.handleSearchSubmit}
              isArabic={isArabic}
              searchIconUrl={`${assetsUrl}/Assets/DubaiHealth/images/search.svg`}
              variant={this.props.searchVariant || 'default'}
            />
          ) : null}

          {showFiltersSidebarLayout ? (
            <div className="dl-mobile-filters-host">
              <button
                type="button"
                className="dl-mobile-filters-toggle dl-filters-toggle"
                aria-expanded={this.state.isFiltersOpen ? 'true' : 'false'}
                onClick={this.toggleFiltersPanel}
              >
                <span className="dl-filters-toggle__icon" aria-hidden="true">
                  <svg width="20" height="20" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M17.7083 10.0002H7.41246ZM3.77829 10.0002H2.29163ZM17.7083 15.5061H12.9183ZM9.28413 15.5061H2.29163ZM17.7083 4.4944H15.1208ZM11.4866 4.4944H2.29163ZM13.3033 6.31107C13.5419 6.31107 13.7781 6.26408 13.9985 6.17278C14.2189 6.08149 14.4192 5.94767 14.5879 5.77898C14.7566 5.61028 14.8904 5.41002 14.9817 5.18961C15.073 4.9692 15.12 4.73297 15.12 4.4944C15.12 4.25583 15.073 4.0196 14.9817 3.79919C14.8904 3.57878 14.7566 3.37852 14.5879 3.20982C14.4192 3.04113 14.2189 2.90732 13.9985 2.81602C13.7781 2.72472 13.5419 2.67773 13.3033 2.67773C12.8215 2.67773 12.3594 2.86913 12.0187 3.20982C11.678 3.55051 11.4866 4.01259 11.4866 4.4944C11.4866 4.97621 11.678 5.43829 12.0187 5.77898C12.3594 6.11967 12.8215 6.31107 13.3033 6.31107ZM5.59496 11.8169C6.07677 11.8169 6.53885 11.6255 6.87954 11.2848C7.22023 10.9441 7.41163 10.482 7.41163 10.0002C7.41163 9.51842 7.22023 9.05635 6.87954 8.71566C6.53885 8.37497 6.07677 8.18357 5.59496 8.18357C5.11315 8.18357 4.65107 8.37497 4.31038 8.71566C3.96969 9.05635 3.77829 9.51842 3.77829 10.0002C3.77829 10.482 3.96969 10.9441 4.31038 11.2848C4.65107 11.6255 5.11315 11.8169 5.59496 11.8169ZM11.1008 17.3236C11.5827 17.3236 12.0449 17.1321 12.3857 16.7914C12.7264 16.4506 12.9183 15.988 12.9183 15.5061C12.9183 15.0241 12.7264 14.5624 12.3857 14.2216C12.0449 13.8808 11.5827 13.6894 11.1008 13.6894C10.619 13.6894 10.1569 13.8808 9.81622 14.2215C9.47552 14.5622 9.28413 15.0243 9.28413 15.5061C9.28413 15.9879 9.47552 16.45 9.81622 16.7906C10.1569 17.1313 10.619 17.3236 11.1008 17.3236Z" fill="white" />
                    <path d="M17.7083 10.0002H7.41246M3.77829 10.0002H2.29163M3.77829 10.0002C3.77829 9.51842 3.96969 9.05635 4.31038 8.71566C4.65107 8.37497 5.11315 8.18357 5.59496 8.18357C6.07677 8.18357 6.53885 8.37497 6.87954 8.71566C7.22023 9.05635 7.41163 9.51842 7.41163 10.0002C7.41163 10.482 7.22023 10.9441 6.87954 11.2848C6.53885 11.6255 6.07677 11.8169 5.59496 11.8169C5.11315 11.8169 4.65107 11.6255 4.31038 11.2848C3.96969 10.9441 3.77829 10.482 3.77829 10.0002ZM17.7083 15.5061H12.9183M12.9183 15.5061C12.9183 15.988 12.7264 16.4506 12.3857 16.7914C12.0449 17.1321 11.5827 17.3236 11.1008 17.3236C10.619 17.3236 10.1569 17.1313 9.81622 16.7906C9.47552 16.45 9.28413 15.9879 9.28413 15.5061M12.9183 15.5061C12.9183 15.0241 12.7264 14.5624 12.3857 14.2216C12.0449 13.8808 11.5827 13.6894 11.1008 13.6894C10.619 13.6894 10.1569 13.8808 9.81622 14.2215C9.47552 14.5622 9.28413 15.0243 9.28413 15.5061M9.28413 15.5061H2.29163M17.7083 4.4944H15.1208M11.4866 4.4944H2.29163M11.4866 4.4944C11.4866 4.01259 11.678 3.55051 12.0187 3.20982C12.3594 2.86913 12.8215 2.67773 13.3033 2.67773C13.5419 2.67773 13.7781 2.72472 13.9985 2.81602C14.2189 2.90732 14.4192 3.04113 14.5879 3.20982C14.7566 3.37852 14.8904 3.57878 14.9817 3.79919C15.073 4.0196 15.12 4.25583 15.12 4.4944C15.12 4.73297 15.073 4.9692 14.9817 5.18961C14.8904 5.41002 14.7566 5.61028 14.5879 5.77898C14.4192 5.94767 14.2189 6.08149 13.9985 6.17278C13.7781 6.26408 13.5419 6.31107 13.3033 6.31107C12.8215 6.31107 12.3594 6.11967 12.0187 5.77898C11.678 5.43829 11.4866 4.97621 11.4866 4.4944Z" stroke="white" stroke-width="1.5" stroke-miterlimit="10" stroke-linecap="round" />
                  </svg>
                </span>
                <span className="dl-filters-toggle__text">Filters</span>
              </button>

              <div
                className={`lookup-filters-container dl-filters dl-filters-panel ${this.state.isFiltersOpen ? 'dl-filters-panel--open' : 'dl-filters-panel--closed'}`}
                dir={isArabic ? 'rtl' : 'ltr'}
                dangerouslySetInnerHTML={{ __html: this.state.dropdownFilterTemplates || "" }}
              ></div>
            </div>
          ) : null}
        </div>

        {customCss && <style dangerouslySetInnerHTML={{ __html: customCss }} />}
        {error && <div style={{ color: "red" }}>{error}</div>}

        {enableFilterLookup == "true" && !showFiltersSidebarLayout ? (
          <div
            className="lookup-filters-container dl-filters"
            dir={isArabic ? 'rtl' : 'ltr'}
            dangerouslySetInnerHTML={{ __html: this.state.dropdownFilterTemplates || "" }}
          ></div>
        ) : null}

        {enableDateFilter ? (
          <div className="dl-layout">
            <div className="dl-content">
              {enableSingleList == "false" ? (
                <div className="d-flex justify-content-between align-items-end mb-3">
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
              ) : null}

              {enableDateFilter && !this.props.dateFilterTargetDiv && !inlineDateFilter
                ? (loadingTabs ? null : this.renderDateFilterElement())
                : null}

              <div className={`container-row-custom${inlineDateFilter ? " container-row-custom--with-date-filter" : ""}`}>
                {inlineDateFilter ? (
                  <div className="date-filter-inline-wrapper">
                    <div className="dl-date-filter-inline-slot">
                      {loadingTabs ? null : this.renderDateFilterElement()}
                    </div>
                    {(loadingTabs || this.state.loadingItems) ? (
                      <div className={`custom-row-items-${targetListClassSafe}`}>
                        <Loader isArabic={isArabic} />
                      </div>
                    ) : (
                      <div
                        className={`custom-row-items-${targetListClassSafe}`}
                        onMouseEnter={this.handleCarouselMouseEnter}
                        onMouseLeave={this.handleCarouselMouseLeave}
                        dangerouslySetInnerHTML={{ __html: rowHtml }}
                      />
                    )}
                  </div>
                ) : (
                  (loadingTabs || this.state.loadingItems) ? (
                    <div className={`custom-row-items-${targetListClassSafe}`}>
                      <Loader isArabic={isArabic} />
                    </div>
                  ) : (
                    <div
                      className={`custom-row-items-${targetListClassSafe}`}
                      onMouseEnter={this.handleCarouselMouseEnter}
                      onMouseLeave={this.handleCarouselMouseLeave}
                      dangerouslySetInnerHTML={{ __html: rowHtml }}
                    />
                  )
                )}
              </div>
            </div>
          </div>
        ) : (
          <>
            {enableSingleList == "false" ? (
              <div className="d-flex justify-content-between align-items-end mb-3">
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
            ) : null}

            <div className={`container-row-custom${inlineDateFilter ? " container-row-custom--with-date-filter" : ""}`}>
              {inlineDateFilter ? (
                <div className="date-filter-inline-wrapper">
                  <div className="dl-date-filter-inline-slot">
                    {loadingTabs ? null : this.renderDateFilterElement()}
                  </div>
                  {(loadingTabs || this.state.loadingItems) ? (
                    <div className={`custom-row-items-${targetListClassSafe}`}>
                      <Loader isArabic={isArabic} />
                    </div>
                  ) : (
                    <div
                      className={`custom-row-items-${targetListClassSafe}`}
                      onMouseEnter={this.handleCarouselMouseEnter}
                      onMouseLeave={this.handleCarouselMouseLeave}
                      dangerouslySetInnerHTML={{ __html: rowHtml }}
                    />
                  )}
                </div>
              ) : (
                (loadingTabs || this.state.loadingItems) ? (
                  <div className={`custom-row-items-${targetListClassSafe}`}>
                    <Loader isArabic={isArabic} />
                  </div>
                ) : (
                  <div
                    className={`custom-row-items-${targetListClassSafe}`}
                    onMouseEnter={this.handleCarouselMouseEnter}
                    onMouseLeave={this.handleCarouselMouseLeave}
                    dangerouslySetInnerHTML={{ __html: rowHtml }}
                  />
                )
              )}
            </div>
          </>
        )}
      </>
    );
    return (
      <div ref={this.rootRef}>
        {showFiltersSidebarLayout ? (
          <div className="dl-page-layout" style={{ display: 'flex', alignItems: 'flex-start', gap: '16px' }}>
            <div className="dl-page-main" style={{ flex: '1 1 auto', minWidth: 0 }}>
              {mainContent}
            </div>

            <div className="dl-page-filters" style={{ flex: '0 0 340px' }}>
              <div
                className="lookup-filters-container dl-filters"
                dir={isArabic ? 'rtl' : 'ltr'}
                dangerouslySetInnerHTML={{ __html: this.state.dropdownFilterTemplates || "" }}
              ></div>
            </div>
          </div>
        ) : (
          mainContent
        )}

        {/* Pagination */}
        {
          enablePager && totalPages > 1 && (
            <div className="pagination-controls dl-pagination d-flex justify-content-between" style={{ borderTop: "1px solid #CCD6E0", marginTop: "3rem", paddingTop: "2rem" }}>
              <button className="btn mx-1 dl-pagination__nav-btn dl-pagination__prev-btn" disabled={currentPage === 1} onClick={() => this.handlePageChange(currentPage - 1, totalPages)}>
                <div className="hide-en d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--ar" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                  </svg>
                  <span className="dl-pagination__nav-text">السابق</span>
                </div>
                <div className="hide-ar d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--en" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                  </svg>
                  <span className="dl-pagination__nav-text">Previous</span>
                </div>
              </button>

              <div className="d-flex align-items-center dl-pagination__pages">
                {(() => {
                  const windowSize = this.getPaginationWindowSize();
                  const w = this.getPaginationWindow(currentPage, totalPages, windowSize);
                  return (
                    <>
                      {w.hasPrevEllipsis && (
                        <button
                          key="dl-pagination-ellipsis-prev"
                          className="btn pagination-btn mx-1 dl-pagination__page-btn btn-outline-primary"
                          onClick={() => this.handlePageChange(w.prevWindowPage, totalPages)}
                          aria-label="Previous pages"
                        >
                          ...
                        </button>
                      )}

                      {w.pages.map((pageNumber) => {
                        const displayNumber = isArabic ? pageNumber.toLocaleString('ar-EG') : pageNumber;
                        return (
                          <button
                            key={pageNumber}
                            className={`btn pagination-btn mx-1 dl-pagination__page-btn ${currentPage === pageNumber ? "default-active" : "btn-outline-primary"}`}
                            onClick={() => this.handlePageChange(pageNumber, totalPages)}
                          >
                            {displayNumber}
                          </button>
                        );
                      })}

                      {w.hasNextEllipsis && (
                        <button
                          key="dl-pagination-ellipsis-next"
                          className="btn pagination-btn mx-1 dl-pagination__page-btn btn-outline-primary"
                          onClick={() => this.handlePageChange(w.nextWindowPage, totalPages)}
                          aria-label="Next pages"
                        >
                          ...
                        </button>
                      )}
                    </>
                  );
                })()}
              </div>

              <button className="btn mx-1 dl-pagination__nav-btn dl-pagination__next-btn" disabled={currentPage === totalPages} onClick={() => this.handlePageChange(currentPage + 1, totalPages)}>
                <div className="hide-ar d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--en" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <span className="dl-pagination__nav-text">Next</span>
                  <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                  </svg>
                </div>
                <div className="hide-en d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--ar" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <span className="dl-pagination__nav-text">التالي</span>
                  <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                  </svg>
                </div>
              </button>
            </div>
          )
        }
      </div>
    );
  }
}
