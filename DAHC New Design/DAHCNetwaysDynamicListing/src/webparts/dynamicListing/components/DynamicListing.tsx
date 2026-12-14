import * as React from "react";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { IDynamicListingProps } from "./IDynamicListingProps";
import { getSP } from "../pnpjsConfig";
import { format } from "date-fns";
import SocialComponent from "./SocialComponent";
import SearchComponent from "./SearchComponent";
import ReactDOM from "react-dom";
import styles from "./DynamicListing.module.scss";
import { ERROR_MAP } from "./errors";
// import { Items } from "@pnp/sp/items";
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
  // Year/Month dropdowns rendered next to the search box.
  searchDateYear: string;
  searchDateMonth: string; // 3-letter English abbreviation (Jan, Feb, ...)
  searchDateField: string;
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

// Invisible marker injected in place of an empty field value. A post-render DOM pass
// (applyEmptyFieldStatus) finds each marker, tags its wrapping element with
// data-status="Empty", then removes the marker.
// const EMPTY_FIELD_SENTINEL = '<span data-dl-empty-field="1" style="display:none"></span>';

// Special marker for empty Location / ArabicLocation values. Unlike the generic
// sentinel above (which only tags its immediate wrapper with data-status="Empty"),
// this one instructs the post-render pass (applyEmptyFieldStatus) to fully HIDE the
// nearest containing block element (e.g. <div class="events-location"> or the
// specific <div class="announce-datelocation"> that holds the location) instead of
// rendering the "Not Listed" fallback text. Only the container holding this token is
// hidden, so other locations reusing the same wrapper class are unaffected.
const EMPTY_LOCATION_FIELD_SENTINEL = '<span data-dl-empty-location="1" style="display:none"></span>';

export default class DynamicListing extends React.Component<
  IDynamicListingProps,
  IDynamicListingState
> {
  private autoSlideInterval: any = null;
  private carouselTransitionTimeout: any = null;
  private carouselItemsCount: number = 0;
  private carouselClonesCount: number = 0;
  private rootRef = React.createRef<HTMLDivElement>();
  private notificationClickBound: boolean = false;
  private locationInteractionBound: boolean = false;
  private touchStartX: number = 0;
  private touchStartY: number = 0;
  private carouselRenderCache?: {
    key: any;
    rowHtml: string;
    filteredItems: any[];
    totalPages: number;
  };
  private dateFilterRendered: boolean = false;
  private dateFilterContainer: HTMLElement | null = null;
  private searchTimeout: any = null;
  private searchTextCache = new WeakMap<object, string>();
  private cachedTemplateFields: Set<string> | null = null;
  private cachedTemplateFieldsSource: string = '';
  private searchFocusPending: boolean = false;
  private currentUserId: number | null = null;
  private currentUserNameId: string = "";
  private currentUserLoginName: string = "";
  private currentUserEmail: string = "";
  private currentUserTitle: string = "";
  private currentUserPromise: Promise<void> | null = null;

  // private isTransitioning: boolean = false;
  // private isPaused: boolean = false;
  private calendarRef = React.createRef<HTMLDivElement>();
  private readonly lookupArabicTitleFieldCache = new Map<string, Promise<string | null>>();

  // ── Separate Folders / Quick Links mode ──────────────────────────
  private isSeparateFoldersMode(): boolean {
    return String(this.props.enableFetchSeparateFolders || 'false') === 'true';
  }

  private getSeparateFoldersLists(): string[] {
    const val = this.props.separateFoldersLists;
    if (Array.isArray(val)) return val.map(v => String(v).trim()).filter(Boolean);
    if (typeof val === 'string') return (val as string).split(',').map(v => v.trim()).filter(Boolean);
    return [];
  }

  private isSeparateFoldersInternalItemsMode(): boolean {
    return String(this.props.separateFoldersFetchInternalItems || 'false') === 'true';
  }

  private shouldHideSeparateFoldersFolders(): boolean {
    return String(this.props.separateFoldersHideFolders || 'false') === 'true';
  }

  private getSeparateFoldersDisplayLimit(): number {
    const totalLimitRaw = Number(this.props.separateFoldersItemsPerList);
    return Number.isFinite(totalLimitRaw) && totalLimitRaw > 0 ? totalLimitRaw : 5;
  }

  private applySeparateFoldersLinkBehavior(url: string, isFolder: boolean = false): string {
    const rawUrl = String(url || '').trim();
    if (!rawUrl) return '';

    const behavior = String(this.props.separateFoldersLinkBehavior || 'default').toLowerCase();
    if (behavior === 'default') return rawUrl;
    if (behavior === 'download' && isFolder) return rawUrl;

    const parts = rawUrl.split('#');
    const beforeHash = parts[0] || '';
    const hash = parts.length > 1 ? `#${parts.slice(1).join('#')}` : '';

    const qIndex = beforeHash.indexOf('?');
    const base = qIndex >= 0 ? beforeHash.substring(0, qIndex) : beforeHash;
    const queryString = qIndex >= 0 ? beforeHash.substring(qIndex + 1) : '';
    const params = new URLSearchParams(queryString);

    if (behavior === 'open') {
      params.set('web', '1');
      params.delete('download');
    } else if (behavior === 'download') {
      // Some tenants block /_layouts/15/download.aspx; keep file URL and hint download.
      params.set('download', '1');
      params.delete('web');
    }

    const nextQuery = params.toString();
    return `${base}${nextQuery ? `?${nextQuery}` : ''}${hash}`;
  }

  private parseSeparateFoldersLinks(): Record<string, string> {
    const raw = String(this.props.separateFoldersLinks || '');
    const map: Record<string, string> = {};
    raw.split('\n').forEach(line => {
      const sep = line.indexOf('|');
      if (sep > 0) {
        const name = line.substring(0, sep).trim();
        const url = line.substring(sep + 1).trim();
        if (name) map[name] = url;
      }
    });
    return map;
  }

  // ─────────────────────────────────────────────────────────────────

  private async getArabicTitleInternalNameForList(targetSP: SPFI, listId: string): Promise<string | null> {
    const id = String(listId || '').trim().replace(/[{}]/g, '');
    if (!id) return null;
    const key = JSON.stringify([this.props.context.pageContext.site.absoluteUrl, this.props.siteRoot, id.toLowerCase()]);
    let request = this.lookupArabicTitleFieldCache.get(key);
    if (!request) {
      request = this.resolveArabicTitleInternalName(targetSP, id).catch(() => {
        this.lookupArabicTitleFieldCache.delete(key);
        return null;
      });
      this.lookupArabicTitleFieldCache.set(key, request);
    }
    return request;
  }

  private async resolveArabicTitleInternalName(targetSP: SPFI, listId: string): Promise<string | null> {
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

    return foundExact ? String(foundExact) : (foundHeuristic ? String(foundHeuristic) : null);
  }

  private getCurrentUserId(): number | null {
    try {
      if (this.currentUserId != null && Number.isFinite(this.currentUserId) && this.currentUserId > 0) {
        return this.currentUserId;
      }
      const id = (this.props?.context as any)?.pageContext?.legacyPageContext?.userId;
      const n = Number(id);
      if (Number.isFinite(n) && n > 0) {
        this.currentUserId = n;
        return n;
      }
      return null;
    } catch {
      return null;
    }
  }

  private getCurrentUserNameId(): string {
    if (this.currentUserNameId) {
      return this.currentUserNameId;
    }
    try {
      const win = typeof window !== 'undefined' ? (window as any) : null;
      if (win?.__CURRENT_USER_NAME_ID__) {
        this.currentUserNameId = String(win.__CURRENT_USER_NAME_ID__).trim();
        return this.currentUserNameId;
      }
      if (win?._currentUserNameId) {
        this.currentUserNameId = String(win._currentUserNameId).trim();
        return this.currentUserNameId;
      }
    } catch {
      // ignore
    }
    return "";
  }

  private async ensureCurrentUserData(): Promise<void> {
    if (this.currentUserNameId && this.currentUserId) {
      return;
    }
    if (this.currentUserPromise) {
      return this.currentUserPromise;
    }

    this.currentUserPromise = (async () => {
      try {
        // 1. Try global window cache (e.g. set by notification extension)
        if (typeof window !== 'undefined') {
          const win = window as any;
          if (!this.currentUserNameId) {
            const winNameId = win.__CURRENT_USER_NAME_ID__ || win._currentUserNameId;
            if (winNameId) {
              this.currentUserNameId = String(winNameId).trim();
            }
          }
          if (!this.currentUserId && win._currentUserId) {
            const n = Number(win._currentUserId);
            if (Number.isFinite(n) && n > 0) this.currentUserId = n;
          }
        }

        // 2. Try legacyPageContext and pageContext.user
        const legacy = (this.props?.context as any)?.pageContext?.legacyPageContext;
        if (!this.currentUserId && legacy?.userId) {
          const n = Number(legacy.userId);
          if (Number.isFinite(n) && n > 0) this.currentUserId = n;
        }
        if (!this.currentUserLoginName && legacy?.userLoginName) {
          this.currentUserLoginName = String(legacy.userLoginName || '').trim();
        }
        if (!this.currentUserEmail && legacy?.userEmail) {
          this.currentUserEmail = String(legacy.userEmail || '').trim();
        }
        if (!this.currentUserTitle && legacy?.userDisplayName) {
          this.currentUserTitle = String(legacy.userDisplayName || '').trim();
        }

        const pageUser = (this.props?.context as any)?.pageContext?.user;
        if (!this.currentUserLoginName && pageUser?.loginName) {
          this.currentUserLoginName = String(pageUser.loginName || '').trim();
        }
        if (!this.currentUserEmail && pageUser?.email) {
          this.currentUserEmail = String(pageUser.email || '').trim();
        }
        if (!this.currentUserTitle && pageUser?.displayName) {
          this.currentUserTitle = String(pageUser.displayName || '').trim();
        }

        // If currentUserNameId is already resolved, save to window and finish
        if (this.currentUserNameId) {
          if (typeof window !== 'undefined') {
            (window as any).__CURRENT_USER_NAME_ID__ = this.currentUserNameId;
          }
          return;
        }

        // 3. Query SharePoint currentUser from siteRoot web or current web
        try {
          const targetSP = this.props.siteRoot
            ? getSP(this.props.context, this.props.siteRoot)
            : getSP(this.props.context);
          const user: any = await targetSP.web.currentUser();
          if (user) {
            if (user.Id && (!this.currentUserId || this.currentUserId <= 0)) {
              const n = Number(user.Id);
              if (Number.isFinite(n) && n > 0) this.currentUserId = n;
            }
            const nameId = user?.UserId?.NameId ?? (user?.UserId as any)?.UserName ?? (user?.UserId as any)?.nameId;
            if (nameId != null && String(nameId).trim() !== '') {
              this.currentUserNameId = String(nameId).trim();
            }
            if (user.LoginName && !this.currentUserLoginName) {
              this.currentUserLoginName = String(user.LoginName).trim();
            }
            if (user.Email && !this.currentUserEmail) {
              this.currentUserEmail = String(user.Email).trim();
            }
            if (user.Title && !this.currentUserTitle) {
              this.currentUserTitle = String(user.Title).trim();
            }
          }
        } catch {
          // Fallback to base SP if siteRoot web failed
          try {
            const sp = getSP(this.props.context);
            const user: any = await sp.web.currentUser();
            if (user) {
              if (user.Id && (!this.currentUserId || this.currentUserId <= 0)) {
                const n = Number(user.Id);
                if (Number.isFinite(n) && n > 0) this.currentUserId = n;
              }
              const nameId = user?.UserId?.NameId ?? (user?.UserId as any)?.UserName ?? (user?.UserId as any)?.nameId;
              if (nameId != null && String(nameId).trim() !== '') {
                this.currentUserNameId = String(nameId).trim();
              }
            }
          } catch {
            // ignore
          }
        }

        // 4. Fallback to direct REST fetch if nameId still not found
        if (!this.currentUserNameId) {
          try {
            const webUrl = (this.props?.context as any)?.pageContext?.web?.absoluteUrl || window.location.origin;
            const res = await fetch(`${webUrl}/_api/web/currentuser`, {
              headers: { 'Accept': 'application/json;odata=verbose' }
            });
            if (res.ok) {
              const data = await res.json();
              const u = data?.d || data;
              if (u) {
                if (u.Id && (!this.currentUserId || this.currentUserId <= 0)) {
                  const n = Number(u.Id);
                  if (Number.isFinite(n) && n > 0) this.currentUserId = n;
                }
                const nameId = u?.UserId?.NameId ?? (u?.UserId as any)?.UserName ?? (u?.UserId as any)?.nameId;
                if (nameId != null && String(nameId).trim() !== '') {
                  this.currentUserNameId = String(nameId).trim();
                }
              }
            }
          } catch {
            // ignore
          }
        }

        // 5. Store globally for other components / customizer
        if (typeof window !== 'undefined') {
          const win = window as any;
          if (this.currentUserNameId) {
            win.__CURRENT_USER_NAME_ID__ = this.currentUserNameId;
            win._currentUserNameId = this.currentUserNameId;
          }
          if (this.currentUserId) {
            win._currentUserId = this.currentUserId;
          }
        }
      } catch {
        // ignore
      }
    })();

    return this.currentUserPromise;
  }

  // SharePoint checkbox fields can arrive as boolean, number, or string (e.g. "true"/"false", "1"/"0").
  private parseTruthyFlag(value: any): boolean {
    if (typeof value === 'boolean') return value;
    if (typeof value === 'number') return value === 1;
    if (typeof value === 'string') {
      const v = value.trim().toLowerCase();
      return v === 'true' || v === '1' || v === 'yes' || v === 'y' || v === 'on';
    }
    return false;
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

  private openLocationMapPin = (rawHref: string): void => {
    const href = String(rawHref || '').trim();
    if (!href) return;

    try {
      window.open(href, '_blank', 'noopener,noreferrer');
    } catch {
      window.open(href, '_blank');
    }
  };

  private onLocationInteractionClick = (ev: MouseEvent): void => {
    const target = ev.target as HTMLElement | null;
    if (!target) return;

    const locationTrigger = target.closest('[data-location-map-pin]') as HTMLElement | null;
    if (!locationTrigger) return;

    const href = String(locationTrigger.getAttribute('data-location-map-pin') || '').trim();
    if (!href) return;

    ev.preventDefault();
    ev.stopPropagation();
    ev.stopImmediatePropagation();
    this.openLocationMapPin(href);
  };

  private onLocationInteractionPointerDown = (ev: PointerEvent): void => {
    const target = ev.target as HTMLElement | null;
    if (!target) return;

    const locationTrigger = target.closest('[data-location-map-pin]') as HTMLElement | null;
    if (!locationTrigger) return;

    // Intercept early so card-level click handlers never receive this interaction.
    ev.preventDefault();
    ev.stopPropagation();
    ev.stopImmediatePropagation();
  };

  private onLocationInteractionKeyDown = (ev: KeyboardEvent): void => {
    const target = ev.target as HTMLElement | null;
    if (!target) return;

    const locationTrigger = target.closest('[data-location-map-pin]') as HTMLElement | null;
    if (!locationTrigger) return;

    if (ev.key !== 'Enter' && ev.key !== ' ') return;

    const href = String(locationTrigger.getAttribute('data-location-map-pin') || '').trim();
    if (!href) return;

    ev.preventDefault();
    ev.stopPropagation();
    ev.stopImmediatePropagation();
    this.openLocationMapPin(href);
  };

  private bindLocationInteractions = (): void => {
    if (this.locationInteractionBound) return;

    // Register at WINDOW level in capture so these fire before SharePoint's
    // document-level SPA router which would otherwise intercept anchor clicks
    // and navigate to the details page before any root-div handlers run.
    window.addEventListener('pointerdown', this.onLocationInteractionPointerDown as any, true);
    window.addEventListener('click', this.onLocationInteractionClick as any, true);
    window.addEventListener('keydown', this.onLocationInteractionKeyDown as any, true);
    this.locationInteractionBound = true;
  };

  private unbindLocationInteractions = (): void => {
    if (!this.locationInteractionBound) return;

    window.removeEventListener('pointerdown', this.onLocationInteractionPointerDown as any, true);
    window.removeEventListener('click', this.onLocationInteractionClick as any, true);
    window.removeEventListener('keydown', this.onLocationInteractionKeyDown as any, true);
    this.locationInteractionBound = false;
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

      // 1) Handle Delete Button click inside the card (No Page Reload)
      const deleteBtn = target.closest && (target.closest('.career-notification-delete') as HTMLElement | null);
      if (deleteBtn) {
        ev.preventDefault();
        ev.stopPropagation();
        ev.stopImmediatePropagation();

        const card = deleteBtn.closest('.career-notification-card') as HTMLElement | null;
        const idRaw =
          deleteBtn.getAttribute('data-notification-id') ||
          deleteBtn.getAttribute('data-id') ||
          card?.getAttribute('data-notification-id') ||
          card?.getAttribute('data-id') ||
          '';
        const notificationItemId = Number(idRaw);

        if (!Number.isFinite(notificationItemId) || notificationItemId <= 0) {
          return;
        }

        // Optimistically remove item from React state so list & pagination update instantly
        this.setState((prevState) => {
          const filterOut = (arr: any[]) =>
            Array.isArray(arr) ? arr.filter((item) => Number(item?.Id || item?.ID) !== notificationItemId) : [];

          const nextMaster = filterOut(prevState.masterItems);
          const nextAll = filterOut(prevState.allItems);
          const nextItems = filterOut(prevState.items);

          const perPage = this.props.itemsPerPage ? parseInt(this.props.itemsPerPage.toString(), 10) : 0;
          const totalPages = perPage > 0 ? Math.max(1, Math.ceil(nextMaster.length / perPage)) : 1;
          const nextPage = Math.min(prevState.currentPage, totalPages);

          return {
            masterItems: nextMaster,
            allItems: nextAll,
            items: nextItems,
            currentPage: nextPage
          };
        });

        // Perform background SharePoint deletion
        try {
          const listTitle = this.getTargetListTitleForIsViewUpdate() || "Notifications";
          const { context, siteRoot } = this.props;
          const targetSP: SPFI = siteRoot ? getSP(context, siteRoot) : getSP(context);

          await targetSP.web.lists.getByTitle(listTitle).items.getById(notificationItemId).delete();
          
          // Notify the header bell application customizer to sync its badge & panel
          window.dispatchEvent(new CustomEvent('career:notifications:updated'));
        } catch (err) {
          console.error('[DynamicListing] Failed to delete notification:', err);
          void this.loadItems(); // Re-sync if API call failed
        }
        return;
      }

      // 2) Handle Card Click (Mark as read & redirect)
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
    const currentUserNameId = this.getCurrentUserNameId();
    const userNameToken = currentUserNameId || (currentUserId != null ? String(currentUserId) : "");

    // 1) Replace user name/NameId tokens first (more specific tokens first)
    // Supports: {{CurrentUserId.userName}}, {{CurrentUserId.NameId}}, {{CurrentUserNameId}}, {{CurrentUserName}}, etc.
    out = out.replace(/\{\{\s*CurrentUser(?:Id)?\.(?:userName|nameId|userNameId)\s*\}\}/gi, userNameToken);
    out = out.replace(/\{\{\s*CurrentUserName(?:Id)?\s*\}\}/gi, userNameToken);
    out = out.replace(/\{\{\s*CurrentUser\.LoginName\s*\}\}/gi, this.currentUserLoginName || userNameToken);
    out = out.replace(/\{\{\s*CurrentUser\.Email\s*\}\}/gi, this.currentUserEmail || "");
    out = out.replace(/\{\{\s*CurrentUser\.Title\s*\}\}/gi, this.currentUserTitle || "");

    // 2) Replace standard {{CurrentUserId}}
    if (currentUserId != null) {
      out = out.replace(/\{\{\s*CurrentUserId\s*\}\}/gi, String(currentUserId));
    } else if (currentUserNameId) {
      out = out.replace(/\{\{\s*CurrentUserId\s*\}\}/gi, currentUserNameId);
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

  private getHistoryRecordTimestamp(item: any): number {
    const candidates = [item?.Created, item?.Modified];
    for (const candidate of candidates) {
      if (candidate === null || candidate === undefined || String(candidate).trim() === '') continue;
      const timestamp = new Date(candidate).getTime();
      if (Number.isFinite(timestamp)) return timestamp;
    }

    try {
      const logs = typeof item?.Logs === 'string' ? JSON.parse(item.Logs) : null;
      const timestamp = logs?.timestamp ? new Date(logs.timestamp).getTime() : NaN;
      return Number.isFinite(timestamp) ? timestamp : 0;
    } catch {
      return 0;
    }
  }

  private normalizeStatusClassValue(value: any): string {
    const raw = String(value ?? '').trim().toLowerCase();
    if (!raw) return '';
    return raw
      .replace(/[_\s]+/g, '-')
      .replace(/[^a-z0-9-]/g, '')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '');
  }

  private resolveHistoryStatusValue(item: any): string {
    const direct = String(item?.HistoryStatusValue || '').trim();
    if (direct) return direct;

    const changedField = String(
      item?.ChangedField || item?.['Changed Field'] || item?.Changed_x0020_Field || ''
    ).trim();
    const changedValue = String(
      item?.ChangedValue || item?.['Changed Value'] || item?.Changed_x0020_Value || ''
    ).trim();

    if (/\bstatus\b/i.test(changedField) && changedValue) {
      return this.stripHtmlTags(changedValue).replace(/\s+/g, ' ').trim();
    }

    try {
      const logsRaw = item?.Logs;
      if (typeof logsRaw === 'string' && logsRaw.trim()) {
        const parsed = JSON.parse(logsRaw);
        const logField = String(parsed?.changedField || parsed?.field || '').trim();
        const logValue = parsed?.newValue;
        if (/\bstatus\b/i.test(logField) && logValue !== null && logValue !== undefined) {
          const normalized = Array.isArray(logValue)
            ? logValue.map((v: any) => String(v ?? '').trim()).filter(Boolean).join(', ')
            : String(logValue).trim();
          return this.stripHtmlTags(normalized).replace(/\s+/g, ' ').trim();
        }
      }
    } catch {
      // Ignore malformed history logs payload.
    }

    return '';
  }

  private injectCaseHistoryStatusClass(templateHtml: string, normalizedStatusClass: string): string {
    if (!normalizedStatusClass) return templateHtml;

    try {
      const root = document.createElement('div');
      root.innerHTML = templateHtml;

      // Case 1: grouped multi-field update — find the subchange whose field is Status/Case Status
      // and add data-status to its .history-subchange-value element.
      const subchanges = Array.from(root.querySelectorAll('.history-subchange')) as HTMLElement[];
      let injectedIntoSubchange = false;

      subchanges.forEach((subchange) => {
        const fieldEl = subchange.querySelector('.history-subchange-field') as HTMLElement | null;
        const valueEl = subchange.querySelector('.history-subchange-value') as HTMLElement | null;
        if (!valueEl) return;

        const fieldText = String(fieldEl?.textContent || '')
          .replace(/\s+/g, ' ')
          .trim()
          .toLowerCase();

        if (!/\bstatus\b/.test(fieldText)) return;

        const valueText = String(valueEl.textContent || '')
          .replace(/\s+/g, ' ')
          .trim();

        const normalized = this.normalizeStatusClassValue(valueText) || normalizedStatusClass;
        if (!normalized) return;

        valueEl.setAttribute('data-status', normalized);
        injectedIntoSubchange = true;
      });

      // Case 2: single-field status-only update — no .history-subchange elements exist.
      // The value is directly inside .history-value-text. Add data-status there instead.
      if (!injectedIntoSubchange) {
        const valueTextEl = root.querySelector('.history-value-text') as HTMLElement | null;
        if (valueTextEl) {
          valueTextEl.setAttribute('data-status', normalizedStatusClass);
        }
      }

      return root.innerHTML;
    } catch {
      return templateHtml;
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

    // Map actionId → index in groups[]. Allows non-consecutive items that share the same
    // actionId (e.g. when Promise.all writes arrive at slightly different Modified timestamps
    // and get interleaved with items from other edits after the sort) to still merge into
    // one group. Items without an actionId fall back to the previous consecutive-only logic.
    const actionIdGroupIndex = new Map<string, number>();

    for (const it of items) {
      const actionId = this.extractHistoryActionId(it);

      if (actionId) {
        if (actionIdGroupIndex.has(actionId)) {
          // Non-consecutive hit: add to the existing group rather than starting a new one.
          groups[actionIdGroupIndex.get(actionId)!].__items.push(it);
        } else {
          // First time we see this actionId: register and create a new group.
          actionIdGroupIndex.set(actionId, groups.length);
          groups.push({ __groupKey: actionId, __items: [it] });
        }
      } else {
        // No actionId available: keep the safe consecutive-only grouping via fallback key
        // so unrelated items that happen to share Created/UpdatedBy/Status are not merged.
        const fallbackKey = makeFallbackKey(it);
        const last = groups.length > 0 ? groups[groups.length - 1] : null;
        // Only merge into the immediately preceding group if it is also a fallback group
        // (i.e. its key is not registered as an actionId group).
        if (last && last.__groupKey === fallbackKey && !actionIdGroupIndex.has(last.__groupKey)) {
          last.__items.push(it);
        } else {
          groups.push({ __groupKey: fallbackKey, __items: [it] });
        }
      }
    }

    const getGroupTimestamp = (group: any): number => {
      return Math.max(0, ...group.__items.map((item: any) => this.getHistoryRecordTimestamp(item)));
    };
    groups.sort((a, b) => getGroupTimestamp(b) - getGroupTimestamp(a));

    return groups.map((g) => {
      const first = g.__items[0] || {};
      if (g.__items.length <= 1) {
        return first;
      }

      const status = String(first.Status || '').trim();
      const merged: any = { ...first };

      // Remove SharePoint internal-name variants that would cause renderTemplate's
      // keyVariations loop (_x0020_ stripping) to collide with the explicitly-set
      // ChangedValue/ChangedField tokens.  Without this, a date value in
      // Changed_x0020_Value (e.g. "2026-01-20T00:00:00Z" for StartDate) triggers
      // the ISO-date early-return path, which replaces {{ChangedValue}} with a raw
      // formatted date and early-exits — so the explicit merged.ChangedValue
      // (the grouped subchanges HTML) never gets rendered.
      delete merged['Changed_x0020_Field'];
      delete merged['Changed_x0020_Field0'];
      delete merged['Changed_x0020_Value'];
      delete merged['Changed_x0020_Value0'];

      const label = (entityLabel || 'case').toLowerCase() === 'job'
        ? {
          created: this.state.isArabic ? 'تم إنشاء الوظيفة' : 'Job Created',
          deleted: this.state.isArabic ? 'تم حذف الوظيفة' : 'Job Deleted',
          comments: this.state.isArabic ? 'تم إضافة تعليق' : 'Comment Added',
          updated: this.state.isArabic ? 'تم تحديث الوظيفة' : 'Job Changed'
        }
        : {
          created: this.state.isArabic ? 'تم إنشاء الحالة' : 'Case Created',
          deleted: this.state.isArabic ? 'تم حذف الحالة' : 'Case Deleted',
          comments: this.state.isArabic ? 'تم إضافة تعليق' : 'Comment Added',
          updated: this.state.isArabic ? 'تم تحديث الحالة' : 'Case Changed'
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

      const isDateOnlyHistoryField = (fieldLabel: string): boolean => {
        const normalized = String(fieldLabel || '').toLowerCase().replace(/[\s_-]+/g, '');
        return /(date|on|by|until|deadline)$/.test(normalized);
      };

      const formatHistoryDateOnly = (dateObj: Date): string => {
        if (!(dateObj instanceof Date) || isNaN(dateObj.getTime())) return '';
        const monthsShortEN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const dd = String(dateObj.getDate()).padStart(2, '0');
        const mmm = monthsShortEN[dateObj.getMonth()] || '';
        if (!mmm) return '';
        return `${dd} ${mmm} ${dateObj.getFullYear()}`;
      };

      const parseAndFormatDateOnly = (raw: string): string => {
        const s = String(raw || '').trim();
        if (!s) return '';

        // yyyy-mm-dd or yyyy/mm/dd
        let m = s.match(/^(\d{4})[-\/](\d{2})[-\/](\d{2})$/);
        if (m) {
          const y = Number(m[1]);
          const mo = Number(m[2]);
          const d = Number(m[3]);
          const dt = new Date(y, mo - 1, d);
          if (!isNaN(dt.getTime()) && dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
            return formatHistoryDateOnly(dt);
          }
        }

        // dd-mm-yyyy or dd/mm/yyyy
        m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
        if (m) {
          const d = Number(m[1]);
          const mo = Number(m[2]);
          const y = Number(m[3]);
          const dt = new Date(y, mo - 1, d);
          if (!isNaN(dt.getTime()) && dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
            return formatHistoryDateOnly(dt);
          }
        }

        return '';
      };

      const formatIfIsoDateTime = (v: string, fieldLabel?: string): string => {
        const s = String(v ?? '').trim();
        if (!s) return '';
        if (/^\d{4}-\d{2}-\d{2}T/.test(s)) {
          const normalizedField = String(fieldLabel || '').toLowerCase().replace(/[\s_-]+/g, '');
          if (/^(start|closing)date$/.test(normalizedField) && /(?:Z|[+-]\d{2}:?\d{2})$/i.test(s)) {
            const timestamp = new Date(s);
            if (!isNaN(timestamp.getTime())) {
              return new Intl.DateTimeFormat('en-GB', {
                timeZone: 'Asia/Dubai', day: '2-digit', month: 'short', year: 'numeric'
              }).format(timestamp);
            }
          }
          const { date, full } = this.formatDateTimeUniversal(s);
          if (isDateOnlyHistoryField(String(fieldLabel || ''))) {
            const formattedIsoDateOnly = parseAndFormatDateOnly(String(s).slice(0, 10));
            return formattedIsoDateOnly || date || full || s;
          }
          return full || s;
        }
        const formattedDateOnly = parseAndFormatDateOnly(s);
        if (formattedDateOnly) {
          return formattedDateOnly;
        }
        return s;
      };

      const getFirstNonEmpty = (obj: any, keys: string[]): string => {
        for (const k of keys) {
          const v = obj?.[k];
          if (v !== null && v !== undefined) {
            const s = String(v).trim();
            if (s) return s;
          }
        }
        return '';
      };

      const getLoggedHistoryValue = (x: any): string => {
        try {
          const logsRaw = x?.Logs;
          if (typeof logsRaw !== 'string' || !logsRaw.trim()) return '';
          const candidate = JSON.parse(logsRaw)?.newValue;
          if (candidate === null || candidate === undefined) return '';
          if (Array.isArray(candidate)) {
            return candidate.map((v: any) => String(v ?? '').trim()).filter(Boolean).join(', ');
          }
          if (typeof candidate === 'object') {
            const value = String(candidate?.Title || candidate?.lookupValue || candidate?.name || candidate?.value || '').trim();
            return value || JSON.stringify(candidate);
          }
          return String(candidate).trim();
        } catch {
          return '';
        }
      };

      const getHistoryFieldLabel = (x: any): string => {
        return getFirstNonEmpty(x, [
          'ChangedField',
          'Changed Field',
          'Changed_x0020_Field',
          'Changed_x0020_Field0'
        ]);
      };

      const normalizeHistoryFieldLabel = (rawField: string): string => {
        return String(rawField || '').replace(/\s+(changed|added|made)\s*$/i, '').trim();
      };

      const isRichTextHistoryField = (fieldLabel: string): boolean => {
        const value = String(fieldLabel || '').toLowerCase().replace(/\s+/g, '');
        const candidates = [
          'jobpurpose', 'description', 'body', 'arabicbody', 'arabicjobpurpose',
          'content', 'details', 'notesbody', 'notes', 'purpose'
        ];
        return candidates.some((k) => value === k || value.endsWith(k) || value.includes(k));
      };

      const hasRichTextMarkup = (value: string): boolean => {
        return /<(?:p|ul|ol|li|img|a|table|thead|tbody|tr|td|th|h[1-6]|strong|em|u|blockquote)\b/i.test(value);
      };

      const sanitizeRichTextHistoryHtml = (html: string): string => {
        const base = String(html || '')
          .replace(/<script[\s\S]*?<\/script>/gi, '')
          .replace(/<iframe[\s\S]*?<\/iframe>/gi, '')
          .replace(/on\w+\s*=\s*"[^"]*"/gi, '')
          .replace(/on\w+\s*=\s*'[^']*'/gi, '')
          .replace(/javascript\s*:/gi, '');

        const addInlineStyle = (input: string, tag: string, style: string): string => {
          return input.replace(new RegExp(`<${tag}\\b([^>]*)>`, 'gi'), (_m, attrs: string) => {
            const rawAttrs = String(attrs || '');
            const styleMatch = rawAttrs.match(/style\s*=\s*(["'])([\s\S]*?)\1/i);
            if (styleMatch) {
              const quote = styleMatch[1] || '"';
              const existing = styleMatch[2] || '';
              const merged = `${existing}; ${style}`.replace(/\s+/g, ' ').trim();
              return `<${tag}${rawAttrs.replace(styleMatch[0], `style=${quote}${merged}${quote}`)}>`;
            }
            return `<${tag}${rawAttrs} style="${style}">`;
          });
        };

        let out = base;
        out = addInlineStyle(out, 'p', 'margin: 0.3rem 0; line-height: 1.65;');
        out = addInlineStyle(out, 'ul', 'list-style-type: disc; padding-inline-start: 1.25rem; margin: 0.4rem 0;');
        out = addInlineStyle(out, 'ol', 'list-style-type: decimal; padding-inline-start: 1.25rem; margin: 0.4rem 0;');
        out = addInlineStyle(out, 'li', 'display: list-item; margin-bottom: 0.2rem; line-height: 1.65;');
        out = addInlineStyle(out, 'strong', 'font-weight: bold;');
        out = addInlineStyle(out, 'em', 'font-style: italic;');
        return out;
      };

      const extractDisplayValue = (x: any, fieldLabel?: string): string => {
        let raw = getFirstNonEmpty(x, [
          'ChangedValue',
          'Changed Value',
          'Changed_x0020_Value',
          'Changed_x0020_Value0'
        ]);

        const loggedValue = getLoggedHistoryValue(x);
        // Prefer the submitted log value when it retains formatting. If the log
        // contains plain text, preserve rich markup still available in ChangedValue.
        if (
          loggedValue &&
          isRichTextHistoryField(String(fieldLabel || '')) &&
          (hasRichTextMarkup(loggedValue) || !hasRichTextMarkup(raw))
        ) {
          raw = loggedValue;
        } else if (!raw) {
          raw = loggedValue;
        }

        const decodeHtmlEntities = (s: string): string => {
          return String(s || '')
            .replace(/&#58;/gi, ':')
            .replace(/&nbsp;/gi, ' ')
            .replace(/&#x2f;/gi, '/')
            .replace(/&#47;/gi, '/');
        };

        // SharePoint history often stores date values as HTML wrappers like:
        // <div class="ExternalClass...">2026-05-23T20&#58;00&#58;00.000Z</div>
        // For date-only fields, strip wrappers/entities first, then format.
        if (isDateOnlyHistoryField(String(fieldLabel || ''))) {
          const normalizedDateRaw = decodeHtmlEntities(this.stripHtmlTags(String(raw || '')).trim());
          return formatIfIsoDateTime(normalizedDateRaw, fieldLabel);
        }

        return formatIfIsoDateTime(raw, fieldLabel);
      };

      const extractPlainTextDisplayValue = (x: any, fieldLabel?: string): string => {
        const raw = extractDisplayValue(x, fieldLabel);
        const stripped = this.stripHtmlTags(String(raw || '')).replace(/\s+/g, ' ').trim();
        return formatIfIsoDateTime(stripped, fieldLabel);
      };

      const toYesNo = (value: any): string => {
        const normalized = String(value ?? '').trim().toLowerCase();
        if (
          normalized === 'true' ||
          normalized === '1' ||
          normalized === 'yes' ||
          normalized === 'y'
        ) {
          return 'Yes';
        }
        if (
          normalized === 'false' ||
          normalized === '0' ||
          normalized === 'no' ||
          normalized === 'n'
        ) {
          return 'No';
        }
        return '';
      };

      const isIsArabicField = (fieldName: string): boolean => {
        const normalized = String(fieldName || '').toLowerCase().replace(/[\s_]+/g, '');
        return normalized === 'isarabic';
      };

      const findStatusChangedValue = (): string => {
        const statusEntry = g.__items.find((x: any) => {
          const normalizedField = normalizeHistoryFieldLabel(getHistoryFieldLabel(x)).toLowerCase();
          return normalizedField === 'status' || /\bstatus\b/.test(normalizedField);
        });
        if (!statusEntry) return '';
        return extractPlainTextDisplayValue(statusEntry, 'Status');
      };

      const mergedStatusValue = findStatusChangedValue();
      if (mergedStatusValue) {
        merged.HistoryStatusValue = mergedStatusValue;
      }

      const renderCreatedJobSubchange = (x: any): string => {
        const rawField = getHistoryFieldLabel(x);
        const normalizedField = normalizeHistoryFieldLabel(rawField);
        const fieldText = escapeHtml(normalizedField);
        if (!fieldText) {
          return '';
        }

        const richTextField = isRichTextHistoryField(normalizedField);
        const rawValueHtml = richTextField
          ? sanitizeRichTextHistoryHtml(extractDisplayValue(x, normalizedField))
          : escapeHtml(extractPlainTextDisplayValue(x, normalizedField));

        const valueHtml = richTextField
          ? `<div class="history-richtext-content history-richtext-content-grouped" style="color: inherit; display: block; width: 100%; margin-top: 0.25rem;">${rawValueHtml}</div>`
          : rawValueHtml;

        if (!valueHtml) {
          return '';
        }

        const richRowStyle = richTextField ? ' style="display:block; width:100%; margin-top:0.35rem;"' : '';
        const richFieldStyle = richTextField ? ' style="display:block; margin-bottom:0.25rem;"' : '';
        const richValueStyle = richTextField ? ' style="display:block; width:100%;"' : '';
        return `<div class="history-subchange${richTextField ? ' history-subchange-rich' : ''}"${richRowStyle}><div class="history-subchange-field"${richFieldStyle}>${fieldText}:</div><div class="history-subchange-value${richTextField ? ' history-subchange-value-rich' : ''}"${richValueStyle}>${valueHtml}</div></div>`;
      };

      const renderGroupedSubchange = (x: any, preferLoggedRichText: boolean = false): string => {
        const rawField = getHistoryFieldLabel(x);
        const normalizedField = normalizeHistoryFieldLabel(rawField);

        if (isIsArabicField(normalizedField)) {
          const rawIsArabicValue = extractPlainTextDisplayValue(x, normalizedField);
          let isArabicYesNo = toYesNo(rawIsArabicValue);
          if (!isArabicYesNo && String(rawIsArabicValue || '').trim() === '{}') {
            isArabicYesNo = toYesNo(first?.IsArabic ?? first?.isArabic ?? first?.Is_x0020_Arabic);
          }
          if (!isArabicYesNo) {
            isArabicYesNo = 'No';
          }

          const isArabicRow = `<div class="history-subchange"><div class="history-subchange-field">Is Arabic:</div><div class="history-subchange-value">${escapeHtml(isArabicYesNo)}</div></div>`;
          return isArabicRow;
        }

        const fieldText = escapeHtml(normalizedField);
        if (!fieldText) {
          return '';
        }

        const loggedValue = preferLoggedRichText && isRichTextHistoryField(normalizedField)
          ? getLoggedHistoryValue(x)
          : '';
        const rawValue = loggedValue || extractDisplayValue(x, normalizedField);
        const richTextField = isRichTextHistoryField(normalizedField) || this.isHtmlContent(rawValue);
        const rawValueHtml = richTextField
          ? sanitizeRichTextHistoryHtml(rawValue)
          : escapeHtml(extractPlainTextDisplayValue(x, normalizedField));

        const valueHtml = richTextField
          ? `<div class="history-richtext-content history-richtext-content-grouped" style="color: inherit; display: block; width: 100%; margin-top: 0.25rem;">${rawValueHtml}</div>`
          : rawValueHtml;

        if (!valueHtml) {
          return '';
        }

        const richRowStyle = richTextField ? ' style="display:block; width:100%; margin-top:0.35rem;"' : '';
        const richFieldStyle = richTextField ? ' style="display:block; margin-bottom:0.25rem;"' : '';
        const richValueStyle = richTextField ? ' style="display:block; width:100%;"' : '';
        return `<div class="history-subchange${richTextField ? ' history-subchange-rich' : ''}"${richRowStyle}><div class="history-subchange-field"${richFieldStyle}>${fieldText}:</div><div class="history-subchange-value${richTextField ? ' history-subchange-value-rich' : ''}"${richValueStyle}>${valueHtml}</div></div>`;
      };

      const getHistoryDisplayPriority = (fieldLabel: string, index: number): number => {
        const lower = String(fieldLabel || '').toLowerCase().replace(/\s+/g, ' ').trim();

        // Keep Job Title first and description-like fields last.
        if (lower === 'job title') return 10;
        if (lower === 'title') return 20;
        if (lower === 'description' || lower === 'job purpose' || lower.endsWith('description')) return 9990;

        const commonPriority: Record<string, number> = {
          'nationality': 30,
          'start date': 40,
          'closing date': 50,
          'experience': 60,
          'status': 70,
          'is active': 80,
          'category': 90,
          'sector': 100,
          'qualification': 110,
          'department': 120,
          'grade': 130,
          'evaluation': 140,
          'is arabic': 150
        };

        return commonPriority[lower] ?? (1000 + index);
      };

      const orderedGroupItems = g.__items
        .map((x: any, index: number) => ({
          item: x,
          index,
          normalizedField: normalizeHistoryFieldLabel(getHistoryFieldLabel(x))
        }))
        .sort((a: any, b: any) => {
          const aPriority = getHistoryDisplayPriority(a.normalizedField, a.index);
          const bPriority = getHistoryDisplayPriority(b.normalizedField, b.index);
          if (aPriority !== bPriority) return aPriority - bPriority;
          return a.index - b.index;
        })
        .map((entry: any) => entry.item);

      const parts = orderedGroupItems
        .map((x: any) => renderGroupedSubchange(x))
        .filter(Boolean)
        .join('');

      const firstNormalizedField = normalizeHistoryFieldLabel(getHistoryFieldLabel(first));
      const fallbackValue = extractDisplayValue(first, firstNormalizedField);
      const createdSummarySource = g.__items.find((x: any) => {
        const rawField = getHistoryFieldLabel(x);
        return /^(job|case) created$/i.test(String(rawField || '').trim());
      }) || null;
      const createdRenderOrder = createdSummarySource
        ? [createdSummarySource, ...g.__items.filter((x: any) => x !== createdSummarySource)]
        : g.__items;
      type ICreatedHistoryEntry = {
        item: any;
        index: number;
        rawField: string;
        normalizedField: string;
      };
      const createdJobItems: ICreatedHistoryEntry[] = createdRenderOrder
        .map((x: any, index: number) => ({
          item: x,
          index,
          rawField: getHistoryFieldLabel(x),
          normalizedField: normalizeHistoryFieldLabel(getHistoryFieldLabel(x))
        }))
        .filter((entry: ICreatedHistoryEntry) => {
          const lower = entry.normalizedField.toLowerCase();
          if (!lower) return false;
          if (lower === 'posted by') return false;
          if (lower === 'job created' || lower === 'case created') return false;
          return true;
        })
        .sort((a: ICreatedHistoryEntry, b: ICreatedHistoryEntry) => {
          const aPriority = getHistoryDisplayPriority(a.normalizedField, a.index);
          const bPriority = getHistoryDisplayPriority(b.normalizedField, b.index);
          if (aPriority !== bPriority) return aPriority - bPriority;
          return a.index - b.index;
        });
      const createdCaseItems: ICreatedHistoryEntry[] = createdRenderOrder
        .map((x: any, index: number) => ({
          item: x,
          index,
          rawField: getHistoryFieldLabel(x),
          normalizedField: normalizeHistoryFieldLabel(getHistoryFieldLabel(x))
        }))
        .sort((a: ICreatedHistoryEntry, b: ICreatedHistoryEntry) => {
          const aIsSummary = /^(job|case) created$/i.test(a.rawField.trim());
          const bIsSummary = /^(job|case) created$/i.test(b.rawField.trim());
          if (aIsSummary !== bIsSummary) return aIsSummary ? -1 : 1;

          const aPriority = getHistoryDisplayPriority(a.normalizedField, a.index);
          const bPriority = getHistoryDisplayPriority(b.normalizedField, b.index);
          if (aPriority !== bPriority) return aPriority - bPriority;
          return a.index - b.index;
        });
      const createdJobMarkup = createdJobItems
        .map((entry: ICreatedHistoryEntry) => renderCreatedJobSubchange(entry.item))
        .filter(Boolean)
        .join('');
      const createdCaseMarkup = createdCaseItems
        .map((entry: ICreatedHistoryEntry) => renderGroupedSubchange(entry.item, true))
        .filter(Boolean)
        .join('');
      const createdSummaryText = createdSummarySource
        ? extractPlainTextDisplayValue(createdSummarySource)
        : '';
      const entityNoun = (entityLabel || 'case').toLowerCase() === 'job'
        ? (this.state.isArabic ? 'الوظيفة' : 'Job')
        : (this.state.isArabic ? 'الحالة' : 'Case');
      const itemIdForFallback = String(first?.JobID || first?.JobId || first?.CaseID || first?.CaseId || first?.Id || '').trim();
      const defaultCreatedText = this.state.isArabic
        ? `${entityNoun}${itemIdForFallback ? ` #${itemIdForFallback}` : ''} تم إنشاؤها`
        : `${entityNoun}${itemIdForFallback ? ` #${itemIdForFallback}` : ''} was created`;
      const guaranteedFallback = fallbackValue || defaultCreatedText;
      const createdSummaryValue = createdSummaryText || this.stripHtmlTags(String(guaranteedFallback || '')).replace(/\s+/g, ' ').trim() || defaultCreatedText;
      merged.ChangedValue = status.toLowerCase() === 'created'
        ? ((entityLabel || 'case').toLowerCase() === 'job'
          ? (createdJobMarkup ? `<div class="history-subchanges">${createdJobMarkup}</div>` : createdSummaryValue)
          : (createdCaseMarkup ? `<div class="history-subchanges">${createdCaseMarkup}</div>` : createdSummaryValue))
        : (parts
          ? `<div class="history-subchanges">${parts}</div>`
          : guaranteedFallback);

      try {
        // console.log('[DL][HistoryGroup]', {
        //   entityLabel: entityLabel || 'case',
        //   groupKey: g.__groupKey,
        //   itemsInGroup: g.__items.length,
        //   firstItemId: first?.Id,
        //   firstStatus: first?.Status,
        //   firstChangedField: first?.ChangedField,
        //   firstChangedValue: first?.ChangedValue,
        //   extractedFallbackValue: fallbackValue,
        //   createdSummaryText,
        //   createdJobMarkup,
        //   defaultCreatedText,
        //   usedParts: !!parts,
        //   mergedChangedField: merged?.ChangedField,
        //   mergedChangedValue: merged?.ChangedValue,
        //   sourceItems: g.__items.map((x: any) => ({
        //     id: x?.Id,
        //     status: x?.Status,
        //     changedField: x?.ChangedField || x?.['Changed Field'] || x?.Changed_x0020_Field,
        //     changedValue: x?.ChangedValue || x?.['Changed Value'] || x?.Changed_x0020_Value
        //   }))
        // });
      } catch {
        // ignore debug logging failures
      }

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

  constructor(props: IDynamicListingProps) {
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
      ignoreUrlFilter: false,
      searchDateYear: '',
      searchDateMonth: '',
      searchDateField: ''
    };

  }

  async componentDidMount() {
    void this.ensureCurrentUserData();
    this.detectLanguage();

    // ✅ Pre-fill search box from the "?q=" query string (used by search
    // redirect mode). Only applied when search is enabled and NOT itself in
    // redirect mode, so the destination page can display results.
    if (this.props.AllowSearch === 'true' && !this.isSearchRedirectEnabled()) {
      const urlSearchTerm = this.getSearchTermFromUrl();
      if (urlSearchTerm !== null && urlSearchTerm !== '') {
        this.setState({ searchValue: urlSearchTerm, currentPage: 1 });
      }
    }

    // ✅ Extract Case ID from URL
    const urlCaseID = this.getCaseIDFromUrl();
    if (urlCaseID !== null) {
      this.setState({ urlCaseID });
      // if (this.shouldDebugLog()) {
      //   console.log('[DynamicListing] Detected Case ID from URL:', urlCaseID);
      // }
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
      // if (this.shouldDebugLog()) {
      //   console.log(`[DL] URL Filter ID detected: ${paramName}=${urlFilterId}`);
      // }
    }

    const afterLoad = () => {
      //console.log('TT');
      if (this.props.customScript) {
        this.injectCustomScript(this.props.customScript);
      }
      // Render search in target div if specified
      this.renderSearchComponent();
      this.renderCustomDateFilter();
    };

    if (this.props.enableGallery === "true") {
      this.loadGallery().then(afterLoad);
    } else if (this.isSeparateFoldersMode()) {
      this.loadItemsFromSeparateFolders().then(afterLoad);
    } else if (this.props.enableSingleList === "true") {
      this.loadItems();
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
    if (this.rootRef.current) {
      this.rootRef.current.addEventListener('touchstart', this.handleCarouselTouchStart as EventListener, { passive: true });
      this.rootRef.current.addEventListener('touchend', this.handleCarouselTouchEnd as EventListener, { passive: true });
    }

    this.tryStartCarouselAutoPlay();

    this.bindCareerNotificationClicks();
    this.bindLocationInteractions();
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
    if (this.rootRef.current) {
      this.rootRef.current.removeEventListener('touchstart', this.handleCarouselTouchStart as EventListener);
      this.rootRef.current.removeEventListener('touchend', this.handleCarouselTouchEnd as EventListener);
    }
    this.unbindCareerNotificationClicks();
    this.unbindLocationInteractions();
    this.unmountSearchComponent();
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
      pauseOnHover: this.props.carouselPauseOnHover !== 'false',
      // Defaults to false: arrows disable at the start/end instead of wrapping.
      // Set to "true" in the property pane to opt into the wrap-around loop.
      infiniteLoop: this.normalizeBool(this.props.carouselInfiniteLoop)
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
    return Math.max(1, totalItems - itemsToShow + 1);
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

    const prevButton = root.querySelector('[data-dl-carousel-action="prev"]') as HTMLButtonElement | null;
    const nextButton = root.querySelector('[data-dl-carousel-action="next"]') as HTMLButtonElement | null;
    const setArrowState = (button: HTMLButtonElement | null, isDisabled: boolean, activeStroke: string, inactiveStroke: string): void => {
      if (!button) return;
      button.disabled = isDisabled;
      button.style.cursor = isDisabled ? 'not-allowed' : 'pointer';
      button.style.opacity = isDisabled ? '0.9' : '1';
      const rect = button.querySelector('rect');
      const path = button.querySelector('path');
      if (rect) {
        rect.setAttribute('fill', isDisabled ? '#E5EBF0' : 'white');
        rect.setAttribute('stroke', isDisabled ? '#CCD6E0' : activeStroke);
      }
      if (path) {
        path.setAttribute('stroke', isDisabled ? inactiveStroke : activeStroke);
      }
    };

    if (cfg.infiniteLoop) {
      // Infinite: arrows always remain enabled so manual clicks can wrap around the loop.
      // Keep the "forward" arrow prominent on whichever side it lives (left in RTL).
      if (isRtl) {
        setArrowState(prevButton, false, '#1B4778', '#99ADC2');
        setArrowState(nextButton, false, '#99ADC2', '#99ADC2');
      } else {
        setArrowState(prevButton, false, '#99ADC2', '#99ADC2');
        setArrowState(nextButton, false, '#1B4778', '#99ADC2');
      }
    } else {
      // Non-infinite: disable the arrow that can't move any further.
      const maxIndex = Math.max(0, totalPositions - 1);
      const atStart = translateIndex <= 0;
      const atEnd = totalPositions <= 1 || translateIndex >= maxIndex;
      if (isRtl) {
        // RTL mirror of the English layout: item 0 sits on the right, so the RIGHT
        // (next) button walks back toward the start and is disabled at the start,
        // while the LEFT (prev) button advances and is disabled at the end.
        setArrowState(prevButton, atEnd, '#1B4778', '#99ADC2');
        setArrowState(nextButton, atStart, '#99ADC2', '#99ADC2');
      } else {
        setArrowState(prevButton, atStart, '#99ADC2', '#99ADC2');
        setArrowState(nextButton, atEnd, '#1B4778', '#99ADC2');
      }
    }

    // Seamless loop snap-back only applies to infinite mode: if we animated into the
    // clone region, jump back without transition. Skipped entirely when not infinite.
    if (cfg.infiniteLoop && this.carouselItemsCount > 0 && totalPositions > 0 && translateIndex >= totalPositions) {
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
      if (this.state.carouselIsPaused) return;

      const { infiniteLoop } = this.getCarouselConfig();
      // In non-infinite mode, stop auto-playing once we reach the last position
      // instead of looping back to the start. Keep the timer alive so a later
      // switch to infinite mode can resume wrapping without remounting.
      if (!infiniteLoop) {
        const totalSlides = this.getCarouselTotalSlides(this.carouselItemsCount);
        const maxIndex = Math.max(0, totalSlides - 1);
        if (this.state.activeSlideIndex >= maxIndex) {
          return;
        }
      }

      this.goToNextSlide();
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
    const { itemsToScroll, infiniteLoop } = this.getCarouselConfig();
    const totalSlides = this.getCarouselTotalSlides(this.carouselItemsCount);
    if (totalSlides <= 1) return;

    const maxIndex = totalSlides - 1;
    const atEnd = this.state.activeSlideIndex >= maxIndex;

    if (!infiniteLoop) {
      // Non-infinite: stop at the last position (no wrap).
      if (atEnd) return;
      const next = Math.min(maxIndex, this.state.activeSlideIndex + itemsToScroll);
      this.goToSlide(next, totalSlides);
      return;
    }

    // Wrap back to the start once we're at (or past) the last position.
    const next = atEnd
      ? 0
      : this.state.activeSlideIndex + itemsToScroll;
    this.goToSlide(next, totalSlides);
  };

  private goToPrevSlide = (): void => {
    if (!this.isCarouselEnabled()) return;
    const { itemsToScroll, infiniteLoop } = this.getCarouselConfig();
    const totalSlides = this.getCarouselTotalSlides(this.carouselItemsCount);
    if (totalSlides <= 1) return;

    const maxIndex = totalSlides - 1;
    const atStart = this.state.activeSlideIndex <= 0;

    if (!infiniteLoop) {
      // Non-infinite: stop at the first position (no wrap).
      if (atStart) return;
      const prev = Math.max(0, this.state.activeSlideIndex - itemsToScroll);
      this.goToSlide(prev, totalSlides);
      return;
    }

    // Wrap to the last position when going back from the start.
    const prev = atStart
      ? maxIndex
      : this.state.activeSlideIndex - itemsToScroll;
    this.goToSlide(prev, totalSlides);
  };

  private handleCarouselMouseEnter = (): void => {
    if (!this.isCarouselEnabled()) return;
    if (!this.getCarouselConfig().pauseOnHover) return;
    if (!window.matchMedia('(hover: hover) and (pointer: fine)').matches) return;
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

  private handleCarouselTouchStart = (event: TouchEvent): void => {
    if (!this.isCarouselEnabled()) return;
    this.touchStartX = event.touches[0].clientX;
    this.touchStartY = event.touches[0].clientY;
  };

  private handleCarouselTouchEnd = (event: TouchEvent): void => {
    if (!this.isCarouselEnabled()) return;
    const endX = event.changedTouches[0].clientX;
    const endY = event.changedTouches[0].clientY;
    const diffX = this.touchStartX - endX;
    const diffY = this.touchStartY - endY;
    // Ignore mostly-vertical swipes (page scroll)
    if (Math.abs(diffX) < 40 || Math.abs(diffX) < Math.abs(diffY)) return;
    if (diffX > 0) {
      this.goToNextSlide();
    } else {
      this.goToPrevSlide();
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

    // In RTL the track is laid out right-to-left, so the physical arrows navigate the
    // opposite way: the left ("prev") button advances and the right ("next") goes back.
    const docDir = (document.documentElement && document.documentElement.getAttribute('dir')) || '';
    const isRtl = this.state.isArabic || docDir.toLowerCase() === 'rtl';

    if (prevBtn) {
      event.preventDefault();
      if ((prevBtn as HTMLButtonElement).disabled) return;
      if (isRtl) { this.goToNextSlide(); } else { this.goToPrevSlide(); }
      return;
    }
    if (nextBtn) {
      event.preventDefault();
      if ((nextBtn as HTMLButtonElement).disabled) return;
      if (isRtl) { this.goToPrevSlide(); } else { this.goToNextSlide(); }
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
      const calendarWrapper = this.calendarRef.current.querySelector('.dynamic-listing-calendar-wrapper');
      if (calendarWrapper && calendarWrapper.contains(target)) {
        return; // Click is inside calendar, don't close
      }

      // Also check if click is on any calendar interactive element
      const isCalendarElement = target.closest('.dynamic-listing-calendar-day, .dynamic-listing-calendar-nav-btn, .dynamic-listing-custom-calendar-card, .dynamic-listing-calendar-header, .dynamic-listing-calendar-grid');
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
    // Requirement: On Arabic pages we keep numbers in English (ASCII) digits.
    // Month names stay Arabic (handled separately by the month-name arrays),
    // but numeric values (days, years, counts, etc.) must remain English digits.
    // Returning the value unchanged makes every digit-conversion call a no-op.
    return value == null ? '' : value.toString();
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

    // Always exclude identifier fields from Arabic numeral translation.
    // These values are often used for filtering, URLs, and lookups and must remain ASCII digits.
    if (
      normalizedField === 'id' ||
      normalizedField.endsWith('id') ||
      normalizedField.endsWith('_id')
    ) {
      return true;
    }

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

      // if (this.shouldDebugLog()) {
      //   console.log('Excluded>>>>', fieldValue, fieldName);
      // }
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

  public componentDidUpdate(prevProps: IDynamicListingProps, prevState: IDynamicListingState) {
    if (this.props.enableGallery === "true") {
      if (prevProps.lists !== this.props.lists) {
        this.loadGallery();
      }
    }

    // When language flips (detectLanguage -> setState is async), refresh lookup filter options so their titles
    // are fetched in the correct language (ArabicTitle vs Title).
    if (this.props.enableFilterLookup === "true" && this.state.isArabic !== prevState.isArabic) {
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
      if (prevProps.tabsList !== this.props.tabsList || prevProps.tabsField !== this.props.tabsField) {
        this.loadTabs();
      }
    }

    // Reload when separate folders mode settings change
    if (this.isSeparateFoldersMode() || prevProps.enableFetchSeparateFolders !== this.props.enableFetchSeparateFolders) {
      const prevLists = JSON.stringify(prevProps.separateFoldersLists);
      const nextLists = JSON.stringify(this.props.separateFoldersLists);
      if (
        prevProps.enableFetchSeparateFolders !== this.props.enableFetchSeparateFolders ||
        prevLists !== nextLists ||
        prevProps.separateFoldersLinks !== this.props.separateFoldersLinks ||
        prevProps.separateFoldersFetchInternalItems !== this.props.separateFoldersFetchInternalItems ||
        prevProps.separateFoldersItemsPerList !== this.props.separateFoldersItemsPerList ||
        prevProps.separateFoldersHideFolders !== this.props.separateFoldersHideFolders ||
        prevProps.separateFoldersLinkBehavior !== this.props.separateFoldersLinkBehavior
      ) {
        this.loadItemsFromSeparateFolders();
      }
    }

    if (this.props.customScript && prevProps.customScript !== this.props.customScript) {
      this.injectCustomScript(this.props.customScript);
    }

    // ✅ بعد أي تحديث في البيانات أو تغيير صفحة
    if (JSON.stringify(this.state.items) !== JSON.stringify(prevState.items)) {
      // console.log("[DL] Injecting custom script 3");
      // console.log("[DL] Current items count:", this.state.items, prevState.items);
      // console.log("[DL] Current page:", this.state.currentPage, prevState.currentPage);
      this.injectCustomScript(this.props.customScript || "");
      this.renderSearchComponent();
    }

    if (this.state.currentPage !== prevState.currentPage) {
      this.injectCustomScript(this.props.customScript || "");
      this.renderSearchComponent();
    }

    // NOTE: We intentionally do NOT re-render the SearchComponent when only
    // searchValue changes. SearchComponent keeps its own local input state and
    // syncs the searchValue prop via useEffect, so re-rendering here is
    // redundant and used to cause the caret to jump (stale selection offsets
    // were being re-applied after ReactDOM.render reconciled the input).

    // Re-render the search box when search-related props change (e.g. placeholder
    // edited in the property pane, or variant/target div changed).
    if (
      prevProps.searchPlaceholder !== this.props.searchPlaceholder ||
      prevProps.searchVariant !== this.props.searchVariant ||
      prevProps.AllowSearch !== this.props.AllowSearch ||
      prevProps.searchTargetDiv !== this.props.searchTargetDiv
    ) {
      this.renderSearchComponent();
    }

    if (
      this.state.searchDateField !== prevState.searchDateField ||
      this.state.searchDateYear !== prevState.searchDateYear ||
      this.state.searchDateMonth !== prevState.searchDateMonth
    ) {
      this.renderSearchComponent();
    }

    // Re-bind after any render since HTML is injected via dangerouslySetInnerHTML
    this.bindCareerNotificationClicks();
    this.bindLocationInteractions();

    // Re-render search if searchValue changes or props change
    // if ( this.state.searchValue !== prevState.searchValue || this.props.searchTargetDiv !== prevProps.searchTargetDiv) {
    //   this.renderSearchComponent();
    // }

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
        prevProps.carouselInfiniteLoop !== this.props.carouselInfiniteLoop ||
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

        // Prevent console spam when templates/custom scripts reference observeShowingInfo
        // but it isn't defined (common on Arabic pages with different templates).
        const observeGuard = /\bobserveShowingInfo\b/.test(raw)
          ? 'window.observeShowingInfo = window.observeShowingInfo || function(){};\n'
          : '';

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

        script.text = `${observeGuard}${raw}`;
        document.body.appendChild(script);
      } catch (e) {
        console.error('[DynamicListing] Failed to inject custom script', e);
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
    const clampLoopBound = (value: number, max: number): number => {
        if (!Number.isSafeInteger(value)) {
          return 0;
        }

        return Math.min(Math.max(value, 0), max);
      };
    const daysInMonth = clampLoopBound(lastDay.getDate(), 31);

    //const daysInMonth = Math.min(Math.max(Number(lastDay.getDate()) || 0, 0), 31);
    const startingDayOfWeek = firstDay.getDay(); // 0 = Sunday, 1 = Monday, etc.

    // Adjust for Monday as first day (0 = Monday, 6 = Sunday)
    const adjustedStartingDay = startingDayOfWeek === 0 ? 6 : startingDayOfWeek - 1;

    // Get previous month's trailing days
    const prevMonth = new Date(year, month - 1, 0);
    const daysInPrevMonth = clampLoopBound(prevMonth.getDate(), 31)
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
    // const remainingCells = Math.min(
    //   Math.max(42 - (trailingDays.length + currentMonthDays.length), 0),
    //   42
    // ); // 6 rows * 7 days
    const remainingCells = clampLoopBound(42 - (trailingDays.length + currentMonthDays.length), 42);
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
      <div className="dynamic-listing-custom-calendar-card">
        <div className="dynamic-listing-calendar-header">
          <button
            type="button"
            className="dynamic-listing-calendar-nav-btn dynamic-listing-calendar-nav-prev"
            onClick={() => this.navigateCalendarMonth('prev')}
            aria-label={isArabic ? "الشهر السابق" : "Previous month"}
          >
            <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M10 12L6 8L10 4" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>
          <div className="dynamic-listing-calendar-month-year">
            {monthName}
          </div>
          <button
            type="button"
            className="dynamic-listing-calendar-nav-btn dynamic-listing-calendar-nav-next"
            onClick={() => this.navigateCalendarMonth('next')}
            aria-label={isArabic ? "الشهر التالي" : "Next month"}
          >
            <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M6 4L10 8L6 12" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>
        </div>

        <div className="dynamic-listing-calendar-weekdays">
          {dayNames.map((day, index) => (
            <div key={index} className="dynamic-listing-calendar-weekday">
              {day}
            </div>
          ))}
        </div>

        <div className="dynamic-listing-calendar-grid">
          {/* Previous month days */}
          {trailingDays.map((day, index) => {
            const date = new Date(year, month - 1, day);
            return (
              <div
                key={`prev-${day}`}
                className="dynamic-listing-calendar-day dynamic-listing-calendar-day-adjacent dynamic-listing-calendar-day-prev"
                onClick={() => this.handleCalendarChange(date)}
              >
                <span className="dynamic-listing-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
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
                className={`dynamic-listing-calendar-day ${selected ? 'dynamic-listing-calendar-day-selected' : ''} ${today ? 'dynamic-listing-calendar-day-today' : ''}`}
                onClick={() => this.handleCalendarDayClick(date)}
              >
                <span className="dynamic-listing-calendar-day-number">
                  {isArabic ? this.toArabicNumerals(day) : day}
                </span>
                {today && <span className="dynamic-listing-calendar-day-today-dot"></span>}
              </div>
            );
          })}

          {/* Next month days */}
          {leadingDays.map((day, index) => {
            const date = new Date(year, month + 1, day);
            return (
              <div
                key={`next-${day}`}
                className="dynamic-listing-calendar-day dynamic-listing-calendar-day-adjacent dynamic-listing-calendar-day-next"
                onClick={() => this.handleCalendarChange(date)}
              >
                <span className="dynamic-listing-calendar-day-number">{isArabic ? this.toArabicNumerals(day) : day}</span>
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
      const day = targetDate.getDate().toString(); // English digits
      const monthsAR = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];
      const monthName = monthsAR[targetDate.getMonth()];

      return `${day} ${monthName}`;
    } else {
      // صياغة التاريخ بالإنجليزي (حسب الفورمات)
      return format(targetDate, "dd MMM");
    }
  };



  private detectLanguage() {
    const pageContext = this.props.context.pageContext as unknown as {
      site?: { absoluteUrl?: string; serverRequestPath?: string };
      web?: { absoluteUrl?: string };
    };
    const pageUrl = (() => {
      const siteAbs = pageContext.site?.absoluteUrl;
      const sitePath = pageContext.site?.serverRequestPath;
      const webAbs = pageContext.web?.absoluteUrl;
      if (siteAbs && sitePath) return `${siteAbs}${sitePath}`;
      if (siteAbs) return String(siteAbs);
      if (webAbs) return String(webAbs);
      return window.location.href;
    })();


    const isArabic =
      pageUrl.toLowerCase().includes("/arabic") ||
      pageUrl.toLowerCase().includes("/ar/");


    if (this.state.isArabic !== isArabic) {
      this.setState({ isArabic });
    }
  }

  private isDevModeEnabled(): boolean {
    try {
      const params = new URLSearchParams(window.location.search);
      const getParamCaseInsensitive = (name: string): string | null => {
        const direct = params.get(name);
        if (direct != null) return direct;
        const target = name.toLowerCase();
        let found: string | null = null;
        params.forEach((value, key) => {
          if (found != null) return;
          if (String(key).toLowerCase() === target) {
            found = value;
          }
        });
        return found;
      };

      const raw = String(getParamCaseInsensitive('devmode') || '').trim().toLowerCase();
      return raw === 'true' || raw === '1' || raw === 'yes' || raw === 'on';
    } catch {
      return false;
    }
  }

  private redirectToErrorPage(errorId: number): void {
    if (this.isDevModeEnabled()) {
      const message = this.state.isArabic
        ? `وضع المطور مفعل: تم منع التحويل إلى صفحة الخطأ (ErrorID=${errorId})`
        : `Developer mode enabled: Error page redirect was bypassed (ErrorID=${errorId})`;
      console.warn('[DL] Dev mode redirect bypass active', {
        errorId,
        href: window.location.href,
      });
      this.setState({ loadingItems: false, error: message });
      return;
    }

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
        const reservedParams = new Set([
          'teamscid'
        ]);
        params.forEach((value, key) => {
          if (detected) return;
          if (reservedParams.has(key.toLowerCase())) return;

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
  // private getUrlFilterParamName(): string | null {
  //   try {
  //     const parseCandidate = (params: URLSearchParams): string | null => {
  //       // 1) Backward compatible default: prefer CategoryId if present
  //       const cat = params.get('CategoryId');
  //       if (cat && !isNaN(parseInt(cat, 10)) && parseInt(cat, 10) > 0) {
  //         return 'CategoryId';
  //       }

  //       // 2) Otherwise pick the first *Id param that looks numeric
  //       let detected: string | null = null;
  //       params.forEach((value, key) => {
  //         if (detected) return;
  //         if (!/Id$/i.test(key)) return;
  //         const n = parseInt(String(value), 10);
  //         if (!isNaN(n) && n > 0) {
  //           detected = key;
  //         }
  //       });
  //       if (detected) return detected;

  //       return null;
  //     };

  //     const searchParams = new URLSearchParams(window.location.search);
  //     const fromSearch = parseCandidate(searchParams);
  //     if (fromSearch) return fromSearch;

  //     const hash = window.location.hash.replace(/^#/, '');
  //     if (hash) {
  //       const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
  //       const fromHash = parseCandidate(hashParams);
  //       if (fromHash) return fromHash;
  //     }
  //   } catch (e) {
  //     console.warn('[DL] Error detecting URL filter param name:', e);
  //   }

  //   return null;
  // }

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
        // if (resFromSearch.status === 'ok' && this.shouldDebugLog()) {
        //   console.log(`[DL] URL Filter detected: ${paramName}=${resFromSearch.id}`);
        // }
        return resFromSearch;
      }

      // Also check hash: #?CategoryId=5 or #CategoryId=5
      const hash = window.location.hash.replace(/^#/, '');
      if (hash) {
        const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
        const resFromHash = parse(hashParams.get(paramName));
        if (resFromHash.status !== 'missing') {
          // if (resFromHash.status === 'ok' && this.shouldDebugLog()) {
          //   console.log(`[DL] URL Filter detected (hash): ${paramName}=${resFromHash.id}`);
          // }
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
    //console.log("[DL] Loading tabs with configuration:");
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
          WebPartName: "DynamicListing",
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
        // console.log(res)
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

    // if (this.shouldDebugLog()) {
    //   console.log('[DL] Normalizing attachments from lookup field', {
    //     lookupFieldName: attachmentsLookupField,
    //     documentLibraryName: documentLibraryName,
    //     itemCount: rawItems.length
    //   });
    // }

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

          // if (item.AttachmentsCount > 0 && this.shouldDebugLog()) {
          //   console.log(`[DL] Item ${item.Id} has ${item.AttachmentsCount} attachment(s)`, {
          //     attachmentNames: item.Attachments.map((a: any) => a.name)
          //   });
          // }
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
    const shouldVacanciesArabicFallback = String(this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList)
      .trim()
      .toLowerCase() === 'vacancies';
    const isArabicItem = this.parseTruthyFlag((item as any)?.IsArabic);
    const shouldPreferArabic = shouldVacanciesArabicFallback && isArabicItem;

    // --- STEP 1: Initial Normalization & Key Cleaning ---
    Object.keys(item).forEach(key => {
      let cleanKey = key;

      // 1️⃣ CASE 1: Handle View Mode
      // Only strip trailing dots if we are actually in View Mode 
      // (SharePoint view-based API calls often append a dot to internal names)
      if (isViewMode && cleanKey.endsWith(".")) {
        if (Number(item[cleanKey.slice(0, -1)].replace(/,/g, ""))) {
          let num1 = item[cleanKey.slice(0, -1)].replace(/,/g, "");
          item[cleanKey] = num1;
        }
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
        // Modern SharePoint image/thumbnail fields can arrive as image metadata objects.
        else if (item[key].serverRelativeUrl || item[key].fileName) {
          //console.log("selected Item before resolving: ", item);
          normalized[cleanKey] = this.resolveImageUrl(item, key);
        }
        // Single lookup object
        else {
          const obj = item[key];
          const arabicCandidates = [
            obj.ArabicTitle,
            obj.Arabic_Title,
            obj.TitleArabic,
            obj.ArabicName,
            obj.Arabic_Name
          ];
          const firstArabic = arabicCandidates.find((v: any) => v !== null && v !== undefined && String(v).trim() !== '');
          const chosenTitle = (shouldPreferArabic && firstArabic !== undefined)
            ? String(firstArabic)
            : (obj.Title !== null && obj.Title !== undefined ? String(obj.Title) : '');

          normalized[cleanKey] =
            obj.lookupValue ||
            chosenTitle ||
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

            // Ensure dot-token Title resolves to the chosen title (ArabicTitle when IsArabic is true).
            if (shouldPreferArabic && chosenTitle) {
              normalized[`${cleanKey}.Title`] = chosenTitle;
              normalized[`${cleanKey}.ArabicTitle`] = chosenTitle;
            }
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
          //console.log("From here will be the image: ", obj);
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

    // Vacancies row-level Arabic text overrides (independent from page language).
    // When IsArabic is true, map plain tokens used by templates to their Arabic fields.
    if (shouldPreferArabic) {
      const arabicLocation = normalized["ArabicLocation"] ?? item?.ArabicLocation;
      if (arabicLocation !== null && arabicLocation !== undefined && String(arabicLocation).trim() !== "") {
        normalized["Location"] = arabicLocation;
      }

      const arabicJobType = normalized["ArabicJobType"] ?? item?.ArabicJobType;
      if (arabicJobType !== null && arabicJobType !== undefined && String(arabicJobType).trim() !== "") {
        normalized["JobType"] = arabicJobType;
      }
    }

    // --- STEP 3: Image Priority & Fallback Logic ---
    // CASE 3: If Photos not exist, check if we have ImageUrl and display it

    // 1. Prefer "Thumbnail", then "Photos", then "ImageUrl" for templates that render {{Photos}}.
    // Priority order required by task: Thumbnail -> Photos -> ImageUrl
    if (normalized["Thumbnail"] && normalized["Thumbnail"] !== "") {
      normalized["Photos"] = normalized["Thumbnail"];
    } else {
      // If Photos already exists and is non-empty, keep it.
      // If it is empty, then fallback to ImageUrl.
      const existingPhotos = normalized["Photos"];
      if (!existingPhotos || existingPhotos === "") {
        if (normalized["ImageUrl"] && normalized["ImageUrl"] !== "") {
          normalized["Photos"] = normalized["ImageUrl"];
        } else {
          // Fallback to any other hyperlink field
          for (const key in item) {
            const val = item[key];
            if (
              key !== "Thumbnail" &&
              key !== "Photos" &&
              key !== "ImageUrl" &&
              val &&
              typeof val === "object" &&
              val.Url
            ) {
              normalized["Photos"] = val.Url;
              break;
            }
          }
        }
      }
    }


    // 5. Final Fallback: First image attachment
    if (!normalized["Photos"]) {
      try {
        const baseUrl = this.baseSiteUrl;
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

  // ── Quick Links / Separate Folders: one virtual item per folder ──
  private async loadItemsFromSeparateFolders(): Promise<void> {
    const selectedLists = this.getSeparateFoldersLists();
    if (!selectedLists.length) {
      this.setState({ items: [], allItems: [], masterItems: [], loadingItems: false, error: null });
      return;
    }

    const configuredLinkOrder = String(this.props.separateFoldersLinks || '')
      .split(/\r?\n/)
      .map(line => {
        const separator = line.indexOf('|');
        return separator > 0 ? line.substring(0, separator).trim().toLowerCase() : '';
      })
      .filter(Boolean);
    const configuredOrderByName = new Map(
      configuredLinkOrder.map((name, index) => [name, index])
    );
    const orderedLists = selectedLists
      .map((name, selectionIndex) => ({ name, selectionIndex }))
      .sort((a, b) => {
        const orderA = configuredOrderByName.get(a.name.toLowerCase());
        const orderB = configuredOrderByName.get(b.name.toLowerCase());
        if (orderA !== undefined || orderB !== undefined) {
          return (orderA ?? Number.MAX_SAFE_INTEGER) - (orderB ?? Number.MAX_SAFE_INTEGER);
        }
        return a.selectionIndex - b.selectionIndex;
      })
      .map(({ name }) => name);

    this.setState({ loadingItems: true, items: [], masterItems: [], allItems: [], currentPage: 1 });

    const { context, siteRoot } = this.props;
    const targetSP: SPFI = getSP(context, siteRoot);

    if (this.isSeparateFoldersInternalItemsMode()) {
      const totalLimit = this.getSeparateFoldersDisplayLimit();

      // When search is enabled we must load ALL items so the search can look
      // through the entire dataset, not just the displayed items. The display
      // limit ("Total Items") is then applied at render time (after search).
      // When search is disabled we keep the old behavior and only fetch/store
      // the limited set.
      const searchEnabled = this.props.AllowSearch === 'true';
      const perListFetch = searchEnabled ? 5000 : totalLimit;
      const hideFoldersFlag = this.shouldHideSeparateFoldersFolders();

      // console.log('[DL][SeparateFolders] Config', {
      //   selectedLists,
      //   totalLimit,
      //   searchEnabled,
      //   perListFetch,
      //   hideFolders: hideFoldersFlag,
      //   rawItemsPerListProp: this.props.separateFoldersItemsPerList,
      // });

      const groupedItems = await Promise.all(
        orderedLists.map(async (listTitle) => {
          try {
            const listMeta = await targetSP.web.lists.getByTitle(listTitle).select('DefaultDisplayFormUrl')();
            const displayFormUrl = String((listMeta as any)?.DefaultDisplayFormUrl || '');
            // When hiding folders, exclude them at the query level (FSObjType eq 0)
            // so the per-list `top` cap counts files only. Otherwise folders occupy
            // slots in the top-N fetch and files ranked below them get dropped.
            let query = targetSP.web.lists.getByTitle(listTitle).items
              .select('Id,Title,Modified,Created,FileRef,FileLeafRef,FSObjType,File/Name,*')
              .expand('File')
              .orderBy('Modified', false);
            if (hideFoldersFlag) {
              query = query.filter('FSObjType eq 0');
            }
            const rawItems = await query.top(perListFetch)();

            // console.log(`[DL][SeparateFolders] Raw fetch for list "${listTitle}"`, {
            //   fetchedCount: (rawItems as any[]).length,
            //   perListFetch,
            //   sample: (rawItems as any[]).slice(0, 5).map((r: any) => ({
            //     Id: r?.Id,
            //     Title: r?.Title,
            //     FileLeafRef: r?.FileLeafRef,
            //     FSObjType: r?.FSObjType,
            //     Modified: r?.Modified,
            //   })),
            // });

            return (rawItems as any[]).map((item: any) => {
              const fileRef = String(item?.FileRef || '').trim();
              const itemId = item?.Id;
              const fromTitle = String(item?.Title || '').trim();
              const fromFileLeaf = String(item?.FileLeafRef || item?.File?.Name || '').trim();
              const fromFileRef = fileRef ? fileRef.split('/').filter(Boolean).pop() || '' : '';
              const looksLikeDocLibraryEntity = Boolean(fileRef || fromFileLeaf);
              const isFolder = Number(item?.FSObjType) === 1;
              const resolvedTitle = looksLikeDocLibraryEntity
                ? (fromFileLeaf || fromTitle || fromFileRef || `Item ${itemId || ''}`)
                : (fromTitle || fromFileLeaf || fromFileRef || `Item ${itemId || ''}`);
              const itemLink = fileRef
                ? fileRef
                : (displayFormUrl && itemId
                  ? `${displayFormUrl}${displayFormUrl.indexOf('?') >= 0 ? '&' : '?'}ID=${itemId}`
                  : '');
              const finalItemLink = this.applySeparateFoldersLinkBehavior(itemLink, isFolder);

              return {
                ...item,
                Title: resolvedTitle,
                FileName: fromFileLeaf || fromFileRef || resolvedTitle,
                ItemType: isFolder ? 'Folder' : 'File',
                FolderName: listTitle,
                SourceListTitle: listTitle,
                ItemLink: finalItemLink,
              };
            });
          } catch {
            return [];
          }
        })
      );

      const hideFolders = this.shouldHideSeparateFoldersFolders();
      const combined: any[] = groupedItems
        .reduce((acc: any[], current: any[]) => acc.concat(current), [])
        // Optionally drop folder entries (FSObjType === 1) so only files/items show.
        .filter((it: any) => !(hideFolders && (it?.ItemType === 'Folder' || Number(it?.FSObjType) === 1)))
        .sort((a: any, b: any) => {
          const ad = new Date(String(a?.Modified || a?.Created || '')).getTime() || 0;
          const bd = new Date(String(b?.Modified || b?.Created || '')).getTime() || 0;
          return bd - ad;
        });

      // Keep the full set in state so search can run across everything.
      // The "Total Items" display cap is enforced during render (after search)
      // when search is enabled; otherwise apply it here to preserve old behavior.
      const allItems: any[] = searchEnabled ? combined : combined.slice(0, totalLimit);

      // console.log('[DL][SeparateFolders] Combined result', {
      //   totalFetchedAcrossLists: groupedItems.reduce((sum: number, arr: any[]) => sum + arr.length, 0),
      //   afterFolderFilter: combined.length,
      //   hideFolders,
      //   totalLimit,
      //   searchEnabled,
      //   finalDisplayedCount: allItems.length,
      //   finalItems: allItems.map((it: any) => ({
      //     Id: it?.Id,
      //     Title: it?.Title,
      //     ItemType: it?.ItemType,
      //     SourceListTitle: it?.SourceListTitle,
      //     Modified: it?.Modified,
      //   })),
      // });

      this.setState({ items: allItems, allItems, masterItems: allItems, loadingItems: false, error: null });
      return;
    }

    const linksMap = this.parseSeparateFoldersLinks();

    // Apply custom FolderName|URL mapping when provided; otherwise fallback to DefaultViewUrl
    const allItems: any[] = await Promise.all(
      orderedLists.map(async (listTitle, index) => {
        let itemLink = linksMap[listTitle] || '';
        try {
          if (!itemLink) {
            const listData = await targetSP.web.lists.getByTitle(listTitle).select('DefaultViewUrl')();
            itemLink = listData.DefaultViewUrl || '';
          }
        } catch (e) {
          // fallback: leave empty
        }
        const finalItemLink = this.applySeparateFoldersLinkBehavior(itemLink, true);
        return {
          Id: index + 1,
          Title: listTitle,
          FolderName: listTitle,
          SourceListTitle: listTitle,
          ItemLink: finalItemLink,
          QuickLinkOrder: index,
        };
      })
    );

    this.setState({ items: allItems, allItems, masterItems: allItems, loadingItems: false, error: null });
  }
  // ─────────────────────────────────────────────────────────────────

  private async loadItems(tabId?: number) {
    if (this.isSeparateFoldersMode()) {
      await this.loadItemsFromSeparateFolders();
      return;
    }

    await this.ensureCurrentUserData();
    const {
      itemsList, lookupField, expandLookupFields: expandLookupFieldsProp, siteRoot,
      context, enableSingleList, lists, viewName, scrollMode,
      enableServerDateFilter, serverDateField, MultiDateFilter, dateFields,
      isDocumentLibrary // ✅ New prop from IDynamicListingProps
    } = this.props;
    const { isArabic } = this.state;

    const shouldForceRestForLookupFiltering =
      this.props.enableFilterLookup === "true" &&
      Array.isArray(this.props.lookupFieldFilters) &&
      this.props.lookupFieldFilters.length > 0;

    const expandLookupFields: string[] = Array.isArray(expandLookupFieldsProp)
      ? (expandLookupFieldsProp as any[]).map((x) => String(x || '').trim()).filter(Boolean)
      : [];

    const lookupTargetListIdByField: Record<string, string> = {};
    const documentLibraryTitles: Record<string, string> = {};
    const lookupArabicTitleInternalNameByField: Record<string, string | null> = {};

    const targetList = enableSingleList === "true" ? lists : itemsList;
    if (!targetList) return;

    const caseIdInfo = this.getCaseIdInfoFromUrl();
    const urlCaseID = caseIdInfo.status === 'ok' ? (caseIdInfo.id as number) : null;
    const listLower = String(targetList).trim().toLowerCase();
    const shouldVacanciesArabicFallback = listLower === 'vacancies';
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
      // ✅ AUTO-DETECT DOCUMENT LIBRARY LOOKUPS: Detect which lookup fields point to document libraries
      const documentLibraryLookupFields = new Set<string>();
      const loadLookupMetadata = async (): Promise<void> => {
        if (expandLookupFields && expandLookupFields.length > 0) {
          try {
            const list = targetSP.web.lists.getByTitle(targetList);
            const fields = await list.fields
              .filter("Hidden eq false and ReadOnlyField eq false")
              .select("InternalName", "TypeAsString", "LookupList", "LookupListId")();

            const targetListRequests = new Map<string, Promise<{ BaseTemplate: number; Title: string }>>();
            const lookupFieldsData = fields.filter((f: any) => {
              const type = f.TypeAsString?.toLowerCase() || '';
              return type.includes('lookup') || type === 'user' || type === 'usermulti';
            });

            // Check each lookup field to see if it points to a document library
            await Promise.all(lookupFieldsData.map(async (field: any) => {
              // Only check fields that are in expandLookupFields
              if (!expandLookupFields.includes(field.InternalName)) {
                return;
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
                if (isArabic || shouldVacanciesArabicFallback) {
                  lookupArabicTitleInternalNameByField[field.InternalName] = await this.getArabicTitleInternalNameForList(targetSP, targetListId);
                }
                try {
                  // Check if the lookup target is a document library (BaseTemplate = 101)
                  const key = targetListId.replace(/[{}]/g, '').toLowerCase();
                  let targetListRequest = targetListRequests.get(key);
                  if (!targetListRequest) {
                    targetListRequest = targetSP.web.lists.getById(key).select("BaseTemplate", "Title")();
                    targetListRequests.set(key, targetListRequest);
                  }
                  const targetList = await targetListRequest;

                  if (targetList.BaseTemplate === 101) {
                    // Found a document library!
                    documentLibraryLookupFields.add(field.InternalName);
                    documentLibraryTitles[field.InternalName] = targetList.Title;
                    // if (this.shouldDebugLog()) {
                    //   console.log(`[DL] ✅ Detected document library lookup: ${field.InternalName} -> ${targetList.Title}`);
                    // }
                  }
                } catch (listCheckError: any) {
                  console.warn(`[DL] Could not check lookup target for ${field.InternalName}:`, listCheckError.message);
                }
              }
            }));
          } catch (fieldsError: any) {
            console.warn('[DL] Could not auto-detect document library lookups:', fieldsError.message);
          }
        }
      };
      const lookupMetadataReady = loadLookupMetadata();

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
      else if (!shouldForceRestForLookupFiltering && !isCaseLogsList && !isJobsLogsList && viewName && viewName.trim() !== "") {
        try {
          const list = targetSP.web.lists.getByTitle(targetList);
          const view = await list.views.getByTitle(viewName)();
          const viewXml = shouldOverFetch ? this.withRowLimit(view.ListViewXml, fetchLimit) : view.ListViewXml;
          const result = await list.renderListDataAsStream({ ViewXml: viewXml });
          rawItems = result?.Row || [];
          // console.info(`[DL] Loaded ${rawItems.length} items from view '${viewName}'`);

          // Arabic lookup titles in View mode:
          // RenderListDataAsStream returns lookup fields as flattened keys like:
          //   JobTitle: "JobTitle1", JobTitle.Id: 1, JobTitle.Title: "JobTitle1"
          // so the REST expand-based Arabic swap won't run. We resolve Arabic by IDs instead.
          if ((isArabic || shouldVacanciesArabicFallback) && expandLookupFields && expandLookupFields.length > 0 && rawItems.length > 0) {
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

              const lookupTextByListAndId: Record<string, Record<number, { en?: string; ar?: string }>> = {};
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
                    const en = r?.Title ? String(r.Title) : '';
                    const ar = r?.[arabicInternal] ? String(r[arabicInternal]) : '';
                    lookupTextByListAndId[listId][id] = { en, ar };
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
                  const rec = lookupTextByListAndId?.[listId]?.[id];
                  if (!rec) continue;

                  const rowIsArabic = shouldVacanciesArabicFallback ? this.parseTruthyFlag((row as any)?.IsArabic) : isArabic;
                  const text = (rowIsArabic && rec.ar) ? rec.ar : rec.en;
                  if (!text) continue;
                  // Keep both the display key (JobTitle) and the common flattened keys updated.
                  row[field] = text;
                  row[`${field}.Title`] = text;
                  row[`${field}.ArabicTitle`] = text;
                }
              }

              // if (this.shouldDebugLog()) {
              //   console.log('[DL] Arabic lookup titles applied (view mode)', {
              //     fields: expandLookupFieldsLocal,
              //     resolved: Object.keys(lookupArabicInternalByFieldView)
              //   });
              // }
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
        await lookupMetadataReady;
        const selectFields = ["Id", "*"];
        const expandFields: string[] = [];

        const ensureExpandLookupField = (field: string) => {
          const f = String(field || '').trim();
          if (!f) return;
          if (!expandFields.includes(f)) expandFields.push(f);
          if (!selectFields.includes(`${f}/Id`)) selectFields.push(`${f}/Id`);
        };


        if (enableSingleList !== "true" && lookupField) {
          selectFields.push(`${lookupField}/Id`);
          expandFields.push(lookupField);
        }

        if (shouldForceRestForLookupFiltering && Array.isArray(this.props.lookupFieldFilters)) {
          this.props.lookupFieldFilters.forEach((f) => ensureExpandLookupField(f));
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
                // if (this.shouldDebugLog()) {
                //   console.log(`[DL] Skipping Title for ${field} (document library or attachment field)`);
                // }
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
            // if (this.shouldDebugLog()) {
            //   console.log('[DL] Applied server-side Case Logs filter', { caseIdInternal, urlCaseID });
            // }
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
      await lookupMetadataReady;
      const attachmentFields = expandLookupFields.filter(field => documentLibraryTitles[field]);
      const attachmentsLookupField = attachmentFields.filter(field => field.toLowerCase().includes('attachment')).pop()
        || attachmentFields[0];
      const documentLibraryName = attachmentsLookupField ? documentLibraryTitles[attachmentsLookupField] : null;

      // Normalize attachments from lookup field
      if (attachmentsLookupField && documentLibraryName) {
        // if (this.shouldDebugLog()) {
        //   console.log('[DL] Starting attachment normalization...');
        // }
        rawItems = await this.normalizeAttachmentsFromLookup(
          targetSP,
          rawItems,
          attachmentsLookupField,
          documentLibraryName
        );
        // if (this.shouldDebugLog()) {
        //   console.log('[DL] Attachment normalization complete');
        // }
      } else {
        // if (this.shouldDebugLog()) {
        //   console.log('[DL] No attachment lookup field detected. Reasons:', {
        //     attachmentsLookupField,
        //     documentLibraryName,
        //     hasExpandLookupFields: !!expandLookupFields,
        //     expandLookupFieldsLength: expandLookupFields?.length || 0,
        //     rawItemsLength: rawItems.length
        //   });
        // }
        // Set empty attachments for all items if no lookup field detected
        rawItems.forEach(item => {
          item.Attachments = [];
          item.AttachmentsCount = 0;
        });
      }

      if (expandLookupFields && expandLookupFields.length > 0 && (isArabic || shouldVacanciesArabicFallback)) {
        try {
          const getLookupIdsFromRow = (row: any, base: string): number[] => {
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

          const lookupTextByListAndId: Record<string, Record<number, { en?: string; ar?: string }>> = {};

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
                const en = r?.Title ? String(r.Title) : '';
                const ar = r?.[arabicInternal] ? String(r[arabicInternal]) : '';
                if (en || ar) lookupTextByListAndId[listId][id] = { en, ar };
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
              const rec = lookupTextByListAndId?.[listId]?.[ids[0]];
              const rowIsArabic = shouldVacanciesArabicFallback ? this.parseTruthyFlag((row as any)?.IsArabic) : isArabic;
              const text = (rowIsArabic && rec?.ar) ? rec.ar : (rec?.en || rec?.ar || '');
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
            const rowIsArabic = shouldVacanciesArabicFallback ? this.parseTruthyFlag((row as any)?.IsArabic) : isArabic;
            if (rowIsArabic && ar) {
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
        // Fix Image Fields & specific 'Photos' field
        Object.keys(item).forEach(key => {
          const isImageField = key.toLowerCase().includes("image") || key.toLowerCase() === "photos" || key.toLowerCase() === "thumbnail";
          const value = item[key];

          if (isImageField && value) {
            // Scenario 1: It's already the SharePoint Image Object
            if (typeof value === "object" && value.serverRelativeUrl) {
              item[key] = { Url: value.serverRelativeUrl };
            }
            // Scenario 2: It's a string (legacy/fallback)
            else if (typeof value === "string") {
              item[key] = { Url: value };
            }
          }
        });
        return item;
      });

      // 1. Fetch Attachments (Only for Lists, Libraries don't use typical attachments)
      if (isDocumentLibrary !== "true") {
        allItems = await this.enrichWithAttachments(targetSP, targetList, allItems);
      }

      allItems = await this.enrichItemsWithSocialCounts(allItems);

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
        // if (this.shouldDebugLog()) {
        //   console.log(`[DL] Applying URL filter: ${urlFilterField}=${urlFilterId}`);
        // }
        items = items.filter(item => {
          const itemIds = this.getLookupId(item, urlFilterField);
          return itemIds.includes(Number(urlFilterId));
        });
        // if (this.shouldDebugLog()) {
        //   console.log(`[DL] Items after URL filter: ${items.length}`);
        // }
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
      item[`${base}.Id`],
      item[`${base}.ID`],
      item[`${base}.LookupId`],
      item[`${base}.LookupID`],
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
    // console.info("[DL][ViewAll] No View All URL configured");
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
        WebPartName: "DynamicListing",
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
      // console.log(res)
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

  /**
   * Generic helper: strips all HTML tags, decodes common entities,
   * collapses whitespace and optionally truncates at a word boundary.
   * Pass maxLen to truncate; omit (or pass 0) for no truncation.
   */
  private htmlToPlainTruncated(html: string, maxLen?: number): string {
    const text = String(html || '')
      .replace(/<[^>]*>/g, ' ')
      .replace(/&nbsp;/g, ' ')
      .replace(/&amp;/g, '&')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&#39;/g, "'")
      .replace(/\s+/g, ' ')
      .trim();

    if (!maxLen || text.length <= maxLen) return text;

    const cut = text.slice(0, maxLen);
    const lastSpace = cut.lastIndexOf(' ');
    return (lastSpace > 0 ? cut.slice(0, lastSpace) : cut) + '\u2026';
  }

  private mapFields(item: any, template: string) {
    const regex = /{{(.*?)}}/g;
    let match;
    const mapped: any = {};
    const DEFAULT_IMAGE = "../../Assets/DubaiHealth/images/default-thumb.png";
    const isArabic = !!this.state.isArabic;

    // Helper to convert an arbitrary date-like value into an ISO string.
    // Returns "" when the value isn't a parseable date so callers can decide
    // whether to fall back to a raw value or leave the token empty.
    const toIsoDateString = (raw: any): string => {
      if (raw === null || raw === undefined) return "";
      if (raw instanceof Date) {
        return isNaN(raw.getTime()) ? "" : raw.toISOString();
      }
      const s = String(raw).trim();
      if (!s) return "";
      // Already ISO-ish — keep as-is
      if (/^\d{4}-\d{2}-\d{2}T/.test(s)) return s;
      // Date-only value
      if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return `${s}T00:00:00Z`;
      const d = new Date(s);
      return isNaN(d.getTime()) ? "" : d.toISOString();
    };

    // Resolve the base date field, falling back to common aliases used across
    // SharePoint list items, folder items and picture library files. This is
    // important for photo library folder mode where ListItemAllFields.Created
    // is sometimes empty but the folder itself carries TimeCreated /
    // vti_x005f_timecreated.
    const resolveDateForBaseField = (baseField: string): string => {
      const direct = toIsoDateString(item?.[baseField]);
      if (direct) return direct;

      const lower = String(baseField || "").toLowerCase();
      const aliasMap: Record<string, string[]> = {
        created: [
          "TimeCreated",
          "Time_Created",
          "vti_timecreated",
          "vti_x005f_timecreated",
          "TimeCreated0",
          "Created0"
        ],
        modified: [
          "TimeLastModified",
          "Time_Last_Modified",
          "vti_timelastmodified",
          "vti_x005f_timelastmodified",
          "TimeLastModified0",
          "Modified0"
        ]
      };

      const aliases = aliasMap[lower];
      if (aliases) {
        for (const a of aliases) {
          const iso = toIsoDateString(item?.[a]);
          if (iso) return iso;
        }
      }

      return "";
    };

    while ((match = regex.exec(template)) !== null) {
      const field = match[1];

      // Support date-suffix tokens like {{Created_date}}, {{Created_time}}, {{Created_full}}.
      // Picture library items always have Created / Modified populated, so if the token
      // has one of these suffixes we resolve against the base field and format via
      // formatDateTimeUniversal. This prevents renderTemplate from later seeing an
      // empty value and substituting "Not Listed".
      const dateSuffixMatch = field.match(/^(.+?)_(date|time|full)$/);
      if (dateSuffixMatch) {
        const baseField = dateSuffixMatch[1];
        const suffix = dateSuffixMatch[2] as "date" | "time" | "full";
        const iso = resolveDateForBaseField(baseField);
        if (iso) {
          const parts = this.formatDateTimeUniversal(iso);
          const resolved = (this.isPhotoLibraryDateOnlyMode() && suffix === "time")
            ? parts.date
            : parts[suffix] || "";
          if (resolved) {
            mapped[field] = resolved;
          }
          // If resolved is empty, deliberately don't set mapped[field] so
          // renderTemplate's empty-field fallback ("Not Listed") never triggers.
          // The final unresolved-token cleanup will strip the {{...}} silently.
        }
        // If iso is empty, skip writing anything to mapped so the token is
        // dropped by the final cleanup regex instead of showing "Not Listed".
        continue;
      }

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
        //console.log("Field is empty, setting default value for", field, item[field], item['Name'], item['Title']);
        //console.log("Item data:", item);
        val = (item['Name'] || item['Title'] || "test"); // نص افتراضي بدل الفراغ
      }

      mapped[field] = val ?? "";
    }

    // Ensure key date base fields survive on the mapped output even if the
    // template doesn't mention them explicitly — the downstream renderTemplate
    // pre-pass uses them to resolve {{Created_date}} / {{Modified_full}} etc.
    ["Created", "Modified", "TimeCreated", "TimeLastModified"].forEach((k) => {
      if (mapped[k] === undefined && item?.[k] !== undefined && item?.[k] !== null && String(item[k]).trim() !== "") {
        mapped[k] = item[k];
      }
    });

    return mapped;
  }

  // Helper to check if a URL has a video file extension
  private isVideoFileExtension(url: string): boolean {
    const videoExtensions = [".mp4", ".webm", ".ogg", ".mov", ".avi", ".mkv"];
    const lowerUrl = String(url || '').toLowerCase().split(/[?#]/)[0];
    return videoExtensions.some(ext => lowerUrl.endsWith(ext));
  }

  private isGalleryMediaFileExtension(url: string): boolean {
    const mediaExtensions = [
      ".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".svg",
      ".mp4", ".webm", ".ogg", ".mov", ".avi", ".mkv"
    ];
    const lowerUrl = String(url || '').toLowerCase().split(/[?#]/)[0];
    return mediaExtensions.some(ext => lowerUrl.endsWith(ext));
  }

  private isPhotoLibraryDateOnlyMode(): boolean {
    return this.props.enableGallery === "true";
  }

  private renderVideoTagsForVideoImages(html: string): string {
    if (!html || !/<img/i.test(html)) return html;

    return html.replace(/<img\b([^>]*)>/gi, (match, attrs) => {
      const srcMatch = String(attrs || '').match(/\bsrc=["']([^"']+)["']/i);
      if (!srcMatch || !this.isVideoFileExtension(srcMatch[1])) {
        return match;
      }

      const src = srcMatch[1];
      const styleMatch = String(attrs || '').match(/\bstyle=["']([^"']*)["']/i);
      const classMatch = String(attrs || '').match(/\bclass=["']([^"']*)["']/i);
      const idMatch = String(attrs || '').match(/\bid=["']([^"']*)["']/i);
      const dataAttrsParts: string[] = [];
      const dataAttrRegex = /\s(data-[\w-]+)=["']([^"']*)["']/gi;
      let dataAttrMatch: RegExpExecArray | null;
      const rawAttrs = String(attrs || '');
      while ((dataAttrMatch = dataAttrRegex.exec(rawAttrs)) !== null) {
        dataAttrsParts.push(` ${dataAttrMatch[1]}="${dataAttrMatch[2]}"`);
      }
      const dataAttrs = dataAttrsParts.join("");
      const classAttr = classMatch ? ` class="${classMatch[1]}"` : "";
      const idAttr = idMatch ? ` id="${idMatch[1]}"` : "";
      const styleAttr = styleMatch ? ` style="${styleMatch[1]}"` : "";

      return `<video src="${src}"${idAttr}${classAttr}${styleAttr}${dataAttrs} controls muted playsinline></video>`;
    });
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
        (f: any) => f.Name && !/^(_|Forms)/.test(f.Name) && Number(f.ItemCount) > 0
      );

      if (folders.length === 0) {
        const filesApiUrl = `${this.baseSiteUrl}${siteRoot}/_api/web/getFolderByServerRelativePath(decodedUrl='${internalPath}')/files?$expand=ListItemAllFields`;
        const filesRes = await fetch(filesApiUrl, {
          headers: { Accept: "application/json;odata=verbose" },
          credentials: "include",
        });
        const filesData = await filesRes.json();
        let mediaFiles = (filesData?.d?.results || []).filter((file: any) => {
          const fileUrl = file?.ServerRelativeUrl || file?.Name || "";
          return file?.Name && this.isGalleryMediaFileExtension(fileUrl);
        });

        mediaFiles = mediaFiles.sort((a: any, b: any) => {
          const orderA = Number(a?.ListItemAllFields?.ItemOrder);
          const orderB = Number(b?.ListItemAllFields?.ItemOrder);
          if (Number.isFinite(orderA) && Number.isFinite(orderB) && orderA !== orderB) {
            return orderA - orderB;
          }
          return String(a?.Name || "").localeCompare(String(b?.Name || ""));
        });

        const galleryItems = mediaFiles.map((file: any) => {
          const listFields = file.ListItemAllFields || {};
          const mediaUrl = file.ServerRelativeUrl || "";
          const displayName =
            listFields.Title ||
            listFields.EnglishName ||
            file.Name;
          const arabicName =
            listFields.ArabicName ||
            listFields.TitleArabic ||
            listFields.Title ||
            file.Name;

          return {
            ...listFields,
            Id: listFields.Id,
            ID: listFields.Id,
            Name: file.Name,
            FileLeafRef: file.Name,
            FileUrl: mediaUrl,
            Url: mediaUrl,
            ServerRelativeUrl: mediaUrl,
            CoverImage: mediaUrl,
            Image: mediaUrl,
            ImageUrl: mediaUrl,
            Photos: mediaUrl,
            EnglishName: displayName,
            ArabicName: arabicName,
            Title: displayName,
            Order0: listFields.Order0 ?? listFields.Order ?? listFields.ItemOrder,
            Order: listFields.Order ?? listFields.Order0 ?? listFields.ItemOrder,
            ItemOrder: listFields.ItemOrder ?? listFields.Order0 ?? listFields.Order,
            Created: listFields.Created || file.TimeCreated,
            Modified: listFields.Modified || file.TimeLastModified,
            IsVideo: this.isVideoFileExtension(mediaUrl),
            TimeCreated: file.TimeCreated,
            TimeLastModified: file.TimeLastModified,
            ColorHex: listFields.ColorHex || "#002F70",
          };
        });

        this.setState({
          items: galleryItems,
          allItems: galleryItems,
          masterItems: galleryItems,
          loadingItems: false,
          currentPage: 1,
        });
        return;
      }

      // 2️⃣ Fetch folder colors
      const colorsRes = await fetch(colorsApiUrl, {
        headers: { Accept: "application/json;odata=verbose" },
        credentials: "include",
      });
      const colorsData = await colorsRes.json();
      // if (this.shouldDebugLog()) {
      //   console.log(colorsData);
      // }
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
      // if (this.shouldDebugLog()) {
      //   console.log(colorMap);
      //   console.log("✅ Folder color map:", colorMap);
      // }

      // 3️⃣ Render gallery HTML
      let galleryItems = folders.map((folder: any) => {

        const props = folder.Properties || {};
        const listFields = folder.ListItemAllFields || {};

        const itemFields: any = {
          ...props,
          ...listFields,
          Name: folder.Name
        };
        // if (this.shouldDebugLog()) {
        //   console.log('Item Fields Event Gallery >>>> ', itemFields);
        // }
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

  private readonly lookupOptionRequests = new Map<string, Promise<{ items: any[]; arabicField: string | null }>>();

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
      const optionGroups = await Promise.all(Array.from(new Set(lookupSourceLists)).map(async listName => {
        try {
          // console.log(`🔍 Fetching lookup items from: ${listName}`);

          const normalizeGuid = (s: string) => s.replace(/[{}]/g, "").trim();
          const isGuid = (s: string) => /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(normalizeGuid(s));

          const listRef = isGuid(listName)
            ? targetSP.web.lists.getById(normalizeGuid(listName))
            : targetSP.web.lists.getByTitle(listName);

          const key = JSON.stringify([context.pageContext.site.absoluteUrl, siteRoot, listName]);
          let request = this.lookupOptionRequests.get(key);
          if (!request) {
            request = (async () => {
              // Detect Arabic title field reliably (fields() is paged in some cases)
              let arabicField: string | null = null;
              try {
                const id = isGuid(listName) ? normalizeGuid(listName) : (await listRef.select('Id')())?.Id;
                arabicField = id ? await this.getArabicTitleInternalNameForList(targetSP, String(id)) : null;
              } catch {
                arabicField = null;
              }

              // Resolve the internal name before fetching filter values from the source list.
              const fields = await listRef.fields
                .select('InternalName', 'TypeAsString')
                .filter("(InternalName eq 'IsActive' or InternalName eq 'isActive') and TypeAsString eq 'Boolean'")();
              const isActiveField = fields.find((field) =>
                String(field?.InternalName || '').toLowerCase() === 'isactive' &&
                String(field?.TypeAsString || '').toLowerCase() === 'boolean'
              )?.InternalName;

              const selectFields = ["Id", "Title"];
              if (arabicField) selectFields.push(arabicField);

              const itemsQuery = listRef.items.select(...selectFields);
              const filteredItemsQuery = isActiveField
                ? itemsQuery.filter(`${isActiveField} eq 1`)
                : itemsQuery;

              return { items: await filteredItemsQuery(), arabicField };
            })().finally(() => {
              this.lookupOptionRequests.delete(key);
            });
            this.lookupOptionRequests.set(key, request);
          }
          const { items, arabicField } = await request;

          const mapped = items.map((i: any) => ({
            id: i.Id,
            title: isArabic
              ? (arabicField ? (i?.[arabicField] || i.Title) : i.Title)
              : i.Title,
            source: listName,
          }));

          return mapped;
        } catch (innerErr) {
          console.warn(`⚠️ Failed to load lookup options from '${listName}':`, innerErr);
          return [];
        }
      }));

      const uniqueOptions = ([] as { id: number; title: string; source: string }[]).concat(...optionGroups);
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
  // browser's `behavior: 'smooth'`. The browser's animation is a one-shot that gets
  // cancelled whenever something shifts the layout or the scroll position mid-flight
  // (header "Showing x-y of z" HTML being replaced, search box re-mount, custom script
  // changes, images, mobile address bar resize...). That is why it only sometimes worked.
  // This loop re-reads the real scroll position every frame, so whatever happens in
  // between, it keeps easing toward 0 and always finishes at the top.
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
      // A newer click took over: just clean up our listeners, it owns the height pin.
      if (token !== this.scrollLockToken) { finish(false); return; }
      // The user grabbed the screen: stop immediately, don't fight them.
      if (userAborted) { finish(false); return; }

      const now = Date.now();
      const dt = Math.min(64, now - lastTs);
      lastTs = now;

      const regionTop = region ? region.scrollTop : 0;
      const windowTop = window.pageYOffset || document.documentElement.scrollTop || 0;

      if (regionTop <= 1 && windowTop <= 1) { finish(true); return; }
      if (now - startedAt > MAX_MS) { finish(true); return; }

      // Exponential ease-out (time-based, so it feels the same at 30/60/120 fps).
      const k = 1 - Math.exp(-dt / 90);
      const ease = (pos: number) => Math.max(0, pos - Math.max(pos * k, Math.min(pos, 2)));

      if (region && regionTop > 1) this.setScrollTopInstant(region, ease(regionTop));
      if (windowTop > 1) this.setScrollTopInstant(null, ease(windowTop));

      window.requestAnimationFrame(step);
    };

    window.requestAnimationFrame(step);
  };

  // Mobile pager: viewport <= 767px (Bootstrap "md" breakpoint). Uses the width
  // already tracked in state by handleCarouselResize so it updates on rotate/resize.
  private isMobilePager = (): boolean => {
    const w = this.state.carouselViewportWidth ?? window.innerWidth;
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
    if (page < 1 || page > maxPages) return;
    // Scroll-to-top is mobile only; desktop keeps the browser's current scroll position.
    const scrollToTop = this.isMobilePager();
    // Pin the current height BEFORE the page content changes (see scrollPageToTop).
    if (scrollToTop) this.lockListingHeight();
    this.setState({ currentPage: page }, () => {
      if (scrollToTop) this.scrollPageToTop();
    });
  };

  // Previous / Next buttons: change page (handlePageChange scrolls to the top on mobile only).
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

  // Redirect is opt-in: existing web parts keep in-place search unless enabled
  // and given a destination page.
  private isSearchRedirectEnabled(): boolean {
    return (
      String(this.props.enableSearchRedirect || 'false') === 'true' &&
      !!(this.props.searchRedirectUrl && String(this.props.searchRedirectUrl).trim())
    );
  }

  // Resolve relative redirect paths from the current page. The search term is
  // added only as an encoded query parameter, never used as the destination.
  private buildSearchRedirectUrl(term: string): string | null {
    const base = String(this.props.searchRedirectUrl || '').trim();
    if (
      !base ||
      base.startsWith('//') ||
      base.startsWith('\\\\') ||
      /^[a-z][a-z0-9+.-]*:/i.test(base)
    ) {
      return null;
    }

    try {
      const currentPage = new URL(window.location.pathname, window.location.origin);
      const target = new URL(base, currentPage);
      if (
        (target.protocol !== 'http:' && target.protocol !== 'https:') ||
        target.origin !== window.location.origin ||
        !target.pathname.startsWith('/') ||
        target.pathname.startsWith('//')
      ) {
        return null;
      }

      target.searchParams.set('q', String(term || ''));
      return `${target.pathname}${target.search}`;
    } catch {
      return null;
    }
  }

  // Read the "q" search term from the current page URL (query string or hash).
  private getSearchTermFromUrl(): string | null {
    try {
      const isSafeSearchTerm = (value: string): boolean => {
        const normalized = value.trim();
        return Boolean(
          normalized &&
          !normalized.startsWith('//') &&
          !/^[a-z][a-z0-9+.-]*:/i.test(normalized)
        );
      };

      const fromParams = (params: URLSearchParams): string | null => {
        const raw = params.get('q');
        return raw != null && isSafeSearchTerm(raw) ? raw : null;
      };

      const searchParams = new URLSearchParams(window.location.search);
      const fromSearch = fromParams(searchParams);
      if (fromSearch != null) return fromSearch;

      const hash = window.location.hash.replace(/^#/, '');
      if (hash) {
        const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
        const fromHash = fromParams(hashParams);
        if (fromHash != null) return fromHash;
      }
    } catch {
      // ignore
    }
    return null;
  }

  private handleSearchSubmit = (e: React.FormEvent, submittedValue?: string) => {
    e.preventDefault();

    // When redirect mode is enabled, navigate to the configured page with the
    // typed term as "?q=<term>" instead of filtering in place.
    if (this.isSearchRedirectEnabled()) {
      const term = String(
        submittedValue !== undefined ? submittedValue : this.state.searchValue || ''
      ).trim();
      if (term) {
        const redirectUrl = this.buildSearchRedirectUrl(term);
        if (redirectUrl) {
          window.location.assign(redirectUrl);
        }
      }
    }
  };
  private handleSearchChange = (value: string) => {
    const { searchTargetDiv } = this.props;
    const target = searchTargetDiv ? document.getElementById(searchTargetDiv) : null;
    const active = document.activeElement as HTMLElement | null;
    this.searchFocusPending = !!target && !!active && target.contains(active) &&
      active.tagName === 'INPUT' && active.getAttribute('type') === 'search';

    this.setState({ searchValue: value, currentPage: 1 }, () => {
      if (!searchTargetDiv) return;

      const searchContainer = document.getElementById(searchTargetDiv);
      if (!searchContainer || !searchContainer.querySelector('input[type="search"]')) {
        // Updating the header's ShowingInfo HTML can replace this externally
        // mounted subtree. Remount only when that replacement removed search.
        this.renderSearchComponent();
      } else {
        this.searchFocusPending = false;
      }
    });
  };

  private handleSearchYearChange = (value: string) => {
    this.setState({ searchDateYear: value, currentPage: 1 });
  };

  private handleSearchMonthChange = (value: string) => {
    this.setState({ searchDateMonth: value, currentPage: 1 });
  };

  private handleSearchDateFieldChange = (value: string) => {
    this.setState({ searchDateField: value, currentPage: 1 });
  };

  private isSearchDateFilterEnabled(): boolean {
    if (String(this.props.enableSearchDateFilter || 'false') !== 'true') return false;
    const fields = this.getSearchDateFilterFields();
    return fields.length > 0;
  }

  private getSearchDateFilterFields(): string[] {
    // Cast to any here because the property can be typed as never/unknown in
    // some generated SPFx props typings. We normalize it to a string array.
    const raw: any = (this.props as any).searchDateFilterFields;
    let fields: string[] = [];

    if (Array.isArray(raw)) {
      fields = raw
        .map((v: any) => String(v || '').trim())
        .filter((v: string) => Boolean(v));
    } else if (typeof raw === 'string') {
      fields = raw
        .split(',')
        .map((v: string) => v.trim())
        .filter((v: string) => Boolean(v));
    }

    return Array.from(new Set(fields));
  }

  private getSearchDateFieldOptions(): { key: string; text: string }[] {
    const isArabic = !!this.state.isArabic;

    return this.getSearchDateFilterFields().map((field) => {
      const normalized = field.toLowerCase();
      let text = field;

      if (normalized === 'created') {
        text = isArabic ? 'تاريخ الإنشاء' : 'Created';
      } else if (normalized === 'modified') {
        text = isArabic ? 'تاريخ التعديل' : 'Modified';
      }

      return { key: field, text };
    });
  }

  private extractItemDateForSearchFilter(item: any, field: string): Date | null {
    if (!item || !field) return null;
    const raw = item[field] ?? item[`${field}.`];
    if (raw === null || raw === undefined || raw === '') return null;

    if (raw instanceof Date) {
      return isNaN(raw.getTime()) ? null : raw;
    }

    const s = String(raw).trim();
    if (!s) return null;

    // ISO / any parseable string
    if (/^\d{4}-\d{2}-\d{2}(T|$)/.test(s)) {
      const d = new Date(s.length === 10 ? `${s}T00:00:00Z` : s);
      return isNaN(d.getTime()) ? null : d;
    }
    const parsed = new Date(s);
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  private getSearchDateAvailableYears(items: any[]): number[] {
    if (!this.isSearchDateFilterEnabled()) return [];

    const fields = this.getSearchDateFilterFields();
    const years = new Set<number>();

    for (const item of items || []) {
      for (const f of fields) {
        const d = this.extractItemDateForSearchFilter(item, f);
        if (d) years.add(d.getFullYear());
      }
    }

    return Array.from(years).sort((a, b) => b - a);
  }

  private getSearchDateYearOptions(items: any[]): { key: string; text: string }[] {
    const years = this.getSearchDateAvailableYears(items);
    if (years.length > 0) {
      return years.map((y) => ({ key: String(y), text: String(y) }));
    }
    // Static fallback when no dates are available yet — current year and previous 4 years.
    const current = new Date().getFullYear();
    const fallback: { key: string; text: string }[] = [];
    for (let i = 0; i < 5; i++) {
      const y = current - i;
      fallback.push({ key: String(y), text: String(y) });
    }
    return fallback;
  }

  private getSearchDateMonthOptions(): { key: string; text: string }[] {
    const isArabic = !!this.state.isArabic;
    const shortEN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const longEN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    const longAR = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];

    return shortEN.map((key, idx) => ({
      key,
      text: isArabic ? longAR[idx] : longEN[idx]
    }));
  }

  private applySearchDateFilter(items: any[]): any[] {
    if (!this.isSearchDateFilterEnabled()) return items;
    const { searchDateField, searchDateYear, searchDateMonth } = this.state;
    if (!searchDateField && !searchDateYear && !searchDateMonth) return items;

    // If a field is selected, filter only against that field. If no field is
    // selected, preserve the previous behavior and search all date fields.
    const fields = searchDateField
      ? [searchDateField]
      : this.getSearchDateFilterFields();
    const shortEN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const monthIndex = searchDateMonth ? shortEN.indexOf(searchDateMonth) : -1;
    const yearNum = searchDateYear ? Number(searchDateYear) : NaN;

    return items.filter((item) => {
      for (const f of fields) {
        const d = this.extractItemDateForSearchFilter(item, f);
        if (!d) continue;
        const matchYear = !searchDateYear || d.getFullYear() === yearNum;
        const matchMonth = monthIndex < 0 || d.getMonth() === monthIndex;
        if (matchYear && matchMonth) return true;
      }
      return false;
    });
  }

  private restoreSearchFocus(container?: HTMLElement | null): void {
    // Only re-focus if a search input in THIS web part was the active element
    // before the re-render (e.g. items/page/date-filter change re-ran
    // renderSearchComponent while the user was typing). We do NOT restore a
    // stored selection range — reapplying stale offsets is what made the caret
    // jump into the middle of the text. After focus, the caret naturally sits at
    // the end of the (already-synced) value, which is the expected behaviour.
    const active = document.activeElement as HTMLElement | null;
    const activeWasOurSearch =
      !!active &&
      active.tagName === 'INPUT' &&
      active.getAttribute('type') === 'search';

    if (!activeWasOurSearch && !this.searchFocusPending) return;

    // Resolve a scope that belongs to THIS web part only. Never fall back to
    // `document`, otherwise document.querySelector('input[type="search"]') would
    // return the first search box on the page — which on mobile is the header's
    // search input — and steal the cursor away from our listing search.
    const scope: ParentNode | null =
      container ||
      (this.props.searchTargetDiv ? document.getElementById(this.props.searchTargetDiv) : null) ||
      this.rootRef.current;

    if (!scope) return;

    const searchInput = scope.querySelector('input[type="search"]') as HTMLInputElement | null;
    if (!searchInput) return;

    if (searchInput !== active) searchInput.focus();
    this.searchFocusPending = false;
  }

  private getSearchTemplateFields(): Set<string> {
    const config = `${this.props.htmlTemplate || ''}||${this.props.rowTemplate || ''}||${this.props.otherConditonTemplate || ''}`;
    if (this.cachedTemplateFieldsSource === config && this.cachedTemplateFields) {
      return this.cachedTemplateFields;
    }

    const templateFields = new Set<string>();
    const fieldRegex = /\{\{\s*(?:#|\/)?(?:if|each)?\s*([A-Za-z0-9_.]+)(?:\|[a-z]+)?[^}]*\}\}/g;

    [this.props.htmlTemplate, this.props.rowTemplate, this.props.otherConditonTemplate].forEach(t => {
      if (!t) return;
      let m;
      while ((m = fieldRegex.exec(t)) !== null) {
        const fullPath = m[1];
        templateFields.add(fullPath);
        if (fullPath.includes('.')) {
          templateFields.add(fullPath.split('.')[0]);
        }
      }
    });


    [
      'Title',
      'TitleText',
      'Summary',
      'Description',
      'EnglishName',
      'ArabicName',
      'EnglishTitle',
      'ArabicTitle',
      'Name',
      'FileLeafRef'
    ].forEach(f => templateFields.add(f));

    this.cachedTemplateFieldsSource = config;
    this.cachedTemplateFields = templateFields;
    return templateFields;
  }

  private getCachedSearchText(item: any): string {
    if (item === null || item === undefined) return '';
    if (typeof item !== 'object') {
      return this.normalizeSearchString(item);
    }

    const cached = this.searchTextCache.get(item as object);
    if (cached !== undefined) {
      return cached;
    }

    const normalized = this.normalizeSearchString(this.getSearchableTextFromItem(item));
    this.searchTextCache.set(item as object, normalized);
    return normalized;
  }

  private applySearch(items: any[], searchValue: string): any[] {
    if (!searchValue || !items?.length) return items;

    const search = this.toEnglishDigits(searchValue).toLowerCase();
    if (!search) return items;

    // Quick Links (Separate Folders) internal-items mode: search should match only
    // the item's Name (FileName) with Title as a fallback, not every template token
    // (e.g. SourceListTitle / Modified) which would produce confusing matches.
    if (this.isSeparateFoldersMode() && this.isSeparateFoldersInternalItemsMode()) {
      const nameFields = ["FileName", "FileLeafRef", "Title"];
      return items.filter(item => {
        return nameFields.some(key => {
          const val = this.getItemFieldValue(item, key);
          const text = this.normalizeToSearchText(val);
          if (!text) return false;
          return this.normalizeSearchString(text).includes(search);
        });
      });
    }

    let templateFields = Array.from(this.getSearchTemplateFields());
    templateFields = templateFields.filter(ele => ele !== "Photos" && ele !== "Thumbnail" && ele !== "Attachments");

    //console.log("Template Fields search: ", templateFields);

    return items.filter(item => {
      const itemSearchText = this.getCachedSearchText(item);
      if (!itemSearchText) return false;

      const templateMatch = templateFields.some(key => {
        const val = this.getItemFieldValue(item, key);
        const text = this.normalizeToSearchText(val);
        if (!text) return false;

        const normalized = this.normalizeSearchString(text);
        return normalized.includes(search);
      });

      if (templateMatch) {
        return true;
      }
      return false;

      //return itemSearchText.includes(search);
    });
  }


  private normalizeToSearchText(val: any): string {
    if (val === null || val === undefined) return "";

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
        "Value",
        "Label",
        "FileName",
        "ServerRelativeUrl"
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
    return this.stripHtmlTags(val.toString()).replace(/\s+/g, " ").trim();
  }

  private normalizeSearchString(value: any): string {
    return this.toEnglishDigits(this.normalizeToSearchText(value))
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();
  }

  private getSearchableTextFromItem(item: any, seen: any[] = []): string {
    if (item === null || item === undefined) return "";

    if (typeof item !== "object") {
      return this.normalizeToSearchText(item);
    }

    if (seen.indexOf(item) !== -1) {
      return "";
    }

    const nextSeen = seen.concat(item);

    if (Array.isArray(item)) {
      return item.map(v => this.getSearchableTextFromItem(v, nextSeen)).join(" ");
    }

    return Object.keys(item)
      .filter(key => {
        const normalizedKey = key.toLowerCase();
        return !normalizedKey.startsWith("__") &&
          normalizedKey !== "odata.type" &&
          normalizedKey !== "odata.id" &&
          normalizedKey !== "odata.etag" &&
          normalizedKey !== "odata.editlink";
      })
      .map(key => this.getSearchableTextFromItem(item[key], nextSeen))
      .join(" ");
  }

  private unmountSearchComponent = (): void => {
    const { searchTargetDiv } = this.props;
    if (!searchTargetDiv) return;

    const container = document.getElementById(searchTargetDiv);
    if (container) {
      ReactDOM.unmountComponentAtNode(container);
    }

  };

  // Render search component in target div (similar to SocialComponent pattern)
  private renderSearchComponent = (retriesLeft: number = 10) => {
    const { searchTargetDiv, AllowSearch, searchVariant } = this.props;

    // Only render if search is enabled and target div is specified
    if (AllowSearch !== "true" || !searchTargetDiv) return;

    // Use requestAnimationFrame for better performance
    requestAnimationFrame(() => {
      const container = document.getElementById(searchTargetDiv);
      if (container) {
        const assetsUrl = `${this.baseSiteUrl}`;
        const searchIconUrl = `${assetsUrl}/Assets/DubaiHealth/images/search.svg`;

        /*<div className="d-flex position-relative" role="search" style={{ alignItems: "flex-end" }}>
            <div className="search-close" data-dhc-bound="true">
              <img src="/sites/Dev-DubaiHealth/assets/DubaiHealth/images/search-close.svg" alt="close" />
            </div>
            <input className="form-control me-2 hide-ar" type="search" id="search-box-en" placeholder="Search by Title..." aria-label="Search by Title..." style={{ maxHeight: "30px !important" }} onChange={(e) => this.setState({ searchValue: e.target.value, currentPage: 1 }, () => {
              this.addEventListeners();
            })} />
            <button className="btn search-btn" role="button" type="button">
              <img src="/sites/Dev-DubaiHealth/assets/DubaiHealth/images/search.svg" alt="" />
            </button>
          </div> */
        const searchDateFilterEnabled = this.isSearchDateFilterEnabled();
        const searchDateYearOptions = searchDateFilterEnabled
          ? this.getSearchDateYearOptions(this.state.masterItems || this.state.allItems || [])
          : [];
        const searchDateMonthOptions = searchDateFilterEnabled ? this.getSearchDateMonthOptions() : [];

        ReactDOM.render(
          <SearchComponent
            searchValue={this.state.searchValue}
            onSearchChange={this.handleSearchChange}
            onSearchSubmit={this.handleSearchSubmit}
            isArabic={this.state.isArabic}
            searchIconUrl={searchIconUrl}
            variant={searchVariant || 'default'}
            placeholder={this.props.searchPlaceholder}
            disableLiveSearch={this.isSearchRedirectEnabled()}
            enableDateFilter={searchDateFilterEnabled}
            dateFieldOptions={searchDateFilterEnabled ? this.getSearchDateFieldOptions() : []}
            selectedDateField={this.state.searchDateField}
            onDateFieldChange={this.handleSearchDateFieldChange}
            yearOptions={searchDateYearOptions}
            monthOptions={searchDateMonthOptions}
            selectedYear={this.state.searchDateYear}
            selectedMonth={this.state.searchDateMonth}
            onYearChange={this.handleSearchYearChange}
            onMonthChange={this.handleSearchMonthChange}
          />,
          container
        );
        this.restoreSearchFocus(container);
      } else if (retriesLeft > 0) {
        // The target div may not be painted yet (e.g. header template rendered via
        // dangerouslySetInnerHTML in the same render cycle). Retry a bounded number
        // of times, decrementing the counter so this cannot loop forever.
        setTimeout(() => {
          this.renderSearchComponent(retriesLeft - 1);
        }, 100);
      } else {
        // Give up after exhausting retries. The miss is usually just a timing
        // issue (an early call ran before the header template was painted), so
        // we don't log it to avoid noise in the console.
        // console.warn(`Search container with ID '${searchTargetDiv}' not found in DOM`);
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
            className="dynamic-listing-calendar-container"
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
              className="dynamic-listing-calendar-wrapper"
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
    // console.log("Rendering Image Function 2: ", item, fieldName);
    const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;
    const listPath = String(listName || '').replace(/\s+/g, '');

    let value = item[fieldName];
    if (!value) {
      // Check for flattened properties from renderListDataAsStream
      //console.log("DL item on Photos :", item, value);
      const serverUrl = item[`${fieldName}.serverUrl`];
      const serverRelativeUrl = item[`${fieldName}.serverRelativeUrl`];
      if (serverUrl && serverRelativeUrl) {
        //console.log("1212121");
        return String(serverUrl) + String(serverRelativeUrl);
      }
      // else if(serverUrl && serverRelativeUrl) {
      //   //console.log("1233333");
      //   return String(serverRelativeUrl);
      // }

      if (serverRelativeUrl) {
        //console.log("8989898989")
        return `${window.location.origin}${serverRelativeUrl}`
      };

      const fileName = item[`${fieldName}.fileName`];
      if (fileName) {

        const id = item.ID || item.Id;
        const absoluteUrl = this.props.context.pageContext.web.absoluteUrl.toLowerCase().indexOf("/arabic") >= 0 ? this.props.context.pageContext.web.absoluteUrl.toLowerCase().replace("/arabic", "/english") : this.props.context.pageContext.web.absoluteUrl;
        if (item['FileRef']) {
          // console.log("In File Ref");
          var nameList = item['FileRef'].split("/").slice(-2, -1)[0];
          // console.log("name of list", nameList);
          return `${absoluteUrl}/Lists/${nameList}/Attachments/${id}/${fileName}`;
        }
        return `${absoluteUrl}/Lists/${listPath}/Attachments/${id}/${fileName}`;
      }
      return "";
    }
    if (fieldName.includes(".")) return "";

    // 1) إذا كان JSON مثل RenderListDataAsStream (Photos, Thumbnail, Customized…)
    if (typeof value === "object" && value.serverUrl && value.serverRelativeUrl) {
      //String(value.serverUrl) + 
      return String(value.serverRelativeUrl);
    }

    if (typeof value === "object" && value.serverRelativeUrl) {
      //${window.location.origin}
      return `${value.serverRelativeUrl}`;
    }

    if (typeof value === "object" && value.fileName) {
      const id = item.ID || item.Id;
      // console.log("Resolving image URL from RenderListDataAsStream object:", { value, id });
      const absoluteUrl = this.props.context.pageContext.web.absoluteUrl.toLowerCase().indexOf("/arabic") >= 0 ? this.props.context.pageContext.web.absoluteUrl.toLowerCase().replace("/arabic", "/english") : this.props.context.pageContext.web.absoluteUrl;
      if (item['FileRef']) {
        // console.log("In File Ref2");
        var nameList = item['FileRef'].split("/").slice(-2, -1)[0];
        // console.log("name of list", nameList);
        return `${absoluteUrl}/Lists/${nameList}/Attachments/${id}/${value.fileName}`;
      }
      return `${absoluteUrl}/Lists/${listPath}/Attachments/${id}/${value.fileName}`;
    }

    // 2) إذا كان JSON محفوظ داخل النص
    if (typeof value === "string" && value.includes("{") && value.includes("fileName")) {
      try {
        const obj = JSON.parse(value);
        if (obj.serverUrl && obj.serverRelativeUrl) {
          return String(obj.serverUrl) + String(obj.serverRelativeUrl);
        }
        if (obj.serverRelativeUrl) {
          return `${window.location.origin}${obj.serverRelativeUrl}`;
        }
        if (obj.fileName) {
          const id = item.ID || item.Id;
          const absoluteUrl = this.props.context.pageContext.web.absoluteUrl.toLowerCase().indexOf("/arabic") >= 0 ? this.props.context.pageContext.web.absoluteUrl.toLowerCase().replace("/arabic", "/english") : this.props.context.pageContext.web.absoluteUrl;
          return `${absoluteUrl}/Lists/${listPath}/Attachments/${id}/${obj.fileName}`;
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



  private shouldHideYearForUpcomingEvents(): boolean {
    // Keep the year in all date tokens, including Upcoming Events.
    return false;
  }

  private stripYearFromFormattedDate(value: string, formatName: string, year: number): string {
    const text = String(value ?? "").trim();
    if (!text || !/\d{4}/.test(text)) return text;

    const withoutYear = text
      .replace(new RegExp(`(^|[\\s,/-])${year}(?=$|[\\s,/-])`, "i"), "$1")
      .replace(/^[\s,/-]+|[\s,/-]+$/g, "")
      .trim();

    if (!withoutYear) return "";

    if (formatName === "yyyy-MM-dd") {
      return withoutYear.replace(/^[-/]+|[-/]+$/g, "").trim();
    }

    return withoutYear;
  }

  private formatDateTimeUniversal(value: string): { date: string; time: string; full: string } {
    if (!value) return { date: "", time: "", full: "" };

    const dtRaw = new Date(value);
    if (isNaN(dtRaw.getTime())) return { date: "", time: "", full: "" };

    // --- Convert to Dubai timezone ---
    const dt = new Date(dtRaw.toLocaleString("en-US", { timeZone: "Asia/Dubai" }));

    const isArabic = this.state.isArabic;
    const shouldHideYear = this.shouldHideYearForUpcomingEvents();

    // --- General Utils ---
    const two = (n: number) => n.toString().padStart(2, "0");

    const monthsShortEN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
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
    // Arabic override: always render dates as "day monthName year" with English digits
    // and Arabic month name in the middle, regardless of the configured format.
    if (isArabic) {
      const monthName = monthsAR[month];
      outDate = `${day} ${monthName} ${year}`;
      outTime = `${hour12_2}:${minutes} ${ampmAr}`;

      if (shouldHideYear) {
        outDate = `${day} ${monthName}`;
      }

      if (f === "dd-MMM-yyyy hh:mm a (single)") {
        outFull = `${day} ${monthName}${shouldHideYear ? "" : ` ${year}`} ${hour12}:${minutes} ${ampmAr}`;
        return { date: outFull, time: "", full: outFull };
      }
    } else {
      switch (f) {

        case "dd-MM-yyyy": {
          outDate = `${day2}-${month2}-${year}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }

        case "MM/dd/yyyy": {
          outDate = `${month2}/${day2}/${year}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }

        case "yyyy-MM-dd": {
          outDate = `${year}-${month2}-${day2}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }

        case "dd-MON-YYYY":
        case "dd-MONTH-YYYY": {
          const monthName = monthsShortEN[month];
          outDate = `${day} ${monthName} ${year}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }

        case "MMM d, yyyy": {
          const monthName = monthsShortEN[month];
          outDate = `${monthName} ${day}, ${year}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }

        case "dd-MMM-yyyy hh:mm a":
        case "dd-MMM-yyyy hh:mm a (single)": {
          const monthName = monthsShortEN[month];
          outFull = `${day} ${monthName} ${year} ${hour12}:${minutes} ${ampm}`;

          if (f.includes("(single)")) {
            return { date: outFull, time: "", full: outFull };
          }

          outDate = `${day} ${monthName} ${year}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }

        default: {
          outDate = `${day2}-${month2}-${year}`;
          outTime = `${hour12_2}:${minutes} ${ampm}`;
          break;
        }
      }
    }

    if (shouldHideYear) {
      outDate = this.stripYearFromFormattedDate(outDate, f, year);
      if (!outDate) {
        outDate = "";
      }
      if (outFull) {
        outFull = this.stripYearFromFormattedDate(outFull, f, year);
      }
    }

    // ----------- FULL FORMAT (date + time) -----------
    if (!outFull) {
      outFull = `${outDate} ${outTime}`.trim();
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


  /**
   * The empty-field tagging feature is scoped to specific section URLs only.
   * It activates when the current page lives under ".../English/it/..." or
   * ".../Arabic/it/..." (case-insensitive).
   */
  private isEmptyFieldStatusEnabledForUrl(): boolean {
    try {
      const href = String(window.location.href || '').toLowerCase();
      return /\/(english|arabic)\/it\//.test(href);
    } catch {
      return false;
    }
  }

  /**
   * Finds every empty-field sentinel in the rendered HTML, tags the element that
   * directly wraps it with data-status="Empty", then removes the sentinel.
   * This lets templates style/hide containers (span, div, etc.) of empty fields
   * via CSS like [data-status="Empty"] { display:none; }.
   */
  private applyEmptyFieldStatus(html: string): string {
    const hasEmptyFieldMarker = html && html.indexOf('data-dl-empty-field') !== -1;
    const hasEmptyLocationMarker = html && html.indexOf('data-dl-empty-location') !== -1;
    if (!hasEmptyFieldMarker && !hasEmptyLocationMarker) return html;

    const emptyFieldStatusEnabled = this.isEmptyFieldStatusEnabledForUrl();

    // Fast path when there is nothing to hide/tag via the DOM. The generic
    // data-status tagging is URL-scoped, but empty-location hiding always applies.
    if (!emptyFieldStatusEnabled && !hasEmptyLocationMarker) {
      return html.replace(/<span data-dl-empty-field="1"[^>]*><\/span>/g, '');
    }

    try {
      const root = document.createElement('div');
      root.innerHTML = html;

      // Empty Location / ArabicLocation: hide the nearest containing block element
      // (the "first containing tag") so no empty location row is shown. Falls back to
      // the immediate parent when no block-level ancestor exists inside the card.
      const locationMarkers = Array.from(root.querySelectorAll('[data-dl-empty-location]'));
      locationMarkers.forEach((marker) => {
        const containerToHide = this.resolveEmptyLocationContainer(marker as HTMLElement, root);
        if (containerToHide && containerToHide !== root) {
          containerToHide.setAttribute('data-status', 'Empty');
          (containerToHide as HTMLElement).style.setProperty('display', 'none', 'important');
        }
        marker.parentNode?.removeChild(marker);
      });

      // Generic empty-field markers only tag their immediate wrapper, and only when
      // the feature is enabled for the current URL. Otherwise strip them silently.
      const genericMarkers = Array.from(root.querySelectorAll('[data-dl-empty-field]'));
      genericMarkers.forEach((marker) => {
        if (emptyFieldStatusEnabled) {
          const parent = marker.parentElement;
          if (parent && parent !== root) {
            parent.setAttribute('data-status', 'Empty');
          }
        }
        marker.parentNode?.removeChild(marker);
      });

      return root.innerHTML;
    } catch {
      // On any failure, strip the markers so they never reach the DOM.
      return html
        .replace(/<span data-dl-empty-field="1"[^>]*><\/span>/g, '')
        .replace(/<span data-dl-empty-location="1"[^>]*><\/span>/g, '');
    }
  }

  /**
   * Given an empty-location marker, walk up to the element that should be hidden.
   * Preference order:
   *  1. The nearest ancestor <div> (the block that visually groups the location,
   *     e.g. div.events-location or the specific div.announce-datelocation).
   *  2. The immediate parent element (e.g. the span holding the token) if no
   *     block-level ancestor is found before reaching the card root.
   * The walk stops at the DOM fragment root so we never hide the entire card.
   */
  private resolveEmptyLocationContainer(marker: HTMLElement, root: HTMLElement): HTMLElement | null {
    const immediateParent = marker.parentElement;
    if (!immediateParent || immediateParent === root) return null;

    let current: HTMLElement | null = immediateParent;
    while (current && current !== root) {
      if (current.tagName && current.tagName.toLowerCase() === 'div') {
        return current;
      }
      const next: HTMLElement | null = current.parentElement;
      if (!next || next === root) break;
      current = next;
    }

    // No wrapping <div> found before the card root: hide the immediate parent.
    return immediateParent;
  }

  private renderTemplate(template: string, item: any): string {
    const excludedFields = ["Thumbnail", "Photos", "Image", "CoverImage", "ImageUrl", "thumbnail", "photo", "image", "coverimage"];
    // console.log('Item To be renderred in template', item)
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
      //console.log("normalize Image To Url");
      //console.log(imgValue);
      if (!imgValue) return "";

      if (typeof imgValue === "object" && imgValue.Url) {
        return imgValue.Url;
      }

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

    const normalizedPhotosUrl = (() => {
      //console.log("Image normalizing fetched ------");
      // Strict priority for {{Photos}} rendering: Thumbnail -> Photos -> ImageUrl
      const imgValue = item?.Thumbnail || item?.Photos || item?.ImageUrl;
      const url = normalizeImageValueToUrl(imgValue) !== "null" ? normalizeImageValueToUrl(imgValue) : `${assetsUrl}/Assets/DubaiHealth/images/default-thumb.png`;
      if (url) return url;

      // Handle flattened keys from renderListDataAsStream if base property is empty
      const serverUrl = item["Thumbnail.serverUrl"] || item["Photos.serverUrl"] || item["Customize.serverUrl"] || item["ImageUrl.serverUrl"];
      const serverRelativeUrl = item["Thumbnail.serverRelativeUrl"] || item["Photos.serverRelativeUrl"] || item["Customize.serverRelativeUrl"] || item["ImageUrl.serverRelativeUrl"];
      if (serverUrl && serverRelativeUrl) return String(serverUrl) + String(serverRelativeUrl);
      if (serverRelativeUrl) return `${window.location.origin}${serverRelativeUrl}`;

      const fileName = item["Thumbnail.fileName"] || item["Photos.fileName"] || item["Customize.fileName"] || item["ImageUrl.fileName"];
      if (fileName) {
        const id = item.ID || item.Id;
        const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;
        const listPath = String(listName || '').replace(/\s+/g, '');
        return `${assetsUrl}${this.props.siteRoot}/Lists/${listPath}/Attachments/${id}/${fileName}`;
      }

      return "";
    })();

    // Description renders its own field normally. Summary tokens fall back to the
    // matching Description field as plain text when no summary value is available.
    const isArabicMode = !!this.state.isArabic;
    const escapeHtml = (input: string): string => String(input || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

    // Replace a template token ONLY where it appears inside a quoted HTML
    // attribute value (e.g. title="{{Location}}", aria-label='{{Location}}').
    // Location-like tokens normally resolve to HTML markup (a link <span>), which
    // corrupts an attribute if injected raw. Here we swap those in-attribute
    // occurrences for attribute-safe plain text and leave content-context tokens
    // (between tags) untouched so they can still receive the rich markup.
    const replaceTokenInsideAttributes = (html: string, token: string, attrSafeValue: string): string => {
      if (html.indexOf(token) === -1) return html;
      const tokenRe = new RegExp(token.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g');
      return html
        .replace(/="([^"]*)"/g, (full, inner) =>
          inner.indexOf(token) === -1 ? full : `="${inner.replace(tokenRe, attrSafeValue)}"`)
        .replace(/='([^']*)'/g, (full, inner) =>
          inner.indexOf(token) === -1 ? full : `='${inner.replace(tokenRe, attrSafeValue)}'`);
    };

    const locationMapPinResolved = String(
      item.LocationMapPin ||
      item['LocationMapPin.'] ||
      item.LocationMapPin0 ||
      item.Location_x0020_Map_x0020_Pin ||
      item['Location_x0020_Map_x0020_Pin.'] ||
      item.LocationMap ||
      ''
    ).trim();
    const toLocationLinkMarkup = (displayText: string): string => {
      const wasEmpty = String(displayText || '').trim() === '';
      // When Location / ArabicLocation is missing, do NOT render "Not Listed".
      // Emit only the location sentinel so the post-render pass hides the whole
      // containing block (e.g. div.events-location / div.announce-datelocation).
      if (wasEmpty) {
        return EMPTY_LOCATION_FIELD_SENTINEL;
      }
      const visibleText = String(displayText).trim();
      const safe = escapeHtml(visibleText);
      // Plain text (no map pin): still wrap so the location carries a title
      // tooltip automatically, without the template author adding title="...".
      if (!locationMapPinResolved) {
        return `<span class="dl-location-text" title="${safe}">${safe}</span>`;
      }
      return `<span class="dynamic-location-link" title="${safe}" data-location-map-pin="${escapeHtml(locationMapPinResolved)}" role="link" tabindex="0" style="color:inherit;cursor:pointer;" onclick="event.preventDefault();event.stopPropagation();">${safe}</span>`;
    };
    const resolveSummaryOrDescription = (arabicToken: boolean = false): { value: string; fieldName: string; isDescriptionFallback: boolean } => {
      const summaryFields = arabicToken || isArabicMode
        ? ['ArabicSummary', 'Arabic_Summary', 'Summary']
        : ['Summary'];
      for (const f of summaryFields) {
        if (item[f] !== null && item[f] !== undefined && String(item[f]).trim() !== '') {
          return { value: String(item[f]), fieldName: f, isDescriptionFallback: false };
        }
      }

      const descriptionFields = arabicToken || isArabicMode
        ? ['Arabic_Description', 'ArabicDescription', 'Description']
        : ['Description'];
      for (const f of descriptionFields) {
        if (item[f] !== null && item[f] !== undefined && String(item[f]).trim() !== '') {
          return { value: String(item[f]), fieldName: f, isDescriptionFallback: true };
        }
      }
      return { value: '', fieldName: '', isDescriptionFallback: false };
    };

    // A Description selected as a Summary fallback is plain text, including
    // values produced by SharePoint's HTML editor. Summary fields otherwise
    // continue to respect their normal rich-text behavior.
    const renderTextOrRichValue = (rawValue: string, fieldName: string, forcePlainText: boolean = false): string => {
      if (forcePlainText) {
        return escapeHtml(this.htmlToPlainTruncated(rawValue));
      }

      if (this.isHtmlContent(rawValue)) return rawValue;
      const isRtEnabled = this.props.enableRichText === "true";
      const rtFields: string[] = this.props.richTextFields || [];
      if (isRtEnabled && fieldName && rtFields.includes(fieldName)) return rawValue;
      return this.htmlToPlainTruncated(rawValue);
    };

    // Wrap a Summary/Description replacement: when the resolved value is empty, render the
    // default text plus the invisible sentinel so the parent gets data-status="Empty".
    const buildTextTokenReplacement = (rawVal: string, fieldName: string, forcePlainText: boolean = false): string => {
      if (String(rawVal || '').trim() === '') {
        const notListedText = this.props.defaultFieldText || (isArabicMode ? 'غير مذكور' : 'Not Listed');
        // return `${notListedText}${EMPTY_FIELD_SENTINEL}`;
        return `${notListedText}`;

      }
      return renderTextOrRichValue(rawVal, fieldName, forcePlainText);
    };

    // Attribute-safe plain text for a Summary/Description-style token: strip any
    // HTML/markup to plain text and HTML-escape it so it can safely live inside a
    // quoted attribute (e.g. title="{{Summary}}") without breaking out of the tag.
    const buildAttrSafeTextToken = (rawVal: string): string => {
      if (String(rawVal || '').trim() === '') {
        const notListedText = this.props.defaultFieldText || (isArabicMode ? 'غير مذكور' : 'Not Listed');
        return escapeHtml(notListedText);
      }
      return escapeHtml(this.htmlToPlainTruncated(rawVal));
    };

    if (output.includes('{{Description}}')) {
      const rawVal = item.Description == null ? '' : String(item.Description);
      // 1) In-attribute usages (e.g. title="{{Description}}") -> escaped plain text.
      output = replaceTokenInsideAttributes(output, '{{Description}}', buildAttrSafeTextToken(rawVal));
      // 2) Remaining content-context usages -> normal field rendering.
      output = output.replace(/{{Description}}/g, buildTextTokenReplacement(rawVal, 'Description'));
    }
    if (output.includes('{{Summary}}')) {
      const { value: rawVal, fieldName, isDescriptionFallback } = resolveSummaryOrDescription();
      output = replaceTokenInsideAttributes(output, '{{Summary}}', buildAttrSafeTextToken(rawVal));
      output = output.replace(/{{Summary}}/g, buildTextTokenReplacement(rawVal, fieldName, isDescriptionFallback));
    }
    if (output.includes('{{ArabicSummary}}')) {
      const { value: rawVal, fieldName, isDescriptionFallback } = resolveSummaryOrDescription(true);
      output = replaceTokenInsideAttributes(output, '{{ArabicSummary}}', buildAttrSafeTextToken(rawVal));
      output = output.replace(/{{ArabicSummary}}/g, buildTextTokenReplacement(rawVal, fieldName, isDescriptionFallback));
    }

    // ✅ Special handling for {{Location}} token with LocationMapPin support
    if (output.includes('{{Location}}')) {
      const locationText = isArabicMode
        ? (item.ArabicLocation || item.Arabic_Location || item.Location || '')
        : (item.Location || '');
      // 1) In-attribute usages (e.g. title="{{Location}}") -> plain, attribute-safe text.
      const attrSafe = escapeHtml(String(locationText || '').trim());
      output = replaceTokenInsideAttributes(output, '{{Location}}', attrSafe);
      // 2) Remaining content-context usages -> rich location markup (link/plain + title).
      const locationReplacement = toLocationLinkMarkup(String(locationText || ''));
      output = output.replace(/{{Location}}/g, locationReplacement);
    }

    // ✅ Support {{Arabiclocation}} token with the same LocationMapPin behavior
    if (output.includes('{{Arabiclocation}}') || output.includes('{{ArabicLocation}}')) {
      const locationText = item.ArabicLocation || item.Arabic_Location || item.Location || '';
      // 1) In-attribute usages -> plain, attribute-safe text.
      const attrSafe = escapeHtml(String(locationText || '').trim());
      output = replaceTokenInsideAttributes(output, '{{Arabiclocation}}', attrSafe);
      output = replaceTokenInsideAttributes(output, '{{ArabicLocation}}', attrSafe);
      // 2) Remaining content-context usages -> rich location markup (link/plain + title).
      const locationReplacement = toLocationLinkMarkup(String(locationText || ''));
      output = output.replace(/{{Arabiclocation}}/g, locationReplacement);
      output = output.replace(/{{ArabicLocation}}/g, locationReplacement);
    }

    const parseTemplateDateValue = (rawValue: any): { date: string; time: string; full: string } => {
      if (rawValue === null || rawValue === undefined) {
        return { date: "", time: "", full: "" };
      }

      if (rawValue instanceof Date) {
        const iso = isNaN(rawValue.getTime()) ? "" : rawValue.toISOString();
        return iso ? this.formatDateTimeUniversal(iso) : { date: "", time: "", full: "" };
      }

      // If the value is a pure number (e.g. an ID like 144), it is NOT a date.
      // Skip date parsing entirely to avoid browsers interpreting small numbers as years.
      if (typeof rawValue === "number") {
        return { date: "", time: "", full: "" };
      }

      const rawString = String(rawValue).trim();
      if (!rawString) {
        return { date: "", time: "", full: "" };
      }

      // If the string is purely numeric (e.g. "144", "12345"), treat it as a number/ID, not a date.
      if (/^\d+$/.test(rawString)) {
        return { date: "", time: "", full: "" };
      }

      const isoLike = /\d{4}-\d{2}-\d{2}T/.test(rawString) ||
        /^\d{4}-\d{2}-\d{2}(?:\s+\d{2}:\d{2}(?::\d{2})?(?:\.\d{1,7})?(?:Z|[+-]\d{2}:\d{2})?)?$/.test(rawString);

      if (isoLike) {
        const normalized = rawString.includes("T") ? rawString : `${rawString}T00:00:00Z`;
        return this.formatDateTimeUniversal(normalized);
      }

      // Guard: the permissive `new Date(rawString)` fallback below happily parses
      // URLs / server-relative paths (e.g. "/english/Lists/Facility/Doc.docx?download=1")
      // into bogus dates (Jan 01 2001), which corrupts non-date tokens like {{ItemLink}}.
      // Skip date parsing for anything that looks like a URL, path or file reference.
      const looksLikeUrlOrPath = /^(https?:)?\/\//i.test(rawString) ||
        rawString.startsWith('/') ||
        rawString.indexOf('\\') >= 0 ||
        rawString.indexOf('?') >= 0 ||
        rawString.indexOf('#') >= 0 ||
        /\.[a-z0-9]{2,5}(\?|$)/i.test(rawString);
      if (looksLikeUrlOrPath) {
        return { date: "", time: "", full: "" };
      }

      const parsed = new Date(rawString);
      if (!isNaN(parsed.getTime())) {
        return this.formatDateTimeUniversal(parsed.toISOString());
      }

      return { date: "", time: "", full: "" };
    };

    // Deterministic pre-pass for date-suffix tokens ({{X_date}}, {{X_time}}, {{X_full}}).
    // Runs before the general per-key loop so it doesn't depend on iteration order or
    // on the base field being non-empty as a string. Handles Created/Modified aliases
    // (TimeCreated/TimeLastModified) used by picture library folder items.
    try {
      const resolveBaseForDateToken = (baseField: string): any => {
        const direct = item?.[baseField];
        if (direct !== undefined && direct !== null && String(direct).trim() !== "") return direct;

        const lower = String(baseField || "").toLowerCase();
        const aliasMap: Record<string, string[]> = {
          created: [
            "TimeCreated",
            "Time_Created",
            "vti_timecreated",
            "vti_x005f_timecreated",
            "TimeCreated0",
            "Created0"
          ],
          modified: [
            "TimeLastModified",
            "Time_Last_Modified",
            "vti_timelastmodified",
            "vti_x005f_timelastmodified",
            "TimeLastModified0",
            "Modified0"
          ]
        };

        const aliases = aliasMap[lower];
        if (aliases) {
          for (const a of aliases) {
            const v = item?.[a];
            if (v !== undefined && v !== null && String(v).trim() !== "") return v;
          }
        }
        return undefined;
      };

      output = output.replace(
        /\{\{\s*([A-Za-z0-9_.\- ]+?)_(date|time|full)\s*\}\}/g,
        (fullMatch: string, baseField: string, suffix: "date" | "time" | "full"): string => {
          const raw = resolveBaseForDateToken(baseField);
          if (raw === undefined || raw === null) return "";
          const parts = parseTemplateDateValue(raw);
          const resolved = parts[suffix] || "";
          // If we couldn't parse it as a date at all, leave the token as-is so
          // downstream logic (unresolved-token cleanup) can handle it. If we
          // parsed but the requested slice is empty, drop it silently.
          if (!parts.date && !parts.time && !parts.full) return fullMatch;
          return resolved;
        }
      );
    } catch {
      // ignore
    }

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

      const normalizedKey = key.replace(/_x0020_/gi, '').replace(/[\s_.-]/g, '').toLowerCase();
      const changedField = String(item?.ChangedField || item?.['Changed Field'] || '')
        .replace(/\s+(changed|added|made)\s*$/i, '')
        .replace(/_x0020_/gi, ' ')
        .replace(/[\s_-]+/g, '')
        .toLowerCase();
      const isHistoryDateValue = normalizedKey === 'changedvalue' &&
        /(date|on|by|until|deadline)$/.test(changedField);
      if (isHistoryDateValue && typeof value === 'string') {
        const dateText = this.stripHtmlTags(value).trim();
        const dateMatch = dateText.match(/^(\d{4})-(\d{2})-(\d{2})(?:T.*)?$/);
        if (dateMatch) {
          const year = Number(dateMatch[1]);
          const month = Number(dateMatch[2]);
          const day = Number(dateMatch[3]);
          const date = new Date(year, month - 1, day);
          if (
            Number.isFinite(date.getTime()) &&
            date.getFullYear() === year &&
            date.getMonth() === month - 1 &&
            date.getDate() === day
          ) {
            value = new Intl.DateTimeFormat('en-GB', {
              day: '2-digit',
              month: 'short',
              year: 'numeric'
            }).format(date);
          }
        }
      }

      // Default text if empty
      const wasEmptyValue = (value === null || value === undefined || value === "");
      if (wasEmptyValue) {
        value = this.props.defaultFieldText || (this.state.isArabic ? "غير مذكور" : "Not Listed");
      }

      // Support template tokens with simple filters: {{Field|raw}} and {{Field|text}}
      // - raw: keep html as-is
      // - text: strip html
      const replaceWithFilters = (v: any): void => {
        //console.log("in replacing const", output);
        const rawString = v == null ? '' : String(v);
        const asRaw = rawString;
        const asText = this.stripHtmlTags(rawString);
        const asPlain = escapeHtml(this.htmlToPlainTruncated(rawString));

        keyVariations.forEach(kv => {
          const esc = kv.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          output = output.replace(new RegExp(`{{${esc}\\|raw}}`, 'g'), asRaw);
          output = output.replace(new RegExp(`{{${esc}\\|text}}`, 'g'), asText);
          output = output.replace(new RegExp(`{{\\s*${esc}\\s*\\|\\s*plain\\s*}}`, 'gi'), asPlain);
        });
      };
      if ((value && typeof value === "string") || value instanceof Date) {
        //console.log("in image handler4", output)
        // DATE + TIME HANDLING
        const trimmedValue = typeof value === "string" ? value.trim() : "";
        const dateTokens = parseTemplateDateValue(value);
        const hasDateTokens = Boolean(dateTokens.full || dateTokens.date || dateTokens.time);
        const isDateLikeField = /(^|[_.\-\s])(date|time|created|modified|published|start|end|expiry|expiration)([_.\-\s]|$)/i.test(key) ||
          /^(date|time|created|modified|published|start|end|expiry|expiration)/i.test(key);

        if (!this.isHtmlContent(trimmedValue) && hasDateTokens && isDateLikeField) {
          keyVariations.forEach(v => {
            const esc = v.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

            output = output.replace(new RegExp(`{{${esc}_date}}`, "g"), dateTokens.date);
            const timeTokenValue = this.isPhotoLibraryDateOnlyMode()
              ? dateTokens.date
              : dateTokens.time;
            output = output.replace(new RegExp(`{{${esc}_time}}`, "g"), timeTokenValue);
            output = output.replace(new RegExp(`{{${esc}_full}}`, "g"), dateTokens.full);
            // Also replace the base token (e.g. {{CommentTime}}) so templates don't show the raw placeholder.
            const baseTokenValue = this.props.dateFormat?.includes("hh:mm")
              ? dateTokens.full
              : dateTokens.date;
            output = output.replace(new RegExp(`{{${esc}}}`, "g"), baseTokenValue || trimmedValue);
          });

          return;
        }

        // Short format like 08-10-2025 or 8/10/2025
        if (typeof value === "string" && /^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$/.test(value)) {
          if (this.state.isArabic && !this.shouldExcludeFromArabicTranslation(key, value) && !this.isHtmlContent(value) && !excludedFields.includes(key)) {

            value = this.toArabicNumerals(value);
          }
        }
      }

      // Handle Image fields
      if (value && typeof value === "object" && value.Url) {
        // Use the actual URL
        //console.log("in image handler", output)
        const imgUrl = value.Url !== "null" ?  value.Url || assetsUrl + "/Assets/DubaiHealth/images/default-thumb.png" : assetsUrl + "/Assets/DubaiHealth/images/default-thumb.png";
        output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), imgUrl);
        return;
      }


      if (typeof value === "object" && value !== null) {
        //console.log("in image handler2", output)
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
//console.log("in image handler3", output)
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


      if (/^(thumbnail|image|photo|customized|cover|photos)/i.test(key)) {
        //console.log("replacing Images ---");
        // Use pre-normalized photo/customize value without mutating the item.
        if ((key === "Thumbnail" || key === "Photos" || key === "Customize") && normalizedPhotosUrl && normalizedPhotosUrl !== "null") {
          //console.log("checking for images");
          //console.log(normalizedPhotosUrl);
          output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), normalizedPhotosUrl);
          return;
        }

        const imgUrl = this.resolveImageUrl(item, key) || `${assetsUrl}/Assets/DubaiHealth/images/default-thumb.png`;
        //console.log("out put before the Image replacing: ", output);
        //console.log("Image after resolving: ",escapedKey, key ,imgUrl);
        output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), imgUrl);
        //console.log("out put after replacing Image: ", output);
        return;
      }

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

      if (locationMapPinResolved && typeof value === 'string') {
        const normalizedKey = String(key || '')
          .toLowerCase()
          .replace(/_x0020_/g, '')
          .replace(/[\s._-]/g, '');
        const isLocationLike = normalizedKey.includes('location') && !normalizedKey.includes('map') && !normalizedKey.includes('pin');
        if (isLocationLike) {
          // In-attribute usages of this field token -> plain, attribute-safe text.
          output = replaceTokenInsideAttributes(output, `{{${key}}}`, escapeHtml(String(value).trim()));
          value = toLocationLinkMarkup(value);
        }
      }

      // Default replacement. When the source field was empty, append an invisible
      // sentinel right after the value so a post-render pass can tag the wrapping
      // element with data-status="Empty".
      const finalValue = value ?? "";
      // const replacement = wasEmptyValue ? `${finalValue}${EMPTY_FIELD_SENTINEL}` : finalValue;
      const replacement = wasEmptyValue ? `${finalValue}` : finalValue;
      output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), replacement);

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
          // Ensure external anchors open in a new tab and are not intercepted by SharePoint.
          output = output.replace(/<a\s+[^>]*>/gi, (match) => {
            let updated = match;

            if (!/\btarget\s*=\s*/i.test(updated)) {
              updated = updated.replace(/>$/, ' target="_blank">');
            } else {
              updated = updated.replace(/\btarget\s*=\s*(['"]?)([^'">]*)(['"]?)/i, 'target="_blank"');
            }

            if (!/\brel\s*=\s*/i.test(updated)) {
              updated = updated.replace(/>$/, ' rel="noopener noreferrer">');
            } else {
              updated = updated.replace(/\brel\s*=\s*(['"]?)([^'">]*)(['"]?)/i, 'rel="noopener noreferrer"');
            }

            if (!/\bdata-interception\s*=\s*/i.test(updated)) {
              updated = updated.replace(/>$/, ' data-interception="off">');
            } else {
              updated = updated.replace(/\bdata-interception\s*=\s*(['"]?)([^'">]*)(['"]?)/i, 'data-interception="off"');
            }

            return updated;
          });
        }
      } catch (err) {
        console.warn(`Error handling blankTarget for field '${fieldName}':`, err);
      }
    }

    // Universal safeguard: any anchor that already asks for target="_blank" (from
    // authored template markup or the enableBlankTarget block above) must also
    // opt out of SharePoint's SPA router via data-interception="off", otherwise
    // same-hostname links open in the current tab. Also ensure rel is set.
    try {
      output = output.replace(/<a\b[^>]*>/gi, (match) => {
        const hasTargetBlank = /\btarget\s*=\s*(['"]?)_blank\1/i.test(match);
        if (!hasTargetBlank) return match;

        let updated = match;

        if (!/\bdata-interception\s*=\s*/i.test(updated)) {
          updated = updated.replace(/\s*>$/, ' data-interception="off">');
        } else {
          updated = updated.replace(
            /\bdata-interception\s*=\s*(['"])([^'"]*)\1/i,
            'data-interception="off"'
          );
        }

        if (!/\brel\s*=\s*/i.test(updated)) {
          updated = updated.replace(/\s*>$/, ' rel="noopener noreferrer">');
        } else if (!/\brel\s*=\s*(['"])([^'"]*)noopener([^'"]*)\1/i.test(updated)) {
          updated = updated.replace(
            /\brel\s*=\s*(['"])([^'"]*)\1/i,
            (_all, quote: string, existing: string) => {
              const merged = `${existing} noopener noreferrer`.replace(/\s+/g, ' ').trim();
              return `rel=${quote}${merged}${quote}`;
            }
          );
        }

        return updated;
      });
    } catch (err) {
      console.warn('Failed to normalize target="_blank" anchors', err);
    }

    const replaceLooseToken = (token: string, v: any): void => {
      const value = (v === null || v === undefined) ? "" : String(v);
      const escaped = token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      output = output.replace(new RegExp(`\\{\\{\\s*${escaped}\\s*\\}\\}`, "g"), value);
    };

    const getHistoryChangedValueFallback = (): string => {
      const rawStatus = String(item?.Status || '').trim().toLowerCase();
      const rawChangedField = String(item?.ChangedField || '').trim();
      const rawChangedValue = String(item?.ChangedValue || '').trim();

      const formatHistoryDateOnly = (dateObj: Date): string => {
        if (!(dateObj instanceof Date) || isNaN(dateObj.getTime())) return '';
        const monthsShortEN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const dd = String(dateObj.getDate()).padStart(2, '0');
        const mmm = monthsShortEN[dateObj.getMonth()] || '';
        if (!mmm) return '';
        return `${dd} ${mmm}`;
      };

      const normalizeDateLikeChangedValue = (value: string): string => {
        const s = String(value || '').trim();
        if (!s) return '';
        if (this.isHtmlContent(s)) return s;

        // yyyy-mm-dd / yyyy/mm/dd
        let m = s.match(/^(\d{4})[-\/](\d{2})[-\/](\d{2})$/);
        if (m) {
          const y = Number(m[1]);
          const mo = Number(m[2]);
          const d = Number(m[3]);
          const dt = new Date(y, mo - 1, d);
          if (!isNaN(dt.getTime()) && dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
            return formatHistoryDateOnly(dt);
          }
        }

        // dd-mm-yyyy / dd/mm/yyyy
        m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
        if (m) {
          const d = Number(m[1]);
          const mo = Number(m[2]);
          const y = Number(m[3]);
          const dt = new Date(y, mo - 1, d);
          if (!isNaN(dt.getTime()) && dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
            return formatHistoryDateOnly(dt);
          }
        }

        return s;
      };

      if (rawChangedValue) {
        return normalizeDateLikeChangedValue(rawChangedValue);
      }

      const isHistoryCreated = rawStatus === 'created' || /^(job|case) created$/i.test(rawChangedField);
      if (!isHistoryCreated) {
        return rawChangedValue;
      }

      const idValue = String(item?.JobID || item?.JobId || item?.CaseID || item?.CaseId || item?.Id || '').trim();
      const entityLabel = /job/i.test(rawChangedField) || item?.JobID || item?.JobId
        ? (this.state.isArabic ? 'الوظيفة' : 'Job')
        : (this.state.isArabic ? 'الحالة' : 'Case');

      return this.state.isArabic
        ? `${entityLabel}${idValue ? ` #${idValue}` : ''} تم إنشاؤها`
        : `${entityLabel}${idValue ? ` #${idValue}` : ''} was created`;
    };

    const resolvedChangedValueForTemplate = getHistoryChangedValueFallback();

    try {
      // if (looksLikeHistory) {
      //   //console.log('[DL][HistoryTemplate]', {
      //     itemId: item?.Id,
      //     status: item?.Status,
      //     changedField: item?.ChangedField,
      //     rawChangedValue: item?.ChangedValue,
      //     resolvedChangedValueForTemplate,
      //     templateContainsChangedValue: template.includes('{{ChangedValue}}'),
      //     outputContainsChangedValueTokenBeforeReplace: /\{\{\s*ChangedValue\s*\}\}/.test(output)
      //   });
      // }
    } catch {
      // ignore debug logging failures
    }

    replaceLooseToken("ChangedValue", resolvedChangedValueForTemplate);
    replaceLooseToken("ChangedField", item?.ChangedField);
    replaceLooseToken("UpdatedBy", item?.UpdatedBy);
    replaceLooseToken("HistoryDate", item?.HistoryDate_full || item?.Created_full || item?.HistoryDate);
    replaceLooseToken("Created_full", item?.Created_full);
    replaceLooseToken("HistoryDate_full", item?.HistoryDate_full);

    const historyStatusValue = this.resolveHistoryStatusValue(item);
    const historyStatusClass = this.normalizeStatusClassValue(historyStatusValue);
    replaceLooseToken("HistoryStatusValue", historyStatusValue);
    replaceLooseToken("HistoryStatusClass", historyStatusClass);
    if (historyStatusClass) {
      output = this.injectCaseHistoryStatusClass(output, historyStatusClass);
    }

    output = this.renderVideoTagsForVideoImages(output);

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

    // Avoid rendering unresolved {{...}} tokens literally, but keep social placeholder
    // for post-template injection via injectSocialComponentPlaceholder().
    // Resolve current user tokens in template before cleaning unresolved tokens
    const currentUserIdForTpl = this.getCurrentUserId();
    const currentUserNameIdForTpl = this.getCurrentUserNameId();
    const userNameTokenForTpl = currentUserNameIdForTpl || (currentUserIdForTpl != null ? String(currentUserIdForTpl) : "");
    output = output.replace(/\{\{\s*CurrentUser(?:Id)?\.(?:userName|nameId|userNameId)\s*\}\}/gi, userNameTokenForTpl);
    output = output.replace(/\{\{\s*CurrentUserName(?:Id)?\s*\}\}/gi, userNameTokenForTpl);
    output = output.replace(/\{\{\s*CurrentUser\.LoginName\s*\}\}/gi, this.currentUserLoginName || userNameTokenForTpl);
    output = output.replace(/\{\{\s*CurrentUser\.Email\s*\}\}/gi, this.currentUserEmail || "");
    output = output.replace(/\{\{\s*CurrentUser\.Title\s*\}\}/gi, this.currentUserTitle || "");
    if (currentUserIdForTpl != null) {
      output = output.replace(/\{\{\s*CurrentUserId\s*\}\}/gi, String(currentUserIdForTpl));
    }

    output = output.replace(/\{\{\s*(?!socialComponent\b)[^}]+\}\}/g, "");

    // Tag wrapping elements of empty fields with data-status="Empty" and remove markers.
    output = this.applyEmptyFieldStatus(output);

    return output;
  }

  // private renderTemplate(template: string, item: any): string {
  //   const excludedFields = ["Thumbnail", "Photos", "Image", "CoverImage", "ImageUrl", "thumbnail", "photo", "image", "coverimage"];
  //   //console.log('Item To be renderred in template', item)
  //   if (!template) return "";
  //   let output = template;

  //   // ✅ Handle {{#each FieldName}} loops for array fields (e.g., {{#each Attachments}})
  //   // This must run before field replacement so that nested {{field}} placeholders work correctly
  //   output = output.replace(
  //     /\{\{#each\s+(\w+)\}\}([\s\S]*?)\{\{\/each\}\}/g,
  //     (_m, fieldName, inner) => {
  //       // Get the field value from item
  //       const fieldValue = item[fieldName];

  //       // If field is an array, loop through it
  //       if (Array.isArray(fieldValue) && fieldValue.length > 0) {
  //         const itemsHtml = fieldValue
  //           .map((arrayItem: any) => {
  //             // For each item in the array, recursively render the inner template
  //             // This allows nested {{field}} placeholders to work
  //             return this.renderTemplate(inner, arrayItem);
  //           })
  //           .join("");
  //         return itemsHtml;
  //       }

  //       // If field doesn't exist or is empty, return empty string
  //       return "";
  //     }
  //   );

  //   // ✅ Handle {{#if FieldName}} conditionals
  //   output = output.replace(
  //     /\{\{#if\s+([^}]+)\}\}([\s\S]*?)\{\{\/if\}\}/g,
  //     (_m, cond, inner) => {
  //       // Check if condition field exists and is truthy
  //       const fieldValue = item[cond.trim()];
  //       const isTruthy = fieldValue !== null &&
  //         fieldValue !== undefined &&
  //         fieldValue !== "" &&
  //         fieldValue !== false &&
  //         !(Array.isArray(fieldValue) && fieldValue.length === 0);
  //       return isTruthy ? inner : "";
  //     }
  //   );
  //   const assetsUrl = `${this.baseSiteUrl}`;

  //   const normalizeImageValueToUrl = (imgValue: any): string => {
  //     if (!imgValue) return "";

  //     if (typeof imgValue === "object" && imgValue.Url) {
  //       return imgValue.Url;
  //     }

  //     // If Modern Image JSON stored as string
  //     if (typeof imgValue === "string" && imgValue.includes("serverRelativeUrl")) {
  //       try {
  //         const img = JSON.parse(imgValue);
  //         if (img?.serverUrl && img?.serverRelativeUrl) {
  //           return img.serverUrl + img.serverRelativeUrl;
  //         }
  //       } catch (e) { }
  //     }

  //     // Absolute for server-relative URL
  //     if (typeof imgValue === "string" && imgValue.startsWith("/")) {
  //       return `${window.location.origin}${imgValue}`;
  //     }

  //     return typeof imgValue === "string" ? imgValue : "";
  //   };

  //   const normalizedPhotosUrl = (() => {
  //     // Strict priority for {{Photos}} rendering: Thumbnail -> Photos -> ImageUrl
  //     const imgValue = item?.Thumbnail || item?.Photos || item?.ImageUrl;
  //     const url = normalizeImageValueToUrl(imgValue);
  //     if (url) return url;

  //     // Handle flattened keys from renderListDataAsStream if base property is empty
  //     const serverUrl = item["Thumbnail.serverUrl"] || item["Photos.serverUrl"] || item["Customize.serverUrl"] || item["ImageUrl.serverUrl"];
  //     const serverRelativeUrl = item["Thumbnail.serverRelativeUrl"] || item["Photos.serverRelativeUrl"] || item["Customize.serverRelativeUrl"] || item["ImageUrl.serverRelativeUrl"];
  //     if (serverUrl && serverRelativeUrl) return String(serverUrl) + String(serverRelativeUrl);
  //     if (serverRelativeUrl) return `${window.location.origin}${serverRelativeUrl}`;

  //     const fileName = item["Thumbnail.fileName"] || item["Photos.fileName"] || item["Customize.fileName"] || item["ImageUrl.fileName"];
  //     if (fileName) {
  //       const id = item.ID || item.Id;
  //       const listName = this.props.enableSingleList === "true" ? this.props.lists : this.props.itemsList;
  //       const listPath = String(listName || '').replace(/\s+/g, '');
  //       return `${assetsUrl}${this.props.siteRoot}/Lists/${listPath}/Attachments/${id}/${fileName}`;
  //     }

  //     return "";
  //   })();

  //   // ✅ {{Description}} / {{Summary}} / {{ArabicSummary}} — Summary-first with Description fallback; always plain text.
  //   // Arabic mode also checks ArabicSummary / Arabic_Summary then Arabic_Description / ArabicDescription.
  //   const isArabicMode = !!this.state.isArabic;
  //   const escapeHtml = (input: string): string => String(input || '')
  //     .replace(/&/g, '&amp;')
  //     .replace(/</g, '&lt;')
  //     .replace(/>/g, '&gt;')
  //     .replace(/"/g, '&quot;')
  //     .replace(/'/g, '&#39;');
  //   const locationMapPinResolved = String(
  //     item.LocationMapPin ||
  //     item['LocationMapPin.'] ||
  //     item.LocationMapPin0 ||
  //     item.Location_x0020_Map_x0020_Pin ||
  //     item['Location_x0020_Map_x0020_Pin.'] ||
  //     item.LocationMap ||
  //     ''
  //   ).trim();
  //   const toLocationLinkMarkup = (displayText: string): string => {
  //     const notListedText = this.props.defaultFieldText || (isArabicMode ? 'غير مذكور' : 'Not Listed');
  //     const visibleText = String(displayText || '').trim() || notListedText;
  //     if (!locationMapPinResolved) return escapeHtml(visibleText);
  //     return `<span class="dynamic-location-link" data-location-map-pin="${escapeHtml(locationMapPinResolved)}" role="link" tabindex="0" style="color:inherit;cursor:pointer;" onclick="event.preventDefault();event.stopPropagation();">${escapeHtml(visibleText)}</span>`;
  //   };
  //   const resolveSummaryOrDescription = (): string => {
  //     if (isArabicMode) {
  //       return item.ArabicSummary || item.Arabic_Summary || item.Summary
  //         || item.Arabic_Description || item.ArabicDescription || item.Description || '';
  //     }
  //     return item.Summary || item.Description || '';
  //   };
  //   const resolveArabicSummary = (): string => {
  //     return item.ArabicSummary || item.Arabic_Summary
  //       || item.Arabic_Description || item.ArabicDescription || item.Description || '';
  //   };

  //   if (output.includes('{{Description}}')) {
  //     output = output.replace(/{{Description}}/g, this.htmlToPlainTruncated(String(resolveSummaryOrDescription())));
  //   }
  //   if (output.includes('{{Summary}}')) {
  //     output = output.replace(/{{Summary}}/g, this.htmlToPlainTruncated(String(resolveSummaryOrDescription())));
  //   }
  //   if (output.includes('{{ArabicSummary}}')) {
  //     output = output.replace(/{{ArabicSummary}}/g, this.htmlToPlainTruncated(String(resolveArabicSummary())));
  //   }

  //   // ✅ Special handling for {{Location}} token with LocationMapPin support
  //   if (output.includes('{{Location}}')) {
  //     const locationText = isArabicMode
  //       ? (item.ArabicLocation || item.Arabic_Location || item.Location || '')
  //       : (item.Location || '');
  //     const locationReplacement = toLocationLinkMarkup(String(locationText || ''));
  //     output = output.replace(/{{Location}}/g, locationReplacement);
  //   }

  //   // ✅ Support {{Arabiclocation}} token with the same LocationMapPin behavior
  //   if (output.includes('{{Arabiclocation}}') || output.includes('{{ArabicLocation}}')) {
  //     const locationText = item.ArabicLocation || item.Arabic_Location || item.Location || '';
  //     const locationReplacement = toLocationLinkMarkup(String(locationText || ''));
  //     output = output.replace(/{{Arabiclocation}}/g, locationReplacement);
  //     output = output.replace(/{{ArabicLocation}}/g, locationReplacement);
  //   }

  //   Object.keys(item).forEach((key) => {
  //     let value: any = item[key];

  //     const escapedKey = key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  //     const keyVariations = [
  //       key,
  //       key.replace(/ /g, "_"),
  //       key.replace(/ /g, ""),
  //       key.replace(/_x0020_/gi, "_"),
  //       key.replace(/_x0020_/gi, ""),
  //       key.replace(/\//g, "_x002f_"),
  //       key.replace(/-/g, "_x002d_"),
  //       key.replace(/\./g, "_x002e_")
  //     ];

  //     // Default text if empty
  //     if (value === null || value === undefined || value === "") {
  //       value = this.props.defaultFieldText || (this.state.isArabic ? "غير مذكور" : "Not Listed");
  //     }

  //     // Support template tokens with simple filters: {{Field|raw}} and {{Field|text}}
  //     // - raw: keep html as-is
  //     // - text: strip html
  //     const replaceWithFilters = (v: any): void => {
  //       const rawString = v == null ? '' : String(v);
  //       const asRaw = rawString;
  //       const asText = this.stripHtmlTags(rawString);

  //       keyVariations.forEach(kv => {
  //         const esc = kv.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  //         output = output.replace(new RegExp(`{{${esc}\\|raw}}`, 'g'), asRaw);
  //         output = output.replace(new RegExp(`{{${esc}\\|text}}`, 'g'), asText);
  //       });
  //     };
  //     if (value && typeof value === "string") {
  //       // ISO format (2025-10-27T...)
  //       // -------------------------
  //       // DATE + TIME HANDLING
  //       // -------------------------
  //       const trimmedValue = typeof value === "string" ? value.trim() : "";
  //       const isPlainIsoDateTime =
  //         !this.isHtmlContent(trimmedValue) &&
  //         /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?(?:Z|[+-]\d{2}:\d{2})?$/.test(trimmedValue);

  //       if (value && typeof value === "string" && isPlainIsoDateTime) {
  //         const { date, time, full } = this.formatDateTimeUniversal(trimmedValue);

  //         keyVariations.forEach(v => {
  //           const esc = v.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

  //           output = output.replace(new RegExp(`{{${esc}_date}}`, "g"), date);
  //           output = output.replace(new RegExp(`{{${esc}_time}}`, "g"), time);
  //           output = output.replace(new RegExp(`{{${esc}_full}}`, "g"), full);
  //           // Also replace the base token (e.g. {{CommentTime}}) so templates don't show the raw placeholder.
  //           output = output.replace(new RegExp(`{{${esc}}}`, "g"), full);
  //         });

  //         return;
  //       }


  //       // Short format like 08-10-2025 or 8/10/2025
  //       if (/^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$/.test(value)) {
  //         if (this.state.isArabic && !this.shouldExcludeFromArabicTranslation(key, value) && !this.isHtmlContent(value) && !excludedFields.includes(key)) {

  //           value = this.toArabicNumerals(value);
  //         }
  //       }
  //     }

  //     // Handle Image fields
  //     if (value && typeof value === "object" && value.Url) {
  //       // Use the actual URL
  //       const imgUrl = value.Url || assetsUrl + "/Assets/DubaiHealth/images/default-thumb.png";
  //       output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), imgUrl);
  //       return;
  //     }


  //     if (typeof value === "object" && value !== null) {
  //       if (Array.isArray(value)) {
  //         // Multi-lookup field
  //         value = value.map(v => v?.Title || v?.Name || v?.Label || v?.Id || "").join(", ");
  //       }
  //       // Check for hyperlink field (has Url property)
  //       else if (value.Url) {
  //         value = value.Url;
  //       }
  //       else if (value?.Title) {
  //         // Regular lookup field (Arabic or English)
  //         const arabicVal =
  //           value.ArabicTitle ||
  //           value.Arabic_Title ||
  //           value.TitleArabic ||
  //           value.ArabicName ||
  //           value.Arabic_Name;

  //         value = this.state.isArabic && arabicVal ? arabicVal : value.Title;
  //       } else if (value?.Id && item[key + "Id"]) {
  //         // Fallback: maybe only Id came through
  //         const relatedTitle = item[key + "Title"] || ""; // SharePoint sometimes gives extra property
  //         value = relatedTitle || value.Id.toString();
  //       } else {
  //         value = "";
  //       }
  //     }


  //     // -------------------------
  //     // 🔥 SMART RICH TEXT HANDLING (FIXED)
  //     // -------------------------
  //     if (typeof value === "string" && value) {

  //       const isRichTextEnabled = this.props.enableRichText === "true";
  //       const richTextFields = this.props.richTextFields || [];

  //       const isExplicitRichText =
  //         richTextFields.length > 0 && richTextFields.includes(key);

  //       const containsHtml = this.isHtmlContent(value);

  //       // ✅ KEEP HTML
  //       if ((isRichTextEnabled && isExplicitRichText) || containsHtml) {
  //         const tempDiv = document.createElement("div");
  //         tempDiv.innerHTML = value;
  //         value = tempDiv.innerHTML; // keep tags
  //       }
  //       // ❌ STRIP HTML
  //       else {
  //         value = this.stripHtmlTags(value);
  //       }
  //     }

  //     // Replace filtered tokens after we've normalized rich text handling for this key.
  //     replaceWithFilters(value);


  //     if (/^(thumbnail|image|photo|customized|cover|photos)/i.test(key)) {
  //       // Use pre-normalized photo/customize value without mutating the item.
  //       if ((key === "Thumbnail" || key === "Photos" || key === "Customize") && normalizedPhotosUrl) {
  //         output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), normalizedPhotosUrl);
  //         return;
  //       }

  //       const imgUrl = this.resolveImageUrl(item, key) || `${assetsUrl}/Assets/DubaiHealth/images/default-thumb.png`;
  //       output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), imgUrl);
  //       return;
  //     }

  //     // ✅ Convert numeric and date-like values to Arabic numerals when in Arabic mode
  //     // ✅ Skip translation for excluded fields (like IDs used in URLs)
  //     if (this.state.isArabic && !this.shouldExcludeFromArabicTranslation(key, value) && !this.isHtmlContent(value)) {
  //       if (typeof value === "number" || /^[0-9]+(\.[0-9]+)?$/.test(value)) {
  //         // Pure number
  //         value = this.toArabicNumerals(value);
  //       } else if (typeof value === "string") {
  //         // Check if it looks like a date: dd-mm-yyyy or yyyy-mm-dd
  //         if (/^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$/.test(value.trim())) {
  //           value = this.toArabicNumerals(value);
  //         } else {
  //           // Mixed string containing numbers (like "Room 12" or "Oct 08, 2025")
  //           value = value.replace(/[0-9]/g, d => this.toArabicNumerals(d));
  //         }
  //       }
  //     }

  //     if (locationMapPinResolved && typeof value === 'string') {
  //       const normalizedKey = String(key || '')
  //         .toLowerCase()
  //         .replace(/_x0020_/g, '')
  //         .replace(/[\s._-]/g, '');
  //       const isLocationLike = normalizedKey.includes('location') && !normalizedKey.includes('map') && !normalizedKey.includes('pin');
  //       if (isLocationLike) {
  //         value = toLocationLinkMarkup(value);
  //       }
  //     }

  //     // Default replacement
  //     output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), value ?? "");

  //     // Default replacement
  //     // output = output.replace(new RegExp(`{{${escapedKey}}}`, "g"), value ?? "");
  //   });
  //   // ✅ Add this before "return output;" in renderTemplate()
  //   if (this.props.enableBlankTarget === "true" && this.props.blankTargetField) {
  //     const fieldName = this.props.blankTargetField;

  //     try {
  //       // Check if field value is truthy (true, 'true', 1, etc.)
  //       const isExternal = item[fieldName] === true ||
  //         item[fieldName] === "true" ||
  //         item[fieldName] === 1 ||
  //         item[fieldName] === "Yes";

  //       if (isExternal) {
  //         // Add target="_blank" and rel="noopener noreferrer" to all <a> tags
  //         output = output.replace(
  //           /<a\s+(?![^>]*\btarget=)[^>]*>/gi,
  //           (match) => match.replace(">", ' target="_blank" rel="noopener noreferrer">')
  //         );
  //       }
  //     } catch (err) {
  //       console.warn(`Error handling blankTarget for field '${fieldName}':`, err);
  //     }
  //   }

  //   const replaceLooseToken = (token: string, v: any): void => {
  //     const value = (v === null || v === undefined) ? "" : String(v);
  //     const escaped = token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  //     output = output.replace(new RegExp(`\\{\\{\\s*${escaped}\\s*\\}\\}`, "g"), value);
  //   };

  //   const getHistoryChangedValueFallback = (): string => {
  //     const rawStatus = String(item?.Status || '').trim().toLowerCase();
  //     const rawChangedField = String(item?.ChangedField || '').trim();
  //     const rawChangedValue = String(item?.ChangedValue || '').trim();

  //     const formatHistoryDateOnly = (dateObj: Date): string => {
  //       if (!(dateObj instanceof Date) || isNaN(dateObj.getTime())) return '';
  //       const monthsShortEN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  //       const dd = String(dateObj.getDate()).padStart(2, '0');
  //       const mmm = monthsShortEN[dateObj.getMonth()] || '';
  //       const yyyy = String(dateObj.getFullYear());
  //       if (!mmm) return '';
  //       return `${dd} ${mmm} ${yyyy}`;
  //     };

  //     const normalizeDateLikeChangedValue = (value: string): string => {
  //       const s = String(value || '').trim();
  //       if (!s) return '';
  //       if (this.isHtmlContent(s)) return s;

  //       // yyyy-mm-dd / yyyy/mm/dd
  //       let m = s.match(/^(\d{4})[-\/](\d{2})[-\/](\d{2})$/);
  //       if (m) {
  //         const y = Number(m[1]);
  //         const mo = Number(m[2]);
  //         const d = Number(m[3]);
  //         const dt = new Date(y, mo - 1, d);
  //         if (!isNaN(dt.getTime()) && dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
  //           return formatHistoryDateOnly(dt);
  //         }
  //       }

  //       // dd-mm-yyyy / dd/mm/yyyy
  //       m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
  //       if (m) {
  //         const d = Number(m[1]);
  //         const mo = Number(m[2]);
  //         const y = Number(m[3]);
  //         const dt = new Date(y, mo - 1, d);
  //         if (!isNaN(dt.getTime()) && dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) {
  //           return formatHistoryDateOnly(dt);
  //         }
  //       }

  //       return s;
  //     };

  //     if (rawChangedValue) {
  //       return normalizeDateLikeChangedValue(rawChangedValue);
  //     }

  //     const isHistoryCreated = rawStatus === 'created' || /^(job|case) created$/i.test(rawChangedField);
  //     if (!isHistoryCreated) {
  //       return rawChangedValue;
  //     }

  //     const idValue = String(item?.JobID || item?.JobId || item?.CaseID || item?.CaseId || item?.Id || '').trim();
  //     const entityLabel = /job/i.test(rawChangedField) || item?.JobID || item?.JobId
  //       ? (this.state.isArabic ? 'الوظيفة' : 'Job')
  //       : (this.state.isArabic ? 'الحالة' : 'Case');

  //     return this.state.isArabic
  //       ? `${entityLabel}${idValue ? ` #${idValue}` : ''} تم إنشاؤها`
  //       : `${entityLabel}${idValue ? ` #${idValue}` : ''} was created`;
  //   };

  //   const resolvedChangedValueForTemplate = getHistoryChangedValueFallback();

  //   try {
  //     // if (looksLikeHistory) {
  //     //   //console.log('[DL][HistoryTemplate]', {
  //     //     itemId: item?.Id,
  //     //     status: item?.Status,
  //     //     changedField: item?.ChangedField,
  //     //     rawChangedValue: item?.ChangedValue,
  //     //     resolvedChangedValueForTemplate,
  //     //     templateContainsChangedValue: template.includes('{{ChangedValue}}'),
  //     //     outputContainsChangedValueTokenBeforeReplace: /\{\{\s*ChangedValue\s*\}\}/.test(output)
  //     //   });
  //     // }
  //   } catch {
  //     // ignore debug logging failures
  //   }

  //   replaceLooseToken("ChangedValue", resolvedChangedValueForTemplate);
  //   replaceLooseToken("ChangedField", item?.ChangedField);
  //   replaceLooseToken("UpdatedBy", item?.UpdatedBy);
  //   replaceLooseToken("Created_full", item?.Created_full);
  //   replaceLooseToken("HistoryDate_full", item?.HistoryDate_full);

  //   const historyStatusValue = this.resolveHistoryStatusValue(item);
  //   const historyStatusClass = this.normalizeStatusClassValue(historyStatusValue);
  //   replaceLooseToken("HistoryStatusValue", historyStatusValue);
  //   replaceLooseToken("HistoryStatusClass", historyStatusClass);
  //   if (historyStatusClass) {
  //     output = this.injectCaseHistoryStatusClass(output, historyStatusClass);
  //   }

  //   output = this.renderVideoTagsForVideoImages(output);

  //   // Arabic token fallbacks for patterns like {{Field.ArabicTitle}} even when the data isn't a lookup object.
  //   if (this.state.isArabic) {
  //     const getArabicAliases = (): Record<string, string> => {
  //       try {
  //         const raw = String((this.props as any)?.arabicFieldAliasesJson || '').trim();
  //         if (!raw) return {};
  //         const parsed = JSON.parse(raw);
  //         if (!parsed || typeof parsed !== 'object') return {};
  //         const out: Record<string, string> = {};
  //         Object.keys(parsed).forEach((k) => {
  //           const key = String(k || '').trim();
  //           const v = (parsed as any)[k];
  //           const val = String(v || '').trim();
  //           if (key && val) out[key] = val;
  //         });
  //         return out;
  //       } catch {
  //         return {};
  //       }
  //     };

  //     const arabicAliases = getArabicAliases();
  //     const resolveArabicToken = (baseField: string): string => {
  //       const f = String(baseField || '').trim();
  //       if (!f) return '';

  //       // 0) Explicit alias mapping (clean field -> real Arabic internal name)
  //       try {
  //         const aliasKeyCandidates = [f, f.toLowerCase()];
  //         for (const ak of aliasKeyCandidates) {
  //           const mapped = arabicAliases?.[ak] || arabicAliases?.[String(ak).toUpperCase?.() as any];
  //           if (mapped) {
  //             const v = item?.[mapped];
  //             if (v !== null && v !== undefined && String(v).trim() !== '') return String(v);
  //           }
  //         }
  //       } catch {
  //         // ignore
  //       }

  //       // 0.5) Heuristic: try to find an Arabic field in the item whose internal name is encoded
  //       // (e.g. Job_x0020_Title_x003a__x0020_Ara) and relates to the base field.
  //       try {
  //         const normalizeForMatch = (s: string): string => {
  //           return String(s || '')
  //             .replace(/_x[0-9a-f]{4}_/gi, '_')
  //             .replace(/[^a-z0-9]+/gi, '_')
  //             .replace(/_+/g, '_')
  //             .toLowerCase()
  //             .trim();
  //         };

  //         const baseNorm = normalizeForMatch(f);
  //         const baseParts = baseNorm.split('_').filter(Boolean);

  //         const keys = Object.keys(item || {});
  //         const scored: Array<{ key: string; score: number; val: any }> = [];

  //         for (const k of keys) {
  //           const v = item?.[k];
  //           if (v === null || v === undefined || String(v).trim() === '') continue;
  //           const kn = normalizeForMatch(k);

  //           // must look like an Arabic field
  //           const looksArabic = /(^|_)(ara|arab|ar)(_|$)/i.test(kn);
  //           if (!looksArabic) continue;

  //           // score based on how many base parts are present
  //           let score = 0;
  //           let matchedParts = 0;
  //           for (const p of baseParts) {
  //             if (p && kn.includes(p)) {
  //               matchedParts += 1;
  //               score += 2;
  //             }
  //           }

  //           // If nothing matched the base field at all, don't consider this key.
  //           if (matchedParts === 0) continue;

  //           // bonus for explicit "arabic" substring
  //           if (kn.includes('arabic')) score += 3;
  //           // bonus if key contains title-ish
  //           if (kn.includes('title')) score += 1;

  //           if (score > 0) scored.push({ key: k, score, val: v });
  //         }

  //         if (scored.length > 0) {
  //           scored.sort((a, b) => b.score - a.score);
  //           return String(scored[0].val);
  //         }
  //       } catch {
  //         // ignore
  //       }

  //       const candidates = [
  //         `${f}.ArabicTitle`,
  //         `${f}.Arabic_Title`,
  //         `${f}.TitleArabic`,
  //         `${f}.ArabicName`,
  //         `${f}.Arabic_Name`,
  //         `Arabic${f}`,
  //         `Arabic_${f}`,
  //         `${f}Arabic`,
  //         `${f}_Arabic`
  //       ];
  //       for (const c of candidates) {
  //         const v = item?.[c];
  //         if (v !== null && v !== undefined && String(v).trim() !== '') return String(v);
  //       }
  //       return '';
  //     };

  //     output = output.replace(/\{\{\s*([A-Za-z0-9_]+)\.(ArabicTitle|Arabic_Title|TitleArabic|ArabicName|Arabic_Name)\s*\}\}/g, (_m, base) => {
  //       const v = resolveArabicToken(String(base || ''));
  //       return v;
  //     });
  //   }

  //   // Avoid rendering unresolved {{...}} tokens literally, but keep social placeholder
  //   // for post-template injection via injectSocialComponentPlaceholder().
  //   output = output.replace(/\{\{\s*(?!socialComponent\b)[^}]+\}\}/g, "");

  //   return output;
  // }

  private get baseSiteUrl(): string {
    const pageContext = this.props?.context?.pageContext;

    // Fallback to window.location if the SPFx context isn't available yet
    const currentUrl = pageContext?.site?.absoluteUrl ||
      pageContext?.web?.absoluteUrl ||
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
      // //console.log(`${url.origin}${basePath}`)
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
    const pageContext = this.props.context.pageContext as unknown as {
      site?: { absoluteUrl?: string };
      web?: { absoluteUrl?: string };
    };
    const currentUrl =
      pageContext.web?.absoluteUrl ||
      pageContext.site?.absoluteUrl ||
      window.location.href;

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
      console.error('[DynamicListing] Error parsing URL:', error);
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
  /**
   * Returns today's date normalised to midnight in the site timezone (Asia/Dubai).
   * All date filter comparisons must use this so that "Today" and SharePoint
   * datetime values are resolved on the same calendar axis.
   */
  private getTodayInSiteTimezone(): Date {
    try {
      const todayStr = new Date().toLocaleDateString('en-CA', { timeZone: 'Asia/Dubai' });
      const [y, m, d] = todayStr.split('-').map(Number);
      return new Date(y, m - 1, d);
    } catch {
      const today = new Date();
      today.setHours(0, 0, 0, 0);
      return today;
    }
  }

  private parseDateValue(val: string): Date {
    const today = this.getTodayInSiteTimezone();

    val = val.trim();

    if (/^today$/i.test(val)) return today;

    const match = val.match(/^(?:today)?\s*([+-]\d+)$/i);
    if (match) {
      const rawOffset = Number(match[1]);
      const maxDateOffsetDays = 3660;
      const offset = Number.isFinite(rawOffset)
        ? Math.max(-maxDateOffsetDays, Math.min(maxDateOffsetDays, rawOffset))
        : 0;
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

  private normalizeDateForFilter(rawValue: any): Date | null {
    if (rawValue == null || rawValue === "") return null;

    let value = rawValue;

    if (typeof value === "object" && value.dateTime) {
      value = value.dateTime;
    } else if (typeof value === "object" && value.value) {
      value = value.value;
    }

    if (value instanceof Date) {
      try {
        const localDateStr = value.toLocaleDateString('en-CA', { timeZone: 'Asia/Dubai' });
        const [y, m, d] = localDateStr.split('-').map(Number);
        return new Date(y, m - 1, d);
      } catch {
        const normalized = new Date(value.getTime());
        normalized.setHours(0, 0, 0, 0);
        return normalized;
      }
    }

    if (typeof value !== "string") return null;

    const trimmed = this.toEnglishDigits(value).trim();
    if (!trimmed) return null;

    const spValue = trimmed.includes(";#") ? trimmed.split(";#")[1] : trimmed;

    // Preserve SharePoint date-only values by constructing a local date from Y-M-D parts.
    // Important: this branch is only for date-only strings (no time component).
    const dateOnlyMatch = spValue.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (dateOnlyMatch) {
      const year = parseInt(dateOnlyMatch[1], 10);
      const month = parseInt(dateOnlyMatch[2], 10) - 1;
      const day = parseInt(dateOnlyMatch[3], 10);
      return new Date(year, month, day);
    }

    // ISO datetime (e.g. 2026-04-01T20:00:00.000Z): parse in site timezone (Asia/Dubai)
    // so that a value stored as "April 2 midnight UTC+4" is correctly treated as April 2
    // regardless of the browser's local timezone.
    if (/^\d{4}-\d{2}-\d{2}T/.test(spValue)) {
      const parsedIso = new Date(spValue);
      if (!isNaN(parsedIso.getTime())) {
        try {
          const localDateStr = parsedIso.toLocaleDateString('en-CA', { timeZone: 'Asia/Dubai' });
          const [y, m, d] = localDateStr.split('-').map(Number);
          return new Date(y, m - 1, d);
        } catch {
          return new Date(parsedIso.getFullYear(), parsedIso.getMonth(), parsedIso.getDate());
        }
      }
    }

    // Accept explicit date strings like dd/MM/yyyy or MM/dd/yyyy only.
    // We intentionally avoid generic Date parsing to prevent non-date values
    // (for example numeric IDs) from being coerced into dates.
    const slashOrDashMatch = spValue.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})(?:\s|$)/); if (slashOrDashMatch) {
      const a = parseInt(slashOrDashMatch[1], 10);
      const b = parseInt(slashOrDashMatch[2], 10);
      const year = parseInt(slashOrDashMatch[3], 10);

      let day = a;
      let month = b;
      // If first part is > 12, we can safely treat it as day/month/year.
      // Otherwise default to month/day/year for US-style values.
      if (a <= 12 && b > 12) {
        day = b;
        month = a;
      }

      if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
        return new Date(year, month - 1, day);
      }
    }

    return null;
  }

  private normalizeBool(val: any): boolean {
    if (typeof val === "string") {
      return val.toLowerCase() === "true";
    }
    return !!val;
  }

  private getSocialItemId(item: any): number | null {
    const rawId = item?.Id ?? item?.ID ?? item?.["ID"];
    const itemId = Number(rawId);
    return Number.isFinite(itemId) && itemId > 0 ? itemId : null;
  }

  private getSocialSourceListName(): string {
    const targetListForRender = this.props.enableSingleList === "true"
      ? this.props.lists
      : this.props.itemsList;

    return String(targetListForRender || "").trim() || "News";
  }

  private async enrichItemsWithSocialCounts(items: any[]): Promise<any[]> {
    if (!Array.isArray(items) || items.length === 0) {
      return items;
    }

    const enableLikes = this.normalizeBool(this.props.enableLikes);
    const enableComments = this.normalizeBool(this.props.enableComments);
    if (!enableLikes && !enableComments) {
      return items.map(item => ({
        ...item,
        LikesCount: Number(item?.LikesCount) || 0,
        CommentsCount: Number(item?.CommentsCount) || 0,
        likesCount: Number(item?.likesCount) || Number(item?.LikesCount) || 0,
        commentsCount: Number(item?.commentsCount) || Number(item?.CommentsCount) || 0,
        SocialLikes: Number(item?.SocialLikes) || Number(item?.LikesCount) || 0,
        SocialComments: Number(item?.SocialComments) || Number(item?.CommentsCount) || 0,
        ...(item?.likes === undefined || item?.likes === null ? { likes: Number(item?.LikesCount) || 0 } : {}),
        ...(item?.comments === undefined || item?.comments === null ? { comments: Number(item?.CommentsCount) || 0 } : {})
      }));
    }

    const itemIds = Array.from(new Set(
      items
        .map(item => this.getSocialItemId(item))
        .filter((id): id is number => Number.isFinite(id as number) && (id as number) > 0)
    ));

    if (itemIds.length === 0) {
      return items;
    }

    const baseItems = items.map(item => ({
      ...item,
      LikesCount: 0,
      CommentsCount: 0,
      likesCount: 0,
      commentsCount: 0,
      SocialLikes: 0,
      SocialComments: 0,
      ...(item?.likes === undefined || item?.likes === null ? { likes: 0 } : {}),
      ...(item?.comments === undefined || item?.comments === null ? { comments: 0 } : {})
    }));

    try {
      const socialWebUrl = this.getEnglishSiteUrl();
      const socialSP = getSP(this.props.context, socialWebUrl);
      const safeList = this.getSocialSourceListName().replace(/'/g, "''");
      const likeCounts = new Map<number, number>();
      const commentCounts = new Map<number, number>();
      const chunkSize = 40;

      for (let i = 0; i < itemIds.length; i += chunkSize) {
        const chunk = itemIds.slice(i, i + chunkSize);
        if (chunk.length === 0) continue;

        const itemFilter = chunk.map(id => `ItemId eq ${id}`).join(" or ");
        const actionTypes: string[] = [];
        if (enableLikes) actionTypes.push(`ActionType eq 'like'`);
        if (enableComments) actionTypes.push(`ActionType eq 'comment'`);
        const actionFilter = actionTypes.length > 1 ? `(${actionTypes.join(" or ")})` : actionTypes[0];
        const filter = `ListName eq '${safeList}' and (${itemFilter}) and ${actionFilter}`;

        const records = await socialSP.web.lists
          .getByTitle("News Likes And Comments")
          .items
          .select("ItemId", "ActionType")
          .filter(filter)
          .top(5000)();

        for (const record of records as any[]) {
          const itemId = Number(record?.ItemId);
          const actionType = String(record?.ActionType || "").toLowerCase();
          if (!Number.isFinite(itemId) || itemId <= 0) continue;

          if (actionType === "like") {
            likeCounts.set(itemId, (likeCounts.get(itemId) || 0) + 1);
          } else if (actionType === "comment") {
            commentCounts.set(itemId, (commentCounts.get(itemId) || 0) + 1);
          }
        }
      }

      return baseItems.map(item => {
        const itemId = this.getSocialItemId(item);
        const likes = itemId ? (likeCounts.get(itemId) || 0) : 0;
        const comments = itemId ? (commentCounts.get(itemId) || 0) : 0;

        return {
          ...item,
          LikesCount: likes,
          CommentsCount: comments,
          likesCount: likes,
          commentsCount: comments,
          SocialLikes: likes,
          SocialComments: comments,
          ...(item?.likes === undefined || item?.likes === null ? { likes } : {}),
          ...(item?.comments === undefined || item?.comments === null ? { comments } : {})
        };
      });
    } catch (error) {
      if (this.shouldDebugLog()) {
        console.warn("[DynamicListing] Failed to enrich social counts for template rendering", error);
      }
      return baseItems;
    }
  }

  private renderSocialComponentInto(containerId: string, item: any): void {
    const container = document.getElementById(containerId);
    const enableLikes = this.normalizeBool(this.props.enableLikes);
    const enableComments = this.normalizeBool(this.props.enableComments);
    const itemId = this.getSocialItemId(item);

    if (!container || (!enableLikes && !enableComments) || itemId == null) {
      return;
    }

    const socialListName = this.getSocialSourceListName();
    const socialWebUrl = this.getEnglishSiteUrl();

    ReactDOM.render(
      <SocialComponent
        context={this.props.context}
        listName={socialListName}
        itemId={itemId}
        enableLikes={enableLikes}
        enableComments={enableComments}
        newsWebUrl={socialWebUrl}
      />,
      container
    );
  }

  private injectSocialComponentPlaceholder(templateHtml: string, item: any, scopeKey: string): string {
    if (!templateHtml || !templateHtml.includes("{{socialComponent}}")) {
      return templateHtml;
    }

    const itemId = this.getSocialItemId(item);
    if (itemId == null) {
      return templateHtml.replace(/\{\{socialComponent\}\}/g, "");
    }

    const instanceKey = this.getWebPartInstanceKey();
    let placeholderIndex = 0;

    return templateHtml.replace(/\{\{socialComponent\}\}/g, () => {
      const socialElementId = `social-${instanceKey}-${scopeKey}-${itemId}-${placeholderIndex++}`;
      setTimeout(() => this.renderSocialComponentInto(socialElementId, item), 0);
      return `<div id="${socialElementId}"></div>`;
    });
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

    if (typeof val === "string") {
      val = this.toEnglishDigits(val);
    }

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

    const normalizedDate = this.normalizeDateForFilter(val);
    if (normalizedDate) return normalizedDate;

    // SharePoint "1;#date"
    if (typeof val === "string" && val.includes(";#"))
      val = val.split(";#")[1];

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

  /**
   * Checks whether the filter condition targets the current timestamp ("Now").
   * Supports "Now", "[Now]", and day offsets like "Now+1", "Now-2" (case-insensitive).
   */
  private isNowFilter(filterVal: string, op?: string): boolean {
    if (!filterVal || typeof filterVal !== "string") return false;
    if (op === "between") {
      const parts = filterVal.split(",").map(p => p.trim().replace(/^['"]|['"]$/g, "").toLowerCase());
      return parts.some(p => /^\[?now\]?(?:\s*[+-]\d+)?$/i.test(p));
    }
    const cleaned = filterVal.trim().replace(/^['"]|['"]$/g, "").toLowerCase();
    return /^\[?now\]?(?:\s*[+-]\d+)?$/i.test(cleaned);
  }

  /**
   * Resolves the target epoch millisecond for a "Now" filter value, including optional day offsets.
   */
  private getNowTargetTime(valStr: string): number {
    let targetTime = Date.now();
    const cleaned = valStr.trim().replace(/^['"]|['"]$/g, "");
    const offsetMatch = cleaned.match(/^\[?now\]?\s*([+-]\d+)$/i);
    if (offsetMatch) {
      const dayOffset = Number(offsetMatch[1]);
      if (Number.isFinite(dayOffset)) {
        targetTime += dayOffset * 24 * 60 * 60 * 1000;
      }
    }
    return targetTime;
  }

  /**
   * Parses an item's raw field value into a Date preserving hours, minutes, and seconds.
   */
  private parseDateTimeForNowFilter(rawValue: any): Date | null {
    if (rawValue == null || rawValue === "") return null;

    let value = rawValue;

    if (typeof value === "object") {
      if (value instanceof Date) {
        return isNaN(value.getTime()) ? null : value;
      }
      if (value.dateTime) {
        value = value.dateTime;
      } else if (value.value) {
        value = value.value;
      }
    }

    if (typeof value !== "string") return null;

    let str = this.toEnglishDigits(value).trim();
    if (!str) return null;

    if (str.includes(";#")) {
      str = str.split(";#")[1];
    }

    // Standard ISO 8601 (e.g. "2026-10-30T14:30:00Z" returned by SharePoint REST)
    const parsedIso = new Date(str);
    if (!isNaN(parsedIso.getTime())) {
      // If the string is purely a date without time (e.g. "2026-10-30"), treat as end-of-day for expiry comparisons
      if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
        const [y, m, d] = str.split('-').map(Number);
        return new Date(y, m - 1, d, 23, 59, 59, 999);
      }
      return parsedIso;
    }

    // Formatted strings with time: YYYY-MM-DD HH:mm(:ss)
    const dashMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?/);
    if (dashMatch) {
      const y = parseInt(dashMatch[1], 10);
      const m = parseInt(dashMatch[2], 10) - 1;
      const d = parseInt(dashMatch[3], 10);
      const hh = parseInt(dashMatch[4], 10);
      const mm = parseInt(dashMatch[5], 10);
      const ss = dashMatch[6] ? parseInt(dashMatch[6], 10) : 0;
      return new Date(y, m, d, hh, mm, ss);
    }

    // Formatted strings with time: DD/MM/YYYY HH:mm(:ss) or MM/DD/YYYY HH:mm(:ss)
    const slashMatch = str.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?/);
    if (slashMatch) {
      const a = parseInt(slashMatch[1], 10);
      const b = parseInt(slashMatch[2], 10);
      const y = parseInt(slashMatch[3], 10);
      const hh = parseInt(slashMatch[4], 10);
      const mm = parseInt(slashMatch[5], 10);
      const ss = slashMatch[6] ? parseInt(slashMatch[6], 10) : 0;
      let day = a;
      let month = b;
      if (a <= 12 && b > 12) {
        day = b;
        month = a;
      }
      return new Date(y, month - 1, day, hh, mm, ss);
    }

    return null;
  }

  /**
   * Dedicated evaluation for "Now" / "[Now]" filter condition to preserve exact time precision.
   * Compares the item's datetime with current date/time without stripping hours/minutes/seconds.
   */
  private evaluateNowCondition(rawItemVal: any, op: string, filterVal: string): boolean {
    const itemDate = this.parseDateTimeForNowFilter(rawItemVal);
    if (!itemDate) {
      return op === "!=";
    }

    const itemTime = itemDate.getTime();

    if (op === "between") {
      const parts = filterVal.split(",");
      if (parts.length >= 2) {
        const fromTime = this.isNowFilter(parts[0])
          ? this.getNowTargetTime(parts[0])
          : (this.parseDateTimeForNowFilter(parts[0])?.getTime() ?? 0);
        const toTime = this.isNowFilter(parts[1])
          ? this.getNowTargetTime(parts[1])
          : (this.parseDateTimeForNowFilter(parts[1])?.getTime() ?? 0);
        return itemTime >= fromTime && itemTime <= toTime;
      }
    }

    const targetTime = this.getNowTargetTime(filterVal);

    switch (op) {
      case ">=":
        return itemTime >= targetTime;
      case "<=":
        return itemTime <= targetTime;
      case ">":
        return itemTime > targetTime;
      case "<":
        return itemTime < targetTime;
      case "=":
        return Math.floor(itemTime / 1000) === Math.floor(targetTime / 1000);
      case "!=":
        return Math.floor(itemTime / 1000) !== Math.floor(targetTime / 1000);
      default:
        return true;
    }
  }

  private getItemFieldValue(item: any, fieldPath: string): any {
    if (!item || !fieldPath) return undefined;

    if (Object.prototype.hasOwnProperty.call(item, fieldPath)) {
      return item[fieldPath];
    }

    const directKey = Object.keys(item).find(k => String(k).toLowerCase() === String(fieldPath).toLowerCase());
    if (directKey) return item[directKey];

    if (fieldPath.includes('.')) {
      const parts = fieldPath.split('.').filter(Boolean);

      const first = parts[0];
      const firstKey = Object.prototype.hasOwnProperty.call(item, first)
        ? first
        : Object.keys(item).find(k => String(k).toLowerCase() === String(first).toLowerCase());

      let cur: any = firstKey ? item[firstKey] : undefined;
      for (let i = 1; i < parts.length; i++) {
        const p = parts[i];
        if (cur == null) return undefined;

        if (typeof cur !== 'object') {
          if (p.toLowerCase() === 'value') {
            if (typeof cur === 'boolean') return cur ? 1 : 0;
            const s = String(cur).trim().toLowerCase();
            if (s === 'yes' || s === 'true') return 1;
            if (s === 'no' || s === 'false') return 0;
          }
          return undefined;
        }

        if (Object.prototype.hasOwnProperty.call(cur, p)) {
          cur = cur[p];
          continue;
        }
        const pKey = Object.keys(cur).find(k => String(k).toLowerCase() === String(p).toLowerCase());
        cur = pKey ? cur[pKey] : undefined;
      }
      return cur;
    }

    return undefined;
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
      // if (this.shouldDebugLog()) {
      //   //console.log('[DynamicListing] Filtered by URL Case ID:', urlCaseID, 'Results:', filtered.length);
      // }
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
    const today = new Date().toISOString().split("T")[0];

    const lines = resolvedConditions
      .split("\n")
      .map(l => l.trim().replace(/\[today\]/gi, today))
      .filter(l => l.length > 0);

    const operator = this.props.filterOperator || "AND";

    // if (shouldLogFilterDebug) {
    //   try {
    //     //console.log('[DL][FilterDebug] Conditions', {
    //       listName: listNameLower,
    //       operator,
    //       lines,
    //       totalItemsBeforeConditionFilter: filtered.length
    //     });
    //   } catch {
    //     // ignore
    //   }
    // }

    return filtered.filter(item => {
      const results = lines.map(line => {

        const parsed = this.parseFilterLine(line);
        const rawItemVal = this.getItemFieldValue(item, parsed.field);

        // Separate handling for "Now" / "[Now]" filter condition to preserve exact time precision
        if (this.isNowFilter(parsed.value, parsed.op)) {
          return this.evaluateNowCondition(rawItemVal, parsed.op, parsed.value);
        }
        let itemVal = this.normalizeValue(rawItemVal);
        let filterVal = parsed.value;

        if (parsed.op === "between") {
          const parts = filterVal.split(",").map(v => this.normalizeValue(v.trim()));
          const betweenResult = this.compareValues(itemVal, parts, "between");
          // if (shouldLogFilterDebug) {
          //   try {
          //     //console.log('[DL][FilterDebug] Item condition (between)', {
          //       itemId,
          //       line,
          //       parsed,
          //       rawItemVal: toLoggable(rawItemVal),
          //       normalizedItemVal: toLoggable(itemVal),
          //       normalizedFilterVal: toLoggable(parts),
          //       result: betweenResult
          //     });
          //   } catch {
          //     // ignore
          //   }
          // }
          return betweenResult;
        }

        filterVal = this.normalizeValue(filterVal);
        let comparisonResult = this.compareValues(itemVal, filterVal, parsed.op);

        // Special handling for UserID field when filtering by current user (matches either NameId or numeric Id)
        const isUserIdField = parsed.field.toLowerCase() === "userid";
        if (isUserIdField && parsed.op === "=" && !comparisonResult) {
          const currentUserNameIdNorm = this.normalizeValue(this.getCurrentUserNameId());
          const currentUserIdNorm = this.normalizeValue(String(this.getCurrentUserId() ?? ''));
          const isFilterForCurrentUser =
            (currentUserNameIdNorm && filterVal === currentUserNameIdNorm) ||
            (currentUserIdNorm && filterVal === currentUserIdNorm);

          if (isFilterForCurrentUser) {
            if ((currentUserNameIdNorm && itemVal === currentUserNameIdNorm) ||
                (currentUserIdNorm && itemVal === currentUserIdNorm)) {
              comparisonResult = true;
            }
          }
        }

        // if (shouldLogFilterDebug) {
        //   try {
        //     //console.log('[DL][FilterDebug] Item condition', {
        //       itemId,
        //       line,
        //       parsed,
        //       rawItemVal: toLoggable(rawItemVal),
        //       normalizedItemVal: toLoggable(itemVal),
        //       normalizedFilterVal: toLoggable(filterVal),
        //       result: comparisonResult
        //     });
        //   } catch {
        //     // ignore
        //   }
        // }

        return comparisonResult;
      });

      const finalResult = operator === "AND"
        ? results.every(Boolean)
        : results.some(Boolean);

      // if (shouldLogFilterDebug) {
      //   try {
      //     //console.log('[DL][FilterDebug] Item final result', {
      //       itemId,
      //       operator,
      //       results,
      //       finalResult,
      //       itemClosingDateRaw: toLoggable(item?.ClosingDate)
      //     });
      //   } catch {
      //     // ignore
      //   }
      // }

      return finalResult;
    });
  }

  private applyDynamicFilters2(items: any[], listNameLower?: string): any[] {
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
      // if (this.shouldDebugLog()) {
      //   //console.log('[DynamicListing] Filtered by URL Case ID:', urlCaseID, 'Results:', filtered.length);
      // }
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
    if (!this.props.filterAdditionalConditions2) return filtered;

    const resolvedConditions = this.resolveFilterTokens(this.props.filterAdditionalConditions2);

    const today = new Date().toISOString().split("T")[0];
    const lines = resolvedConditions
      .split("\n")
      .map(l => l.trim().replace(/\[today\]/gi, today))
      .filter(l => l.length > 0);

    const operator = this.props.filterOperator || "AND";

    // if (shouldLogFilterDebug) {
    //   try {
    //     //console.log('[DL][FilterDebug] Conditions', {
    //       listName: listNameLower,
    //       operator,
    //       lines,
    //       totalItemsBeforeConditionFilter: filtered.length
    //     });
    //   } catch {
    //     // ignore
    //   }
    // }

    return filtered.filter(item => {
      const results = lines.map(line => {

        const parsed = this.parseFilterLine(line);
        const rawItemVal = this.getItemFieldValue(item, parsed.field);

        // Separate handling for "Now" / "[Now]" filter condition to preserve exact time precision
        if (this.isNowFilter(parsed.value, parsed.op)) {
          return this.evaluateNowCondition(rawItemVal, parsed.op, parsed.value);
        }
        let itemVal = this.normalizeValue(rawItemVal);
        let filterVal = parsed.value;

        if (parsed.op === "between") {
          const parts = filterVal.split(",").map(v => this.normalizeValue(v.trim()));
          const betweenResult = this.compareValues(itemVal, parts, "between");
          // if (shouldLogFilterDebug) {
          //   try {
          //     //console.log('[DL][FilterDebug] Item condition (between)', {
          //       itemId,
          //       line,
          //       parsed,
          //       rawItemVal: toLoggable(rawItemVal),
          //       normalizedItemVal: toLoggable(itemVal),
          //       normalizedFilterVal: toLoggable(parts),
          //       result: betweenResult
          //     });
          //   } catch {
          //     // ignore
          //   }
          // }
          return betweenResult;
        }

        filterVal = this.normalizeValue(filterVal);
        let comparisonResult = this.compareValues(itemVal, filterVal, parsed.op);

        // Special handling for UserID field when filtering by current user (matches either NameId or numeric Id)
        const isUserIdField = parsed.field.toLowerCase() === "userid";
        if (isUserIdField && parsed.op === "=" && !comparisonResult) {
          const currentUserNameIdNorm = this.normalizeValue(this.getCurrentUserNameId());
          const currentUserIdNorm = this.normalizeValue(String(this.getCurrentUserId() ?? ''));
          const isFilterForCurrentUser =
            (currentUserNameIdNorm && filterVal === currentUserNameIdNorm) ||
            (currentUserIdNorm && filterVal === currentUserIdNorm);

          if (isFilterForCurrentUser) {
            if ((currentUserNameIdNorm && itemVal === currentUserNameIdNorm) ||
                (currentUserIdNorm && itemVal === currentUserIdNorm)) {
              comparisonResult = true;
            }
          }
        }

        // if (shouldLogFilterDebug) {
        //   try {
        //     //console.log('[DL][FilterDebug] Item condition', {
        //       itemId,
        //       line,
        //       parsed,
        //       rawItemVal: toLoggable(rawItemVal),
        //       normalizedItemVal: toLoggable(itemVal),
        //       normalizedFilterVal: toLoggable(filterVal),
        //       result: comparisonResult
        //     });
        //   } catch {
        //     // ignore
        //   }
        // }

        return comparisonResult;
      });

      const finalResult = operator === "AND"
        ? results.every(Boolean)
        : results.some(Boolean);

      // if (shouldLogFilterDebug) {
      //   try {
      //     //console.log('[DL][FilterDebug] Item final result', {
      //       itemId,
      //       operator,
      //       results,
      //       finalResult,
      //       itemClosingDateRaw: toLoggable(item?.ClosingDate)
      //     });
      //   } catch {
      //     // ignore
      //   }
      // }

      return finalResult;
    });
  }

  private toEnglishDigits(str: string): string {
    if (!str) return str;
    const ar = '٠١٢٣٤٥٦٧٨٩';
    const fa = '۰۱۲۳۴۵۶۷۸۹';
    const en = '0123456789';
    return str
      .replace(/[\u0660-\u0669]/g, (d) => en[ar.indexOf(d)])
      .replace(/[\u06F0-\u06F9]/g, (d) => en[fa.indexOf(d)]);
  }

  render() {
    // //console.log("[DynamicListing] Render called", this.state);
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
      searchDateField: this.state.searchDateField,
      searchDateYear: this.state.searchDateYear,
      searchDateMonth: this.state.searchDateMonth,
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
      this.carouselRenderCache.key.searchDateYear === (cacheKey as any).searchDateYear &&
      this.carouselRenderCache.key.searchDateMonth === (cacheKey as any).searchDateMonth &&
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
      // Source items for searching: use masterItems (tab/URL filtered) or allItems (scroll/group mode)
      const searchSource = (this.props.scrollMode === "true")
        ? this.state.allItems
        : this.state.masterItems;

      filteredItems = [...searchSource];

      // ----------------------------
      // Apply dynamic filter conditions (user-friendly DSL)
      // ----------------------------
      // ----------------------------
      // Apply dynamic filter conditions (ALWAYS call to apply URL Case ID filtering)
      // ----------------------------
      filteredItems = this.applyDynamicFilters(filteredItems, listNameLower);

      // ----------------------------
      // Order by
      // ----------------------------
      // ----------------------------
      // Order by (Fixed) - Priority: Order0 > orderByField > alphabetical
      // ----------------------------
      // Check if Order0 field exists in items
      const hasOrder0Field = filteredItems.length > 0 && ('Order0' in filteredItems[0] || 'Order' in filteredItems[0]);
      const hasQuickLinkOrder =
        this.isSeparateFoldersMode() &&
        !this.isSeparateFoldersInternalItemsMode() &&
        filteredItems.some(item => typeof item?.QuickLinkOrder === 'number');

      // Apply Order0/Order priority only when explicitly sorting by it (or no orderByField selected)
      const shouldUseOrderPriority = hasOrder0Field && (!orderByField || orderByField === 'Order0' || orderByField === 'Order');

      if (hasOrder0Field || orderByField || hasQuickLinkOrder) {
        filteredItems.sort((a, b) => {
          if (hasQuickLinkOrder) {
            return Number(a.QuickLinkOrder) - Number(b.QuickLinkOrder);
          }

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
      // if (this.shouldDebugLog()) {
      //   //console.log('ITEMs Ordered  :::', filteredItems);
      // }


      if (enableDateFilter) {
        ////console.log("in enable date filter");

        const selectedFields: string[] =
          Array.isArray(this.props.MultiDateFilter) &&
            this.props.MultiDateFilter.length > 0
            ? this.props.MultiDateFilter.map(f => f.trim()).filter(f => f.length > 0)
            : [];

        if (selectedFields.length === 0) {
          console.warn("[DL] MultiDateFilter enabled but array is empty.");
        } else {
          ////console.log("in date fitler condition");
          const filterDate = this.state.selectedDay || new Date();
          ////console.log(filterDate);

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

            ////console.log("Valid Dates: ", validDates);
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
              const start = sorted[0].setHours(0, 0, 0, 0);
              const end = sorted[1].setHours(0, 0, 0, 0);
              // //console.log("Start Date: ", start);
              // console.log("Eng Date: ", end);

              const filterDate2 = filterDate.setHours(0, 0, 0, 0);

              return filterDate2 >= start && filterDate2 <= end;
            }
            // ---------------------------------------
            // Case 3: More than 2 → OR match for any date
            // ---------------------------------------
            return validDates.some(d => d.toDateString() === filterDate.toDateString());
          });
        }
      }

      // if (this.shouldDebugLog()) {
      //   console.log('ITEMs Date Filter  :::', filteredItems);
      // }

      if (
        this.props.enableFilterLookup === "true" &&
        Array.isArray(this.props.lookupFieldFilters) &&
        this.props.lookupFieldFilters.length > 0
      ) {
        filteredItems = filteredItems.filter(item => {
          return this.props.lookupFieldFilters!.every(field => {
            const selectedId = this.state.selectedLookupFilter?.[field];
            if (!selectedId) return true; // no filter applied on this field

            const itemIds = this.getLookupId(item, field);
            const toNumber = (v: any) => {
              const s = String(v ?? '')
                .replace(/[\u0660-\u0669]/g, (d) => String(d.charCodeAt(0) - 0x0660))
                .replace(/[\u06F0-\u06F9]/g, (d) => String(d.charCodeAt(0) - 0x06F0));
              const n = Number(s);
              return Number.isFinite(n) ? n : NaN;
            };

            const selectedIds: number[] = Array.isArray(selectedId)
              ? selectedId.map((v: any) => toNumber(v)).filter((n: any) => !isNaN(n))
              : [toNumber(selectedId)].filter((n: any) => !isNaN(n));

            // If selectedIds is empty, treat as no filter
            if (selectedIds.length === 0) return true;

            if (!itemIds || itemIds.length === 0) return false;

            return itemIds.some((id) => selectedIds.includes(id));
          });
        });
      }

      filteredItems = this.applySearch(filteredItems, this.state.searchValue);
      filteredItems = this.applySearchDateFilter(filteredItems);

      // Separate Folders (Quick Links) internal-items mode: when search is enabled
      // we load ALL items into state so search covers everything, then apply the
      // configured "Total Items" display cap here — after search runs.
      if (this.isSeparateFoldersMode() && this.isSeparateFoldersInternalItemsMode() && this.props.AllowSearch === "true") {
        const separateFoldersLimit = this.getSeparateFoldersDisplayLimit();
        if (separateFoldersLimit > 0) {
          filteredItems = filteredItems.slice(0, separateFoldersLimit);
        }
      }

      // For history lists, group first so itemsToDisplay/pagination operate on
      // complete timeline actions instead of raw per-field log rows.
      if (isCaseLogsListForRender) {
        const finalFilteredItems = this.checkIfItemsWithSameActionID(filteredItems);
        // console.log(x);
        filteredItems = this.groupCaseLogsForRender(finalFilteredItems, historyEntityLabel);
      }

      if (itemsToDisplay && itemsToDisplay > 0) {
        filteredItems = filteredItems.slice(0, itemsToDisplay);
      }

      // ----------------------------
      // Pagination
      // ----------------------------
      pagedItems = filteredItems;
      // if (this.shouldDebugLog()) {
      //   console.log('ITEMs Paged  :::', pagedItems);
      // }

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
          itemsHtml = this.props.noItemsHtml || `<div style="text-align:center; padding:2rem; color:#666;">${isArabic ? 'لا توجد عناصر' : 'No items found'}</div>`;
          rowHtml = itemsHtml;
        }
        else {

          // ==================================================
          // 📌 Group Mode when scrollMode === "true"
          // ==================================================
          if (this.props.scrollMode === "true") {
            const lookupField = this.props.lookupField;
            // if (this.shouldDebugLog()) {
            //   console.log('Filtered Items IN Scroll Mode >>>>>>>>>>>>', filteredItems);
            // }
            itemsHtml = this.state.tabs
              .filter(tab => tab.Id !== ALL_TAB_ID)
              .map(tab => {
                if (!lookupField) return null; // Fix: Ensure lookupField is defined before using
                const groupItems = filteredItems.filter(item => {
                  const baseField = lookupField.trim();

                  // Possible field name variations
                  const keyId = baseField + "Id";
                  const keyText = baseField;

                  const itemValue = item[keyId] ?? item[keyText];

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

                // if (this.shouldDebugLog()) {
                //   console.log('Grouped Items IN Scroll Mode >>>>>>>>>>>>', groupItems);
                // }

                const itemsForGroup = groupItems
                  .map((item, itemIndex) => {
                    let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);
                    templateHtml = this.injectSocialComponentPlaceholder(templateHtml, item, `scroll-${tab.Id}-${itemIndex}`);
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
                // if (this.shouldDebugLog()) {
                //   console.log('Template Of Items IN Scroll Mode >>>>>>>>>>>>', finalRowTemplate);
                // }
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
            const itemsToRender = pagedItems;
            carouselTotalItems = itemsToRender.length;
            this.carouselItemsCount = carouselTotalItems;
            itemsHtml = itemsToRender
              .map((item, itemIndex) => {
                // if (isCaseLogsListForRender && this.shouldDebugLog()) {
                //   console.log('[DynamicListing] History item for render', {
                //     listName: targetListForRender,
                //     itemId: item?.Id,
                //     status: item?.Status,
                //     changedField: item?.ChangedField,
                //     changedValueType: typeof item?.ChangedValue,
                //     changedValue: item?.ChangedValue,
                //     hasLogs: !!item?.Logs,
                //     actionId: this.extractHistoryActionId(item)
                //   });
                // }

                let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);
                templateHtml = this.injectSocialComponentPlaceholder(templateHtml, item, `list-${itemIndex}`);
                return templateHtml;
              })
              .join("");

            let rowtmp = rowTemplate;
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

                const clonesCount = 0;
                this.carouselClonesCount = clonesCount;
                if (clonesCount > 0 && itemsToRender.length > 0) {
                  for (let i = 0; i < clonesCount; i++) {
                    renderItems.push(itemsToRender[i % itemsToRender.length]);
                  }
                }

                const trackItemsHtml = renderItems
                  .map((item, idx) => {
                    let templateHtml = this.renderTemplate(htmlTemplate || "<div>{{Title}}</div>", item);
                    templateHtml = this.injectSocialComponentPlaceholder(templateHtml, item, `carousel-${idx}`);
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
       <button type="button" data-dl-carousel-action="prev" id="gallery-prevbutton" class="event-gallery-arrow event-gallery-arrow--left" style="position:absolute !important; top:50% !important; transform:translateY(-50%) !important; z-index:999; display:flex !important;">
         ${isArabic ? `   <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#1B4778" />
                <path d="M14 11.5L20 17.5L14 23.5" stroke="#1B4778" stroke-width="2" stroke-linecap="round"
                    stroke-linejoin="round" />
            </svg>
` : `  <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#99ADC2" />
                <path d="M20 11.5L14 17.5L20 23.5" stroke="#99ADC2" stroke-width="2" stroke-linecap="round"
                    stroke-linejoin="round" />
            </svg>
`}
       </button>`: '';
                const nextArrow = cfg.showArrows ? `
       <button type="button" data-dl-carousel-action="next"  id="gallery-nextbutton" class="event-gallery-arrow event-gallery-arrow--right" style="position:absolute !important; top:50% !important; transform:translateY(-50%) !important; z-index:999; display:flex !important;">
         ${isArabic ? `    <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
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
                  [data-dl-carousel-instance="${instanceKey}"] .dl-carousel-viewport,
                  [data-dl-carousel-instance="${instanceKey}"] .dl-carousel-track {
                    touch-action: pan-y !important;
                  }
                  [data-dl-carousel-instance="${instanceKey}"] .dl-carousel-item,
                  [data-dl-carousel-instance="${instanceKey}"] .dl-carousel-item-inner {
                    touch-action: pan-y !important;
                  }
                </style>
                
              ${PrefArrow ?? ''}
              
                <div class="dl-carousel-viewport" style="overflow-x:hidden; overflow-y:visible; width:100%;">
                  <div class="dl-carousel-track" style="display:flex; flex-direction:${isArabic ? 'row-reverse' : 'row'}; will-change: transform; transform: translateX(0%); transition: transform ${cfg.transitionSpeed}ms ease-in-out;">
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
              // Two-template mode.
              //
              // IMPORTANT: split the ALREADY-FILTERED/PAGED items (pagedItems), NOT the raw
              // state.items. Splitting raw items reintroduces rows that filterConditions,
              // date/lookup filters and pagination already removed, which is why the property
              // pane appeared to have no control over what showed up.
              //
              // "primaryItems"   -> items in pagedItems that ALSO match filterAdditionalConditions2
              //                     (rendered with the main htmlTemplate)
              // "secondaryItems" -> the remaining pagedItems
              //                     (rendered with otherConditonTemplate)
              const source = pagedItems || [];

              // Items matching the second condition set.
              const matchingItems = this.applyDynamicFilters2(source, listNameLower);
              const matchingSet = new Set<any>(matchingItems);
              const nonMatchingItems = source.filter((item) => !matchingSet.has(item));
              const matchedLimit = Number(this.props.matchedItemsLimit);
              const unmatchedLimit = Number(this.props.unmatchedItemsLimit);
              const primaryItems = Number.isFinite(matchedLimit) && matchedLimit > 0
                ? matchingItems.slice(0, matchedLimit)
                : matchingItems;
              const secondaryItems = Number.isFinite(unmatchedLimit) && unmatchedLimit > 0
                ? nonMatchingItems.slice(0, unmatchedLimit)
                : nonMatchingItems;

              const primaryHtml = primaryItems
                .map((item, itemIndex) => {
                  let templateHtml = this.renderTemplate(this.props.htmlTemplate || "<div>{{Title}}</div>", item);
                  templateHtml = this.injectSocialComponentPlaceholder(templateHtml, item, `matched-${itemIndex}`);
                  return templateHtml;
                })
                .join("");

              const secondaryHtml = secondaryItems
                .map((item, itemIndex) => {
                  let templateHtml = this.renderTemplate(this.props.otherConditonTemplate || "<div>{{Title}}</div>", item);
                  templateHtml = this.injectSocialComponentPlaceholder(templateHtml, item, `unmatched-${itemIndex}`);
                  return templateHtml;
                })
                .join("");

              // Combined fallback (used only if rowTemplate has no {{items}}/{{secondItems}} tokens).
              itemsHtml = primaryHtml + secondaryHtml;

              rowHtml = (rowtmp || "<div class='items-row'>{{items}}{{secondItems}}</div>")
                .replace("{{items}}", primaryHtml)
                .replace("{{secondItems}}", secondaryHtml);

            } // ✨ Split filtered items into two groups by the secondary condition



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

          {this.props.AllowSearch === "true" && !this.props.searchTargetDiv && !this.isSearchDateFilterEnabled() ? (
            <SearchComponent
              searchValue={this.state.searchValue}
              onSearchChange={this.handleSearchChange}
              onSearchSubmit={this.handleSearchSubmit}
              isArabic={isArabic}
              searchIconUrl={`${assetsUrl}/Assets/DubaiHealth/images/search.svg`}
              variant={this.props.searchVariant || 'default'}
              placeholder={this.props.searchPlaceholder}
              disableLiveSearch={this.isSearchRedirectEnabled()}
              enableDateFilter={false}
              yearOptions={[]}
              monthOptions={[]}
              selectedYear={this.state.searchDateYear}
              selectedMonth={this.state.searchDateMonth}
              onYearChange={this.handleSearchYearChange}
              onMonthChange={this.handleSearchMonthChange}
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

        {/* Search with Year/Month filter — rendered OUTSIDE custom_webpart_header */}
        {this.props.AllowSearch === "true" && !this.props.searchTargetDiv && this.isSearchDateFilterEnabled() ? (
          <SearchComponent
            searchValue={this.state.searchValue}
            onSearchChange={this.handleSearchChange}
            onSearchSubmit={this.handleSearchSubmit}
            isArabic={isArabic}
            searchIconUrl={`${assetsUrl}/Assets/DubaiHealth/images/search.svg`}
            variant={this.props.searchVariant || 'default'}
            placeholder={this.props.searchPlaceholder}
            disableLiveSearch={this.isSearchRedirectEnabled()}
            enableDateFilter={true}
            dateFieldOptions={this.getSearchDateFieldOptions()}
            selectedDateField={this.state.searchDateField}
            onDateFieldChange={this.handleSearchDateFieldChange}
            yearOptions={this.getSearchDateYearOptions(this.state.masterItems || this.state.allItems || [])}
            monthOptions={this.getSearchDateMonthOptions()}
            selectedYear={this.state.searchDateYear}
            selectedMonth={this.state.searchDateMonth}
            onYearChange={this.handleSearchYearChange}
            onMonthChange={this.handleSearchMonthChange}
          />
        ) : null}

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
              {enableSingleList == "false" && !this.isSeparateFoldersMode() ? (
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
            {enableSingleList == "false" && !this.isSeparateFoldersMode() ? (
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
            <div className="pagination-controls d-flex justify-content-between" style={{ borderTop: "1px solid #CCD6E0", marginTop: "3rem", paddingTop: "2rem" }}>
              <button className="btn mx-1" aria-label={isArabic ? 'السابق' : 'Previous'} disabled={currentPage === 1} onClick={() => this.handlePagerStep(currentPage - 1, totalPages)}>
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

              <button className="btn mx-1" aria-label={isArabic ? 'التالي' : 'Next'} disabled={currentPage === totalPages} onClick={() => this.handlePagerStep(currentPage + 1, totalPages)}>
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
          )
        }
      </div>
    );
  }




  private checkIfItemsWithSameActionID(items: any[]): any[] {
    //console.log("in CheckIfItemsWithSameAction ID");
    ////console.log(items);
    const arrOfActionIDs = items.map(e => this.extractHistoryActionId(e)).filter(e => e !== null);
    //console.log("Array of action IDs", arrOfActionIDs);
    const finalArr = this.state.allItems.filter(ele => arrOfActionIDs.indexOf(this.extractHistoryActionId(ele) ?? "") >= 0);

    // var finalArr = items.forEach(element => {
    //   const ActionId = this.extractHistoryActionId(element);
    //   //console.log("Action id", ActionId);
    //   let arr = this.state.allItems.filter(e => this.extractHistoryActionId(e) === ActionId);
    //   return arr;
    // });
    //console.log("in Final Array of same action ID", finalArr);
    const arr = Array.from(
      new Set([...finalArr, ...items].map(obj => JSON.stringify(obj)))
    ).map(str => JSON.parse(str));

    //console.log("in Unique Array of same action ID", arr);

    return arr;
  }

}