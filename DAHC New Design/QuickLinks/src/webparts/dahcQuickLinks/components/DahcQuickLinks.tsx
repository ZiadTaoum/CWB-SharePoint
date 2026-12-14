import * as React from 'react';
import { IQuickLinkItem, IQuickLinksProps, IQuickLinksState } from './IDahcQuickLinksProps';
import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp";
import "@pnp/sp/presets/all"; // ✅ ضروري حتى يتعرف TypeScript على web.lists
import { ERROR_MAP } from './errors';
import SearchComponent from './SearchComponent';
// import { logToList } from "../services/SpLogger"; // disabled: comment out WebPartLogs writes to avoid 400s
function getParentEnglishUrl1(currentUrl: string): string {
  try {
    const url = new URL(currentUrl);
    let path = url.pathname.replace(/\/+/g, "/"); // normalize slashes

    // Replace Arabic variants with English
    path = path.replace(/\/(arabic|ar-sa|ar|en-us|en)(\/|$)/i, "/English$2");

    // Keep only up to the site folder, just before /SitePages or /Lists or /_layouts
    const cutoff = path.search(/\/(SitePages|Lists|_layouts|_catalogs)\b/i);
    if (cutoff !== -1) {
      path = path.substring(0, cutoff);
    }

    // Remove trailing slash if any
    path = path.replace(/\/$/, "");

    return `${url.origin}${path}`;
  } catch (e) {
    console.warn("getParentEnglishUrl1 failed:", e);
    return currentUrl;
  }
}

export async function submitError(err: any, context: any) {
  const siteRoot = getParentEnglishUrl1(window.location.href);

  try {

    const targetSP: SPFI = spfi(siteRoot).using(SPFx(context));
    const errorCode = err.status || err.code || "999";
    const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

    console.error(`[${errorCode}] ${errorInfo.en}`, err);

    await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
      Title: `Error ${errorCode}`,
      LogType: "Error",
      WebPartName: "QuickLinks",
      Message: errorInfo.en,
      ArabicMessage: errorInfo.ar,
      StackTrace: err.stack || "No stack trace",
      PageUrl: {
        Url: window.location.href,
        Description: document.title,
      },
      Timestamp: new Date(),
      Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
      SubmittedBy: context.pageContext.user.displayName || "Unknown User",
      UserEmail: context.pageContext.user.email || "N/A",
    });

    
  } catch (logErr) {
    console.warn("⚠️ Failed to log error to WebPartLogs:", logErr);
  }
}


function getBaseSiteUrl(siteUrl: string): string {
  try {
    const url = new URL(siteUrl);
    const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);
    const langIndex = pathSegments.findIndex(seg =>
      seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
    );
    const baseSegments = (langIndex !== -1)
      ? pathSegments.slice(0, langIndex)
      : pathSegments;
    const basePath = baseSegments.length > 0
      ? `/${baseSegments.join('/')}`
      : '';
    return `${url.origin}${basePath}`;
  } catch (error) {
    console.error('[getBaseSiteUrl] Error parsing URL:', error);
    return siteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
  }
}

/** Robust JSON fetch to avoid "Unexpected end of JSON input" */
async function safeFetchJson(url: string, init?: RequestInit): Promise<any | null> {
  const res = await fetch(url, {
    credentials: 'same-origin',
    headers: {
      Accept: 'application/json;odata=verbose',
      ...(init?.headers || {})
    },
    ...init
  });

  if (!res.ok) {
    const errText = await res.text().catch(() => '');
    throw new Error(`HTTP ${res.status} ${res.statusText} at ${url}\n${errText.slice(0, 300)}`);
  }

  if (res.status === 204) return null;

  const text = await res.text();
  if (!text || !text.trim()) return null;

  const ct = res.headers.get('Content-Type') || '';
  const looksJson = /application\/json/i.test(ct) || text.trim().startsWith('{') || text.trim().startsWith('[');
  if (!looksJson) {
    throw new Error(`Non-JSON response (Content-Type: ${ct || 'n/a'}) at ${url}`);
  }

  try {
    return JSON.parse(text);
  } catch (e: any) {
    throw new Error(`Bad JSON at ${url}: ${e.message}\nBody: ${text.slice(0, 300)}`);
  }
}

/** Normalize UsersLiked into a Set of lowercased emails (handles Arabic delimiters) */
const normalizeLikedSet = (s?: string) =>
  new Set((s || '')
    .toLowerCase()
    .split(/[;,\s\u060C\u061B]+/)
    .map(x => x.trim())
    .filter(Boolean));

/** Parse LastLikedDate field to get user-specific timestamp 
 * Format: "user1@email.com:2024-01-15T10:30:00;user2@email.com:2024-01-16T14:20:00"
 */
const getUserLastLikedDate = (lastLikedStr?: string, userEmail?: string): number => {
  if (!lastLikedStr || !userEmail) return 0;

  const me = userEmail.trim().toLowerCase();
  const entries = lastLikedStr.split(/[;,\u060C\u061B]+/).map(x => x.trim()).filter(Boolean);

  for (const entry of entries) {
    // Split only on the FIRST colon to separate email from ISO timestamp (which contains colons)
    const colonIndex = entry.indexOf(':');
    if (colonIndex === -1) continue;

    const email = entry.substring(0, colonIndex).trim();
    const timestamp = entry.substring(colonIndex + 1).trim();

    if (email.toLowerCase() === me && timestamp) {
      return new Date(timestamp).getTime();
    }
  }

  return 0;
};

/** Update LastLikedDate field with user-specific timestamp */
const updateUserLastLikedDate = (lastLikedStr: string | undefined, userEmail: string, isLiking: boolean): string => {
  const me = userEmail.trim().toLowerCase();
  const entries = (lastLikedStr || '').split(/[;,\u060C\u061B]+/).map(x => x.trim()).filter(Boolean);

  // Remove existing entry for this user
  const filtered = entries.filter(entry => {
    const colonIndex = entry.indexOf(':');
    if (colonIndex === -1) return true; // Keep malformed entries
    const email = entry.substring(0, colonIndex).trim();
    return email.toLowerCase() !== me;
  });

  // If liking, add new timestamp for this user
  if (isLiking) {
    const now = new Date().toISOString();
    filtered.push(`${me}:${now}`);
  }

  return filtered.join(';');
};

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

/** Convert SharePoint boolean variants ("Yes"/"No", "1"/"0") to actual booleans */
const toBoolean = (value: unknown): boolean | undefined => {
  if (value === undefined || value === null) {
    return undefined;
  }
  if (typeof value === 'boolean') {
    return value;
  }
  if (typeof value === 'number') {
    return value !== 0;
  }
  if (typeof value === 'string') {
    const normalized = value.trim().toLowerCase();
    if (['true', '1', 'yes', 'y', 'on'].includes(normalized)) {
      return true;
    }
    if (['false', '0', 'no', 'n', 'off'].includes(normalized)) {
      return false;
    }
  }
  return undefined;
};

const getItemLink = (item: IQuickLinkItem, isArabicPage: boolean): string => {
  const link = isArabicPage && item.ArabicLink ? item.ArabicLink : item.Link;

  if (typeof link === 'string') {
    return link;
  }

  return link?.Url || '';
};

/** Filter by Show field, then favorites-first (most recently liked first by current user), then order by Order0 field */
const sortItems = (items: IQuickLinkItem[], currentUser: string, enableShowFilter: boolean = true) => {
  const me = (currentUser || '').trim().toLowerCase();

  // FIRST PRIORITY: Filter by Show field - only show items where Show is explicitly true (if enabled)
  const visibleItems = enableShowFilter
    ? items.filter(it => it.Show === true)
    : items;

  const liked: IQuickLinkItem[] = [];
  const others: IQuickLinkItem[] = [];

  for (const it of visibleItems) {
    const likedSet = normalizeLikedSet(it.UsersLiked);
    const isLiked = likedSet.has(me);
    (isLiked ? liked : others).push(it);
  }

  // SECOND PRIORITY for liked items: Most recently liked first (using user-specific LastLikedDate), then by Order0
  // SECOND PRIORITY for others: Order by Order0 field (ascending)
  // Items without Order0 or with null/undefined Order0 go to the end
  const byLastLikedThenOrder = (a: IQuickLinkItem, b: IQuickLinkItem) => {
    // Get user-specific timestamps from LastLikedDate field
    const dateA = getUserLastLikedDate(a.LastLikedDate, me);
    const dateB = getUserLastLikedDate(b.LastLikedDate, me);

    if (dateA !== dateB) {
      return dateB - dateA; // Most recent first
    }

    // If no LastLikedDate difference, fall back to Order0
    const orderA = a.Order0 ?? Number.MAX_SAFE_INTEGER;
    const orderB = b.Order0 ?? Number.MAX_SAFE_INTEGER;
    if (orderA !== orderB) {
      return orderA - orderB;
    }
    // If Order0 is the same, fallback to Title A–Z
    const isArabicPage = /\/arabic(\/|$)/i.test(window.location.pathname);
    const ka = isArabicPage ? (a.ArabicTitle || a.Title || '') : (a.Title || a.ArabicTitle || '');
    const kb = isArabicPage ? (b.ArabicTitle || b.Title || '') : (b.Title || b.ArabicTitle || '');
    return ka.localeCompare(kb, isArabicPage ? 'ar' : 'en', { sensitivity: 'base' });
  };

  const byOrder = (a: IQuickLinkItem, b: IQuickLinkItem) => {
    const orderA = a.Order0 ?? Number.MAX_SAFE_INTEGER;
    const orderB = b.Order0 ?? Number.MAX_SAFE_INTEGER;
    if (orderA !== orderB) {
      return orderA - orderB;
    }
    // If Order0 is the same, fallback to Title A–Z
    const isArabicPage = /\/arabic(\/|$)/i.test(window.location.pathname);
    const ka = isArabicPage ? (a.ArabicTitle || a.Title || '') : (a.Title || a.ArabicTitle || '');
    const kb = isArabicPage ? (b.ArabicTitle || b.Title || '') : (b.Title || b.ArabicTitle || '');
    return ka.localeCompare(kb, isArabicPage ? 'ar' : 'en', { sensitivity: 'base' });
  };

  liked.sort(byLastLikedThenOrder);
  others.sort(byOrder);

  const result = liked.concat(others);

  return result;
};

const QuickLinks: React.FC<IQuickLinksProps> = (props) => {
  // console.log('🚀 QUICKLINKS COMPONENT INITIALIZED:', {
  //   url: window.location.href,
  //   useSecondDesign: props.useSecondDesign,
  //   disablePagination: props.disablePagination,
  //   listName: props.listName
  // });
  const baseSiteUrl = getBaseSiteUrl(props.siteUrl);
  const isArabicPage = /\/arabic(\/|$)/i.test(window.location.pathname);
  const noItemsHtmlMarkup = props.noItemsHtml?.trim() ? props.noItemsHtml : '';
  const [state, setState] = React.useState<IQuickLinksState>({
    userEmail: '',
    items: [],
    searchQuery: '',
    loading: true
  });

  const getVisiblePages = React.useCallback((totalPages: number, current: number): Array<number | 'ellipsis'> => {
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
    pages.add(current - 1);
    pages.add(current);
    pages.add(current + 1);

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
  }, []);

  const rootRef = React.useRef<HTMLDivElement>(null);
  const scrollLockTokenRef = React.useRef(0);

  const lockListingHeight = (): void => {
    const root = rootRef.current;
    if (root) root.style.minHeight = `${root.offsetHeight}px`;
  };

  const releaseListingHeight = (): void => {
    const root = rootRef.current;
    if (root) root.style.minHeight = '';
  };

  const getScrollRegion = (): HTMLElement | null =>
    document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;

  const setScrollTopInstant = (el: HTMLElement | null, top: number): void => {
    if (el) {
      el.scrollTo({ top, behavior: 'instant' as ScrollBehavior });
    } else {
      window.scrollTo({ top, left: 0, behavior: 'instant' as ScrollBehavior });
    }
  };

  const scrollPageToTop = (): void => {
    const token = ++scrollLockTokenRef.current;
    const region = getScrollRegion();
    const startedAt = Date.now();
    const MAX_MS = 1500;
    let lastTs = startedAt;
    let userAborted = false;

    const onUserInput = () => { userAborted = true; };
    window.addEventListener('touchstart', onUserInput, { passive: true });
    window.addEventListener('wheel', onUserInput, { passive: true });

    const finish = (snapToTop: boolean) => {
      window.removeEventListener('touchstart', onUserInput);
      window.removeEventListener('wheel', onUserInput);
      if (snapToTop) {
        setScrollTopInstant(region, 0);
        setScrollTopInstant(null, 0);
      }
      if (token === scrollLockTokenRef.current) releaseListingHeight();
    };

    const step = () => {
      if (token !== scrollLockTokenRef.current) { finish(false); return; }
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

      if (region && regionTop > 1) setScrollTopInstant(region, ease(regionTop));
      if (windowTop > 1) setScrollTopInstant(null, ease(windowTop));

      window.requestAnimationFrame(step);
    };

    window.requestAnimationFrame(step);
  };

  const isMobilePager = (): boolean => {
    return typeof window !== 'undefined' ? window.innerWidth <= 767 : false;
  };

  const getPagerBtnStyle = (): React.CSSProperties => {
    if (isMobilePager()) {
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

  const handlePagerStep = (page: number) => {
    const scrollToTop = isMobilePager();
    if (scrollToTop) lockListingHeight();
    setCurrentPage(page);
    if (scrollToTop) {
      setTimeout(() => {
        scrollPageToTop();
      }, 50);
    }
  };

  /**
   * Get the English site URL based on current site depth
   * - If on /English or /Arabic → read from /English
   * - If on /English/{subsite} or /Arabic/{subsite} → read from /English/{subsite}
   */
  const getParentEnglishUrl = React.useCallback((): string => {
    const currentUrl = props.siteUrl;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex === -1) {
        // No language segment found, fallback to root + /English
        return `${url.origin}/${pathSegments.slice(0, 2).join('/')}/English`;
      }

      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';

      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[QuickLinks] Error parsing URL:', error);
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }, [props.siteUrl]);

  const log = React.useCallback(async (
    level: "Error" | "Warning" | "Info" | "Debug",
    message: string,
    details?: any,
    stack?: string
  ) => {
    // Logging to the WebPartLogs list commented out to avoid REST failures (400).
    // Keep a local console entry for debugging; remove or re-enable when logger is fixed.
    try {
      // const ld = (typeof details === 'string') ? { message: details } : (details || {});
      // console[level === 'Error' ? 'error' : (level === 'Warning' ? 'warn' : 'log')](
      //   `[WebPartLog ${level}] ${message}`,
      //   { ...ld, pageUrl: typeof window !== 'undefined' ? window.location.href : '', userEmail: state.userEmail },
      //   stack
      // );
    } catch {
      //  logging must not break the component
    }
  }, [/* keep deps to silence lint but do not call external logger */]);

  // Always present a sorted view based on the current user
  const viewItems = React.useMemo(
    () => {
      // console.log('🔄 QUICKLINKS VIEWITEMS USEMEMO:', {
      //   itemsCount: state.items.length,
      //   userEmail: state.userEmail,
      //   url: window.location.href,
      //   useSecondDesign: props.useSecondDesign,
      //   disablePagination: props.disablePagination
      // });

      const sorted = sortItems(state.items, state.userEmail, props.enableShowFilter !== false);

      // Client-side search: filter sorted list by current searchQuery
      const q = (state.searchQuery || '').toLowerCase();
      const filtered = q
        ? sorted.filter(i =>
          ((i.Title || '') + ' ' + (i.ArabicTitle || '')).toLowerCase().includes(q)
        )
        : sorted;

      // console.log('📊 QUICKLINKS VIEWITEMS RESULT:', {
      //   originalCount: state.items.length,
      //   filteredCount: filtered.length,
      //   filteredOrder: filtered.map(i => `${i.ID}: ${i.Title}`)
      // });

      return filtered;
    },
    [state.items, state.userEmail, state.searchQuery, props.enableShowFilter]
  );

  const [currentPage, setCurrentPage] = React.useState(1);
  const pageSize = props.pageSize ?? 20;
  const paginationEnabled = props.disablePagination !== true;
  const carouselEnabled = props.enableCarousel === true && paginationEnabled;

  // Carousel-specific settings
  const carouselItemsPerPage = props.carouselItemsPerPage ?? 8;
  const carouselTotalItems = props.carouselTotalItems ?? 0; // 0 means show all items


  /** Load current user and return email */
  const loadCurrentUser = async (): Promise<string> => {
    const englishUrl = getParentEnglishUrl();
    const tryFetch = async (base: string) => {
      const data = await safeFetchJson(`${base}/_api/web/currentuser`);
      return (data?.d?.Email || data?.d?.UserPrincipalName ||'').toLowerCase();
    };
    try {
      const email = await tryFetch(englishUrl);
      setState(prev => ({ ...prev, userEmail: email }));
      await log("Info", "Loaded current user", { email });

      return email;
    } catch (err) {
      setState(prev => ({ ...prev, userEmail: '' }));
      await log("Warning", "Failed to load current user");
      submitError(err, props.context);
      return '';
    }
  };

  /** Normalize item fields from view data (removes trailing dots, normalizes lookup fields) */
  const normalizeItemFields = (item: any): any => {
    const normalized: any = {};

    Object.keys(item).forEach(key => {
      let cleanKey = key;

      // Remove trailing dot from fields like "Date."
      if (cleanKey.endsWith(".")) {
        cleanKey = cleanKey.slice(0, -1);
      }

      // Normalize lookup fields
      if (Array.isArray(item[key])) {
        // Multi-lookup → convert to readable text
        normalized[cleanKey] = item[key].map((v: any) =>
          v.lookupValue || v.Title || v.Name || v.Label || ""
        ).join(", ");
      }
      else if (item[key] && typeof item[key] === "object") {
        // Single lookup object
        normalized[cleanKey] =
          item[key].lookupValue ||
          item[key].Title ||
          item[key].Name ||
          item[key].Label ||
          "";
      }
      else {
        // Normal text / number / boolean / date
        normalized[cleanKey] = item[key];
      }
    });

    return normalized;
  };

  /** Load items (optionally with query) and sort using provided/current user */
  const loadItems = async (query: string = '', currentUser?: string) => {
    try {
      const englishUrl = getParentEnglishUrl();
      setState(prev => ({ ...prev, loading: true }));
      const listTitle = props.listName; // e.g. "Quick Links"
      const pageSize = props.pageSize ?? 20;

      // Fetch a larger set once so client-side pagination + filtering work.
      // Adjust fetchTop if you expect more items (watch list thresholds).
      const fetchTop = Math.max(pageSize * 2, 500);

      let results: IQuickLinkItem[] = [];

      // Track if we successfully loaded from view
      let loadedFromView = false;

      // If a view is selected, load from the view directly using renderListDataAsStream
      if (props.viewName && props.viewName.trim() !== "") {
        try {
          
          const list = props.sp.web.lists.getByTitle(listTitle);
          const view = await list.views.getByTitle(props.viewName)();
          const viewXml = view.ListViewXml;

          // Log view details to debug filtering
          // console.log(`[QuickLinks] View details:`, {
          //   viewTitle: view.Title,
          //   viewId: view.Id,
          //   hasQuery: viewXml?.includes('<Query>'),
          //   viewXmlPreview: viewXml?.substring(0, 500) // First 500 chars
          // });

          

          // Use renderListDataAsStream to fetch the view data (this already applies view filters on server-side)
          const result = await list.renderListDataAsStream({ ViewXml: viewXml });

          // console.log(`[QuickLinks] renderListDataAsStream result:`, {
          //   rowCount: result?.Row?.length || 0,
          //   hasMore: result?.NextHref ? true : false
          // });

          let allItems: any[] = (result?.Row || []).map((row: any) => normalizeItemFields(row));

          // ArabicLink may not be included in the selected view fields. Load it separately
          // so the view's filtering and ordering remain unchanged.
          try {
            const arabicLinks = await list.items.select('ID', 'ArabicLink').top(fetchTop)();
            const arabicLinkById = new Map<number, any>(
              arabicLinks.map((linkItem: any) => [linkItem.ID, linkItem.ArabicLink])
            );
            allItems = allItems.map(item => ({
              ...item,
              ArabicLink: arabicLinkById.get(Number(item.Id || item.ID)) || item.ArabicLink
            }));
          } catch (arabicLinkErr) {
            console.warn('[QuickLinks] ArabicLink could not be loaded for view items; using Link:', arabicLinkErr);
          }

          

          // Ensure numeric ID is available from View results
          allItems = allItems.map(item => {
            // Map view fields to QuickLinkItem format (handle different field name variations)
            const mapped: any = {
              ID: item.Id || item.ID || item["ID."] || Number(item.ID) || Number(item.Id) || 0,
              Title: item.Title || item["Title."] || '',
              ArabicTitle: item.ArabicTitle || item["ArabicTitle."] || '',
              ToolTip: item.ToolTip || item["ToolTip."] || '',
              ArabicToolTip: item.ArabicToolTip || item["ArabicToolTip."] || '',
              Link: item.Link || item["Link."] || '',
              ArabicLink: item.ArabicLink || item["ArabicLink."] || '',
              SVG: item.SVG || item["SVG."] || '',
              UsersLiked: item.UsersLiked || item["UsersLiked."] || '',
              Created: item.Created || item["Created."] || '',
              Order0: item.Order0 !== undefined ? item.Order0 : (item["Order0."] !== undefined ? item["Order0."] : undefined),
              Show: toBoolean(
                item.Show !== undefined ? item.Show : (item["Show."] !== undefined ? item["Show."] : undefined)
              ),
              IsExternal: toBoolean(
                item.IsExternal !== undefined ? item.IsExternal : (item["IsExternal."] !== undefined ? item["IsExternal."] : undefined)
              ),
              LastLikedDate: item.LastLikedDate || item["LastLikedDate."] || ''
            };

            // Handle Link field if it's an object (URL field)
            if (mapped.Link && typeof mapped.Link === 'object') {
              mapped.Link = mapped.Link.Url || mapped.Link.Href || '';
            }

            return mapped;
          });

          results = allItems.filter(item => item.ID > 0); // Filter out invalid items
          loadedFromView = true; // Mark that we successfully loaded from view
          // console.info(`[QuickLinks] Successfully loaded ${results.length} filtered items from view '${props.viewName}' (view filters already applied by SharePoint)`);

        } catch (viewErr: any) {
          console.error('[QuickLinks] Error loading items from view:', viewErr);
          console.error('[QuickLinks] View error details:', {
            viewName: props.viewName,
            listTitle: listTitle,
            error: viewErr?.message,
            stack: viewErr?.stack
          });
          await log("Error", "Failed to load items from view", { viewName: props.viewName, error: viewErr?.message });
          // Fall through to regular API call only if view loading fails
          loadedFromView = false;
        }
      }

      // If no view was used or view loading failed, use the regular API
      if (!loadedFromView) {
        let url = `${englishUrl}/_api/web/lists/getbytitle('${listTitle}')/items` +
          `?$select=ID,Title,ArabicTitle,ToolTip,ArabicToolTip,Link,ArabicLink,SVG,UsersLiked,Created,Order0,Show,IsExternal,LastLikedDate`;

        let filter = '';
        if (query) {
          const safe = query.replace(/'/g, "''");
          filter = `&$filter=substringof('${safe}',Title) or substringof('${safe}',ArabicTitle)`;
        }

        // Always order by Created desc (latest first)
        url += `${filter}&$orderby=Created desc&$top=${fetchTop}`; // fetch larger set for client-side pagination/filtering

        const data = await safeFetchJson(url);
        const rawResults = (data?.d?.results ?? []) as IQuickLinkItem[];
        results = rawResults.map(result => ({
          ...result,
          Show: toBoolean(result.Show),
          IsExternal: toBoolean(result.IsExternal)
        }));
      }

      // FIRST PRIORITY: Filter by Show field - only show items where Show is explicitly true (if enabled)
      const visibleResults = props.enableShowFilter !== false
        ? results.filter(it => toBoolean(it.Show) === true)
        : results;

      const user = (currentUser ?? state.userEmail) || '';
      const me = (user || '').trim().toLowerCase();

      const liked: IQuickLinkItem[] = [];
      const others: IQuickLinkItem[] = [];

      for (const it of visibleResults) {
        const likedSet = normalizeLikedSet(it.UsersLiked);
        if (likedSet.has(me)) liked.push(it); else others.push(it);
      }

      // SECOND PRIORITY: Sort by Order0 field (ascending)
      const byOrder = (a: IQuickLinkItem, b: IQuickLinkItem) => {
        const orderA = a.Order0 ?? Number.MAX_SAFE_INTEGER;
        const orderB = b.Order0 ?? Number.MAX_SAFE_INTEGER;
        return orderA - orderB;
      };

      liked.sort(byOrder);
      others.sort(byOrder);

      // keep the full merged list (capped by fetchTop) so client-side pagination can work
      const merged = liked.concat(others);
      const final = merged.slice(0, fetchTop);
      setState(prev => ({ ...prev, items: final, loading: false }));
      setCurrentPage(1);
      await log("Info", "QuickLinks loaded (backend limited)", { count: final.length, query, pageSize, viewName: props.viewName });

    } catch (err) {
      console.error('loadItems failed:', err);
      await log("Error", "QuickLinks load failed");
      submitError(err, props.context);
      setState(prev => ({ ...prev, items: [], loading: false }));
    }
  };

  /** Like / Dislike toggle with normalization + resort */
  const toggleLike = async (item: IQuickLinkItem) => {
    try {
      
      const englishUrl = getParentEnglishUrl();
      const me = (state.userEmail || '').trim().toLowerCase();
      if (!me) {

        
        await log("Warning", "toggleLike blocked: no current user");
        return;
      }

      const set = normalizeLikedSet(item.UsersLiked);
      const wasLiked = set.has(me);
      const isLiking = !wasLiked;

      if (wasLiked) set.delete(me); else set.add(me);
      const updatedUsersLiked = Array.from(set).join(';');

      // Update LastLikedDate with user-specific timestamp
      const updatedLastLikedDate = updateUserLastLikedDate(item.LastLikedDate, me, isLiking);

      // IMPORTANT: get digest from the same web you write to
      const digestData = await safeFetchJson(`${englishUrl}/_api/contextinfo`, { method: 'POST' });
      const formDigest = digestData?.d?.GetContextWebInformation?.FormDigestValue;

      // Get entity type from the data web
      const listTitle = props.listName; // e.g. "Quick Links"
      const metaData = await safeFetchJson(
        `${englishUrl}/_api/web/lists/getbytitle('${listTitle}')?$select=ListItemEntityTypeFullName`
      );

      await safeFetchJson(
        `${englishUrl}/_api/web/lists/getbytitle('${listTitle}')/items(${item.ID})`,
        {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json;odata=verbose',
            'X-RequestDigest': formDigest,
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          },
          body: JSON.stringify({
            "__metadata": { type: metaData?.d?.ListItemEntityTypeFullName },
            UsersLiked: updatedUsersLiked,
            LastLikedDate: updatedLastLikedDate
          })
        }
      );

      const updatedList = state.items.map(i =>
        i.ID === item.ID
          ? { ...i, UsersLiked: updatedUsersLiked, LastLikedDate: updatedLastLikedDate }
          : i
      );
      const sortedList = sortItems(updatedList, state.userEmail, props.enableShowFilter !== false);
      setState(prev => ({ ...prev, items: sortedList }));
    } catch (err) {
      submitError(err, props.context);
      console.error('toggleLike failed:', err);
    }
  };

  /** Ensure user is known before first load (for proper sorting) */
  React.useEffect(() => {
    void (async () => {
      const email = await loadCurrentUser();
      await loadItems('', email);
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Reload items when viewName or listName changes (but skip initial mount) */
  const isFirstMount = React.useRef(true);
  React.useEffect(() => {
    if (isFirstMount.current) {
      isFirstMount.current = false;
      return;
    }
    void (async () => {
      const email = state.userEmail || await loadCurrentUser();
      if (email) {
        await loadItems('', email);
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [props.viewName, props.listName]);

  // ---- pagination slice (respects disablePagination and carousel settings) ----
  const allItems = viewItems;

  // Apply carousel total items limit if specified
  const limitedItems = carouselEnabled && carouselTotalItems > 0
    ? allItems.slice(0, carouselTotalItems)
    : allItems;

  // Use carousel-specific page size when in carousel mode
  const effectivePageSize = carouselEnabled ? carouselItemsPerPage : pageSize;

  const currentItems = paginationEnabled
    ? limitedItems.slice((currentPage - 1) * effectivePageSize, currentPage * effectivePageSize)
    : limitedItems;
  const totalPages = paginationEnabled ? Math.ceil(limitedItems.length / effectivePageSize) : 1;

  /** Reset to page 1 when carousel settings change */
  React.useEffect(() => {
    setCurrentPage(1);
  }, [carouselItemsPerPage, carouselTotalItems, carouselEnabled]);

  /** Carousel auto-rotation */
  React.useEffect(() => {
    if (!carouselEnabled || !props.carouselAutoRotate || totalPages <= 1) return;

    const intervalMs = (props.carouselInterval ?? 3) * 1000;
    const timer = setInterval(() => {
      setCurrentPage(prev => (prev >= totalPages ? 1 : prev + 1));
    }, intervalMs);

    return () => clearInterval(timer);
  }, [carouselEnabled, props.carouselAutoRotate, props.carouselInterval, totalPages, carouselItemsPerPage, carouselTotalItems]);

  // console.log('🎯 Render preparation:', {
  //   url: window.location.href,
  //   useSecondDesign: props.useSecondDesign,
  //   paginationEnabled: paginationEnabled,
  //   disablePagination: props.disablePagination,
  //   allItemsCount: allItems.length,
  //   currentItemsCount: currentItems.length,
  //   currentPage: currentPage,
  //   totalPages: totalPages,
  //   allItemsOrder: allItems.map(i => `${i.ID}: ${i.Title}`),
  //   currentItemsOrder: currentItems.map(i => `${i.ID}: ${i.Title}`)
  // });

  // ====== RENDER: SECOND DESIGN (exact classes) ======
  if (props.useSecondDesign) {
    // console.log('🎨 Rendering SECOND DESIGN:', {
    //   url: window.location.href,
    //   itemsToRender: currentItems.length,
    //   loading: state.loading,
    //   userEmail: state.userEmail,
    //   itemsOrder: currentItems.map(i => `${i.ID}: ${i.Title}`)
    // });

    const targetList = props.listName || 'Quick Links';
    return (
      <div className={`quick-links-section custom-row-items-${targetList.replace(/\s+/g, '')}`} style={{ flex: 1 }}>
        <div className="quick-links-header">
          <div className="section-title w-100" style={{ marginTop: '0px' }}>
            <div className="main-title">
              <h1 className="hide-ar">Quick Links</h1>
              <h1 className="hide-en">الروابط السريعة</h1>
            </div>
          </div>

          <div className="view-all-section">
            <a href={props.viewAllUrl || '#'} className="view-all-btn d-flex align-items-center hide-ar">
              View All
            </a>
            <a href={props.viewAllUrl || '#'} className="view-all-btn d-flex align-items-center hide-en">
              عرض الكل
            </a>
          </div>
        </div>

        <div className="quick-links-grid">
          {state.loading && <Loader isArabic={isArabicPage} />}
          {!state.loading && limitedItems.length === 0 && noItemsHtmlMarkup && (
            <div
              className="quick-links-no-items-template"
              style={{ gridColumn: '1 / -1', width: '100%' }}
              dangerouslySetInnerHTML={{
                __html: noItemsHtmlMarkup
              }}
            />
          )}
          {!state.loading && currentItems.length > 0 && currentItems.map((item, index) => {
            const liked = normalizeLikedSet(item.UsersLiked).has(state.userEmail);
            const tooltip = isArabicPage ? item.ArabicToolTip : item.ToolTip;

            const linkStr = getItemLink(item, isArabicPage);

            // console.log(`🎯 Rendering item ${index}:`, {
            //   ID: item.ID,
            //   Title: item.Title,
            //   UsersLiked: item.UsersLiked,
            //   liked: liked,
            //   userEmail: state.userEmail,
            //   linkStr: linkStr,
            //   rawLink: item.Link
            // });

            return (
              <div className="quick-link" key={item.ID}>
                <span className="quick-link-icon">
                  <img src={item.SVG || ''} alt="" />
                </span>

                <a
                  href={linkStr || 'javascript:void(0);'}
                  className="quick-link-text hide-ar"
                  style={{ color: '#003366' }}
                  title={tooltip || undefined}
                  target={item.IsExternal ? '_blank' : '_self'}
                  rel={item.IsExternal ? 'noopener noreferrer' : undefined}
                >
                  {item.Title}
                </a>
                <a
                  href={linkStr || 'javascript:void(0);'}
                  className="quick-link-text hide-en"
                  style={{ color: '#003366' }}
                  title={tooltip || undefined}
                  target={item.IsExternal ? '_blank' : '_self'}
                  rel={item.IsExternal ? 'noopener noreferrer' : undefined}
                >
                  {item.ArabicTitle}
                </a>

                {/* hidden span preserved exactly */}
                {/* Commented out to prevent user emails from being exposed in DOM - not needed for React component */}
                {/* <span className="d-none usersLiked" id={`usersLiked${item.ID}`}>{item.UsersLiked}</span> */}

                {props.showFavorites !== false ? (
                  <span className="quick-link-fav" onClick={() => toggleLike(item)}>
                    <svg width="22" height="20" viewBox="0 0 22 20" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
                      <path
                        d="M18 12C19.49 10.54 21 8.79 21 6.5C21 5.04131 20.4205 3.64236 19.3891 2.61091C18.3576 1.57946 16.9587 1 15.5 1C13.74 1 12.5 1.5 11 3C9.5 1.5 8.26 1 6.5 1C5.04131 1 3.64236 1.57946 2.61091 2.61091C1.57946 3.64236 1 5.04131 1 6.5C1 8.8 2.5 10.55 4 12L11 19L18 12Z"
                        stroke="#003366"
                        strokeWidth="1.5"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        fill={liked ? '#32AFFC' : 'none'}
                      />
                    </svg>
                  </span>
                ) : (
                  <>
                    <span className="quick-link-arrow hide-ar">
                      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M8.09524 3L7 4.104L14.8333 12L7 19.896L8.09524 21L16.4762 12.552L17 12L16.4762 11.448L8.09524 3Z" fill="#002F70" />
                      </svg>
                    </span>
                    <span className="quick-link-arrow hide-en">
                      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" style={{ transform: 'scaleX(-1)' }}>
                        <path d="M8.09524 3L7 4.104L14.8333 12L7 19.896L8.09524 21L16.4762 12.552L17 12L16.4762 11.448L8.09524 3Z" fill="#002F70" />
                      </svg>
                    </span>
                  </>
                )}
              </div>
            );
          })}
        </div>

        {/* Carousel Dot Navigation for Second Design */}
        {carouselEnabled && !state.loading && totalPages > 1 && (
          <div className="carousel-dots d-flex justify-content-center align-items-center" style={{ marginTop: '1.8rem', gap: '8px' }}>
            {Array.from({ length: totalPages }, (_, i) => (
              <button
                key={i + 1}
                onClick={() => setCurrentPage(i + 1)}
                style={{
                  width: currentPage === i + 1 ? '10px' : '7px',
                  height: currentPage === i + 1 ? '10px' : '7px',
                  borderRadius: '50%',
                  border: 'none',
                  backgroundColor: currentPage === i + 1 ? '#002F70' : '#DCDCDC',
                  cursor: 'pointer',
                  padding: 0,
                  transition: 'all 0.3s ease'
                }}
                aria-label={`Go to page ${i + 1}`}
                title={`Page ${i + 1}`}
              />
            ))}
          </div>
        )}
      </div>
    );
  }

  // ====== RENDER: DEFAULT DESIGN (with optional pagination + search) ======
  // console.log('🎨 Rendering DEFAULT DESIGN:', {
  //   url: window.location.href,
  //   itemsToRender: currentItems.length,
  //   loading: state.loading,
  //   userEmail: state.userEmail,
  //   itemsOrder: currentItems.map(i => `${i.ID}: ${i.Title}`)
  // });

  const targetList = props.listName || 'Quick Links';
  return (
    <div ref={rootRef} className={`quick-links-section custom-row-items-${targetList.replace(/\s+/g, '')} first-design`} style={{ flex: 1 }}>
      <div className="quick-links-header listing">
        <div className="section-title w-100" style={{ margin: '10px 0' }}>
          <div className="main-title">
            <h1 className="hide-ar">Quick Links</h1>
            <h1 className="hide-en">الروابط السريعة</h1>
          </div>
        </div>

        <div className="d-flex justify-content-between align-items-center">
          {/* search for listing view */}
          <SearchComponent
            searchValue={state.searchQuery}
            onSearchChange={(val) => {
              setState(prev => ({ ...prev, searchQuery: val }));
              // do not call loadItems on change — filtering is client-side now
            }}
            onSearchSubmit={(e) => {
              e.preventDefault();
              setCurrentPage(1);
              // client-side filter in viewItems
            }}
            isArabic={isArabicPage}
            searchIconUrl={baseSiteUrl + `/Assets/DubaiHealth/images/search.svg`}
            placeholder={isArabicPage ? 'ابحث عن...' : 'Search'}
            variant="default"
          />
        </div>
      </div>

      <div className="quick-links-grid">
        {state.loading && (
          <div
            style={{
              gridColumn: '1 / -1',
              minHeight: '300px',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center'
            }}
          >
            <Loader isArabic={isArabicPage} />
          </div>
        )}
        {!state.loading && limitedItems.length === 0 && noItemsHtmlMarkup && (
          <div
            className="quick-links-no-items-template"
            style={{ gridColumn: '1 / -1', width: '100%' }}
            dangerouslySetInnerHTML={{
              __html: noItemsHtmlMarkup
            }}
          />
        )}
        {!state.loading && currentItems.length > 0 && currentItems.map((item, index) => {
          const liked = normalizeLikedSet(item.UsersLiked).has(state.userEmail);
          const tooltip = isArabicPage ? item.ArabicToolTip : item.ToolTip;

          const linkStr = getItemLink(item, isArabicPage);

          // console.log(`🎯 Rendering item ${index}:`, {
          //   ID: item.ID,
          //   Title: item.Title,
          //   UsersLiked: item.UsersLiked,
          //   liked: liked,
          //   userEmail: state.userEmail,
          //   linkStr: linkStr,
          //   rawLink: item.Link
          // });

          return (
            <div className="all-quick-link" key={item.ID}>
              <span className="quick-link-icon">
                <img src={item.SVG || ''} alt="" />
              </span>
              <a
                href={linkStr || 'javascript:void(0)'}
                className="all-quick-link-text hide-ar"
                style={{ color: '#003366' }}
                title={tooltip || undefined}
                target={item.IsExternal ? '_blank' : '_self'}
                rel={item.IsExternal ? 'noopener noreferrer' : undefined}
              >
                {item.Title}
              </a>
              <a
                href={linkStr || 'javascript:void(0)'}
                className="all-quick-link-text hide-en"
                style={{ color: '#003366', textAlign: 'right' }}
                title={tooltip || undefined}
                target={item.IsExternal ? '_blank' : '_self'}
                rel={item.IsExternal ? 'noopener noreferrer' : undefined}
              >
                {item.ArabicTitle}
              </a>
              {/* hidden span preserved exactly */}
              {/* Commented out to prevent user emails from being exposed in DOM - not needed for React component */}
              {/* <span className="d-none usersLiked" id={`usersLiked${item.ID}`}>{item.UsersLiked}</span> */}
              {props.showFavorites !== false ? (
                <span className="quick-link-fav" onClick={() => toggleLike(item)}>
                  <svg width="22" height="20" viewBox="0 0 22 20" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
                    <path
                      d="M18 12C19.49 10.54 21 8.79 21 6.5C21 5.04131 20.4205 3.64236 19.3891 2.61091C18.3576 1.57946 16.9587 1 15.5 1C13.74 1 12.5 1.5 11 3C9.5 1.5 8.26 1 6.5 1C5.04131 1 3.64236 1.57946 2.61091 2.61091C1.57946 3.64236 1 5.04131 1 6.5C1 8.8 2.5 10.55 4 12L11 19L18 12Z"
                      stroke="#003366"
                      strokeWidth="1.5"
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      fill={liked ? '#32AFFC' : 'none'}
                    />
                  </svg>
                </span>
              ) : (
                <>
                  <span className="quick-link-arrow hide-ar">
                    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M8.09524 3L7 4.104L14.8333 12L7 19.896L8.09524 21L16.4762 12.552L17 12L16.4762 11.448L8.09524 3Z" fill="#002F70" />
                    </svg>
                  </span>
                  <span className="quick-link-arrow hide-en">
                    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" style={{ transform: 'scaleX(-1)' }}>
                      <path d="M8.09524 3L7 4.104L14.8333 12L7 19.896L8.09524 21L16.4762 12.552L17 12L16.4762 11.448L8.09524 3Z" fill="#002F70" />
                    </svg>
                  </span>
                </>
              )}
            </div>
          );
        })}
      </div>

      {/* Pagination (only if enabled) */}
      {paginationEnabled && !state.loading && totalPages > 1 && !carouselEnabled && (
        <div className="pagination-controls d-flex justify-content-between " style={{ borderTop: '1px solid #CCD6E0', marginTop: '3rem', paddingTop: '1.8rem' }}>
          <button className="btn mx-1" aria-label={isArabicPage ? 'السابق' : 'Previous'} disabled={currentPage === 1} onClick={() => handlePagerStep(currentPage - 1)}>
            <div className="hide-en d-flex align-items-center dl-pagination__btn dl-pagination__btn--prev" style={getPagerBtnStyle()}>
              <svg style={isMobilePager() ? undefined : { marginLeft: '8px' }} width="10" className={isMobilePager() ? undefined : 'mx-3'} height="19" viewBox="0 0 10 19"><path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" /></svg>
              {!isMobilePager() && 'السابق'}
            </div>
            <div className="hide-ar d-flex align-items-center dl-pagination__btn dl-pagination__btn--prev" style={getPagerBtnStyle()}>
              <svg style={isMobilePager() ? undefined : { marginLeft: '8px' }} width="10" className={isMobilePager() ? undefined : 'mx-3'} height="19" viewBox="0 0 10 19"><path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" /></svg>
              {!isMobilePager() && 'Previous'}
            </div>
          </button>

          {isMobilePager() ? (
            <div
              className="d-flex align-items-center justify-content-center"
              style={{ color: '#002F70', fontWeight: 700, fontSize: '16px', whiteSpace: 'nowrap', flex: '1 1 auto' }}
            >
              {isArabicPage ? `صفحة ${currentPage} من ${totalPages}` : `Page ${currentPage} of ${totalPages}`}
            </div>
          ) : (
            <div className="d-flex align-items-center">
              {getVisiblePages(totalPages, currentPage).map((page, index) => (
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
                    onClick={() => setCurrentPage(page)}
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

          <button className="btn mx-1" aria-label={isArabicPage ? 'التالي' : 'Next'} disabled={currentPage === totalPages} onClick={() => handlePagerStep(currentPage + 1)}>
            <div className="hide-ar d-flex align-items-center dl-pagination__btn dl-pagination__btn--next" style={getPagerBtnStyle()}>
              {!isMobilePager() && 'Next'}
              <svg style={isMobilePager() ? undefined : { marginRight: '8px' }} className={isMobilePager() ? undefined : 'mx-3'} width="10" height="19" viewBox="0 0 10 19"><path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" /></svg>
            </div>
            <div className="hide-en d-flex align-items-center dl-pagination__btn dl-pagination__btn--next" style={getPagerBtnStyle()}>
              {!isMobilePager() && 'التالي'}
              <svg style={isMobilePager() ? undefined : { marginRight: '8px' }} width="10" className={isMobilePager() ? undefined : 'mx-3'} height="19" viewBox="0 0 10 19"><path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" /></svg>
            </div>
          </button>
        </div>
      )}

      {/* Carousel Dot Navigation */}
      {carouselEnabled && !state.loading && totalPages > 1 && (
        <div className="carousel-dots d-flex justify-content-center align-items-center" style={{ marginTop: '1.8rem', gap: '8px' }}>
          {Array.from({ length: totalPages }, (_, i) => (
            <button
              key={i + 1}
              onClick={() => setCurrentPage(i + 1)}
              style={{
                width: currentPage === i + 1 ? '10px' : '7px',
                height: currentPage === i + 1 ? '10px' : '7px',
                borderRadius: '50%',
                border: 'none',
                backgroundColor: currentPage === i + 1 ? '#002F70' : '#DCDCDC',
                cursor: 'pointer',
                padding: 0,
                transition: 'all 0.3s ease'
              }}
              aria-label={`Go to page ${i + 1}`}
              title={`Page ${i + 1}`}
            />
          ))}
        </div>
      )}
    </div>
  );
};

export default QuickLinks;