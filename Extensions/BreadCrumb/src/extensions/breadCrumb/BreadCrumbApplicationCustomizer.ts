// BreadCrumbApplicationCustomizer.ts
import { BaseApplicationCustomizer } from "@microsoft/sp-application-base";
import * as DOMPurifyModule from "dompurify";

type DOMPurifyModuleWithDefault = typeof DOMPurifyModule & {
  default?: typeof DOMPurifyModule;
};

const DOMPurify =
  (DOMPurifyModule as DOMPurifyModuleWithDefault).default ||
  DOMPurifyModule;

export interface IBreadCrumbApplicationCustomizerProperties {}

export default class BreadCrumbApplicationCustomizer extends BaseApplicationCustomizer<IBreadCrumbApplicationCustomizerProperties> {
  private _isInitialized: boolean = false;
  private _defaultPage: string | null = null;
  private _defaultPagePromise: Promise<string> | null = null;
  private _availablePages: string[] = [];
  private _siteInfo: {
    siteName: string;
    isArabic: boolean;
    language: string;
  } | null = null;
  private _subsiteTitle: string | null = null;
  private _subsiteTitlePromise: Promise<string> | null = null;
  private _renderAttempts: number = 0;
  private _maxRenderAttempts: number = 10;
  private _observer: MutationObserver | null = null;
  private _retryTimeout: number | null = null;
  private _cachedPages: any[] | null = null;
  private _cachedPagesPromise: Promise<any[]> | null = null;

  private _log(...args: unknown[]): void {
    // console.log(...args);
  }

  private _warn(...args: unknown[]): void {
    // console.warn(...args);
  }

  private _error(...args: unknown[]): void {
    // console.error(...args);
  }

  private _info(...args: unknown[]): void {
    // console.info(...args);
  }

  // Dynamic site detection following patterns from other webparts
  private _getCurrentSiteInfo(): {
    siteName: string;
    isArabic: boolean;
    language: string;
  } {
    if (this._siteInfo) {
      return this._siteInfo;
    }

    const currentPath = window.location.pathname.toLowerCase();

    // Extract site name from URL (e.g., /sites/DubaiHealth/English -> DubaiHealth)
    const siteMatch = currentPath.match(/\/sites\/([^/]+)/);
    const siteName = siteMatch ? siteMatch[1] : "DubaiHealth"; // fallback to DubaiHealth

    // Determine if Arabic site using the same pattern as NotificationCenter
    const currentUrl = this.context.pageContext.site.absoluteUrl.toLowerCase();
    const pageUrl = window.location.href.toLowerCase();

    let isArabic = false;
    if (currentUrl.includes("/arabic") || pageUrl.includes("/arabic")) {
      isArabic = true;
    }

    const language = isArabic ? "Arabic" : "English";

    this._siteInfo = { siteName, isArabic, language };
    this._log("Detected site info:", this._siteInfo);

    return this._siteInfo;
  }

  // Build dynamic URLs using the same pattern as pnpjsConfig.ts
  // private _getSiteUrl(): string {
  //   const { siteName, language } = this._getCurrentSiteInfo();
  //   return `/sites/${siteName}/${language}`;
  // }

  private _getSitePagesUrl(): string {
    // Use the web serverRelativeUrl to get current subsite/site URL
    const webRel = (
      this.context.pageContext.web.serverRelativeUrl || ""
    ).replace(/\/$/, "");
    return `${webRel}/SitePages`;
  }

  private _getDefaultHomePage(): string {
    // Use the web serverRelativeUrl to point to current subsite/site home
    const webRel = (
      this.context.pageContext.web.serverRelativeUrl || ""
    ).replace(/\/$/, "");

    const welcomePage = (this._defaultPage || "SitePages/Home.aspx").replace(
      /^\//,
      ""
    );

    return `${webRel}/${welcomePage}`;
  }

  private _getHomeUrl(): string {
    // Point to current site's home page (current subsite or root language site)
    return this._getDefaultHomePage();
  }

  private _getRootLanguageHomeUrl(): string {
    const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, "");
    return `${rootLanguageSiteUrl}/SitePages/Home.aspx`;
  }

  // Get current subsite name from URL
  // Returns empty string if on root language site (e.g., /English or /Arabic) or if path is a SharePoint system path
  private _getCurrentSubsiteName(): string {
    const webRelUrl = this.context.pageContext.web.serverRelativeUrl;

    // SharePoint system paths that should not be considered as subsites
    const systemPaths = [
      "sitepages",
      "_layouts",
      "_catalogs",
      "_api",
      "_vti_bin",
      "style library",
      "siteassets",
      "images",
    ];

    // Check if we're at the root language web by comparing serverRelativeUrl
    // Root language web would be like: /sites/{siteName}/{language}
    // Subsite would be like: /sites/{siteName}/{language}/{subsite}
    const rootLanguagePattern = /\/sites\/[^/]+\/(English|Arabic)$/i;
    if (rootLanguagePattern.test(webRelUrl)) {
      // We're at the root language site, no subsite
      return "";
    }

    // Extract subsite from web's serverRelativeUrl
    // Pattern: /sites/{siteName}/{language}/{subsite}/...
    const match = webRelUrl.match(/\/sites\/[^/]+\/(English|Arabic)\/([^/]+)/i);
    if (match && match[2]) {
      const potentialSubsite = match[2].toLowerCase();
      // Exclude system paths
      if (!systemPaths.includes(potentialSubsite)) {
        return match[2]; // Return with original case
      }
    }

    return "";
  }

  // Fetch current subsite title from SharePoint REST API
  private _getSubsiteTitle(): Promise<string> {
    if (this._subsiteTitle !== null) {
      return Promise.resolve(this._subsiteTitle);
    }

    if (this._subsiteTitlePromise) {
      return this._subsiteTitlePromise;
    }

    this._subsiteTitlePromise = this._loadSubsiteTitle();
    return this._subsiteTitlePromise;
  }

  private async _loadSubsiteTitle(): Promise<string> {
    try {
      // Use the current web's absolute URL to construct the API endpoint
      const webAbsoluteUrl = this.context.pageContext.web.absoluteUrl;

      // Use current web's REST API to get title
      const apiUrl = `${webAbsoluteUrl}/_api/web/Title`;

      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
      });

      if (response.ok) {
        const data = await response.json();
        if (data.d && data.d.Title) {
          this._subsiteTitle = data.d.Title;
          this._log("Fetched subsite title:", this._subsiteTitle);
          return this._subsiteTitle;
        }
      }
    } catch (error) {
      this._log("Could not fetch subsite title:", error);
    }

    // Fallback: use subsite name from URL
    const subsiteName = this._getCurrentSubsiteName();
    this._subsiteTitle = subsiteName || "";
    return this._subsiteTitle;
  }

  // Dynamically detect the default page by checking SharePoint site settings
  private _detectDefaultPage(): Promise<string> {
    if (this._defaultPage) {
      return Promise.resolve(this._defaultPage);
    }

    if (this._defaultPagePromise) {
      return this._defaultPagePromise;
    }

    this._defaultPagePromise = this._loadDefaultPage();
    return this._defaultPagePromise;
  }

  private async _loadDefaultPage(): Promise<string> {
    try {
      const webUrl = this.context.pageContext.web.absoluteUrl;

      // Get the site's welcome page (default page)
      const apiUrl = `${webUrl}/_api/web/RootFolder/WelcomePage`;

      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
      });

      if (response.ok) {
        const data = await response.json();
        if (data.d && data.d.WelcomePage) {
          this._defaultPage = data.d.WelcomePage;
          this._log("Detected default page:", this._defaultPage);
          return this._defaultPage;
        }
      }
    } catch (error) {
      this._log("Could not detect default page, using fallback:", error);
    }

    // Fallback to common default pages
    this._defaultPage = "SitePages/Home.aspx";
    return this._defaultPage;
  }

  // Dynamically detect available pages in the site
  private async _detectAvailablePages(): Promise<string[]> {
    if (this._availablePages.length > 0) {
      return this._availablePages;
    }

    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const siteUrl = tenantUrl;

      // Get all pages from SitePages library
      const apiUrl = `${siteUrl}/_api/web/lists/getbytitle('Site Pages')/items?$select=FileLeafRef&$top=100`;

      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
      });

      if (response.ok) {
        const data = await response.json();
        if (data.d && data.d.results) {
          this._availablePages = data.d.results.map(
            (item: { FileLeafRef: string }) => item.FileLeafRef
          );
          this._log("Detected available pages:", this._availablePages);
          return this._availablePages;
        }
      }
    } catch (error) {
      this._log("Could not detect available pages:", error);
    }

    return [];
  }

  // Automatically detect page type based on URL patterns and available pages
  private _detectPageType(url: string): {
    type: string;
    parentPage?: string;
    label?: string;
  } {
    const currentPath = url.toLowerCase();
    const fileName = currentPath.split("/").pop() || "";

    // Pattern 1: Details pages (e.g., NewsDetails.aspx, EventDetails.aspx)
    const detailsMatch = fileName.match(/^(\w+)details\.aspx$/);
    if (detailsMatch) {
      const baseType = detailsMatch[1];
      const listingPage = `${
        baseType.charAt(0).toUpperCase() + baseType.slice(1)
      }Listing.aspx`;
      return {
        type: "details",
        parentPage: listingPage,
        label: this._isArabicSite()
          ? this._getArabicLabel(baseType)
          : baseType.charAt(0).toUpperCase() + baseType.slice(1),
      };
    }

    // Pattern 2: Listing pages (e.g., NewsListing.aspx, EventsListing.aspx)
    const listingMatch = fileName.match(/^(\w+)listing\.aspx$/);
    if (listingMatch) {
      const baseType = listingMatch[1];
      return {
        type: "listing",
        label: this._isArabicSite()
          ? this._getArabicLabel(baseType)
          : baseType.charAt(0).toUpperCase() + baseType.slice(1),
      };
    }

    // Pattern 3: Other pages
    return {
      type: "other",
      label: this._isArabicSite() ? "الصفحة الحالية" : "Current Page",
    };
  }

  // Helper method to get Arabic labels for common page types
  private _getArabicLabel(baseType: string): string {
    const arabicLabels: { [key: string]: string } = {
      news: "الأخبار",
      event: "الأحداث",
      events: "الأحداث",
      announcement: "الإعلانات",
      announcements: "الإعلانات",
      offer: "العروض",
      offers: "العروض",
      survey: "الاستطلاعات",
      surveys: "الاستطلاعات",
      service: "الخدمات",
      services: "الخدمات",
    };

    return (
      arabicLabels[baseType.toLowerCase()] ||
      baseType.charAt(0).toUpperCase() + baseType.slice(1)
    );
  }

  private _lastUrl: string = '';
  private _breadcrumbElement: HTMLElement | null = null;
  private _shouldRenderCache: { url: string; result: boolean } | null = null;
  private _itemLoadedRenderTimeout: number | null = null;
  private _suppressRenderUntilNavigationMs: number = 0;

  public async onInit(): Promise<void> {
    this._log("🍞🍞🍞 BREADCRUMB EXTENSION IS LOADED AND RUNNING 🍞🍞🍞");
    this._log("Current URL:", window.location.href);
    this._log("Current Pathname:", window.location.pathname);

    // ✅ Hook into SharePoint navigation events (like HeaderFooter extension)
    this.context.application.navigatedEvent.add(this, () => {
      this._log("🔄 Breadcrumb: Navigation detected, updating breadcrumb...");
      this._handleNavigationUpdate();
    });

    // Listen for GenericItemsDetails item loaded event
    // Use debouncing to prevent multiple rapid re-renders when isArabic settles
    window.addEventListener('genericItemsDetailsLoaded', () => {
      this._log("🔄 Breadcrumb: GenericItemsDetails item loaded, updating breadcrumb...");
      if (this._itemLoadedRenderTimeout !== null) {
        clearTimeout(this._itemLoadedRenderTimeout);
      }
      this._itemLoadedRenderTimeout = window.setTimeout(() => {
        this._itemLoadedRenderTimeout = null;
        if (this._isInitialized) {
          void this._renderBreadcrumb();
        }
      }, 400);
    });

    // ✅ Check if page is loaded in an iframe - skip rendering if so
    const urlParams = new URLSearchParams(window.location.search);
    if (urlParams.get("inIframe") === "true") {
      this._log("⚠️ BreadCrumb extension skipped - page loaded in iframe");
      return Promise.resolve();
    }

    // Store initial URL
    this._lastUrl = window.location.href;

    // Setup DOM observer to watch for header/canvas elements
    this._setupDOMObserver();

    // Initial check for elements
    this._checkForBreadcrumbTarget();

    return Promise.resolve();
  }

  /**
   * Setup DOM observer to watch for header/canvas elements (like HeaderFooter extension)
   */
  private _setupDOMObserver(): void {
    // Observe for header/canvas so we can inject breadcrumb when available
    this._observer = new MutationObserver(this._checkForBreadcrumbTarget.bind(this));
    this._observer.observe(document.body, { childList: true, subtree: true });
  }

  /**
   * Check for breadcrumb target elements and render if needed (like HeaderFooter's _checkForSPCanvas)
   */
  private _checkForBreadcrumbTarget(): void {
    // First, try to find the custom header
    const header = document.querySelector(".custom-header-container");
    // If no custom header, look for SPCanvas-canvas
    const spCanvas = document.querySelector(".SPCanvas-canvas");

    if (!header && !spCanvas) {
      return; // Target elements not found yet
    }

    // Check if breadcrumb is properly attached
    const breadcrumbContainer = document.getElementById("breadcrumb-container");
    const isBreadcrumbAttached = 
      (header && breadcrumbContainer && header.parentElement?.contains(breadcrumbContainer)) ||
      (spCanvas && breadcrumbContainer && spCanvas.parentElement?.contains(breadcrumbContainer));

    // If already initialized and properly attached, skip re-rendering
    if (this._isInitialized && isBreadcrumbAttached && breadcrumbContainer) {
      this._log('✅ [Breadcrumb] Breadcrumb already properly attached, skipping render');
      return;
    }

    // If elements exist but breadcrumb is not properly attached, we need to re-render
    if (this._isInitialized && !isBreadcrumbAttached) {
      this._log('🔄 [Breadcrumb] Breadcrumb exists but not properly attached, re-rendering');
      this._isInitialized = false; // Reset flag to allow re-rendering
      // Remove old breadcrumb if it exists
      if (breadcrumbContainer) {
        breadcrumbContainer.remove();
      }
    }

    // Check if we should render (not on homepage)
    void this._shouldRenderBreadcrumb().then((shouldRender) => {
      if (!shouldRender) {
        return; // Don't render on homepage
      }

      // Render breadcrumb
      if (!this._isInitialized) {
        this._log('✅ [Breadcrumb] Target elements found, injecting breadcrumb');
        
        // Stop the observer since we found what we need
        if (this._observer) {
          this._observer.disconnect();
          this._observer = null;
        }

        // Remove old breadcrumb if it exists
        if (breadcrumbContainer) {
          breadcrumbContainer.remove();
        }

        // Render breadcrumb
        void this._renderBreadcrumb();
      }
    });
  }

  /**
   * Check if breadcrumb should be rendered (not on homepage)
   */
  private async _shouldRenderBreadcrumb(): Promise<boolean> {
    // Clean URL by removing ? and # - use pathname instead of full href
    const cleanUrl = window.location.pathname.toLowerCase().split(/[?#]/)[0];
    const subsiteName = this._getCurrentSubsiteName();
    const isInWorkspace = !!(subsiteName && subsiteName.length > 0);
    
    // Check cache to avoid repeated checks and logs for the same URL
    if (this._shouldRenderCache && this._shouldRenderCache.url === cleanUrl) {
      return this._shouldRenderCache.result;
    }
    
    // ✅ FIRST: Synchronously check for SharePoint system pages (before async operations)
    // This prevents breadcrumb from briefly appearing on system pages like "site contents"
    const systemPathPatterns = [
      '/_layouts/',
      '/_catalogs/',
      '/_api/',
      '/_vti_bin/',
      '/lists/',
      '/siteassets/',
      '/images/',
      '/style library/',
      '/viewlsts.aspx', // Site Contents page
      '/settings.aspx',
      '/people.aspx',
      '/recyclebin.aspx',
      '/userdisp.aspx',
      '/siteadmin.aspx'
    ];
    
    const isSystemPage = systemPathPatterns.some(pattern => cleanUrl.includes(pattern));
    if (isSystemPage) {
      // Only log once per URL
      if (!this._shouldRenderCache || this._shouldRenderCache.url !== cleanUrl) {
        this._log("❌ [Breadcrumb] Skipped on system page:", cleanUrl);
      }
      this._shouldRenderCache = { url: cleanUrl, result: false };
      return false;
    }
    
    // Detect default page dynamically
    const defaultPage = await this._detectDefaultPage();
    const defaultPageFileName = (defaultPage || "")
      .toLowerCase()
      .split("/")
      .pop() || "";
    const currentFileName = cleanUrl.split("/").pop() || "";

    // Skip breadcrumb on default page
    const isHomePage =
      currentFileName === defaultPageFileName ||
      currentFileName === "home.aspx" ||
      currentFileName === "default.aspx";

    if (isHomePage && !isInWorkspace) {
      // Only log once per URL
      if (!this._shouldRenderCache || this._shouldRenderCache.url !== cleanUrl) {
        this._log("❌ [Breadcrumb] Skipped on default page:", defaultPage);
      }
      this._shouldRenderCache = { url: cleanUrl, result: false };
      return false;
    }

    this._shouldRenderCache = { url: cleanUrl, result: true };
    return true;
  }

  /**
   * Handle navigation updates - re-render if elements are missing (like HeaderFooter)
   */
  private _handleNavigationUpdate(): void {
    const currentUrl = window.location.href;

    if (currentUrl === this._lastUrl) {
      return; // No actual navigation occurred
    }

    this._log('🔄 [Breadcrumb] URL changed from', this._lastUrl, 'to', currentUrl);
    this._lastUrl = currentUrl;
    this._suppressRenderUntilNavigationMs = 0;

    // Reset cached data to force fresh detection
    this._siteInfo = null;
    this._defaultPage = null;
    this._defaultPagePromise = null;
    this._availablePages = [];
    this._subsiteTitle = null;
    this._subsiteTitlePromise = null;
    this._cachedPages = null;
    this._cachedPagesPromise = null; // Clear cached pages and in-flight requests on navigation
    this._shouldRenderCache = null; // Clear render cache to re-check for new URL

    // Check if breadcrumb still exists in the DOM
    const header = document.querySelector(".custom-header-container");
    const spCanvas = document.querySelector(".SPCanvas-canvas");
    const breadcrumbContainer = document.getElementById("breadcrumb-container");
    
    const isBreadcrumbAttached = 
      (header && breadcrumbContainer && header.parentElement?.contains(breadcrumbContainer)) ||
      (spCanvas && breadcrumbContainer && spCanvas.parentElement?.contains(breadcrumbContainer));

    // Check if we're on homepage
    void this._shouldRenderBreadcrumb().then((shouldRender) => {
      if (!shouldRender) {
        // Hide breadcrumb on homepage
        if (breadcrumbContainer) {
          this._log('🔄 [Breadcrumb] Navigation detected homepage, hiding breadcrumb');
          breadcrumbContainer.remove();
          this._breadcrumbElement = null;
          this._isInitialized = false;
        }
        return;
      }

      if (!isBreadcrumbAttached || !breadcrumbContainer) {
        this._log('⚠️ [Breadcrumb] Breadcrumb missing after navigation, re-rendering');
        
        // Clean up
        if (breadcrumbContainer) {
          breadcrumbContainer.remove();
        }
        this._breadcrumbElement = null;
        this._isInitialized = false;

        // Disconnect and restart observer
        if (this._observer) {
          this._observer.disconnect();
          this._observer = null;
        }

        this._setupDOMObserver();

        // Trigger immediate re-check
        this._checkForBreadcrumbTarget();
        return;
      }

      // Breadcrumb is still attached, just update it
      this._log('🔄 [Breadcrumb] Breadcrumb still attached, updating content');
      void this._renderBreadcrumb();
    });
  }

  private _cleanup(): void {
    // Clear retry timeout
    if (this._retryTimeout !== null) {
      clearTimeout(this._retryTimeout);
      this._retryTimeout = null;
    }

    // Disconnect observer
    if (this._observer) {
      this._observer.disconnect();
      this._observer = null;
    }

    document.removeEventListener(
      "click",
      this._handleBreadcrumbNewTabClick,
      true
    );
    // Clear fallback timeout
    if ((this as any)._fallbackTimeout) {
      clearTimeout((this as any)._fallbackTimeout);
      (this as any)._fallbackTimeout = null;
    }
  }

  private async _renderBreadcrumb(): Promise<void> {
    if (
      this._suppressRenderUntilNavigationMs > Date.now() &&
      window.location.href === this._lastUrl
    ) {
      this._log('⏳ [Breadcrumb] Skipping render while waiting for breadcrumb navigation to settle');
      return;
    }

    this._log("🎨 _renderBreadcrumb() called");
    let container = document.getElementById("breadcrumb-container");

    if (!container) {
      this._log("Creating new breadcrumb container");
      container = document.createElement("div");
      container.id = "breadcrumb-container";

      // Try to inject below custom header first
      const customHeader = document.querySelector(".custom-header-container");

      if (customHeader && customHeader.parentElement) {
        this._log("📍 Injecting breadcrumb below custom header");
        customHeader.parentElement.insertBefore(
          container,
          customHeader.nextSibling
        );
      } else {
        // If no custom header, inject above SPCanvas-canvas
        const spCanvas = document.querySelector(".SPCanvas-canvas");

        if (spCanvas && spCanvas.parentElement) {
          this._log("📍 Injecting breadcrumb above SPCanvas-canvas");
          spCanvas.parentElement.insertBefore(container, spCanvas);
        } else {
          // Fallback: inject at the beginning of body
          this._log(
            "📍 Injecting breadcrumb at beginning of body (fallback)"
          );
          document.body.insertBefore(container, document.body.firstChild);
        }
      }

      // Delegated click listener: when a breadcrumb link is clicked we wait a short
      // time (allowing client-side routing to update the URL/state) and then
      // re-render the breadcrumb so it reflects the new page immediately.
      container.addEventListener("click", (ev: Event) => {
        try {
          const mouseEv = ev as MouseEvent;
          // Skip optimistic trim when opening in a new tab (Ctrl/Meta/middle-click)
          if (mouseEv.ctrlKey || mouseEv.metaKey || mouseEv.button === 1) {
            return;
          }
          const target = ev.target as HTMLElement;
          const anchor =
            target &&
            (target.closest
              ? (target.closest("a") as HTMLAnchorElement)
              : null);
          if (
            anchor &&
            anchor.href &&
            anchor.pathname &&
            anchor.pathname.toLowerCase().includes("/sitepages/")
          ) {
            this._applyOptimisticTrim(anchor);
          }
        } catch {
          // ignore
        }
      });

      document.addEventListener(
        "click",
        this._handleBreadcrumbNewTabClick,
        true
      );
    } else {
      this._log("Breadcrumb container already exists, updating content");
    }

    const breadcrumbHtml = await this._getBreadcrumbHtml();
    const sanitizedBreadcrumbHtml = DOMPurify.sanitize(breadcrumbHtml);
    const parsedBreadcrumb = new DOMParser().parseFromString(
      sanitizedBreadcrumbHtml,
      "text/html"
    );

    while (container.firstChild) {
      container.removeChild(container.firstChild);
    }

    while (parsedBreadcrumb.body.firstChild) {
      container.appendChild(parsedBreadcrumb.body.firstChild);
    }

    // Store reference and mark as initialized (like HeaderFooter extension)
    this._breadcrumbElement = container;
    this._isInitialized = true;
    this._log('✅ [Breadcrumb] Breadcrumb rendered and initialized');
    this._log("✅ Breadcrumb HTML rendered successfully");
    this._log("Breadcrumb container element:", container);
  }

  // Capture-phase click handler: intercepts Ctrl/Meta/middle clicks on breadcrumb links
  // before SharePoint's SPA router sees them, preventing the current page from navigating.
  private _handleBreadcrumbNewTabClick = (ev: Event): void => {
    try {
      const mouseEv = ev as MouseEvent;
      if (!mouseEv.ctrlKey && !mouseEv.metaKey && mouseEv.button !== 1) {
        return;
      }
      const target = ev.target as HTMLElement | null;
      if (!target) return;
      const anchor = (target.closest &&
        target.closest("#breadcrumb-container a.breadcrumb-link")) as HTMLAnchorElement | null;
      if (!anchor || !anchor.href) return;

      // Stop SharePoint's router from seeing this click (prevents current-page navigation)
      ev.stopPropagation();
      // Prevent browser default (we open manually below)
      ev.preventDefault();
      // Open the link in a new tab
      window.open(anchor.href, "_blank", "noopener,noreferrer");
    } catch {
      // ignore
    }
  };

  private _applyOptimisticTrim(anchor: HTMLAnchorElement): void {
    this._suppressRenderUntilNavigationMs = Date.now() + 1200;

    const breadcrumbTrack = anchor.closest(
      ".d-flex.align-items-center.gap-3"
    ) as HTMLElement | null;
    if (!breadcrumbTrack) {
      return;
    }

    const nodes = Array.from(breadcrumbTrack.children);
    const clickedIndex = nodes.indexOf(anchor);
    if (clickedIndex < 0) {
      return;
    }

    for (let i = nodes.length - 1; i > clickedIndex; i--) {
      nodes[i].remove();
    }

    // Keep anchor in place so native navigation still happens.
    // We only make it look like current item during the transition.
    anchor.classList.add("current");

    const lastChild = breadcrumbTrack.lastElementChild;
    if (
      lastChild &&
      lastChild.tagName.toLowerCase() === "svg" &&
      lastChild.classList.contains("arrow")
    ) {
      lastChild.remove();
    }
  }

  private _isRtl(): boolean {
    return (
      (document?.documentElement?.dir || "").toLowerCase() === "rtl" ||
      window.location.pathname.toLowerCase().includes("/arabic")
    );
  }

  private _isArabicSite(): boolean {
    return (
      window.location.pathname.toLowerCase().includes("/arabic") ||
      this._isRtl()
    );
  }

  // private _getHomeUrl(): string {
  //   // keep single source for computed home URL
  //   return this._getDefaultHomePage();
  // }

  private async _getBreadcrumbHtml(): Promise<string> {
    this._log("=== Rendering Breadcrumb ===");
    this._log("Current URL:", window.location.href);
    this._log("URL pathname:", window.location.pathname);
    this._log("URL search params:", window.location.search);

    // Get tenant URL for dynamic asset paths
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const homeIconUrl = `${tenantUrl}/Assets/DubaiHealth/images/BreadcrumbHomeIcon.svg`;

    // Page title will be determined based on whether it's a detail page or normal page

    // Get subsite title (will use cached value if available)
    const subsiteTitle = await this._getSubsiteTitle();
    const subsiteName = this._getCurrentSubsiteName();
    const subsiteDisplayName = subsiteTitle || subsiteName;

    // Only show subsite level if we're actually in a subsite (not at root language site)
    const showSubsiteLevel = subsiteName && subsiteName.length > 0;
    const defaultPage = await this._detectDefaultPage();
    const defaultPageFileName = (defaultPage || "")
      .toLowerCase()
      .split("/")
      .pop() || "";

    const subsiteHomeUrl = showSubsiteLevel ? this._getDefaultHomePage() : "";

    const homeHref = showSubsiteLevel ? this._getRootLanguageHomeUrl() : this._getHomeUrl();
    const currentFileName = window.location.pathname
      .toLowerCase()
      .split(/[?#]/)[0]
      .split("/")
      .pop() || "";
    const isWorkspaceHomePage =
      showSubsiteLevel &&
      (currentFileName === defaultPageFileName ||
        currentFileName === "home.aspx" ||
        currentFileName === "default.aspx");

    const urlParams = new URLSearchParams(window.location.search);
    const customId = urlParams.get("CustomID");
    const jobId = urlParams.get("JobID");
    const jobAppId = urlParams.get("JobApp");
    const currentPath = window.location.pathname.toLowerCase();

    let breadcrumbItems = "";
    let finalPageTitle = "";

    // Check if this is EvaluationForm page coming from JobApplicants (has JobApp parameter)
    if (currentPath.includes("/admin/managecareer/") && currentFileName === "evaluationform.aspx" && jobAppId) {
      // Special handling for EvaluationForm from JobApplicants: Home > Manage Career > Manage Vacancies > JobTitle > Job Applicants > Evaluation Form
      const jobTitle = await this._fetchJobTitle(jobAppId);
      const isArabic = this._isArabicSite();
      const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, '');
      
      breadcrumbItems = `
        <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
          <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
        </a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/Home.aspx" class="breadcrumb-link">${isArabic ? "إدارة الوظائف" : "Manage Career"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/ManageVacancies.aspx" class="breadcrumb-link">${isArabic ? "إدارة الشواغر" : "Manage Vacancies"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/JobDetails.aspx?JobID=${jobAppId}" class="breadcrumb-link">${jobTitle || (isArabic ? "الوظيفة" : "Job")}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/JobApplicants.aspx?JobID=${jobAppId}" class="breadcrumb-link">${isArabic ? "المتقدمون للوظيفة" : "Job Applicants"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <span class="current">${isArabic ? "نموذج التقييم" : "Evaluation Form"}</span>
      `;
      finalPageTitle = isArabic ? "نموذج التقييم" : "Evaluation Form";
    } else if (currentPath.includes("/admin/managecareer/") && currentFileName === "jobapplicants.aspx" && jobId) {
      // Special handling for JobApplicants page: Home > Manage Career > Manage Vacancies > JobTitle > Job Applicants
      const jobTitle = await this._fetchJobTitle(jobId);
      const isArabic = this._isArabicSite();
      
      // Get the root language site URL (e.g., /sites/Dev-DubaiHealth/English)
      const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, '');
      
      breadcrumbItems = `
        <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
          <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
        </a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/Home.aspx" class="breadcrumb-link">${isArabic ? "إدارة الوظائف" : "Manage Career"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/ManageVacancies.aspx" class="breadcrumb-link">${isArabic ? "إدارة الشواغر" : "Manage Vacancies"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/JobDetails.aspx?JobID=${jobId}" class="breadcrumb-link">${jobTitle || (isArabic ? "الوظيفة" : "Job")}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <span class="current">${isArabic ? "المتقدمون للوظيفة" : "Job Applicants"}</span>
      `;
      finalPageTitle = isArabic ? "المتقدمون للوظيفة" : "Job Applicants";
    } else if (currentPath.includes("/admin/managecareer/") && jobId && !customId &&
               (currentFileName === "hiringmanagerdetails.aspx" || 
                currentFileName === "approverdetails.aspx" || 
                currentFileName === "evaluationdetails.aspx")) {
      // ManageCareer detail pages without CustomID: Home > Manage Career > Parent Home > JobTitle > Current Page
      const isArabic = this._isArabicSite();
      const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, '');
      const breadcrumb = await this._buildBreadcrumbFromSitePages("");
      const jobTitle = await this._fetchJobTitle(jobId);
      
      if (breadcrumb.length > 0) {
        const parentPages = breadcrumb.slice(0, -1);
        const currentPageInTrail = breadcrumb[breadcrumb.length - 1];
        
        breadcrumbItems = `
          <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
            <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
          </a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ${showSubsiteLevel ? `
            <a href="${subsiteHomeUrl}" class="breadcrumb-link">${subsiteDisplayName}</a>
            <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ` : ''}
          ${parentPages.map((page) => {
            return `
              <a href="${page.url}" class="breadcrumb-link">${page.title}</a>
              <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
            `;
          }).join('')}
          <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/JobDetails.aspx?JobID=${jobId}" class="breadcrumb-link">${jobTitle || (isArabic ? "الوظيفة" : "Job")}</a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          <span class="current">${currentPageInTrail?.title || "Current Page"}</span>
        `;
        finalPageTitle = currentPageInTrail?.title || "Current Page";
      }
    } else if (currentPath.includes("/admin/managecareer/") && currentFileName === "evaluationform.aspx" && 
               urlParams.get("Source")?.toLowerCase() === "approver" && jobId) {
      // EvaluationForm from ApproverDetails (with Source=Approver): Home > Manage Career > Approver Home > Approver Details > Evaluation Form
      const isArabic = this._isArabicSite();
      const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, '');
      
      breadcrumbItems = `
        <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
          <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
        </a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        ${showSubsiteLevel ? `
          <a href="${subsiteHomeUrl}" class="breadcrumb-link">${subsiteDisplayName}</a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        ` : ''}
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/Home.aspx" class="breadcrumb-link">${isArabic ? "إدارة الوظائف" : "Manage Career"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/ApproverHome.aspx" class="breadcrumb-link">${isArabic ? "الصفحة الرئيسية للموافق" : "Approver Home"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/ApproverDetails.aspx?JobID=${jobId}" class="breadcrumb-link">${isArabic ? "تفاصيل الموافق" : "Approver Details"}</a>
        <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
        <span class="current">${isArabic ? "نموذج التقييم" : "Evaluation Form"}</span>
      `;
      finalPageTitle = isArabic ? "نموذج التقييم" : "Evaluation Form";
    } else if (customId) {
      // Detail page: Home > Parent Page > Item Title
      const breadcrumb = await this._buildBreadcrumbFromSitePages(customId);
      
      // Get item title from GenericItemsDetails component
      let itemTitle = this._getItemTitleFromGenericDetails();

      // Special case: AnnouncementDetails should show Subject from Annoucements list.
      const isAnnouncementDetailsPage =
        currentFileName === "announcementdetails.aspx" &&
        currentPath.includes("/admin/announcementsystem/");

      if (isAnnouncementDetailsPage) {
        const subjectTitle = await this._fetchAnnouncementSubject(customId);
        if (subjectTitle) {
          itemTitle = subjectTitle;
          (window as any).__breadcrumbItemTitle = subjectTitle;
        }
      }
      
      if (breadcrumb.length > 0) {
        // Build breadcrumb HTML with parent pages + item title
        // Note: breadcrumb includes current page as last item, but we want to show item title instead
        const parentPages = breadcrumb.slice(0, -1); // All except last
        const currentPageInTrail = breadcrumb[breadcrumb.length - 1]; // Last page
        
        // Check if this is EvaluationForm page coming from ApproverDetails
        const isEvaluationForm = currentPath.includes("/admin/managecareer/") && currentFileName === "evaluationform.aspx";
        const sourceParam = urlParams.get("Source"); // Check for Source parameter to detect navigation source
        
        // Override parent pages if EvaluationForm is coming from ApproverDetails (Source=Approver)
        let effectiveParentPages = parentPages;
        if (isEvaluationForm && sourceParam?.toLowerCase() === "approver") {
          const isArabic = this._isArabicSite();
          const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, '');
          
          // Build custom breadcrumb: Home > Manage Career > Approver Home > Approver Details > Evaluation Form
          effectiveParentPages = [
            {
              title: isArabic ? "إدارة الوظائف" : "Manage Career",
              url: `${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/Home.aspx`
            },
            {
              title: isArabic ? "الصفحة الرئيسية للموافق" : "Approver Home",
              url: `${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/ApproverHome.aspx`
            },
            {
              title: isArabic ? "تفاصيل الموافق" : "Approver Details",
              url: `${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/ApproverDetails.aspx${jobId ? `?JobID=${jobId}` : ''}`
            }
          ];
        }
        
        // Check if this is a ManageCareer detail page that needs JobTitle layer
        const isManageCareerDetailPage = currentPath.includes("/admin/managecareer/") && 
          (currentFileName === "hiringmanagerdetails.aspx" || 
           currentFileName === "approverdetails.aspx" || 
           currentFileName === "evaluationdetails.aspx");
        
        let jobTitleLayer = '';
        if (isManageCareerDetailPage && jobId) {
          const jobTitle = await this._fetchJobTitle(jobId);
          const isArabic = this._isArabicSite();
          const rootLanguageSiteUrl = this._getRootSiteUrl().replace(/\/$/, '');
          
          jobTitleLayer = `
            <a href="${rootLanguageSiteUrl}/admin/ManageCareer/SitePages/JobDetails.aspx?JobID=${jobId}" class="breadcrumb-link">${jobTitle || (isArabic ? "الوظيفة" : "Job")}</a>
            <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          `;
        }
        
        breadcrumbItems = `
          <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
            <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
          </a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ${showSubsiteLevel ? `
            <a href="${subsiteHomeUrl}" class="breadcrumb-link">${subsiteDisplayName}</a>
            <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ` : ''}
          ${effectiveParentPages.map((page) => {
            return `
              <a href="${page.url}" class="breadcrumb-link">${page.title}</a>
              <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
            `;
          }).join('')}
          ${jobTitleLayer}
          <span class="current">${itemTitle || ""}</span>
        `;
        finalPageTitle = itemTitle || "";
      } else {
        // Fallback if breadcrumb not found - just show Home > Item Title
        this._log("Breadcrumb: No parent pages found, showing simple breadcrumb with item title");
        breadcrumbItems = `
          <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
            <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
          </a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ${showSubsiteLevel ? `
            <a href="${subsiteHomeUrl}" class="breadcrumb-link">${subsiteDisplayName}</a>
            <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ` : ''}
          <span class="current">${itemTitle || ""}</span>
        `;
        finalPageTitle = itemTitle || "";
      }
    } else {
      // Normal page
      let sitePagesTrail = await this._buildBreadcrumbFromSitePages("");
      if (currentFileName === "evaluationform.aspx" &&
          sitePagesTrail.some(page => page.url.split(/[?#]/)[0].split("/").pop()?.toLowerCase() === "evaluationdetails.aspx")) {
        const evaluationRecordId = urlParams.get("FormID") || urlParams.get("FormId") ||
          urlParams.get("EvalID") || urlParams.get("EvalId") || "";
        const vacancyId = await this._getEvaluationFormVacancyId(evaluationRecordId);

        sitePagesTrail = sitePagesTrail.flatMap(page => {
          const pageFileName = page.url.split(/[?#]/)[0].split("/").pop()?.toLowerCase();
          if (pageFileName !== "evaluationdetails.aspx") return [page];
          if (vacancyId === null) return [];

          const detailsUrl = new URL(page.url, window.location.origin);
          detailsUrl.searchParams.set("JobID", String(vacancyId));
          const url = page.url.startsWith("/")
            ? `${detailsUrl.pathname}${detailsUrl.search}${detailsUrl.hash}`
            : detailsUrl.toString();
          return [{ ...page, url }];
        });
      }
      const hasParentTrail = sitePagesTrail && sitePagesTrail.length > 1;

      if (isWorkspaceHomePage) {
        // Workspace home: Home > Workspace
        breadcrumbItems = `
          <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
            <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
          </a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          <span class="current">${subsiteDisplayName}</span>
        `;
        finalPageTitle = subsiteDisplayName;
      } else if (hasParentTrail) {
        const parentPages = sitePagesTrail.slice(0, -1);
        const currentPageInTrail = sitePagesTrail[sitePagesTrail.length - 1];
        finalPageTitle = currentPageInTrail?.title || this._getCurrentPageTitle();
        // If the URL carries a $List parameter (e.g. SurveyDisplaying.aspx?%24List=…),
        // use its decoded value as the page title instead of the generic Site Pages title.
        const listTitleParam = urlParams.get("$List");
        if (listTitleParam) {
          finalPageTitle = listTitleParam;
        }

        breadcrumbItems = `
          <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
            <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
          </a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ${showSubsiteLevel ? `
            <a href="${subsiteHomeUrl}" class="breadcrumb-link">${subsiteDisplayName}</a>
            <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ` : ''}
          ${parentPages.map((page) => {
            return `
              <a href="${page.url}" class="breadcrumb-link">${page.title}</a>
              <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
            `;
          }).join('')}
          <span class="current">${finalPageTitle}</span>
        `;
      } else {
        // Workspace inner page: Home > Workspace > Page
        finalPageTitle = urlParams.get("$List") || this._getCurrentPageTitle();
        breadcrumbItems = `
          <a href="${homeHref}" class="breadcrumb-link" aria-label="Home">
            <img src="${homeIconUrl}" alt="Home" style="vertical-align: middle;">
          </a>
          <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ${showSubsiteLevel ? `
            <a href="${subsiteHomeUrl}" class="breadcrumb-link">${subsiteDisplayName}</a>
            <svg width="7" height="12" viewBox="0 0 7 12" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M0.730159 0L0 0.736L5.22222 6L0 11.264L0.730159 12L6.31746 6.368L6.66667 6L6.31746 5.632L0.730159 0Z" fill="#002F70"/></svg>
          ` : ''}
          <span class="current">${finalPageTitle}</span>
        `;
      }
    }

    // On Arabic (RTL) pages the right-pointing chevron must be mirrored
    if (this._isArabicSite()) {
      breadcrumbItems = breadcrumbItems.replace(
        /<svg width="7" height="12" viewBox="0 0 7 12"/g,
        '<svg width="7" height="12" viewBox="0 0 7 12" style="transform:scaleX(-1);display:inline-block"'
      );
    }

    return `
      <div class="breadcrumb">
        <div class="custom-container container">
          <div class="d-flex align-items-center gap-3">
            ${breadcrumbItems}
          </div>

        </div>
      </div>
    `;
  }

  private _getParentPageInfo(url: string): { url: string; label: string } {
    // Use automatic page type detection instead of hardcoded configs
    const pageType = this._detectPageType(url);

    if (pageType.type === "details" && pageType.parentPage) {
      const sitePagesUrl = this._getSitePagesUrl();
      return {
        url: `${sitePagesUrl}/${pageType.parentPage}`,
        label: pageType.label || "Content",
      };
    }

    // Default fallback
    const sitePagesUrl = this._getSitePagesUrl();
    return {
      url: `${sitePagesUrl}/NewsListing.aspx`,
      label: this._isArabicSite() ? "الأخبار" : "News",
    };
  }

  private async _getEvaluationFormVacancyId(evaluationRecordId: string): Promise<number | null> {
    if (!/^\d+$/.test(evaluationRecordId)) {
      this._warn("Breadcrumb: Cannot resolve Evaluation Details link without a valid evaluation record ID");
      return null;
    }

    try {
      const webUrl = this.context.pageContext.web.absoluteUrl;
      const apiUrl = `${webUrl}/_api/web/lists/getbytitle('Evaluated Job')/items(${evaluationRecordId})?$select=JobIDId`;
      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
        credentials: "include"
      });

      if (!response.ok) {
        this._warn("Breadcrumb: Failed to resolve Evaluation Details JobID:", response.status, response.statusText);
        return null;
      }

      const data = await response.json();
      const rawVacancyId = data?.d?.JobIDId ?? data?.JobIDId;
      const vacancyId = Number(rawVacancyId);
      return Number.isInteger(vacancyId) && vacancyId > 0 ? vacancyId : null;
    } catch (error) {
      this._warn("Breadcrumb: Error resolving Evaluation Details JobID:", error);
      return null;
    }
  }

  // Helper method to fetch JobTitle from Vacancies list using JobID
  private async _fetchJobTitle(jobId: string): Promise<string> {
    try {
      this._log("Fetching JobTitle for JobID:", jobId);
      
      const webUrl = this.context.pageContext.web.absoluteUrl;
      // Expand JobTitle lookup field to get the Title from JobTitles list
      const apiUrl = `${webUrl}/_api/web/lists/getbytitle('Vacancies')/items?$filter=ID eq ${jobId}&$select=JobTitle/Title&$expand=JobTitle&$top=1`;
      
      this._log("JobTitle API URL:", apiUrl);
      
      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
        credentials: "include"
      });
      
      if (response.ok) {
        const data = await response.json();
        this._log("JobTitle API Response:", data);
        
        if (data.d && data.d.results && data.d.results.length > 0) {
          const item = data.d.results[0];
          // JobTitle is a lookup field, expanded to get Title from JobTitles list
          const jobTitle = item.JobTitle && item.JobTitle.Title
            ? item.JobTitle.Title
            : "";
          
          this._log("Fetched JobTitle:", jobTitle);
          return jobTitle || "";
        }
      } else {
        this._error("Failed to fetch JobTitle:", response.status, response.statusText);
      }
    } catch (error) {
      this._error("Error fetching JobTitle:", error);
    }
    
    return "";
  }

  // For AnnouncementDetails breadcrumb: replace final label with the Announcements.Subject value.
  private async _fetchAnnouncementSubject(customId: string): Promise<string> {
    try {
      if (!customId || !/^\d+$/.test(customId)) {
        return "";
      }

      const webUrl = this.context.pageContext.web.absoluteUrl;
      const apiUrl = `${webUrl}/_api/web/lists/getbytitle('Announcements')/items?$filter=ID eq ${customId}&$select=Subject&$top=1`;

      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
        credentials: "include"
      });

      if (response.ok) {
        const data = await response.json();
        if (data.d && data.d.results && data.d.results.length > 0) {
          const subject = (data.d.results[0] as { Subject?: string }).Subject || "";
          if (subject.trim()) {
            this._log("Breadcrumb: Fetched announcement subject:", subject);
            return subject;
          }
        }
      } else {
        this._error("Breadcrumb: Failed to fetch announcement subject:", response.status, response.statusText);
      }
    } catch (error) {
      this._error("Breadcrumb: Error fetching announcement subject:", error);
    }

    return "";
  }

  // Helper method to get item title from GenericItemsDetails
  private _getItemTitleFromGenericDetails(): string {
    // Try to get the full item object first (exposed by GenericItemsDetails)
    const item = (window as any).__genericItemsDetailsItem;
    const explicitLanguage = (window as any).__genericItemsDetailsLanguage; // "Arabic" or "English" - NO FALLBACKS

    if (item && explicitLanguage) {
      // GenericItemsDetails has set the language explicitly - respect it, NO cross-language fallback
      const isArabic = explicitLanguage === "Arabic";

      this._log("Breadcrumb: Explicit language from GenericItemsDetails - isArabic:", isArabic);
      this._log("Breadcrumb: Item fields - English_Title:", item.English_Title, "Arabic_Title:", item.Arabic_Title);

      // Helper to check if a value is non-empty
      const hasValue = (val: any): boolean => val !== null && val !== undefined && String(val).trim() !== "";

      let itemTitle = "";

      if (isArabic) {
        // Arabic page: ONLY Arabic fields, NO fallback to English
        itemTitle = (item.Arabic_Title && hasValue(item.Arabic_Title)) ? item.Arabic_Title :
                    (item.ArabicTitle && hasValue(item.ArabicTitle)) ? item.ArabicTitle :
                    (item.Arabic_Name && hasValue(item.Arabic_Name)) ? item.Arabic_Name :
                    (item.ArabicName && hasValue(item.ArabicName)) ? item.ArabicName : "";
      } else {
        // English page: ONLY English fields, NO fallback to Arabic
        itemTitle = (item.English_Title && hasValue(item.English_Title)) ? item.English_Title :
                    (item.EnglishTitle && hasValue(item.EnglishTitle)) ? item.EnglishTitle :
                    (item.EnglishName && hasValue(item.EnglishName)) ? item.EnglishName :
                    (item.Subject && hasValue(item.Subject)) ? item.Subject :
                    (item.subject && hasValue(item.subject)) ? item.subject :
                    (item.Name && hasValue(item.Name)) ? item.Name :
                    (item.Title && hasValue(item.Title)) ? item.Title : "";
      }

      if (itemTitle) {
        this._log("Breadcrumb: Got item title from GenericItemsDetails (language-strict):", itemTitle);
        (window as any).__breadcrumbItemTitle = itemTitle;
        return itemTitle;
      }
    }

    const title = (window as any).__genericItemsDetailsTitle;
    if (typeof title === "string") {
      this._log("Breadcrumb: Got item title from GenericItemsDetails:", title);
      return title;
    }

    // DOM fallback for template-driven details pages (e.g., AnnouncementSystemDetails/PreviewDetails)
    const titleSelectors = [
      "h1.ar-nd-title",
      ".en-nd-title-container h1",
      "article.news-details h1",
      ".news-details h1",
    ];

    for (const selector of titleSelectors) {
      const titleElement = document.querySelector(selector);
      const domTitle = titleElement?.textContent?.trim() || "";
      if (domTitle) {
        this._log("Breadcrumb: Got item title from DOM:", domTitle);
        (window as any).__breadcrumbItemTitle = domTitle;
        return domTitle;
      }
    }

    return "";
  }

  // Build breadcrumb from Site Pages using ParentPage lookup
  private async _buildBreadcrumbFromSitePages(customId: string): Promise<Array<{title: string, url: string}>> {
    try {
      const pages = await this._getCachedPages();
      
      // Get current page filename from URL
      const currentUrl = window.location.pathname;
      const currentFileName = currentUrl.split('/').pop() || '';
      this._log("Breadcrumb: Current page filename:", currentFileName);
      
      // Try to find current page by filename first (for custom ASPX pages not in list)
      let currentPage = pages.find(p => {
        const pageFileName = (p.FileLeafRef || p.FileRef || '').split('/').pop() || '';
        return pageFileName.toLowerCase() === currentFileName.toLowerCase();
      });
      
      // If not found by filename, try by ID (for modern pages)
      if (!currentPage) {
        const currentPageId = this.context.pageContext.listItem?.id;
        if (currentPageId) {
          // Try matching by numeric ID
          currentPage = pages.find(p => p.ID === currentPageId);
          // If still not found and pages have GUID IDs, try matching by string
          if (!currentPage && typeof currentPageId === 'number') {
            // Pages might have GUID IDs from folder API, skip ID matching
            this._log("Breadcrumb: Current page not found by ID, will infer parent from filename");
          }
        }
      }
      
      // If current page is not in Site Pages (like NewsDetails.aspx), infer parent from filename
      if (!currentPage && currentFileName) {
        // Extract base type from filename (e.g., "NewsDetails.aspx" -> "News")
        const detailsMatch = currentFileName.match(/^(\w+)Details\.aspx$/i);
        if (detailsMatch) {
          const baseType = detailsMatch[1];
          const parentFileName = `${baseType.charAt(0).toUpperCase() + baseType.slice(1)}Listing.aspx`;
          
          // Find parent page by filename
          const parentPage = pages.find(p => {
            const pageFileName = (p.FileLeafRef || p.FileRef || '').split('/').pop() || '';
            return pageFileName.toLowerCase() === parentFileName.toLowerCase();
          });
          
          if (parentPage) {
            const sitePagesUrl = this._getSitePagesUrl();
            const parentUrl = parentPage.FileRef || `${sitePagesUrl}/${parentPage.FileLeafRef}`;
            const parentLabel = this._isArabicSite() 
              ? this._getArabicLabel(baseType.toLowerCase())
              : baseType.charAt(0).toUpperCase() + baseType.slice(1);
            
            this._log("Breadcrumb: Inferred parent page from filename:", parentFileName, parentLabel);
            return [{
              title: parentLabel,
              url: parentUrl
            }];
          }
        }
        
        this._warn("Breadcrumb: Current page not found in Site Pages and couldn't infer parent");
        return [];
      }
      
      if (!currentPage) {
        this._warn("Breadcrumb: Current page not found in Site Pages");
        return [];
      }
      
      this._log("Breadcrumb: Found current page:", currentPage.Title, "FileLeafRef:", currentPage.FileLeafRef);
      this._log("Breadcrumb: Current page ParentPageId:", currentPage.ParentPageId);
      this._log("Breadcrumb: Current page ParentPage:", currentPage.ParentPage);
      
      // Build breadcrumb trail by following ParentPage lookup
      const breadcrumb: Array<{title: string, url: string}> = [];
      let pageId: any = currentPage.ID;
      const visited = new Set<any>(); // Prevent infinite loops (support both number and GUID IDs)
      
      while (pageId && !visited.has(pageId)) {
        visited.add(pageId);
        const page = pages.find(p => p.ID === pageId || String(p.ID) === String(pageId));
        
        if (page) {
          // Get page URL - try FileRef first, then construct from FileLeafRef
          let pageUrl = page.FileRef || "";
          if (!pageUrl && page.FileLeafRef) {
            const sitePagesUrl = this._getSitePagesUrl();
            pageUrl = `${sitePagesUrl}/${page.FileLeafRef}`;
          }
          
          breadcrumb.unshift({
            title: page.Title,
            url: pageUrl
          });
          
          // Get parent page ID from ParentPage lookup field
          // ParentPage lookup will be expanded as: {ID: 123, Title: "Parent Title"}
          pageId = page.ParentPageId || (page.ParentPage && page.ParentPage.ID) || null;
        } else {
          break;
        }
      }
      
      this._log("Breadcrumb: Built trail from Site Pages:", breadcrumb);
      return breadcrumb;
      
    } catch (error) {
      this._error("Breadcrumb: Error building from Site Pages:", error);
      return [];
    }
  }

  // Get language site URL (without subsite path) for API calls
  // The Site Pages list exists at the language site level (e.g., /sites/UAT-DubaiHealth/Arabic)
  private _getRootSiteUrl(): string {
    const siteAbsoluteUrl = this.context.pageContext.site.absoluteUrl;
    const webAbsoluteUrl = this.context.pageContext.web.absoluteUrl;
    const { language } = this._getCurrentSiteInfo();
    
    // Try to extract language site URL from current web URL first
    // Pattern: https://domain.sharepoint.com/sites/SiteName/Language or /sites/SiteName/Language/Subsite
    const webUrlMatch = webAbsoluteUrl.match(/(.*\/sites\/[^/]+\/(?:English|Arabic))(?:\/.*)?/i);
    if (webUrlMatch) {
      this._log("Breadcrumb: Extracted language site URL from web URL:", webUrlMatch[1]);
      return webUrlMatch[1];
    }
    
    // Fallback: try site absolute URL
    const siteUrlMatch = siteAbsoluteUrl.match(/(.*\/sites\/[^/]+\/(?:English|Arabic))(?:\/.*)?/i);
    if (siteUrlMatch) {
      this._log("Breadcrumb: Extracted language site URL from site URL:", siteUrlMatch[1]);
      return siteUrlMatch[1];
    }
    
    // Last resort: construct from site info
    const { siteName } = this._getCurrentSiteInfo();
    const baseUrl = siteAbsoluteUrl.match(/(.*\/sites\/[^/]+)/)?.[1] || siteAbsoluteUrl;
    const constructedUrl = `${baseUrl}/${language}`;
    this._log("Breadcrumb: Constructed language site URL:", constructedUrl);
    return constructedUrl;
  }

  // Get cached pages from Site Pages list using REST API
  private _getCachedPages(): Promise<any[]> {
    if (this._cachedPages) {
      return Promise.resolve(this._cachedPages);
    }

    if (this._cachedPagesPromise) {
      return this._cachedPagesPromise;
    }

    this._cachedPagesPromise = this._loadCachedPages();
    return this._cachedPagesPromise;
  }

  private async _loadCachedPages(): Promise<any[]> {
    try {
      // Use current web URL directly (same for both English and Arabic)
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      const serverRelativeUrl = this.context.pageContext.web.serverRelativeUrl || "";
      const sitePagesFolderPath = `${serverRelativeUrl}/SitePages`.replace(/\/+/g, '/'); // Normalize slashes
      
      this._log("Breadcrumb: Fetching Site Pages from:", siteUrl);
      this._log("Breadcrumb: Site Pages folder path:", sitePagesFolderPath);
      
      // Use the exact same query as English sites - try list API first
      let pages: any[] = [];
      let workingUrl = siteUrl;
      
      // Try list API first (same as English sites)
      const listApiUrlWithParent = `${siteUrl}/_api/web/lists/getbytitle('Site Pages')/items?` +
        `$select=ID,Title,FileRef,FileLeafRef,ParentPage/ID,ParentPage/Title&` +
        `$expand=ParentPage&$top=5000`;
      const listApiUrlBasic = `${siteUrl}/_api/web/lists/getbytitle('Site Pages')/items?` +
        `$select=ID,Title,FileRef,FileLeafRef&$top=5000`;
      
      let parentLookupIncluded = false;
      let response = await fetch(listApiUrlWithParent, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
        credentials: "include"
      });
      
      if (response.ok) {
        const data = await response.json();
        pages = data.d?.results || [];
        parentLookupIncluded = true;
        pages.forEach((page: any) => {
          page.ParentPageId = page.ParentPage?.ID || null;
        });
        this._log("Breadcrumb: Successfully fetched pages and ParentPage in one request");
      } else {
        // If the ParentPage field cannot be expanded on this site, retain the basic query fallback.
        response = await fetch(listApiUrlBasic, {
          method: "GET",
          headers: {
            Accept: "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose",
          },
          credentials: "include"
        });

        if (response.ok) {
          const data = await response.json();
          pages = data.d?.results || [];
          this._log("Breadcrumb: Successfully fetched pages using basic list query");
        } else {
        // List API failed, fallback to folder-based API
        this._log("Breadcrumb: List API failed, trying folder-based API");
        // Cannot expand ParentPage directly in folder API - only expand ListItemAllFields
        // Include ParentPageId in select to ensure it's returned
        const folderApiUrl = `${siteUrl}/_api/web/GetFolderByServerRelativeUrl('${sitePagesFolderPath}')/Files?` +
          `$select=UniqueId,Name,ServerRelativeUrl,ListItemAllFields/ID,ListItemAllFields/Title,ListItemAllFields/FileRef,ListItemAllFields/FileLeafRef,ListItemAllFields/ParentPageId&` +
          `$expand=ListItemAllFields&$top=5000`;
        
        response = await fetch(folderApiUrl, {
          method: "GET",
          headers: {
            Accept: "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose",
          },
          credentials: "include"
        });
        
        if (response.ok) {
          let data = await response.json();
          let files = data.d?.results || [];
          
          // Construct pages from files with list item properties
          pages = files.map((file: any) => {
            const listItem = file.ListItemAllFields;
            if (listItem) {
              // ParentPageId might be stored as a number field in ListItemAllFields
              const parentPageId = listItem.ParentPageId || 
                                 listItem.ParentPage || 
                                 (listItem.ParentPage && typeof listItem.ParentPage === 'object' ? listItem.ParentPage.ID : null);
              
              // Use list item properties if available
              const page = {
                ID: listItem.ID,
                Title: listItem.Title || file.Name.replace(/\.aspx$/i, ''),
                FileRef: listItem.FileRef || file.ServerRelativeUrl,
                FileLeafRef: listItem.FileLeafRef || file.Name,
                ParentPageId: typeof parentPageId === 'number' ? parentPageId : null
              };
              
              // Debug logging for first page
              if (pages.length === 0) {
                this._log("Breadcrumb: Sample file ListItemAllFields keys:", Object.keys(listItem));
                this._log("Breadcrumb: ParentPageId from listItem:", listItem.ParentPageId);
                this._log("Breadcrumb: ParentPage from listItem:", listItem.ParentPage);
              }
              
              return page;
            } else {
              // Fallback to file properties
              return {
                ID: file.UniqueId,
                Title: file.Name.replace(/\.aspx$/i, ''),
                FileRef: file.ServerRelativeUrl,
                FileLeafRef: file.Name
              };
            }
          });
          this._log("Breadcrumb: Using folder-based API with list item properties");
          this._log(`Breadcrumb: Found ${pages.filter((p: any) => p.ParentPageId).length} pages with ParentPageId`);
        } else {
          const errorText = await response.text();
          this._error("Breadcrumb: Failed to fetch pages (folder API):", response.status);
          this._error("Breadcrumb: Error response:", errorText);
          // Don't throw - return empty array so we can still show basic breadcrumb
          return [];
        }
        }
      }
      
      // Only run legacy lookup fallbacks when ParentPage was not included in the initial request.
      if (!parentLookupIncluded) {
      // Always try to get ParentPage lookup field using the exact same query as English sites
      // Try different field names: ParentPage, ParentPageId, or ParentPageLookup
      const lookupFieldNames = ['ParentPage', 'ParentPageId', 'ParentPageLookup'];
      
      for (const fieldName of lookupFieldNames) {
        try {
          // Use exact same query as English sites
          const lookupUrl = `${workingUrl}/_api/web/lists/getbytitle('Site Pages')/items?` +
            `$select=ID,${fieldName}/ID,${fieldName}/Title&` +
            `$expand=${fieldName}&$top=5000`;
          
          const lookupResponse = await fetch(lookupUrl, {
            method: "GET",
            headers: {
              Accept: "application/json;odata=verbose",
              "Content-Type": "application/json;odata=verbose",
            },
            credentials: "include"
          });
          
          if (lookupResponse.ok) {
            const lookupData = await lookupResponse.json();
            const pagesWithParent = lookupData.d?.results || [];
            
            // Merge parent page info into pages array
            pages.forEach((page: any) => {
              const pageWithParent = pagesWithParent.find((p: any) => p.ID === page.ID);
              if (pageWithParent && pageWithParent[fieldName]) {
                page.ParentPage = pageWithParent[fieldName];
                page.ParentPageId = pageWithParent[fieldName].ID;
              }
            });
            
            this._log(`Breadcrumb: Successfully fetched ParentPage using field name: ${fieldName}`);
            this._log(`Breadcrumb: Found ${pages.filter((p: any) => p.ParentPageId).length} pages with parent`);
            break;
          } else {
            const errorText = await lookupResponse.text();
            this._log(`Breadcrumb: Failed to fetch ${fieldName} lookup (${lookupResponse.status}):`, errorText.substring(0, 200));
          }
        } catch (lookupError) {
          this._log(`Breadcrumb: Failed to fetch ${fieldName} lookup:`, lookupError);
          // Continue to next field name
        }
      }
      
      // If we have ParentPageId numbers but no ParentPage objects, resolve them
      // This happens when we fetch via folder API and get ParentPageId as a number
      const pagesWithParentIdOnly = pages.filter((p: any) => p.ParentPageId && !p.ParentPage);
      if (pagesWithParentIdOnly.length > 0) {
        this._log(`Breadcrumb: Resolving ${pagesWithParentIdOnly.length} ParentPageId numbers to page objects`);
        pages.forEach((page: any) => {
          if (page.ParentPageId && !page.ParentPage && typeof page.ParentPageId === 'number') {
            const parentPage = pages.find((p: any) => p.ID === page.ParentPageId);
            if (parentPage) {
              page.ParentPage = {
                ID: parentPage.ID,
                Title: parentPage.Title
              };
              this._log(`Breadcrumb: Resolved ParentPageId ${page.ParentPageId} to page: ${parentPage.Title}`);
            }
          }
        });
      }
      
      // Log final status
      const pagesWithParent = pages.filter((p: any) => p.ParentPage || p.ParentPageId);
      this._log(`Breadcrumb: Final count - Found ${pagesWithParent.length} pages with parent`);
      if (pagesWithParent.length > 0) {
        this._log("Breadcrumb: Sample page with ParentPage:", pagesWithParent[0]);
      }
      
      // Alternative: Try to get ParentPageId directly (if it's a number field)
      if (!pages.some((p: any) => p.ParentPageId)) {
        try {
          const parentIdUrl = `${workingUrl}/_api/web/lists/getbytitle('Site Pages')/items?` +
            `$select=ID,ParentPageId&$top=5000`;
          
          const parentIdResponse = await fetch(parentIdUrl, {
            method: "GET",
            headers: {
              Accept: "application/json;odata=verbose",
              "Content-Type": "application/json;odata=verbose",
            },
            credentials: "include"
          });
          
          if (parentIdResponse.ok) {
            const parentIdData = await parentIdResponse.json();
            const pagesWithParentId = parentIdData.d?.results || [];
            
            pages.forEach((page: any) => {
              const pageWithParentId = pagesWithParentId.find((p: any) => p.ID === page.ID);
              if (pageWithParentId && pageWithParentId.ParentPageId) {
                page.ParentPageId = pageWithParentId.ParentPageId;
              }
            });
            
            this._log("Breadcrumb: Successfully fetched ParentPageId as number field");
          }
        } catch (parentIdError) {
          this._log("Breadcrumb: Failed to fetch ParentPageId:", parentIdError);
        }
      }
      }
      
      this._cachedPages = pages;
      this._log("Breadcrumb: Cached pages from Site Pages:", pages.length);
      this._log("Breadcrumb: Sample page with parent:", pages.find((p: any) => p.ParentPageId));
      return pages;
    } catch (error: any) {
      this._error("Breadcrumb: Error fetching pages:", error);
      this._error("Breadcrumb: Error details:", error.message, error.stack);
      return [];
    } finally {
      this._cachedPagesPromise = null;
    }
  }

  private _getCurrentPageTitle(): string {
    this._log("=== Getting Current Page Title ===");

    // First priority: Try to get title from URL parameters (for dynamic pages like details pages)
    const fullUrl = window.location.href;
    const urlParams = new URLSearchParams(window.location.search);
    this._log("Full URL:", fullUrl);

    // Always use English_Title for breadcrumb (regardless of site language)
    const titleParam = "English_Title"; // Previously: isArabic ? 'Arabic_Title' : 'English_Title'
    let extractedTitle = "";

    // Handle edge case where title contains unencoded & character
    // Extract manually from URL - capture everything until we hit a known parameter or end
    const titleMatch = fullUrl.match(
      /English_Title=(.*?)(?=&(?:Parent_Page|Parent_Label|CustomID)|$|#)/i
    );
    if (titleMatch && titleMatch[1]) {
      extractedTitle = titleMatch[1].replace(/=+$/, ""); // Remove trailing = if exists
      const decodedTitle = decodeURIComponent(extractedTitle.trim());
      this._log(`English_Title extracted via regex:`, decodedTitle);
      return decodedTitle;
    }

    // Fallback: Use URLSearchParams
    extractedTitle = urlParams.get(titleParam) || urlParams.get("Title") || "";
    if (extractedTitle && extractedTitle.trim()) {
      const decodedTitle = decodeURIComponent(extractedTitle.trim());
      this._log(`${titleParam} final decoded:`, decodedTitle);
      return decodedTitle;
    }

    // Second priority: Try to get title from page heading (h1, page header, etc.)
    const pageHeading = document.querySelector(
      'h1, [data-automation-id="pageHeader"], .ms-compositeHeader-title, .page-title, .content-title'
    );
    this._log("Page heading element:", pageHeading);

    if (pageHeading) {
      const headingText = (pageHeading.textContent || "").trim();
      this._log("Page heading text:", headingText);

      if (headingText && headingText.length > 0) {
        this._log("Using page heading as title:", headingText);
        return headingText;
      }
    }

    // Third priority: Try document title
    const title = document.title || "";
    this._log("Document title:", title);

    if (title && title.length > 0) {
      // Clean up document title (remove site name suffix if present)
      let cleanTitle = title;
      if (title.includes(" - ")) {
        cleanTitle = title.split(" - ")[0];
      }

      if (cleanTitle && cleanTitle.length > 0) {
        this._log("Using document title:", cleanTitle);
        return cleanTitle;
      }
    }

    // If CustomID exists but no title params provided, DO NOT call API: return fallback label
    const customId = urlParams.get("CustomID");
    if (customId) {
      this._log(
        'CustomID present but no title params - using fallback title "OffersDetails" (no API calls)'
      );
      return "OffersDetails";
    }

    // Final fallback: try to get title from URL filename
    const urlFileName = window.location.pathname.split("/").pop() || "";
    const urlPageName = urlFileName
      .replace(".aspx", "")
      .replace(/([A-Z])/g, " $1")
      .trim();
    this._log("Fallback URL page name:", urlPageName);

    if (urlPageName && urlPageName.length > 0) {
      this._log("Using URL-based title:", urlPageName);
      return urlPageName;
    }

    this._log("Using default fallback title");
    return "Current Page";
  }

  private async _fetchItemTitleFromAnyList(customId: string): Promise<void> {
    this._log("Searching for CustomID:", customId, "across common lists");

    // Common list names to search
    const commonLists = [
      "News",
      "Events",
      "Announcements",
      "Offers",
      "Surveys",
    ];

    this._log("Lists to search:", commonLists);

    // Try each list until we find the item
    for (let i = 0; i < commonLists.length; i++) {
      const listName = commonLists[i];
      try {
        const result = await this._searchInList(customId, listName);
        if (result.found) {
          this._log(`Item found in list: ${listName}`, result);

          // Update breadcrumb with the found item's info
          this._updateBreadcrumbWithTitle(result.title);

          // Also update the breadcrumb structure with correct parent page
          this._updateBreadcrumbWithParent(result.pageType);
          return;
        }
      } catch (error) {
        this._log(`Error searching in list ${listName}:`, error);
        continue;
      }
    }

    this._log("Item not found in any common list");
    this._updateBreadcrumbWithTitle(document.title || "Current Page");
  }

  private async _searchInList(
    customId: string,
    listName: string
  ): Promise<{ found: boolean; title?: string; pageType?: string }> {
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const { siteName, isArabic } = this._getCurrentSiteInfo();
    const parentSiteUrl = `${tenantUrl}/sites/${siteName}/English`;

    // Select both English and Arabic titles
    const apiUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${listName}')/items?$filter=ID eq ${customId}&$select=Title,English_Title,Arabic_Title&$top=1`;

    this._log(`Searching in ${listName}:`, apiUrl);

    const response = await fetch(apiUrl, {
      method: "GET",
      headers: {
        Accept: "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
      },
    });

    if (response.ok) {
      const data = await response.json();

      if (data.d && data.d.results && data.d.results.length > 0) {
        const item = data.d.results[0] as {
          English_Title?: string;
          Arabic_Title?: string;
          Title?: string;
        };

        // Use the appropriate title based on current site language
        let title = "";
        if (isArabic && item.Arabic_Title) {
          title = item.Arabic_Title;
        } else if (!isArabic && item.English_Title) {
          title = item.English_Title;
        } else {
          // Fallback to the other language or Title field
          title = item.English_Title || item.Arabic_Title || item.Title || "";
        }

        // Determine page type based on list name
        const pageType = this._getPageTypeFromListName(listName);

        return {
          found: true,
          title: title,
          pageType: pageType,
        };
      }
    }

    return { found: false };
  }

  // Helper method to determine page type from list name
  private _getPageTypeFromListName(listName: string): string {
    const listNameLower = listName.toLowerCase();

    if (listNameLower.includes("news")) return "newsdetails";
    if (listNameLower.includes("event")) return "eventdetails";
    if (listNameLower.includes("announcement")) return "announcementdetails";
    if (listNameLower.includes("offer")) return "offerdetails";
    if (listNameLower.includes("survey")) return "surveydetails";

    return "other";
  }

  private _updateBreadcrumbWithParent(pageType?: string): void {
    if (!pageType) return;

    this._log("Updating breadcrumb parent for page type:", pageType);

    // Use dynamic page type detection instead of hardcoded configs
    const sitePagesUrl = this._getSitePagesUrl();
    const parentPage = this._getParentPageFromPageType(pageType);
    const parentLabel = this._getParentLabelFromPageType(pageType);

    const parentUrl = `${sitePagesUrl}/${parentPage}`;

    // Update parent link in breadcrumb using the specific CSS class
    const parentLink = document.querySelector(
      ".breadcrumb-parent-link"
    ) as HTMLAnchorElement;
    if (parentLink) {
      parentLink.href = parentUrl;
      parentLink.textContent = parentLabel;
      this._log("Updated parent link:", parentUrl, parentLabel);
    }
  }

  // Helper methods for dynamic page type handling
  private _getParentPageFromPageType(pageType: string): string {
    const typeMap: { [key: string]: string } = {
      newsdetails: "NewsListing.aspx",
      eventdetails: "EventsListing.aspx",
      announcementdetails: "AnnouncementsListing.aspx",
      offerdetails: "OffersListing.aspx",
      surveydetails: "SurveysListing.aspx",
    };

    return typeMap[pageType] || "NewsListing.aspx";
  }

  private _getParentLabelFromPageType(pageType: string): string {
    const isArabic = this._isArabicSite();
    const labelMap: { [key: string]: { en: string; ar: string } } = {
      newsdetails: { en: "News", ar: "الأخبار" },
      eventdetails: { en: "Events", ar: "الأحداث" },
      announcementdetails: { en: "Announcements", ar: "الإعلانات" },
      offerdetails: { en: "Offers", ar: "العروض" },
      surveydetails: { en: "Surveys", ar: "الاستطلاعات" },
    };

    const labels = labelMap[pageType] || { en: "Content", ar: "المحتوى" };
    return isArabic ? labels.ar : labels.en;
  }

  // These methods are no longer needed with dynamic detection
  // private _isDetailsPage and _getPageConfig removed

  private async _fetchItemTitle(
    customId: string,
    pageUrl: string
  ): Promise<void> {
    try {
      this._log(
        "Fetching item with CustomID:",
        customId,
        "for page:",
        pageUrl
      );

      // Use dynamic page type detection
      const pageType = this._detectPageType(pageUrl);
      if (pageType.type !== "details") {
        this._log("Not a details page, using document title");
        this._updateBreadcrumbWithTitle(document.title || "Current Page");
        return;
      }

      // Determine list name from page type
      const listName = this._getListNameFromPageType(pageType);

      // Always read from English site using dynamic site detection
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const { siteName, isArabic } = this._getCurrentSiteInfo();
      const parentSiteUrl = `${tenantUrl}/sites/${siteName}/English`;

      this._log("Using list:", listName, "for page type:", pageType.type);

      // Build SharePoint REST API URL - select both English and Arabic titles
      const apiUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${listName}')/items?$filter=ID eq ${customId}&$select=Title,English_Title,Arabic_Title`;

      this._log("API URL:", apiUrl);

      const response = await fetch(apiUrl, {
        method: "GET",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
        },
      });

      if (response.ok) {
        const data = await response.json();
        this._log("API Response:", data);

        if (data.d && data.d.results && data.d.results.length > 0) {
          const item = data.d.results[0] as {
            English_Title?: string;
            Arabic_Title?: string;
            Title?: string;
          };

          // Use the appropriate title based on current site language
          let itemTitle = "";
          if (isArabic && item.Arabic_Title) {
            itemTitle = item.Arabic_Title;
          } else if (!isArabic && item.English_Title) {
            itemTitle = item.English_Title;
          } else {
            // Fallback to the other language or Title field
            itemTitle =
              item.English_Title || item.Arabic_Title || item.Title || "";
          }

          this._log("Fetched item title:", itemTitle);

          if (itemTitle) {
            this._updateBreadcrumbWithTitle(itemTitle);
          } else {
            this._updateBreadcrumbWithTitle(document.title || "Current Page");
          }
        } else {
          this._log(
            "No item found with CustomID:",
            customId,
            "in list:",
            listName
          );
          this._updateBreadcrumbWithTitle(document.title || "Current Page");
        }
      } else {
        this._error(
          "Failed to fetch item:",
          response.status,
          response.statusText
        );
        this._updateBreadcrumbWithTitle(document.title || "Current Page");
      }
    } catch (error) {
      this._error("Error fetching item title:", error);
      this._updateBreadcrumbWithTitle(document.title || "Current Page");
    }
  }

  // Helper method to get list name from page type
  private _getListNameFromPageType(pageType: { type: string }): string {
    const listMap: { [key: string]: string } = {
      newsdetails: "News",
      eventdetails: "Events",
      announcementdetails: "Announcements",
      offerdetails: "Offers",
      surveydetails: "Surveys",
    };

    return listMap[pageType.type] || "News";
  }

  private _updateBreadcrumbWithTitle(title: string): void {
    this._log("Updating breadcrumb with title:", title);

    // Don't override if we already have a title from Name field
    const storedTitle = (window as any).__breadcrumbItemTitle;
    if (storedTitle) {
      this._log("Breadcrumb: Skipping update - preserving Name field title:", storedTitle);
      return;
    }

    // Update current page title spans
    const currentTitleSpans = document.querySelectorAll(
      ".breadcrumb .current, .breadcrumb .page-title"
    );
    currentTitleSpans.forEach((span) => {
      if (span.textContent === "Loading...") {
        span.textContent = title;
      }
    });
  }
}

// SPFx will handle the initialization
