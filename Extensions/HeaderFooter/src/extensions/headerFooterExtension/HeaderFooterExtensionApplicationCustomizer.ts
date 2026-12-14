import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer, PlaceholderContent, PlaceholderName
} from '@microsoft/sp-application-base';
import { SPComponentLoader } from '@microsoft/sp-loader';
// import 'bootstrap/dist/css/bootstrap.min.css';
// import 'bootstrap/dist/js/bootstrap.bundle.min.js';
import "@pnp/sp/webs";
import "@pnp/sp/files";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { SPHttpClient } from '@microsoft/sp-http';
declare global {
  interface Window {
    jQuery: any;
    $: any;
  }
}


import { FooterMenuService, IFooterMenuItem } from './services/FooterMenuService';
import { FooterContactsService, IFooterContactItem } from './services/FooterContactsService';
import { FooterSocialService, IFooterSocialItem } from './services/FooterSocialService';

import { HeaderMenuService, renderHeaderMenu, renderHeaderMenuSimple, highlightActiveMenuItemUpdated, filterDashboardMenuItems } from './services/HeaderMenuService';

// import { SPEventArgs } from '@microsoft/sp-core-library';

import { PrayerTimesService, IPrayerTimes, IPrayerInfo, IWeatherData } from './services/PrayerTimesService';
import { TranslationService } from './services/TranslationService';
import { LoggerService } from './services/logService';
// NOTE: WebpartAnimation.css is injected at runtime in _injectWebpartAnimationStyles()
// instead of imported here, because SPFx cannot resolve a plain .css side-effect import (ts(2882)).


const LOG_SOURCE: string = 'HeaderFooterExtensionApplicationCustomizer';

// Extend window interface for script loading tracking
declare global {
  interface Window {
    translationScriptLoaded?: boolean;
  }
}

export interface IHeaderFooterExtensionApplicationCustomizerProperties {
  standalone?: boolean;
  siteCssFileName?: string;
  headerHtmlLibraryPath: string; // e.g. "ExtensionCSS"
  headerHtmlFileName: string;    // e.g. "header.html"
  footerHtmlLibraryPath: string; // e.g. "ExtensionCSS"
  footerHtmlFileName: string;    // e.g. "footer.html"
  // Prayer times configuration
  prayerCity?: string;           // e.g. "Dubai"
  prayerCountry?: string;        // e.g. "UAE"
  prayerMethod?: number;         // Islamic calculation method (1-12)
  prayerRefreshInterval?: number; // Refresh interval in minutes (default: 60)
}

export default class HeaderFooterExtensionApplicationCustomizer
  extends BaseApplicationCustomizer<IHeaderFooterExtensionApplicationCustomizerProperties> {

  private _headerElement: HTMLElement | undefined;
  private _footerElement: HTMLElement | undefined;
  private _observer: MutationObserver | undefined;
  private _documentObserver: MutationObserver | undefined;
  private _isInitialized: boolean = false;
  private _isRendering: boolean = false;
  private _lastUrl: string = '';
  private _dashboardPermissionWebUrl: string = '';
  private _dashboardPermissionCheck: Promise<boolean> | undefined;
  private _notificationButton: HTMLElement | undefined; // Keep notification button stable
  private _quickTourButton: HTMLElement | undefined; // Keep QuickTour button stable
  // Prayer times properties
  private prayerService: PrayerTimesService = {} as PrayerTimesService;
  private prayerTimes: IPrayerTimes | null = null;
  private prayerRefreshTimer: number | undefined;
  private translationService: TranslationService = {} as TranslationService;

  private footerMenuService: FooterMenuService = {} as FooterMenuService;
  private footerContactsService: FooterContactsService = {} as FooterContactsService;
  private footerSocialService: FooterSocialService = {} as FooterSocialService;
  private _footerFetchAttempts: number = 0;
  private readonly _maxFooterFetchAttempts: number = 4;
  private _footerRetryTimer: number | undefined;
  private _trustedDomains: string[] = [];
  private _pendingExternalUrl: string = '';
  private _pendingExternalTarget: string = '_self';
  private _isExternalLinkListenerAttached: boolean = false;
  // public async refreshFooter(): Promise<void> {
  //   if (this.footerMenuService) {
  //     console.log("Refresh 1");
  //     await this.footerMenuService.refreshFooterMenu(this._footerElement);
  //     Log.info(LOG_SOURCE, 'Footer menu refreshed');
  //   }
  // }
  private standaloneHeader?: PlaceholderContent;
  private standaloneFooter?: PlaceholderContent;
  private standaloneCss?: HTMLLinkElement;

  private readonly renderStandalone = (): void => {
    if (!this.standaloneHeader) {
      this.standaloneHeader = this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top, {
        onDispose: () => { this.standaloneHeader = undefined; }
      });
      if (this.standaloneHeader) {
        this.loadStandaloneHtml(this.standaloneHeader, this.properties.headerHtmlLibraryPath, this.properties.headerHtmlFileName || 'policy-hub-header.html').catch(console.error);
      }
    }
    if (!this.standaloneFooter && this.properties.footerHtmlFileName) {
      this.standaloneFooter = this.context.placeholderProvider.tryCreateContent(PlaceholderName.Bottom, {
        onDispose: () => { this.standaloneFooter = undefined; }
      });
      if (this.standaloneFooter) {
        this.loadStandaloneHtml(this.standaloneFooter, this.properties.footerHtmlLibraryPath, this.properties.footerHtmlFileName).catch(console.error);
      }
    }
  };

  private standaloneAssetUrl(library: string | undefined, name: string): string {
    const path = (library || 'ExtensionCSS').split('/').filter(Boolean).map(encodeURIComponent).join('/');
    return this.context.pageContext.web.absoluteUrl.replace(/\/$/, '') + '/' + path + '/' + encodeURIComponent(name);
  }

  private async loadStandaloneHtml(placeholder: PlaceholderContent, library: string, name: string): Promise<void> {
    const response = await this.context.spHttpClient.get(this.standaloneAssetUrl(library, name), SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error('Unable to load HeaderFooter asset ' + name + ' (' + response.status + ')');
    }
    const html = await response.text();
    placeholder.domElement.innerHTML = html;
  }

  public async onInit(): Promise<void> {
    if (this.properties.standalone === true) {
      if (this.properties.siteCssFileName) {
        this.standaloneCss = document.createElement('link');
        this.standaloneCss.rel = 'stylesheet';
        this.standaloneCss.href = this.standaloneAssetUrl(this.properties.headerHtmlLibraryPath, this.properties.siteCssFileName);
        document.head.appendChild(this.standaloneCss);
      }
      this.context.placeholderProvider.changedEvent.add(this, this.renderStandalone);
      this.renderStandalone();
      return;
    }
    Log.info(LOG_SOURCE, `✅ Initialized HeaderFooterExtensionApplicationCustomizer`);
    LoggerService.init(this.context);



    // ✅ Set favicon
    this._setFavicon();

    // ✅ EXECUTE IMMEDIATELY - Before any SharePoint rendering
    this._enforceSharePointLanguage();

    // ✅ Force direction based on URL (overrides browser language)
    this._forceDirectionFromUrl();

    if (await this._enforceDashboardPagePermission()) {
      return Promise.resolve();
    }

    // ✅ MINIMAL BUT EFFECTIVE: Prevent browser translation
    this._preventBrowserTranslation();

    setTimeout(() => {
      this._hideAdminManageCareerButtons();
    }, 200);

    // ✅ Hook into SharePoint navigation events using BreadCrumb-style detection
    this.context.application.navigatedEvent.add(this, () => {
      //console.log("🔄 Navigation detected, updating header state...");
      this._enforceSharePointLanguage(); // Force SharePoint language on navigation
      this._forceDirectionFromUrl(); // Force direction on navigation
      void this._enforceDashboardPagePermission();
      this._handleNavigationUpdate();
      this._applyDynamicYear()
      //this.refreshFooter();// New method for navigation handling (includes search redirect setup if re-rendered)
    });


    // ✅ Additional initialization logic

    // 1. Load scripts
    await this._loadExternalScripts();

    // 2. Initialize services
    this._initializeTranslationService();
    this._initializePrayerService();        // << MUST BE BEFORE injection
    this._initializeFooterMenuService();
    this._initializeFooterContactsService();
    this._initializeFooterSocialService();

    // 3. Inject prayer times & weather AFTER services setup
    await this._injectPrayerTimesAndWeather();  // << FIXED

    // 4. Setup observers and carousels
    this._setupDOMObserver();
    this._setupSPCanvasRecreationObserver();
    this._applyDynamicYear();
    this._initCelebrationCarousel();
    this._initOffersCarousel();
    this._initQuoteCarouselAndTitles();
    // this.loadRecaptchaV2();
    this._initWebpartScrollAnimation(); // Initialize scroll-triggered fade-up animations

    void this._initExternalLinkInterceptor(); // Initialize external link popup & TrustedSites check


    //Disable navigationPreload
    //   if ('serviceWorker' in navigator) {
    //     try {
    //       navigator.serviceWorker.ready
    //         .then((reg: any) => reg.navigationPreload?.disable?.())
    //         .catch(() => {});
    //     } catch {}
    //   }

    //   return Promise.resolve();
  }
  // private loadRecaptchaV2(): void {
  //   if (document.getElementById("recaptcha-v2-script")) return;

  //   const script = document.createElement("script");
  //   script.id = "recaptcha-v2-script";
  //   script.src = `${this.context.pageContext.site.absoluteUrl}/Assets/DubaiHealth/JS/api.js`;
  //   script.async = true;
  //   script.defer = true;

  //   document.head.appendChild(script);
  // }

  /**
   * Initialize scroll-triggered fade-up animations for webparts
   * - First 3 elements (first 2 on mobile <= 768px): Always visible, no animation
   * - Elements 4+: Fade up from 60px below when scrolling down
   * - Animation repeats each time you scroll down to element
   */
  private _initWebpartScrollAnimation(): void {
    // Inject animation styles once (replaces the bundled WebpartAnimation.css import,
    // which SPFx cannot resolve for a plain .css side-effect import -> ts(2882)).
    this._injectWebpartAnimationStyles();

    // DESIGN NOTE (fail-safe):
    // Elements are NEVER hidden by a persistent CSS class. The previous approach
    // (opacity:0 on `.webpart-animate`, visible only with `.fade-up-animate`)
    // broke whenever SharePoint/React re-rendered a ControlZone and rewrote its
    // className: the hidden class was re-applied, but observer.observe() on an
    // already-observed element is a no-op, so no intersection event ever fired
    // again and the webpart stayed invisible forever.
    //
    // Now the fade-up is a one-shot Web Animations API effect played when the
    // element enters the viewport. Outside of that ~1s animation the element is
    // in its natural, fully visible state - if anything goes wrong, the worst
    // case is "no animation", never "missing webpart".

    const prefersReducedMotion =
      !!window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    const canAnimate = 'animate' in Element.prototype;

    // State is tracked in WeakSets (not classes) so React className rewrites
    // cannot corrupt it, and detached elements are garbage-collected.
    const observed = new WeakSet<Element>(); // elements registered with the observer
    const shown = new WeakSet<Element>();    // elements that already played for the current pass

    const playFadeUp = (el: HTMLElement): void => {
      if (!canAnimate || prefersReducedMotion) return;
      el.animate(
        [
          { opacity: 0, transform: 'translateY(60px)' },
          { opacity: 1, transform: 'translateY(0)' }
        ],
        // fill:'none' -> once finished, no inline opacity/transform is left
        // behind (also avoids a lingering transform breaking position:fixed
        // popups/modals inside webparts).
        { duration: 1000, easing: 'ease-out', fill: 'none' }
      );
    };

    const observer = new IntersectionObserver((entries) => {
      entries.forEach(entry => {
        const el = entry.target as HTMLElement;

        if (entry.isIntersecting) {
          // Leading webparts (first 2 on mobile, first 3 on desktop) never animate
          if (el.classList.contains('webpart-skip-animation')) return;

          if (!shown.has(el)) {
            shown.add(el);
            // Kept for existing CSS that targets this class (e.g. case-history min-height).
            el.classList.add('fade-up-animate');
            playFadeUp(el);
          }
          return;
        }

        // Left the viewport BELOW (user scrolled up past it): allow it to
        // replay next time the user scrolls down to it. Elements that left
        // through the TOP are not re-armed.
        const rootBottom = entry.rootBounds ? entry.rootBounds.bottom : window.innerHeight;
        if (entry.boundingClientRect.top >= rootBottom) {
          shown.delete(el);
        }
      });
    }, {
      threshold: 0,
      rootMargin: '0px'
    });

    const register = (el: Element, markerClass: string): void => {
      // Re-apply the marker class if React wiped it (harmless, purely a marker).
      if (!el.classList.contains(markerClass)) {
        el.classList.add(markerClass);
      }
      if (!observed.has(el)) {
        observed.add(el);
        observer.observe(el);
      }
    };

    // Number of leading webparts that never animate:
    // - Mobile (<= 768px, same breakpoint as Workspace.css): first 2
    // - Desktop/tablet: first 3
    const mobileQuery = window.matchMedia('(max-width: 768px)');
    const getSkipCount = (): number => (mobileQuery.matches ? 2 : 3);

    // Setup animation for all webparts
    const setupWebparts = (): void => {
      const webparts = document.querySelectorAll('.ControlZone.ControlZone--clean');
      const skipCount = getSkipCount();

      webparts.forEach((webpart: Element, index: number) => {
        // Leading elements - always visible, no animation
        if (index < skipCount) {
          if (!webpart.classList.contains('webpart-skip-animation')) {
            webpart.classList.add('webpart-skip-animation');
          }
          return;
        }
        // Remaining elements - fade-up on enter.
        // Remove the skip marker in case the viewport changed from desktop to
        // mobile (e.g. rotation), so the 3rd webpart starts animating.
        webpart.classList.remove('webpart-skip-animation');
        register(webpart, 'webpart-animate');
      });
    };

    // Re-evaluate which webparts skip the animation when crossing the breakpoint
    const onBreakpointChange = (): void => setupWebparts();
    if (typeof mobileQuery.addEventListener === 'function') {
      mobileQuery.addEventListener('change', onBreakpointChange);
    } else {
      // Older Safari
      mobileQuery.addListener(onBreakpointChange);
    }

    // Setup animation for case history cards
    const setupCaseHistoryCards = (): void => {
      document.querySelectorAll('.case-history-item').forEach((card: Element) => {
        register(card, 'case-history-animate');
      });
    };

    // Initialize
    setTimeout(() => {
      setupWebparts();
      setupCaseHistoryCards();
    }, 100);

    // Watch for new webparts / re-renders (batched to one pass per frame)
    let scheduled = false;
    new MutationObserver(() => {
      if (scheduled) return;
      scheduled = true;
      requestAnimationFrame(() => {
        scheduled = false;
        setupWebparts();
        setupCaseHistoryCards();
      });
    }).observe(document.body, {
      childList: true,
      subtree: true
    });

    //console.log('✅ [Webpart Animation] Fade-up animation initialized (first 3 skipped, scroll-down only)');
  }

  /**
   * Inject the webpart fade-up animation CSS as an inline <style> tag.
   * Runtime injection is used instead of `import './WebpartAnimation.css'`
   * because SPFx has no type declarations for plain .css side-effect imports (ts(2882)),
   * and it keeps this in line with how the rest of the extension loads CSS.
   */
  private _injectWebpartAnimationStyles(): void {
    const STYLE_ID = 'dhc-webpart-animation-styles';
    if (document.getElementById(STYLE_ID)) {
      return; // already injected
    }

    const style = document.createElement('style');
    style.id = STYLE_ID;
    // NOTE: there is intentionally NO hidden resting state (no opacity:0 on
    // .webpart-animate / .case-history-animate). The fade-up itself is played
    // via the Web Animations API in _initWebpartScrollAnimation(), so a webpart
    // can never get stuck invisible if a class is lost or an event is missed.
    style.textContent = `
/* First 3 elements - always visible, no animation */
.ControlZone.ControlZone--clean.webpart-skip-animation {
  opacity: 1 !important;
  transform: translateY(0) !important;
}
`;
    document.head.appendChild(style);
  }

  /**
   * Get base site URL (removes language segments from URL)
   */
  private get baseSiteUrl(): string {
    const currentUrl = window.location.href;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);

      // Find index of 'English' or 'Arabic'
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      // If found, slice everything before that
      const baseSegments =
        langIndex !== -1 ? pathSegments.slice(0, langIndex) : pathSegments;

      return `${url.origin}/${baseSegments.join('/')}`;
    } catch (error) {
      // console.error('[HeaderFooterExtension] Error parsing baseSiteUrl:', error);
      // fallback: strip manually
      return currentUrl
        .replace(/\/Arabic(\/|$)/i, '')
        .replace(/\/English(\/|$)/i, '');
    }
  }

  /**
   * Set favicon for the site page
   */
  private _setFavicon(): void {
    const faviconUrl = `${this.baseSiteUrl}/Assets/DubaiHealth/Icons/favicon.ico`;

    const link = document.querySelector("link[rel*='icon']") || document.createElement("link");
    link.setAttribute("rel", "shortcut icon");
    link.setAttribute("href", faviconUrl);
    document.head.appendChild(link);
  }
  /**
   * Load external scripts
   */
  // private async _loadExternalScripts(): Promise<void> {

  //   // Load local CSS from SharePoint using dynamic URL construction
  //   const tenantUrl = this.context.pageContext.site.absoluteUrl;
  //   // const tenantUrl = this.context.pageContext.site.absoluteUrl;

  //   // 🚫 Avoid loading custom branding on system pages
  //   if (!this._isSystemPage()) {
  //     SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/styles.css`);
  //   } else {
  //     console.log("⛔ Skipped loading styles.css on system pages");
  //   }
  //   // SPComponentLoader.loadCss(`${tenantUrl}/Assets/fonts/font-awesome.css`);
  //   SPComponentLoader.loadCss('https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css');

  //   // Load Bootstrap CSS
  //   SPComponentLoader.loadCss("https://cdn.jsdelivr.net/npm/bootstrap@5.3.7/dist/css/bootstrap.min.css");
  //   SPComponentLoader.loadCss("https://cdnjs.cloudflare.com/ajax/libs/OwlCarousel2/2.3.4/assets/owl.carousel.min.css");
  //   SPComponentLoader.loadCss("https://cdnjs.cloudflare.com/ajax/libs/OwlCarousel2/2.3.4/assets/owl.theme.default.min.css");

  //   try {
  //     // const tAll = performance.now();
  //     // let t = performance.now();
  //     // await SPComponentLoader.loadScript("https://code.jquery.com/jquery-3.6.0.min.js");
  //     await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/jQueryv3.6.0.js`);
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'jQuery' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // t = performance.now();
  //     // await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/common2.js?Rev=1.0.0.7`);
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'common2' loaded in ${Math.round(performance.now() - t)}ms`);
  //     // ✅ common2.js commented out - using HeaderFooter extension logo injection instead

  //     // t = performance.now();
  //     // Check if translation script is already loaded to prevent duplicates
  //     if (!window.translationScriptLoaded) {
  //       await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/translation1.js?Rev=1.0.0.5`);
  //       window.translationScriptLoaded = true;
  //       console.log(`✅ [${LOG_SOURCE}] Translation script loaded successfully`);
  //       this._initializeTranslationService();
  //     } else {
  //       console.log(`⚠️ [${LOG_SOURCE}] Translation script already loaded, skipping`);
  //     }
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'translation1' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // t = performance.now();
  //     await SPComponentLoader.loadScript("https://cdn.jsdelivr.net/npm/bootstrap@5.3.7/dist/js/bootstrap.bundle.min.js");
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'bootstrap' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // t = performance.now();
  //     await SPComponentLoader.loadScript("https://cdnjs.cloudflare.com/ajax/libs/OwlCarousel2/2.3.4/owl.carousel.min.js");
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'owl.carousel' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // t = performance.now();
  //     await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/caroussel.js?Rev=1.0.0.1`);
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'caroussel' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // t = performance.now();
  //     await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/offers3.js?Rev=1.0.0.2`);
  //     await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/quoteCarousel.js?Rev=1.0.0.9`);
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'offers3' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // t = performance.now();
  //     await SPComponentLoader.loadScript(`${tenantUrl}/Assets/DubaiHealth/JS/holidayStatus.js?Rev=1.0.0.7`);
  //     // console.log(`[${LOG_SOURCE}] ⏱ JS 'holidayStatus' loaded in ${Math.round(performance.now() - t)}ms`);

  //     // ✅ NEW: new-joiner-period-filter.js removed - now using server-side filtering in DAHCNetwaysDynamicListing webpart
  //     // Date filtering is now configured in webpart property pane (Server-Side Date Filtering section)
  //     console.log("[HeaderFooterExtensionApplicationCustomizer] 🔵 All JS loaded");
  //     // console.log(`[${LOG_SOURCE}] ⏱ All JS loaded in ${Math.round(performance.now() - tAll)}ms`);
  //   } catch (error) {
  //     await LoggerService.logError(error, "Script Load Error ");

  //     console.error("❌ Failed to load one or more scripts", error);
  //   }
  // }
  private async _loadExternalScripts(): Promise<void> {

    const tenantUrl = this.context.pageContext.site.absoluteUrl;

    try {

      // Load CSS safely
      // Load styles.css on regular pages AND on the search page (/_layouts/15/search.aspx)
      const isSearchPage = window.location.pathname.toLowerCase().includes('/search.aspx');
      //console.log("Calling styles.css 1");
      if (!this._isSystemPage() || isSearchPage) {
        //console.log(`Calling styles.css 1 (isSearchPage=${isSearchPage})`);
        SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/styles.css`);
        SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/DH_styles.css`);
      }

      SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/all.min.css`);
      SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/bootstrap.min.css`);
      // SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/owl.carousel.min.css`);
      // SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/owl.theme.default.min.css`);
      SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/fonts/font-awesome.css`);

      const safeLoad = (url: string): Promise<void> => {
        return SPComponentLoader.loadScript(url)
          .then(() => { }
            // console.log("✅ Loaded:", url)s
          )
          .catch((err) => {
            // console.error("❌ Failed to load script:", url, err);
          });
      };

      // 🟦 ALWAYS FIRST — BLOCKING jQuery
      await safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/jquery-3.6.0.min.js`);
      // 🔵 Fire others AFTER jQuery is guaranteed loaded
      safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/translation1.js?Rev=1.0.0.9`);
      safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/bootstrap.bundle.min.js`);
      // safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/owl.carousel.min.js`);

      // safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/offers3.js?Rev=1.0.0.2`);
      // safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/quoteCarouselWithTitles.js?Rev=1.0.2.10`);
      // safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/holidayStatus.js?Rev=1.0.1.0`);
      // safeLoad(`${tenantUrl}/Assets/DubaiHealth/JS/faq-support-contact-script.js?Rev=1.0.0.2`);

    } catch (err) {
      // console.error("❌ Script loader general failure", err);
    }

    return Promise.resolve();
  }



  private _isSystemPage(): boolean {
    const url = window.location.pathname.toLowerCase();

    return (
      // SharePoint system layouts
      url.includes("/_layouts/") ||

      // List form pages (new, edit, display)
      url.includes("/newform.aspx") ||
      url.includes("/editform.aspx") ||
      url.includes("/dispform.aspx") ||

      // List view pages (AllItems, Pending Items, any .aspx inside /lists/)
      url.includes("/lists/") ||

      // Library forms
      url.includes("/forms/") ||

      // Settings and permissions
      url.endsWith("/settings.aspx") ||
      url.includes("/permissions.aspx") ||
      url.includes("/sitepages/forms/")
    );
  }

  // private _quickTourVisibilityObserver: MutationObserver | undefined;
  // private _quickTourVisibilityRetries: number = 0;
  // private readonly _maxQuickTourRetries: number = 10;

  /**
   * Update QuickTour button visibility based on page type
   * Uses delayed checks and MutationObserver to wait for QuickTour extension to create button
   */
  // private _updateQuickTourButtonVisibility(isQuickTourPage: boolean): void {
  //   const placeholder = this._headerElement?.querySelector('.tour-button-placeholder') as HTMLElement | null;

  //   if (!placeholder) {
  //     // Retry if placeholder doesn't exist yet (might be created later)
  //     if (this._quickTourVisibilityRetries < this._maxQuickTourRetries) {
  //       this._quickTourVisibilityRetries++;
  //       setTimeout(() => this._updateQuickTourButtonVisibility(isQuickTourPage), 200);
  //     }
  //     return;
  //   }

  //   // Reset retry counter when placeholder is found
  //   this._quickTourVisibilityRetries = 0;

  //   // Always show on homepage - never hide it
  //   if (isQuickTourPage) {
  //     placeholder.style.removeProperty('display');
  //     placeholder.style.removeProperty('visibility');
  //     placeholder.classList.remove('hidden');
  //     placeholder.removeAttribute('hidden');
  //     console.log('✅ [HeaderFooter] QuickTour placeholder shown (homepage detected)');

  //     // Set up observer to watch for button creation and ensure it stays visible
  //     this._watchQuickTourButtonCreation(placeholder, isQuickTourPage);
  //     return;
  //   }

  //   // For non-homepage: check if button exists before hiding
  //   this._checkAndUpdateVisibility(placeholder, isQuickTourPage);
  // }

  /**
   * Watch for QuickTour button creation using MutationObserver
   */
  // private _watchQuickTourButtonCreation(placeholder: HTMLElement, isQuickTourPage: boolean): void {
  //   // Disconnect existing observer
  //   if (this._quickTourVisibilityObserver) {
  //     this._quickTourVisibilityObserver.disconnect();
  //   }

  //   // Check immediately
  //   this._ensureButtonVisible(placeholder);

  //   // Set up observer to watch for button creation
  //   this._quickTourVisibilityObserver = new MutationObserver(() => {
  //     this._ensureButtonVisible(placeholder);
  //   });

  //   this._quickTourVisibilityObserver.observe(placeholder, {
  //     childList: true,
  //     subtree: true,
  //     attributes: true,
  //     attributeFilter: ['data-qt-injected', 'style', 'class']
  //   });

  //   // Also check after delays to catch button creation
  //   setTimeout(() => this._ensureButtonVisible(placeholder), 500);
  //   setTimeout(() => this._ensureButtonVisible(placeholder), 1000);
  //   setTimeout(() => this._ensureButtonVisible(placeholder), 2000);
  // }

  /**
   * Ensure button/placeholder is visible (for homepage)
   */
  // private _ensureButtonVisible(placeholder: HTMLElement): void {
  //   const existingButton = placeholder.querySelector('button, .customTourButton, .profileTourButton');
  //   const hasButton = existingButton !== null || placeholder.getAttribute('data-qt-injected') === 'true';

  //   if (hasButton || placeholder.style.display === 'none') {
  //     placeholder.style.removeProperty('display');
  //     placeholder.style.removeProperty('visibility');
  //     placeholder.classList.remove('hidden');
  //     placeholder.removeAttribute('hidden');
  //     console.log('✅ [HeaderFooter] QuickTour button/placeholder ensured visible');
  //   }
  // }

  /**
   * Check if button exists and update visibility accordingly (for non-homepage)
   */
  // private _checkAndUpdateVisibility(placeholder: HTMLElement, isQuickTourPage: boolean): void {
  //   const existingButton = placeholder.querySelector('button, .customTourButton, .profileTourButton');
  //   const hasQuickTourButton = existingButton !== null || placeholder.getAttribute('data-qt-injected') === 'true';

  //   if (hasQuickTourButton) {
  //     // Button exists - keep it visible even on non-homepage
  //     placeholder.style.removeProperty('display');
  //     placeholder.style.removeProperty('visibility');
  //     placeholder.classList.remove('hidden');
  //     console.log('✅ [HeaderFooter] QuickTour button exists, keeping visible (even on non-homepage)');
  //   } else {
  //     // No button yet - check again after delay (QuickTour extension might create it)
  //     // if (this._quickTourVisibilityRetries < this._maxQuickTourRetries) {
  //     //   this._quickTourVisibilityRetries++;
  //     //   setTimeout(() => {
  //     //     this._checkAndUpdateVisibility(placeholder, isQuickTourPage);
  //     //   }, 300);
  //     // } else {
  //     //   // After max retries, hide if still no button
  //     //   placeholder.style.setProperty('display', 'none');
  //     //   placeholder.classList.add('hidden');
  //     //   console.log('⚠️ [HeaderFooter] QuickTour placeholder hidden (not homepage, no button after retries)');
  //     // }
  //   }
  // }

  /**
   * Check if current path is the unified homepage
   * Only matches exactly /English/SitePages/Home.aspx or /Arabic/SitePages/Home.aspx
   * Does NOT match subsite home pages like /English/Template01/SitePages/Home.aspx
   */
  private _isHomePage(currentPath: string, sitePath: string): boolean {
    // Normalize paths for comparison
    const normalizedCurrent = currentPath.toLowerCase().replace(/\/$/, '');
    const normalizedSite = sitePath.toLowerCase().replace(/\/$/, '');

    // Only exact matches for unified homepage paths (no subsites)
    const exactPaths = [
      `${normalizedSite}/english/sitepages/home.aspx`,
      `${normalizedSite}/arabic/sitepages/home.aspx`
    ];

    return exactPaths.indexOf(normalizedCurrent) !== -1;
  }

  /**
 * Minimal but effective browser translation prevention
 */
  private _preventBrowserTranslation(): void {
    // Add meta tag immediately (before page renders)
    const meta = document.createElement('meta');
    meta.name = 'google';
    meta.content = 'notranslate';
    document.head.insertBefore(meta, document.head.firstChild);

    // Add notranslate class to body and html
    document.documentElement.classList.add('notranslate');
    document.body?.classList.add('notranslate');

    // Set translate="no" on html and body
    document.documentElement.setAttribute('translate', 'no');
    document.body?.setAttribute('translate', 'no');

    // Apply to all SharePoint containers immediately
    const applyToSharePoint = (): void => {
      const selectors = [
        '#SuiteNavWrapper',
        '.ms-CommandBar',
        '#DeltaTopNavigation',
        '.SPCanvas',
        '[data-automation-id="CanvasZone"]'
      ];

      selectors.forEach(selector => {
        document.querySelectorAll(selector).forEach(el => {
          el.classList.add('notranslate');
          el.setAttribute('translate', 'no');
        });
      });
    };

    // Apply immediately and after DOM ready
    applyToSharePoint();

    // Re-apply on mutation for dynamically loaded elements
    const observer = new MutationObserver(() => {
      applyToSharePoint();
    });

    observer.observe(document.body, {
      childList: true,
      subtree: true
    });

    //console.log('🌐 [Translation] Browser translation prevention active');
  }

  private _initCelebrationCarousel(): void {
    let initialized = false;

    const maybeInit = (): void => {
      if (initialized) return;
      const w = window as unknown as { initCelebrateGallery?: () => void };
      const el = document.getElementById('TeamCelebration');
      if (el && typeof w.initCelebrateGallery === 'function') {
        initialized = true;
        w.initCelebrateGallery();
      }
    };

    const observer = new MutationObserver(() => {
      maybeInit();
      if (initialized) observer.disconnect();
    });
    observer.observe(document.body, { childList: true, subtree: true });

    // Immediate attempt in case element already exists
    maybeInit();
  }

  private _initOffersCarousel(): void {
    let initialized = false;

    const maybeInit = (): void => {
      if (initialized) return;
      const w = window as unknown as { initOffersCarousel?: () => void };
      const el = document.getElementById('offersCarousel');
      if (el && typeof w.initOffersCarousel === 'function') {
        initialized = true;
        w.initOffersCarousel();
      }
    };

    const observer = new MutationObserver(() => {
      maybeInit();
      if (initialized) observer.disconnect();
    });
    observer.observe(document.body, { childList: true, subtree: true });

    // Immediate attempt in case element already exists
    maybeInit();
  }

  private _initQuoteCarouselAndTitles(): void {
    let titlesInitialized = false;
    let observer: MutationObserver | null = null;

    const maybeInit = (): void => {
      const w = window as unknown as {
        replaceQuoteTitles?: () => Promise<void>;
      };

      // Initialize titles
      if (!titlesInitialized) {
        const quoteHeader = document.querySelector('.quote-header');
        if (quoteHeader && typeof w.replaceQuoteTitles === 'function') {
          titlesInitialized = true;
          w.replaceQuoteTitles().catch((err) => {
            // console.error('Error initializing quote titles:', err);
          });
        }
      }

      // Disconnect observer once titles are initialized
      if (titlesInitialized && observer) {
        observer.disconnect();
      }
    };

    observer = new MutationObserver(() => {
      maybeInit();
    });
    observer.observe(document.body, { childList: true, subtree: true });

    maybeInit();
  }

  private _initializeFooterSocialService(): void {
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const parentSiteUrl = `${tenantUrl}/English`;

    this.footerSocialService = new FooterSocialService({
      spHttpClient: this.context.spHttpClient,
      siteUrl: parentSiteUrl
    });

    Log.info(LOG_SOURCE, `Footer social service initialized for ${parentSiteUrl}`);
  }
  private _initializeFooterContactsService(): void {
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const parentSiteUrl = `${tenantUrl}/English`;

    this.footerContactsService = new FooterContactsService({
      spHttpClient: this.context.spHttpClient,
      siteUrl: parentSiteUrl
    });

    Log.info(LOG_SOURCE, `Footer contacts service initialized for ${parentSiteUrl}`);
  }

  private _initializeFooterMenuService(): void {
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const parentSiteUrl = `${tenantUrl}/English`;

    this.footerMenuService = new FooterMenuService({
      spHttpClient: this.context.spHttpClient,
      siteUrl: parentSiteUrl
    });

    Log.info(LOG_SOURCE, `Footer menu service initialized for ${parentSiteUrl}`);
  }


  private _setFooterYear = (): boolean => {
    const year = new Date().getFullYear().toString();

    const en = document.getElementById('copyright-en');
    const ar = document.getElementById('copyright-ar');

    if (en) en.textContent = `© ${year} Dubai Health. All rights reserved.`;
    if (ar) {
      // If you want Eastern Arabic numerals, uncomment the next 2 lines:
      const easternYear = this._toEasternArabicDigits(year);
      ar.textContent = `© ${easternYear} دبي الصحية. جميع الحقوق محفوظة.`;
      // ar.textContent = `© ${year} دبي الصحية. جميع الحقوق محفوظة.`;
      // Ensure RTL, in case it's missing in the markup:
      if (!ar.getAttribute('dir')) ar.setAttribute('dir', 'rtl');
    }
    return !!(en && ar);
  };

  private _hideAdminManageCareerButtons(): void {
    const path = window.location.pathname.toLowerCase();

    // Only target the admin page
    if (!path.includes('/admin/managecareer')) return;

    // Hide translation button
    const translationBtn =
      document.querySelector('.translation-btn') ||
      document.querySelector('#translation-btn') ||
      document.querySelector('[data-translation]');

    if (translationBtn) {
      (translationBtn as HTMLElement).style.display = 'none';
    }

    // Hide notification button
    const notificationBtn =
      document.querySelector('.notification-btn') ||
      document.querySelector('#notification-button') ||
      document.querySelector('.header-notification');

    if (notificationBtn) {
      (notificationBtn as HTMLElement).style.display = 'none';
    }

    // console.log('✅ Admin ManageCareer: translation & notification buttons hidden');
  }

  /** Observes the DOM until the footer spans exist, then fills once and disconnects */
  private _applyDynamicYear = (): void => {
    // Try immediately (works if footer already rendered)
    if (this._setFooterYear()) return;

    const observer = new MutationObserver(() => {
      if (this._setFooterYear()) {
        observer.disconnect();
      }
    });

    observer.observe(document.body, { childList: true, subtree: true });

    // Safety timeout to stop observing after a while (optional)
    setTimeout(() => observer.disconnect(), 15000);
  };

  /** Optional: convert 0-9 to Eastern Arabic numerals for AR */
  private _toEasternArabicDigits = (western: string): string => {
    // const map: Record<string, string> = {
    //   '0': '٠', '1': '١', '2': '٢', '3': '٣', '4': '٤', '5': '٥', '6': '٦', '7': '٧', '8': '٨', '9': '٩'
    // };
    const map: Record<string, string> = {
      '0': '0', '1': '1', '2': '2', '3': '3', '4': '4', '5': '5', '6': '6', '7': '7', '8': '8', '9': '9'
    };
    return western.replace(/\d/g, d => map[d]);
  };

  /**
   * Convert numeric content inside Arabic UI elements to Eastern Arabic digits
   * Mirrors the behavior implemented in DahcNetwaysDynamicListing
   */
  private _applyArabicNumerals(): void {
    if (!this.translationService || !this.translationService.isArabic()) {
      return;
    }

    const selectors = ['.hide-en', '[data-apply-eastern-digits="true"]'];
    selectors.forEach(selector => {
      document.querySelectorAll(selector).forEach(element => {
        this._convertElementDigits(element as HTMLElement);
      });
    });
  }

  /**
   * Replace western digits in text nodes within the provided element
   */
  private _convertElementDigits(element: HTMLElement): void {
    if (element.dataset?.skipArabicDigits === 'true') {
      return;
    }

    const convertText = (value: string): string => {
      if (!value) {
        return value;
      }
      return this.translationService?.toEasternArabicDigits(value) || this._toEasternArabicDigits(value);
    };

    const walker = document.createTreeWalker(
      element,
      NodeFilter.SHOW_TEXT,
      {
        acceptNode: (node: Node): number => {
          return /\d/.test(node.nodeValue || '') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
        }
      }
    );

    while (walker.nextNode()) {
      const textNode = walker.currentNode as Text;
      if (textNode.nodeValue) {
        textNode.nodeValue = convertText(textNode.nodeValue);
      }
    }

    if (element instanceof HTMLInputElement && /\d/.test(element.value)) {
      element.value = convertText(element.value);
    }

    if (element instanceof HTMLTextAreaElement && /\d/.test(element.value)) {
      element.value = convertText(element.value);
    }
  }
  private _initializeTranslationService(): void {
    this.translationService = TranslationService.getInstance();
    Log.info(LOG_SOURCE, `Translation service initialized for language: ${this.translationService.getCurrentLanguage()}`);
  }

  /**
   * Enforce SharePoint UI language immediately (before React renders)
   * Uses SPO_Language localStorage to control SharePoint's language pack selection
   */
  private _enforceSharePointLanguage(): void {
    const path = window.location.pathname.toLowerCase();

    if (path.includes('/arabic')) {
      localStorage.setItem('SPO_Language', 'ar-sa');
      sessionStorage.setItem('SPO_Language', 'ar-sa');
      //console.log(`🌐 [SharePoint UI] Set SPO_Language to ar-sa for Arabic subsite`);
    } else if (path.includes('/english')) {
      localStorage.setItem('SPO_Language', 'en-us');
      sessionStorage.setItem('SPO_Language', 'en-us');
      //console.log(`🌐 [SharePoint UI] Set SPO_Language to en-us for English subsite`);
    } else {
      // Default to English for root or other paths
      localStorage.setItem('SPO_Language', 'en-us');
      sessionStorage.setItem('SPO_Language', 'en-us');
      //console.log(`🌐 [SharePoint UI] Set SPO_Language to en-us for default path`);
    }
  }

  /**
   * Force direction (RTL/LTR) based on URL path
   * Overrides browser language settings AND SharePoint UI language
   */
  private _forceDirectionFromUrl(): void {
    const currentUrl = window.location.href.toLowerCase();

    // Detect language from URL
    const isArabic = currentUrl.includes('/arabic');
    const isEnglish = currentUrl.includes('/english');

    // Determine direction and language
    let direction: 'rtl' | 'ltr' = 'ltr'; // Default to LTR
    let language = 'en';
    let spoLanguage = 'en-us';

    if (isArabic) {
      direction = 'rtl';
      language = 'ar';
      spoLanguage = 'ar-sa';
    } else if (isEnglish) {
      direction = 'ltr';
      language = 'en';
      spoLanguage = 'en-us';
    }

    // Force direction on HTML element
    const htmlElement = document.documentElement;
    if (htmlElement.getAttribute('dir') !== direction) {
      htmlElement.setAttribute('dir', direction);
      // console.log(`🌐 [Direction] Forced dir="${direction}" based on URL`);
    }

    // ✅ Prevent browser auto-translation while keeping our manual language control
    htmlElement.setAttribute('translate', 'no');

    // Force direction on body element (additional override)
    const bodyElement = document.body;
    if (bodyElement) {
      bodyElement.setAttribute('dir', direction);
      // ✅ Also prevent translation on body
      bodyElement.setAttribute('translate', 'no');
    }

    // Set language attribute
    htmlElement.setAttribute('lang', language);

    // ✅ Force SharePoint UI Language (reinforce in case of navigation)
    localStorage.setItem('SPO_Language', spoLanguage);
    sessionStorage.setItem('SPO_Language', spoLanguage);
    //console.log(`🌐 [SharePoint UI] Reinforced SPO_Language to "${spoLanguage}" for ${language} subsite`);

    // Add a class to body for additional CSS targeting
    if (isArabic) {
      bodyElement?.classList.add('rtl-mode', 'arabic-mode');
      bodyElement?.classList.remove('ltr-mode', 'english-mode');
    } else {
      bodyElement?.classList.add('ltr-mode', 'english-mode');
      bodyElement?.classList.remove('rtl-mode', 'arabic-mode');
    }

    // Force direction on all SharePoint components and containers
    this._forceDirectionOnAllElements(direction);

    // Inject CSS to enforce direction styling
    this._injectDirectionCSS(direction);

    Log.info(LOG_SOURCE, `Direction forced to ${direction} (lang: ${language}) based on URL: ${window.location.pathname}`);

    // Set up a MutationObserver to prevent any script from changing the dir attribute
    this._setupDirectionObserver(direction);

    // Set up periodic check to ensure direction is maintained
    this._setupPeriodicDirectionCheck(direction);
  }

  /**
   * Force direction on specific SharePoint parent containers
   */
  private _forceDirectionOnAllElements(direction: 'rtl' | 'ltr'): void {
    // Target only the main CanvasZone parent containers (the parent divs you mentioned)
    const targetSelectors = [
      '[data-automation-id="CanvasZone"]', // Main parent container
      '.CanvasZone', // Backup selector
    ];

    // Apply direction to target containers
    targetSelectors.forEach(selector => {
      const elements = document.querySelectorAll(selector);
      elements.forEach(element => {
        if (element instanceof HTMLElement) {
          element.setAttribute('dir', direction);
          //console.log(`🌐 [Direction] Applied dir="${direction}" to:`, element.className);
        }
      });
    });

    //console.log(`🌐 [Direction] Applied dir="${direction}" to ${targetSelectors.length} parent CanvasZone containers`);
  }

  /**
   * Set up MutationObserver to continuously enforce direction
   * Prevents browser or other scripts from changing dir attribute
   */
  private _directionObserver: MutationObserver | undefined;

  private _setupDirectionObserver(expectedDirection: 'rtl' | 'ltr'): void {
    // Disconnect any existing observer
    if (this._directionObserver) {
      this._directionObserver.disconnect();
    }

    const htmlElement = document.documentElement;
    const bodyElement = document.body;

    // Create new observer to watch for attribute changes AND new CanvasZone elements
    this._directionObserver = new MutationObserver((mutations) => {
      mutations.forEach((mutation) => {
        // Handle attribute changes on HTML and body
        if (mutation.type === 'attributes' && (mutation.attributeName === 'dir' || mutation.attributeName === 'translate')) {
          const target = mutation.target as HTMLElement;
          const currentDir = target.getAttribute('dir');
          const currentTranslate = target.getAttribute('translate');

          // Only force back on HTML/body elements
          if (target.tagName === 'HTML' || target.tagName === 'BODY') {
            // Fix direction if changed
            if (currentDir !== expectedDirection && currentDir !== null) {
              // console.warn(`🌐 [Direction] Detected dir change to "${currentDir}" on ${target.tagName}, forcing back to "${expectedDirection}"`);
              target.setAttribute('dir', expectedDirection);
            }

            // ✅ Ensure translate="no" is always maintained
            if (currentTranslate !== 'no') {
              // console.warn(`🌐 [Translation] Detected translate="${currentTranslate}" on ${target.tagName}, forcing back to "no"`);
              target.setAttribute('translate', 'no');
            }
          }
        }

        // Handle new CanvasZone elements being added
        if (mutation.type === 'childList' && mutation.addedNodes.length > 0) {
          mutation.addedNodes.forEach((node) => {
            if (node.nodeType === Node.ELEMENT_NODE) {
              const element = node as HTMLElement;

              // Check if the new element is a CanvasZone or contains CanvasZones
              const canvasZones = element.matches?.('[data-automation-id="CanvasZone"], .CanvasZone')
                ? [element]
                : Array.from(element.querySelectorAll('[data-automation-id="CanvasZone"], .CanvasZone'));

              // Apply direction to found CanvasZones
              canvasZones.forEach((zone) => {
                if (zone instanceof HTMLElement && zone.getAttribute('dir') !== expectedDirection) {
                  zone.setAttribute('dir', expectedDirection);
                  // console.log(`🌐 [Direction] Applied dir="${expectedDirection}" to new CanvasZone`);
                }
              });
            }
          });
        }
      });
    });

    // Observe the entire document for changes
    this._directionObserver.observe(htmlElement, {
      attributes: true,
      attributeFilter: ['dir', 'lang', 'translate'], // ✅ Also watch translate attribute
      childList: true,
      subtree: true // Watch all descendants
    });

    if (bodyElement) {
      this._directionObserver.observe(bodyElement, {
        attributes: true,
        attributeFilter: ['dir', 'translate'], // ✅ Also watch translate attribute on body
        childList: true,
        subtree: true
      });
    }

    //console.log(`🌐 [Direction] MutationObserver active - watching for direction changes and new elements`);
  }

  /**
   * Inject CSS to enforce direction styling
   */
  private _directionStyleElement: HTMLStyleElement | undefined;

  private _injectDirectionCSS(direction: 'rtl' | 'ltr'): void {
    // Remove any existing direction style element
    if (this._directionStyleElement && this._directionStyleElement.parentNode) {
      this._directionStyleElement.parentNode.removeChild(this._directionStyleElement);
    }

    // Create new style element
    this._directionStyleElement = document.createElement('style');
    this._directionStyleElement.id = 'dhc-direction-override';

    const css = `
      /* Force direction on HTML and body */
      html, body {
        direction: ${direction} !important;
      }

      /* Force direction specifically on CanvasZone parent containers */
      [data-automation-id="CanvasZone"],
      .CanvasZone {
        direction: ${direction} !important;
      }
    `;

    this._directionStyleElement.textContent = css;
    document.head.appendChild(this._directionStyleElement);

    // ✅ Add meta tag to prevent Google Translate
    let metaTag = document.querySelector('meta[name="google"]');
    if (!metaTag) {
      metaTag = document.createElement('meta');
      metaTag.setAttribute('name', 'google');
      metaTag.setAttribute('content', 'notranslate');
      document.head.appendChild(metaTag);
      //console.log(`🌐 [Translation] Added meta tag to prevent Google Translate`);
    }

    //console.log(`🌐 [Direction] Injected CSS to enforce dir="${direction}" on CanvasZone containers`);
  }

  /**
   * Set up periodic check to ensure direction is maintained
   */
  private _directionCheckInterval: number | undefined;

  private _setupPeriodicDirectionCheck(expectedDirection: 'rtl' | 'ltr'): void {
    // Clear any existing interval
    if (this._directionCheckInterval) {
      clearInterval(this._directionCheckInterval);
    }

    // Check every 2 seconds
    this._directionCheckInterval = window.setInterval(() => {
      const htmlElement = document.documentElement;
      const bodyElement = document.body;
      const currentUrl = window.location.href.toLowerCase();

      // Determine expected SharePoint language
      let expectedSPOLanguage = 'en-us';
      if (currentUrl.includes('/arabic')) {
        expectedSPOLanguage = 'ar-sa';
      } else if (currentUrl.includes('/english')) {
        expectedSPOLanguage = 'en-us';
      }

      // ✅ Check SharePoint UI Language
      const currentSPOLanguage = localStorage.getItem('SPO_Language');
      if (currentSPOLanguage !== expectedSPOLanguage) {
        // console.warn(`🌐 [SharePoint UI] Periodic check: Correcting SPO_Language from "${currentSPOLanguage}" to "${expectedSPOLanguage}"`);
        localStorage.setItem('SPO_Language', expectedSPOLanguage);
        sessionStorage.setItem('SPO_Language', expectedSPOLanguage);
      }

      // Check HTML element direction
      if (htmlElement.getAttribute('dir') !== expectedDirection) {
        // console.warn(`🌐 [Direction] Periodic check: Correcting HTML dir to "${expectedDirection}"`);
        htmlElement.setAttribute('dir', expectedDirection);
      }

      // ✅ Check HTML element translation
      if (htmlElement.getAttribute('translate') !== 'no') {
        // console.warn(`🌐 [Translation] Periodic check: Correcting HTML translate to "no"`);
        htmlElement.setAttribute('translate', 'no');
      }

      // Check body element direction
      if (bodyElement && bodyElement.getAttribute('dir') !== expectedDirection) {
        // console.warn(`🌐 [Direction] Periodic check: Correcting body dir to "${expectedDirection}"`);
        bodyElement.setAttribute('dir', expectedDirection);
      }

      // ✅ Check body element translation
      if (bodyElement && bodyElement.getAttribute('translate') !== 'no') {
        // console.warn(`🌐 [Translation] Periodic check: Correcting body translate to "no"`);
        bodyElement.setAttribute('translate', 'no');
      }

      // Check all CanvasZone parent containers
      const canvasZones = document.querySelectorAll('[data-automation-id="CanvasZone"], .CanvasZone');
      canvasZones.forEach((zone) => {
        if (zone instanceof HTMLElement && zone.getAttribute('dir') !== expectedDirection) {
          zone.setAttribute('dir', expectedDirection);
          //console.log(`🌐 [Direction] Periodic check: Corrected CanvasZone dir to "${expectedDirection}"`);
        }
      });
    }, 2000);

    //console.log(`🌐 [Direction] Periodic direction check active for HTML, body, and CanvasZone containers (every 2 seconds)`);
  }

  /**
   * Safely access translation service with fallback
   */
  // private getSafeTranslationService(): TranslationService | null {
  //   return this.translationService || null;
  // }


  // private _initializePrayerService(): void {
  //   // Initialize prayer service with configuration from properties
  //   const prayerConfig = {
  //     city: 'Dubai',
  //     country: 'UAE',
  //     method: 2
  //   };

  //   this.prayerService = new PrayerTimesService(prayerConfig);

  //   // Set up automatic refresh timer (default: every hour)
  //   const refreshInterval = (this.properties.prayerRefreshInterval || 60) * 60 * 1000;
  //   this.prayerRefreshTimer = window.setInterval(() => {
  //     void this._injectPrayerTimesAndWeather();
  //   }, refreshInterval);

  //   Log.info(LOG_SOURCE, `Prayer service initialized for ${prayerConfig.city}, ${prayerConfig.country}`);
  // }
  private _initializePrayerService(): void {
    const prayerConfig = {
      city: 'Dubai',
      country: 'UAE',
      method: 4
    };

    this.prayerService = new PrayerTimesService(prayerConfig);

    const refreshInterval = (this.properties.prayerRefreshInterval || 60) * 60 * 1000;

    this.prayerRefreshTimer = window.setInterval(() => {
      this._injectPrayerTimesAndWeather()
        .catch(err => console.warn("⚠️ Prayer refresh failed (ignored)", err));
    }, refreshInterval);

    Log.info(LOG_SOURCE, `Prayer service initialized for ${prayerConfig.city}, ${prayerConfig.country}`);
  }

  private _setupDOMObserver(): void {
    // Observe for SPCanvas so we can inject header/footer when available
    // Wrap callback to check initialization state before calling _checkForSPCanvas
    this._observer = new MutationObserver(() => {
      // Skip if already initialized and properly attached to avoid infinite loops
      if (this._isInitialized) {
        const isSearchPage = window.location.pathname.toLowerCase().includes('/search.aspx');
        const containerElement = isSearchPage
          ? document.querySelector('section.mainContent') as HTMLElement
          : document.querySelector('.SPCanvas') as HTMLElement;

        if (containerElement) {
          const isHeaderAttached = this._headerElement && containerElement.contains(this._headerElement);
          const isFooterAttached = this._footerElement && containerElement.contains(this._footerElement);
          if (isHeaderAttached && isFooterAttached) {
            // Already initialized and properly attached, skip observer callbacks
            return;
          }
        }
      }
      this._checkForSPCanvas();
    });
    this._observer.observe(document.body, { childList: true, subtree: true });

    // Defer DOM-based logic slightly after page load
    setTimeout(() => {
      //console.log("🚀 [Logo] Starting logo injection process...");

      // ✅ Inject logo dynamically from site settings using MutationObserver
      const self = this; // Capture the class instance reference

      const $: any = (window as any)['jQuery'];
      //console.log("🔍 [Logo] jQuery available:", !!$);

      if (!$) {
        // console.error("❌ [Logo] jQuery not available, cannot proceed with logo injection.");
        return;
      }

      const performLogoInjection = (): void => {
        // Use URL-based language detection (like common2.js) instead of translationService
        const currentUrl = window.location.href.toLowerCase();
        const languagePath = currentUrl.includes('/arabic') ? 'Arabic' : 'English';

        // console.log("🔍 [Logo] Current URL:", window.location.href);
        // console.log("🔍 [Logo] URL lowercase:", currentUrl);
        // console.log("🔍 [Logo] Detected language path:", languagePath);
        // console.log("🔍 [Logo] Site URL:", self.context.pageContext.site.absoluteUrl);

        const apiUrl = `${self.context.pageContext.site.absoluteUrl}/${languagePath}/_api/web`;
        // console.log("🔍 [Logo] API URL:", apiUrl);

        // console.log("📡 [Logo] Making AJAX request to SharePoint API...");
        $.ajax({
          url: apiUrl,
          method: "GET",
          headers: { "Accept": "application/json;odata=verbose" },
          success: function (data: any): void {
            // console.log("✅ [Logo] AJAX request successful");
            // console.log("📊 [Logo] Response data:", data);

            const logoUrl: string = data?.d?.SiteLogoUrl;
            // console.log("🔍 [Logo] Raw logo URL from API:", logoUrl);

            if (!logoUrl) {
              // console.warn("⚠️ [Logo] No logo URL in site settings.");
              // console.warn("⚠️ [Logo] API response structure:", {
              // hasData: !!data,
              // hasDataD: !!data?.d,
              // dataDKeys: data?.d ? Object.keys(data.d) : 'no d property',
              // fullResponse: data
              // });
              return;
            }

            const fullLogoUrl: string = logoUrl.startsWith("http") ? logoUrl : window.location.origin + logoUrl;
            // console.log("🔍 [Logo] Original logo URL:", logoUrl);
            // console.log("🔍 [Logo] Full logo URL:", fullLogoUrl);
            // console.log("🔍 [Logo] Window origin:", window.location.origin);

            const createAndReplaceLogo = (selector: string): void => {
              // console.log(`🔍 [Logo] Looking for element: ${selector}`);
              const original: HTMLElement | null = document.querySelector(selector);

              if (!original) {
                // console.warn(`⚠️ [Logo] Logo element not found: ${selector}`); 
                // Log all available elements that might be logos
                document.querySelectorAll('[id*="logo"], [class*="logo"]');
                // console.log(`🔍 [Logo] Available logo-like elements:`,
                // Array.from(possibleLogos).map(el => ({
                // tagName: el.tagName,
                // id: el.id,
                // className: el.className,
                // selector: `${el.tagName.toLowerCase()}${el.id ? '#' + el.id : ''}${el.className ? '.' + el.className.split(' ').join('.') : ''}`
                // }))
                // );
                return;
              }

              // console.log(`✅ [Logo] Found element ${selector}:`, original);
              // console.log(`🔄 [Logo] Creating replacement image for ${selector}...`);

              const img: HTMLImageElement = new Image();
              img.src = fullLogoUrl;
              img.alt = "logo";
              img.className = (original as HTMLElement).className || "logo";
              img.style.width = "80px";
              img.style.height = "60px";
              img.id = (original as HTMLElement).id || "";

              // console.log(`🖼️ [Logo] New image element created:`, {
              //   src: img.src,
              //   alt: img.alt,
              //   className: img.className,
              //   style: img.style.cssText,
              //   id: img.id
              // });

              img.onload = async () => {
                // console.log(`🖼️ [Logo] Image loaded successfully for ${selector}`);
                // console.log(`🔄 [Logo] Replacing original element with new image...`);

                try {
                  original.replaceWith(img);
                  // console.log(`✅ [Logo] Successfully replaced ${selector}`);

                  // Verify replacement
                  // const verifyElement = document.querySelector(selector);
                  // console.log(`🔍 [Logo] Verification - element after replacement:`, verifyElement);
                  // console.log(`🔍 [Logo] Verification - is new image:`, verifyElement === img);
                } catch (replaceError) {
                  await LoggerService.logError(replaceError, "Header footer Extension");
                  // console.error(`❌ [Logo] Error during replacement for ${selector}:`, replaceError);
                }
              };

              img.onerror = () => {
                // console.error(`❌ [Logo] Failed to load logo image for ${selector}:`, fullLogoUrl);
                // console.error(`❌ [Logo] Image load error details:`, {
                // src: img.src,
                // complete: img.complete,
                // naturalWidth: img.naturalWidth,
                // naturalHeight: img.naturalHeight
                // });
              };
            };

            //console.log("🔄 [Logo] Starting logo replacement for all elements...");

            // Replace multiple logo elements (like common2.js does)
            const selectors = ["#logo", "#logo2", "#logo3", "#logo4", ".footer-logo img"];
            selectors.forEach(selector => {
              // //console.log(`🔄 [Logo] Processing selector: ${selector}`);
              createAndReplaceLogo(selector);
            });

            //console.log("✅ [Logo] Logo replacement process completed for all selectors");
          },
          error: function (xhr: any, status: string, error: string): void {
            // console.error("❌ [Logo] AJAX request failed");
            // console.error("❌ [Logo] Error details:", {
            // status: status,
            // error: error,
            // xhr: xhr,
            // responseText: xhr.responseText,
            // statusCode: xhr.status,
            // statusText: xhr.statusText
            // });

            // Log the URL that failed
            // console.error("❌ [Logo] Failed URL:", apiUrl);

            // Log current page context
            // console.error("❌ [Logo] Page context:", {
            // currentUrl: window.location.href,
            // siteUrl: self.context.pageContext.site.absoluteUrl,
            // languagePath: languagePath
            // });
          }
        });
      };

      // Check if logo element already exists
      const logoElement = document.getElementById('logo');
      // //console.log("🔍 [Logo] Logo element found:", !!logoElement);
      // //console.log("🔍 [Logo] Logo element:", logoElement);

      if (logoElement) {
        //console.log("✅ [Logo] Logo element already exists, proceeding immediately...");
        performLogoInjection();
      } else {
        //console.log("⏳ [Logo] Logo element not found, setting up MutationObserver...");

        // Create MutationObserver to watch for logo element
        const logoObserver = new MutationObserver((mutations: MutationRecord[]) => {
          for (const mutation of mutations) {
            // Check if any added nodes contain a logo element
            for (const node of Array.from(mutation.addedNodes)) {
              if (node.nodeType === Node.ELEMENT_NODE) {
                const element = node as Element;
                // Check if the added element itself is a logo or contains one
                if (element.id === 'logo' || element.querySelector('#logo')) {
                  //console.log("🎯 [Logo] MutationObserver detected logo element:", element);
                  logoObserver.disconnect(); // Stop observing
                  performLogoInjection();
                  return;
                }
              }
            }
          }
        });

        // Start observing
        logoObserver.observe(document.body, {
          childList: true,
          subtree: true
        });

        // console.log("👁️ [Logo] MutationObserver started, watching for logo element...");

        // Fallback timeout in case MutationObserver doesn't catch it
        setTimeout(() => {
          const fallbackLogo = document.getElementById('logo');
          if (fallbackLogo) {
            // console.log("⏰ [Logo] Fallback timeout triggered, logo found, proceeding...");
            logoObserver.disconnect();
            performLogoInjection();
          } else {
            // console.warn("⚠️ [Logo] Fallback timeout reached, no logo found after 10 seconds");
            // console.warn("🔍 [Logo] Available elements with 'logo' in id:",
            // Array.from(document.querySelectorAll('[id*="logo"]')).map(el => el.id));
            logoObserver.disconnect();
          }
        }, 10000); // 10 second fallback
      }

      // ✅ Bind global "click outside" + "Escape" once (SPFx reuses the page shell)
      const w = window as any;
      if (!w.__dhcCloseOutsideBound) {
        // Close any open <details.nojs-dropdown> when clicking outside
        document.addEventListener("click", (event) => {
          document.querySelectorAll("details.nojs-dropdown[open]").forEach((dd) => {
            if (!dd.contains(event.target as Node)) dd.removeAttribute("open");
          });
        });

        // Optional: Close all on Escape
        document.addEventListener("keydown", (e) => {
          if (e.key === "Escape") {
            document.querySelectorAll("details.nojs-dropdown[open]").forEach((dd) => dd.removeAttribute("open"));
          }
        });

        w.__dhcCloseOutsideBound = true;
      }

      // ✅ Initialize mobile search toggle functionality
      this._initializeMobileAndMenuToggle();



    }, 500);

    // Initial check for SPCanvas presence
    this._checkForSPCanvas();

    // Set up BreadCrumb-style navigation detection
    this._setupNavigationDetection();
  }

  /**
   * Detect the active language from the URL.
   */
  private _getUrlLanguage(url: string): 'en' | 'ar' | 'unknown' {
    const normalized = url.toLowerCase();

    if (normalized.includes('/arabic')) {
      return 'ar';
    }

    if (normalized.includes('/english')) {
      return 'en';
    }

    return 'unknown';
  }

  /**
   * Handle navigation updates - re-render if elements are missing
   */
  private _handleNavigationUpdate(): void {
    const currentUrl = window.location.href;
    const previousUrl = this._lastUrl;

    if (currentUrl === previousUrl) {
      return; // No actual navigation occurred
    }

    const previousLanguage = this._getUrlLanguage(previousUrl);
    const currentLanguage = this._getUrlLanguage(currentUrl);

    //console.log('🔄 HeaderFooter: URL changed from', previousUrl, 'to', currentUrl);
    this._lastUrl = currentUrl;

    // If the language segment changed, force a full reload to rebuild the page correctly.
    if (previousLanguage !== 'unknown' && currentLanguage !== 'unknown' && previousLanguage !== currentLanguage) {
      //console.log('🌐 [HeaderFooter] Language changed from', previousLanguage, 'to', currentLanguage, '- reloading page');
      window.location.reload();
      return;
    }

    // Force direction based on new URL (override browser settings)
    this._forceDirectionFromUrl();

    // Check if header/footer still exist in the DOM
    const canvasElement = document.querySelector('.SPCanvas');
    const isHeaderAttached = this._headerElement && canvasElement && canvasElement.contains(this._headerElement);
    const isFooterAttached = this._footerElement && canvasElement && canvasElement.contains(this._footerElement);

    if (!isHeaderAttached || !isFooterAttached) {
      //console.log('⚠️ [HeaderFooter] Elements missing after navigation, re-rendering entire extension');

      // Save QuickTour button before removing header
      if (this._headerElement) {
        const tourButton = this._headerElement.querySelector('.tour-button-placeholder button, .tour-button-placeholder .customTourButton') as HTMLElement;
        if (tourButton) {
          this._quickTourButton = tourButton;
          //console.log('💾 [HeaderFooter] QuickTour button saved before re-render');
        }
      }

      // Clean up everything
      this._headerElement?.remove();
      this._footerElement?.remove();
      this._isInitialized = false;

      // Disconnect and restart observer
      if (this._observer) {
        this._observer.disconnect();
        this._observer = undefined;
      }

      // Wrap callback to check initialization state before calling _checkForSPCanvas
      this._observer = new MutationObserver(() => {
        // Skip if already initialized and properly attached to avoid infinite loops
        if (this._isInitialized) {
          const isSearchPage = window.location.pathname.toLowerCase().includes('/search.aspx');
          const containerElement = isSearchPage
            ? document.querySelector('section.mainContent') as HTMLElement
            : document.querySelector('.SPCanvas') as HTMLElement;

          if (containerElement) {
            const isHeaderAttached = this._headerElement && containerElement.contains(this._headerElement);
            const isFooterAttached = this._footerElement && containerElement.contains(this._footerElement);
            if (isHeaderAttached && isFooterAttached) {
              // Already initialized and properly attached, skip observer callbacks
              return;
            }
          }
        }
        this._checkForSPCanvas();
      });
      this._observer.observe(document.body, { childList: true, subtree: true });

      // Trigger immediate re-check
      this._checkForSPCanvas();
      return;
    }

    // Update header state without re-rendering
    this._updateHeaderState();
  }

  /**
   * Restore QuickTour button if it was lost during navigation
   * Safe check that doesn't interfere with existing functionality
   */
  private _restoreQuickTourButtonIfNeeded(): void {
    if (!this._headerElement) {
      return;
    }

    const placeholder = this._headerElement.querySelector('.tour-button-placeholder') as HTMLElement | null;
    if (!placeholder) {
      return; // No placeholder found, nothing to restore
    }

    // Check if QuickTour button exists in placeholder
    const existingButton = placeholder.querySelector('button, .customTourButton') as HTMLElement | null;

    // If button already exists, update reference and return
    if (existingButton) {
      if (!this._quickTourButton || this._quickTourButton !== existingButton) {
        this._quickTourButton = existingButton;
        //console.log('✅ [HeaderFooter] QuickTour button found in placeholder, reference updated');
      }
      return;
    }

    // No button found - try to restore from saved reference
    if (this._quickTourButton) {
      // Check if saved button is still connected to DOM
      if (!this._quickTourButton.isConnected) {
        // Button was detached, try to restore it
        try {
          placeholder.innerHTML = '';
          placeholder.appendChild(this._quickTourButton);
          //console.log('✅ [HeaderFooter] QuickTour button restored after navigation');
          return; // Successfully restored
        } catch {
          // If restoration fails, clear reference and trigger re-injection
          // console.warn('⚠️ [HeaderFooter] Failed to restore QuickTour button, will trigger re-injection');
          this._quickTourButton = undefined;
        }
      } else if (!placeholder.contains(this._quickTourButton)) {
        // Button exists elsewhere in DOM, move it to placeholder
        try {
          placeholder.innerHTML = '';
          placeholder.appendChild(this._quickTourButton);
          //console.log('✅ [HeaderFooter] QuickTour button moved to placeholder');
          return; // Successfully moved
        } catch {
          // console.warn('⚠️ [HeaderFooter] Failed to move QuickTour button');
          this._quickTourButton = undefined;
        }
      }
    }

    // No button found and no valid saved reference - QuickTour extension will handle injection on its own
    // We don't trigger it here to avoid interfering with its own initialization logic
  }

  /**
   * Update header state based on current page without re-rendering
   */
  private _updateHeaderState(): void {
    if (!this._headerElement) {
      //console.log('🔄 HeaderFooter: No header element found, skipping state update');
      return;
    }

    //console.log('🔄 HeaderFooter: Updating header state for new page...');

    const menuRoot = this._headerElement.querySelector('#dh-header-menu-root') as HTMLElement | null;
    if (menuRoot) {
      highlightActiveMenuItemUpdated(menuRoot);
    }

    // ✅ FIX: Restore QuickTour button if it was lost during navigation
    this._restoreQuickTourButtonIfNeeded();

    // Update QuickTour button visibility based on current page
    const siteUrl = this.context.pageContext.site.absoluteUrl;
    const sitePath = new URL(siteUrl).pathname.toLowerCase();
    const currentPath = window.location.pathname.toLowerCase().split('?')[0].split('#')[0];
    const isQuickTourPage = this._isHomePage(currentPath, sitePath);

    // Update immediately
    // this._updateQuickTourButtonVisibility(isQuickTourPage);

    // ✅ Also restore QuickTour button after delays to catch QuickTour extension injection
    setTimeout(() => {
      this._restoreQuickTourButtonIfNeeded();
    }, 500);

    setTimeout(() => {
      this._restoreQuickTourButtonIfNeeded();
    }, 1500);

    setTimeout(() => {
      this._restoreQuickTourButtonIfNeeded();
    }, 2500);

    // Update body class for CSS-based hiding (QuickTour and star points)
    if (document?.body) {
      document.body.classList.toggle('no-quicktour', !isQuickTourPage);
      document.body.classList.toggle('no-star-points', !isQuickTourPage);
    }

    // Update dynamic content that might change based on page
    this._updatePrayerTimes();
    this._updateUserName();

    // Update any page-specific header content without re-rendering the entire header
    this._updatePageSpecificContent();
    this._applyArabicNumerals();

    this._setupTranslationButtons();

    this._restoreQuickTourButtonIfNeeded();
  }

  /**
   * Update page-specific content in header without re-rendering
   */
  private _updatePageSpecificContent(): void {
    // Update any dynamic elements that might change based on page context
    // const currentPage = window.location.pathname.split('/').pop() || '';
    //console.log('🔄 HeaderFooter: Updating content for page:', currentPage);

    // Add any page-specific logic here without touching the main header structure
    // This preserves the translation and notification functionality
  }

  /**
   * Update prayer times without re-rendering header
   */
  private _updatePrayerTimes(): void {
    if (this.prayerService && this.prayerTimes) {
      // Update prayer times display without re-rendering
      //console.log('🔄 HeaderFooter: Updating prayer times...');
      // Implementation would update existing prayer time elements
    }
  }

  /**
   * Update user name display without re-rendering header
   */
  private _updateUserName(): void {
    // Update user name display without re-rendering
    //console.log('🔄 HeaderFooter: Updating user name...');
    // Implementation would update existing user name elements
  }

  /**
   * Set up comprehensive navigation detection like BreadCrumb extension
   */
  private _setupNavigationDetection(): void {
    //console.log('🔄 HeaderFooter: Setting up navigation detection...');

    // Store initial URL
    this._lastUrl = window.location.href;

    // Intercept history API calls
    const originalPushState = history.pushState;
    const originalReplaceState = history.replaceState;

    //as typeof history.pushState
    history.pushState = function (state: unknown, title: string, url?: string | URL | null) {
      originalPushState.call(this, state, title, url);
      setTimeout(() => {
        const event = new CustomEvent('headerfooter-navigation');
        document.dispatchEvent(event);
      }, 100);
    };

    //as typeof history.replaceState
    history.replaceState = function (state: unknown, title: string, url?: string | URL | null) {
      originalReplaceState.call(this, state, title, url);
      setTimeout(() => {
        const event = new CustomEvent('headerfooter-navigation');
        document.dispatchEvent(event);
      }, 100);
    };

    // Listen for navigation events
    window.addEventListener('popstate', () => {
      setTimeout(() => {
        const event = new CustomEvent('headerfooter-navigation');
        document.dispatchEvent(event);
      }, 100);
    });

    window.addEventListener('hashchange', () => {
      setTimeout(() => {
        const event = new CustomEvent('headerfooter-navigation');
        document.dispatchEvent(event);
      }, 100);
    });

    // Listen for our custom navigation events
    document.addEventListener('headerfooter-navigation', () => {
      this._handleNavigationUpdate();
    });

    // Event-driven URL change detection
    let currentUrl = window.location.href;

    const handleUrlChange = (): void => {

      this._hideNDevelopmentApprovedITemsView();
      this.addEventForMoreViewsButton();
      const newUrl = window.location.href;
      if (newUrl !== currentUrl) {
        //console.log('🔄 HeaderFooter: URL changed via DOM mutation:', currentUrl, '→', newUrl);
        currentUrl = newUrl;
        this._handleNavigationUpdate();
      }
    };

    // Listen for page load events
    window.addEventListener('load', () => {
      handleUrlChange();
    });

    // Use MutationObserver to detect URL changes in the browser
    const urlObserver = new MutationObserver(() => {
      handleUrlChange();
    });

    // Observe the document for any changes that might indicate navigation
    urlObserver.observe(document, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['href']
    });
  }

  // from taher side
  private _hideNDevelopmentApprovedITemsView(): void {

    //console.log("from hideNDevelopmentApprovedITemsView 2");
    const button = document.querySelector('button[title="NDevelopment Approved Items"]') as HTMLElement | null;

    //console.log("button 2", button);
    button?.remove();

  }


  // from taher side
  private addEventForMoreViewsButton(): void {
    //console.log("add addtional click event to More details button");
    const moreDetailsButton = document.querySelector('button[title="More views"]') as HTMLElement | null;
    if (moreDetailsButton) {
      moreDetailsButton.addEventListener('click', () => {
        //console.log("in more views");
        const observer: MutationObserver = new MutationObserver(() => {
          const labels =
            document.querySelectorAll<HTMLSpanElement>(
              '.ms-ContextualMenu-itemText'
            );

          labels.forEach(label => {
            if (label.textContent?.trim() === 'NDevelopment Approved Items') {
              const li = label.closest('li') as HTMLLIElement | null;
              li?.remove();
              observer.disconnect(); // stop once removed
            }
          });
        });

        observer.observe(document.body, {
          childList: true,
          subtree: true
        });

      });
    }
  }


  private _checkForSPCanvas(): void {
    // Prevent concurrent renders caused by overlapping observers
    if (this._isRendering) {
      this._setupTranslationButtons();
      return;
    }

    // Check if this is a search page
    const isSearchPage = window.location.pathname.toLowerCase().includes('/search.aspx');

    let containerElement: HTMLElement | null = null;

    if (isSearchPage) {
      // For search pages, look for section.mainContent container
      containerElement = document.querySelector('section.mainContent') as HTMLElement;
      if (containerElement) {
        //console.log('🔍 [HeaderFooter] Search page detected, using section.mainContent container');
      }
    } else {
      // For regular pages, look for the SPCanvas element (existing functionality)
      containerElement = document.querySelector('.SPCanvas') as HTMLElement;
    }

    if (!containerElement) {
      return;
    }

    // Check if header/footer are properly attached to the current container
    const isHeaderAttached = this._headerElement && containerElement.contains(this._headerElement);
    const isFooterAttached = this._footerElement && containerElement.contains(this._footerElement);
    const isProperlyAttached = isHeaderAttached && isFooterAttached;

    // If already initialized and properly attached, skip re-rendering silently
    // (no console log to avoid infinite loop spam)
    if (this._isInitialized && isProperlyAttached) {
      return;
    }

    // If elements exist but are not properly attached, we need to re-render
    if (this._isInitialized && !isProperlyAttached) {
      //console.log('🔄 [HeaderFooter] Elements exist but not properly attached, re-rendering');
      this._isInitialized = false; // Reset flag to allow re-rendering
      // Stop the old observer since we're re-rendering
      if (this._observer) {
        this._observer.disconnect();
        this._observer = undefined;
      }
    }

    // Render header/footer
    if (!this._isInitialized) {
      this._isRendering = true; // lock to avoid duplicate renders
      Log.info(LOG_SOURCE, `${isSearchPage ? 'Search page' : 'SPCanvas'} element found, injecting header and footer`);

      // Stop the observer since we found what we need
      if (this._observer) {
        this._observer.disconnect();
        this._observer = undefined;
      }
      // If header/footer already exist, remove them before re-rendering
      this._headerElement?.remove();
      this._footerElement?.remove();
      // Render our header and footer
      this._renderHeaderFooter(containerElement as HTMLElement, isSearchPage)
        .catch((error) => {
          // console.error('❌ [HeaderFooter] Render failed', error);
        })
        .finally(() => {
          this._isRendering = false; // release lock even on failure
        });
    }
    else {
      this._setupTranslationButtons();
    }
  }

  // In your class HeaderFooterExtensionApplicationCustomizer
  private _setupSearchRedirect(): void {
    //console.log("🔁 [Search Init] Running search setup for:", window.location.href);

    // Refresh language detection on navigation
    if (this.translationService) {
      this.translationService.refreshLanguage();
      //console.log("🌐 [Language] Refreshed language detection to:", this.translationService.getCurrentLanguage());
    }

    const waitForSearchElements = (): void => {
      // Scope to the header container so we never grab search inputs that belong
      // to other web parts on the page (e.g. DahcNetwaysDynamicListing), which
      // also use input[type='search'] and would otherwise steal focus.
      const headerScope: ParentNode = this._headerElement || document.querySelector(".custom-header-container") || document;
      const searchBoxEn = headerScope.querySelector("input.hide-ar[type='search']") as HTMLInputElement;
      const searchBoxAr = headerScope.querySelector("input.hide-en[type='search']") as HTMLInputElement;
      const searchBtn = headerScope.querySelector(".search-btn");

      if ((searchBoxEn || searchBoxAr) && searchBtn) {
        //console.log("✅ [Search] Elements found and binding...");

        if (window.location.pathname.toLowerCase().includes('/search.aspx')) {
          const searchQuery = new URLSearchParams(window.location.search).get("q");
          if (searchQuery) {
            const siteFilter = ` AND Site:${this.context.pageContext.web.absoluteUrl}`;
            const query = searchQuery.trim();
            const searchTerm = query.toLowerCase().endsWith(siteFilter.toLowerCase())
              ? query.slice(0, -siteFilter.length).trim()
              : query;

            if (searchTerm) {
              if (searchBoxEn) {
                searchBoxEn.value = searchTerm;
              }
              if (searchBoxAr) {
                searchBoxAr.value = searchTerm;
              }
            }
          }
        }

        // Function to handle search
        const performSearch = (input: HTMLInputElement): void => {
          const query = input.value.trim();
          if (query) {
            // Always use centralized site for path filtering
            // const centralizedSiteUrl = "https://dubaihealthae.sharepoint.com/sites/MyDH/English";
            // Get current web's absolute URL for the search page URL (keeps search on current site)
            const webAbsoluteUrl = this.context.pageContext.web.absoluteUrl;
            // Construct search query with centralized path filter to scope results to central site
            const searchQuery = `${query} AND Site:${webAbsoluteUrl}`;
            // Use current site's search page URL but filter to centralized site
            const searchUrl = `${webAbsoluteUrl}/_layouts/15/search.aspx?q=${encodeURIComponent(searchQuery)}`;
            //console.log("🔍 [Search Triggered] Query:", query, "| Centralized path filter:", centralizedSiteUrl);
            window.location.href = searchUrl;
          } else {
            this._showSearchAlert();
          }
        };

        // Bind click event to button
        searchBtn.addEventListener("click", (e) => {
          e.preventDefault();

          // Determine which search box is currently visible
          let activeSearchBox: HTMLInputElement | null = null;

          // Check if we're in Arabic mode (English elements are hidden)
          const isArabicMode = document.body.classList.contains('arabic-mode') ||
            document.documentElement.lang === 'ar' ||
            searchBoxEn?.offsetParent === null;

          if (isArabicMode && searchBoxAr) {
            activeSearchBox = searchBoxAr;
          } else if (searchBoxEn) {
            activeSearchBox = searchBoxEn;
          } else if (searchBoxAr) {
            activeSearchBox = searchBoxAr;
          }

          //console.log("🔍 [Search] Active search box:", activeSearchBox?.id || 'unknown', "Arabic mode:", isArabicMode);

          if (activeSearchBox) {
            performSearch(activeSearchBox);
          }
        });

        // Bind Enter key event to English search box
        if (searchBoxEn) {
          searchBoxEn.addEventListener("keypress", (e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              performSearch(searchBoxEn);
            }
          });
        }

        // Bind Enter key event to Arabic search box
        if (searchBoxAr) {
          searchBoxAr.addEventListener("keypress", (e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              performSearch(searchBoxAr);
            }
          });
        }

        // ✅ Initialize mobile search toggle after search elements are ready
        this._initializeMobileAndMenuToggle();


      } else {
        //console.log("⏳ [Search] Elements not found yet, retrying...");
        setTimeout(waitForSearchElements, 300);
      }
    };

    waitForSearchElements();
  }

  /**
   * Shows a simple search modal inspired by modern UI design
   */
  private _showSearchAlert(): void {
    // Remove any existing search modals
    const existingModal = document.querySelector('.search-alert-modal');
    if (existingModal) {
      existingModal.remove();
    }

    // Check if we're in Arabic mode
    const isArabicMode = document.body.classList.contains('arabic-mode') ||
      document.documentElement.lang === 'ar' ||
      window.location.href.includes('/Arabic/');

    const alertMessage = isArabicMode ? 'يرجى إدخال مصطلح البحث' : 'Please enter a search term';
    const okButtonText = isArabicMode ? 'موافق' : 'OK';

    const searchIcon = `
      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
        <circle cx="11" cy="11" r="8" stroke="#2A638B" stroke-width="2"/>
        <path d="M21 21L16.65 16.65" stroke="#2A638B" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>
    `;

    // Create the modal
    const modal = document.createElement('div');
    modal.className = 'search-alert-modal';
    modal.innerHTML = `
      <div class="search-modal-overlay">
        <div class="search-modal-content">
          <div class="search-modal-body">
            <div class="search-modal-icon">${searchIcon}</div>
            <p class="search-modal-message">${alertMessage}</p>
            <button class="search-modal-ok-btn">${okButtonText}</button>
          </div>
        </div>
      </div>
    `;

    // Add styles for the modal
    const modalStyles = `
      position: fixed;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      z-index: 10000;

      opacity: 0;
      visibility: hidden;
      transition: all 0.3s ease;
    `;

    const overlayStyles = `
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      background: rgba(0, 0, 0, 0.4);
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
    `;

    const contentStyles = `
      background: #ffffff;
      border-radius: 12px;
      box-shadow: 0 20px 40px rgba(26, 71, 120, 0.2);
      max-width: 320px;
      width: 100%;
      transform: scale(0.9);
      transition: transform 0.3s ease;
      overflow: hidden;
      border: 1px solid #e5e7eb;
    `;

    const bodyStyles = `
      padding: 32px 24px 24px 24px;
      text-align: center;
    `;

    const iconStyles = `
      margin-bottom: 16px;
      display: flex;
      justify-content: center;
      align-items: center;
    `;

    const messageStyles = `
      margin: 0 0 24px 0;
      font-size: 16px;
      color: #374151;
      line-height: 1.5;
      font-weight: 400;
      ${isArabicMode ? 'direction: rtl; text-align: center;' : ''}
    `;

    const buttonStyles = `
      background: linear-gradient(135deg, #2A638B 0%, #1B4778 100%);
      color: white;
      border: none;
      border-radius: 8px;
      padding: 12px 24px;
      font-size: 14px;
      font-weight: 500;
      cursor: pointer;
      transition: all 0.2s ease;
      min-width: 100px;
      box-shadow: 0 2px 8px rgba(42, 99, 139, 0.3);
    `;

    // Apply styles to modal elements
    modal.style.cssText = modalStyles;

    const overlay = modal.querySelector('.search-modal-overlay') as HTMLElement;
    const content = modal.querySelector('.search-modal-content') as HTMLElement;
    const body = modal.querySelector('.search-modal-body') as HTMLElement;
    const icon = modal.querySelector('.search-modal-icon') as HTMLElement;
    const message = modal.querySelector('.search-modal-message') as HTMLElement;
    const okBtn = modal.querySelector('.search-modal-ok-btn') as HTMLElement;

    if (overlay) overlay.style.cssText = overlayStyles;
    if (content) content.style.cssText = contentStyles;
    if (body) body.style.cssText = bodyStyles;
    if (icon) icon.style.cssText = iconStyles;
    if (message) message.style.cssText = messageStyles;
    if (okBtn) {
      okBtn.style.cssText = buttonStyles;

      // Add hover effects
      okBtn.onmouseenter = () => {
        okBtn.style.background = 'linear-gradient(135deg, #1B4778 0%, #0f2d4d 100%)';
        okBtn.style.transform = 'translateY(-1px)';
        okBtn.style.boxShadow = '0 4px 12px rgba(42, 99, 139, 0.4)';
      };
      okBtn.onmouseleave = () => {
        okBtn.style.background = 'linear-gradient(135deg, #2A638B 0%, #1B4778 100%)';
        okBtn.style.transform = 'translateY(0)';
        okBtn.style.boxShadow = '0 2px 8px rgba(42, 99, 139, 0.3)';
      };
    }

    // Add to DOM
    document.body.appendChild(modal);

    // Animate in
    requestAnimationFrame(() => {
      modal.style.opacity = '1';
      modal.style.visibility = 'visible';
      if (content) {
        content.style.transform = 'scale(1)';
      }
    });

    // Close modal functionality
    const closeModal = (): void => {
      this._hideSearchAlert(modal);

      // Focus the appropriate search box after closing modal.
      // Scope to the header container so focus never jumps to another web part's
      // search input (e.g. DahcNetwaysDynamicListing) that also uses input[type='search'].
      setTimeout(() => {
        const headerScope: ParentNode = this._headerElement || document.querySelector(".custom-header-container") || document;
        const searchBoxEn = headerScope.querySelector("input.hide-ar[type='search']") as HTMLInputElement;
        const searchBoxAr = headerScope.querySelector("input.hide-en[type='search']") as HTMLInputElement;

        if (isArabicMode && searchBoxAr) {
          searchBoxAr.focus();
        } else if (searchBoxEn) {
          searchBoxEn.focus();
        }
      }, 300);
    };

    // OK button click
    if (okBtn) {
      okBtn.addEventListener('click', closeModal);
    }

    // Click outside to close
    if (overlay) {
      overlay.addEventListener('click', (e) => {
        if (e.target === overlay) {
          closeModal();
        }
      });
    }
  }

  /**
   * Hides the search alert modal with animation
   */
  private _hideSearchAlert(modal: HTMLElement): void {
    modal.style.opacity = '0';
    modal.style.visibility = 'hidden';
    const content = modal.querySelector('.search-modal-content') as HTMLElement;
    if (content) {
      content.style.transform = 'scale(0.9)';
    }
    setTimeout(() => {
      modal.remove();
    }, 300);
  }

  /**
   * Initialize mobile search toggle functionality with navy-space overlay
   */
  private _initializeMobileAndMenuToggle(): void {
    const w = window as any;

    // Keep document-level listeners single-instance, but allow re-binding on DOM replacement
    // (SharePoint/SPFx navigation can re-create header markup without a full refresh)
    if (!w.__dhcMobileAndMenuState) {
      w.__dhcMobileAndMenuState = {
        active: null as 'search' | 'menu' | null
      };
    }

    const initialize = (): void => {
      const searchBtn = document.querySelector('.search-mobile') as HTMLElement | null;
      const menuBtn = document.querySelector('.side-menu-logo') as HTMLElement | null;
      const form = document.querySelector('.search-and-prayer form') as HTMLElement | null;
      const prayerWeather = document.querySelector('.prayer-weather') as HTMLElement | null;
      const navySpace = document.querySelector('.navy-space') as HTMLElement | null;
      const sideLogo = document.querySelector('.side-menu-logo img') as HTMLElement | null;
      const closeSearch = document.querySelector('.search-close') as HTMLElement | null;

      const trArBtn = document.getElementById('tr-ar') as HTMLElement | null;
      const trEnBtn = document.getElementById('tr-en') as HTMLElement | null;
      const settingsBtn = document.querySelector('.settings-gear-btn') as HTMLElement | null;

      const isTabletSearchRange = (): boolean => window.innerWidth >= 768 && window.innerWidth <= 1120;

      if (!searchBtn || !menuBtn || !prayerWeather || !navySpace || !sideLogo || !closeSearch || (isTabletSearchRange() && !form)) {
        setTimeout(initialize, 300);
        return;
      }

      const state = w.__dhcMobileAndMenuState as { active: 'search' | 'menu' | null };
      const originalLocations = new Map<HTMLElement, { parent: Node; nextSibling: ChildNode | null }>();

      const isMobile = (): boolean => window.innerWidth < 992;

      const getActionsContainer = (): HTMLElement => {
        let container = navySpace.querySelector('.dh-mobile-actions') as HTMLElement | null;
        if (!container) {
          container = document.createElement('div');
          container.className = 'dh-mobile-actions';
          navySpace.appendChild(container);
        }
        return container;
      };

      const removeMobileMenuClose = (): void => {
        const closeBtn = navySpace.querySelector('.dh-mobile-menu-close') as HTMLElement | null;
        if (closeBtn) closeBtn.remove();
      };

      const ensureActionsPanel = (): HTMLElement => {
        let panel = document.querySelector('.dh-mobile-actions-panel') as HTMLElement | null;
        if (!panel) {
          panel = document.createElement('div');
          panel.className = 'dh-mobile-actions-panel';
          navySpace.insertAdjacentElement('afterend', panel);
        }
        return panel;
      };

      const removeActionsPanel = (): void => {
        const panel = document.querySelector('.dh-mobile-actions-panel') as HTMLElement | null;
        if (panel) panel.remove();
      };

      const ensureActionLabel = (node: HTMLElement, label: string): void => {
        if (node.querySelector('.dh-mobile-action-label')) return;
        const span = document.createElement('span');
        span.className = 'dh-mobile-action-label';
        span.textContent = label;
        node.appendChild(span);
      };

      const removeActionLabel = (node: HTMLElement): void => {
        const span = node.querySelector('.dh-mobile-action-label') as HTMLElement | null;
        if (span) span.remove();
      };

      const showMobileActionsPanel = (): void => {
        if (!isMobile() && !isTabletSearchRange()) return;

        navySpace.style.setProperty('display', 'flex', 'important');
        navySpace.style.setProperty('align-items', 'center', 'important');
        navySpace.style.setProperty('justify-content', 'space-between', 'important');
        navySpace.style.setProperty('gap', '10px', 'important');
        navySpace.style.setProperty('padding', '0 12px', 'important');

        const container = getActionsContainer();
        container.innerHTML = '';

        const panel = ensureActionsPanel();
        panel.innerHTML = '';

        // Create wrapper div for Languages and Settings buttons
        const buttonsWrapper = document.createElement('div');
        buttonsWrapper.className = 'container';

        // Detect if we're on Arabic page
        const isArabicPage = window.location.href.toLowerCase().includes('/arabic');

        // Settings first
        if (settingsBtn) {
          if (!originalLocations.has(settingsBtn) && settingsBtn.parentNode) {
            originalLocations.set(settingsBtn, { parent: settingsBtn.parentNode, nextSibling: settingsBtn.nextSibling });
          }
          settingsBtn.classList.add('dh-mobile-action-row');
          ensureActionLabel(settingsBtn, isArabicPage ? 'الإعدادات' : 'Settings');
          buttonsWrapper.appendChild(settingsBtn);
        }

        // Languages second (only if language toggle is available)
        const languageAvailable = w.__dhcLanguageToggleAvailable !== false;
        if (languageAvailable) {
          const langRow = document.createElement('button');
          langRow.type = 'button';
          langRow.className = 'dh-mobile-action-row dh-mobile-action-lang';
          const langIconSource = (trArBtn || trEnBtn)?.querySelector('img') as HTMLImageElement | null;

          if (langIconSource) {
            const icon = langIconSource.cloneNode(true) as HTMLImageElement;
            icon.removeAttribute('id');
            langRow.appendChild(icon);
          }

          const label = document.createElement('span');
          label.className = 'dh-mobile-action-label';
          label.textContent = isArabicPage ? 'English' : 'العربية';
          langRow.appendChild(label);

          // Attach click handler that re-queries buttons at click time (after navigation/DOM updates)
          langRow.addEventListener('click', (e: MouseEvent) => {
            e.stopPropagation();
            e.preventDefault();

            // Re-query buttons at click time to ensure we have the latest DOM state
            const currentArBtn = document.getElementById('tr-ar') as HTMLElement | null;
            const currentEnBtn = document.getElementById('tr-en') as HTMLElement | null;

            if (!currentArBtn && !currentEnBtn) {
              // console.warn(' [Mobile] Language buttons not found in DOM');
              return;
            }

            // Determine which button to click based on current URL
            const currentUrl = window.location.href.toLowerCase();
            const isCurrentlyArabic = currentUrl.includes('/arabic');

            // If on Arabic page, click English button; if on English page, click Arabic button
            const target = isCurrentlyArabic ? currentEnBtn : currentArBtn;

            if (target && target.style.display !== 'none') {
              //console.log(' [Mobile] Switching language, clicking:', target.id);
              target.click();
            } else {
              // console.warn(' [Mobile] Target language button not available:', isCurrentlyArabic ? 'tr-en' : 'tr-ar');
            }
          });

          buttonsWrapper.appendChild(langRow);
        }

        panel.appendChild(buttonsWrapper);

        // If Settings is the only action, adjust panel position
        if (!languageAvailable) {
          panel.style.setProperty('bottom', '-90px', 'important');
        } else {
          panel.style.removeProperty('bottom');
        }
      };

      const restoreHeaderActions = (): void => {
        originalLocations.forEach((loc, node) => {
          try {
            if (loc.nextSibling) {
              loc.parent.insertBefore(node, loc.nextSibling);
            } else {
              loc.parent.appendChild(node);
            }
          } catch {
            // ignore
          }
        });

        if (settingsBtn) {
          settingsBtn.classList.remove('dh-mobile-action-row');
          removeActionLabel(settingsBtn);
        }

        removeActionsPanel();
        removeMobileMenuClose();

        const container = navySpace.querySelector('.dh-mobile-actions') as HTMLElement | null;
        if (container) {
          container.remove();
        }
      };

      const hideAll = (hideSearchForm: boolean = true): void => {
        if (hideSearchForm && form && isTabletSearchRange()) {
          form.style.setProperty('display', 'none', 'important');
        }
        prayerWeather.style.setProperty('display', 'none', 'important');
        navySpace.style.setProperty('display', 'none', 'important');
        restoreHeaderActions();
        sideLogo.style.setProperty('filter', 'brightness(20)');
        state.active = null;
      };

      // Expose the current hideAll implementation for the single-instance document listeners.
      // SPFx navigation can recreate DOM; initialize() reruns and updates this reference.
      w.__dhcMobileAndMenuHideAll = hideAll;

      // Search toggle
      if (!searchBtn.dataset.dhcBound) {
        searchBtn.dataset.dhcBound = 'true';
        searchBtn.addEventListener('click', (e: MouseEvent) => {
          e.stopPropagation();
          if (!isTabletSearchRange() || !form) return;
          if (state.active !== 'search') {
            hideAll();
            form.style.setProperty('display', 'flex', 'important');
            form.style.position = 'absolute';
            form.style.bottom = '-3px';
            navySpace.style.setProperty('display', 'none', 'important');
            state.active = 'search';
          } else {
            hideAll();
          }
        });
      }

      // Menu toggle
      if (!menuBtn.dataset.dhcBound) {
        menuBtn.dataset.dhcBound = 'true';
        menuBtn.addEventListener('click', (e: MouseEvent) => {
          e.stopPropagation();
          if (state.active !== 'menu') {
            hideAll(false);
            prayerWeather.style.setProperty('display', 'flex', 'important');
            navySpace.style.setProperty('display', 'flex', 'important');
            showMobileActionsPanel();
            sideLogo.style.setProperty('filter', 'brightness(1)');
            state.active = 'menu';
          } else {
            hideAll(false);
            sideLogo.style.setProperty('filter', 'brightness(20)');
          }
        });
      }

      if (!closeSearch.dataset.dhcBound) {
        closeSearch.dataset.dhcBound = 'true';
        closeSearch.addEventListener('click', (e: MouseEvent) => {
          e.stopPropagation();
          if (!isTabletSearchRange() || !form) return;
          form.style.setProperty('display', 'none', 'important');
          state.active = null;
        });
      }

      // Click outside to hide
      if (!w.__dhcMobileAndMenuDocListeners) {
        w.__dhcMobileAndMenuDocListeners = true;
        document.addEventListener('click', (e: MouseEvent) => {
          const st = (window as any).__dhcMobileAndMenuState as { active: 'search' | 'menu' | null };
          if (!st?.active) return;

          const target = e.target as Node;
          const currentForm = document.querySelector('.search-and-prayer form') as HTMLElement | null;
          const currentPrayerWeather = document.querySelector('.prayer-weather') as HTMLElement | null;
          const currentNavySpace = document.querySelector('.navy-space') as HTMLElement | null;
          const currentActionsPanel = document.querySelector('.dh-mobile-actions-panel') as HTMLElement | null;
          const currentSearchBtn = document.querySelector('.search-mobile') as HTMLElement | null;
          const currentMenuBtn = document.querySelector('.side-menu-logo') as HTMLElement | null;
          const currentSideLogo = document.querySelector('.side-menu-logo img') as HTMLElement | null;

          if (!currentPrayerWeather || !currentNavySpace || !currentSearchBtn || !currentMenuBtn) {
            return;
          }

          const tabletRange = window.innerWidth >= 768 && window.innerWidth <= 1120;
          const formOutside = !tabletRange || !currentForm ? true : !currentForm.contains(target);
          const clickedOutside =
            formOutside &&
            !currentPrayerWeather.contains(target) &&
            !currentNavySpace.contains(target) &&
            !(currentActionsPanel && currentActionsPanel.contains(target)) &&
            !currentSearchBtn.contains(target) &&
            !currentMenuBtn.contains(target);

          if (clickedOutside) {
            const hide = (window as any).__dhcMobileAndMenuHideAll as (() => void) | undefined;
            if (hide) {
              hide();
            } else {
              currentPrayerWeather.style.setProperty('display', 'none', 'important');
              currentNavySpace.style.setProperty('display', 'none', 'important');
              st.active = null;
              currentSideLogo?.style.setProperty('filter', 'brightness(20)');
            }
          }
        });

        // Escape key to hide
        document.addEventListener('keydown', (e: KeyboardEvent) => {
          const st = (window as any).__dhcMobileAndMenuState as { active: 'search' | 'menu' | null };
          if (e.key === 'Escape' && st?.active) {
            const hide = (window as any).__dhcMobileAndMenuHideAll as (() => void) | undefined;
            if (hide) {
              hide();
            } else {
              const currentPrayerWeather = document.querySelector('.prayer-weather') as HTMLElement | null;
              const currentNavySpace = document.querySelector('.navy-space') as HTMLElement | null;
              const currentSideLogo = document.querySelector('.side-menu-logo img') as HTMLElement | null;

              currentPrayerWeather?.style.setProperty('display', 'none', 'important');
              currentNavySpace?.style.setProperty('display', 'none', 'important');
              st.active = null;
              currentSideLogo?.style.setProperty('filter', 'brightness(20)');
            }
          }
        });
      }
    };

    // Start initialization
    initialize();
  }

  // private async _injectCssFile(libraryPath: string, fileName: string): Promise<void> {
  //   try {
  //     const tenantUrl = this.context.pageContext.site.absoluteUrl;
  //     const parentSiteUrl = tenantUrl;
  //     const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, "");
  //     const fileAbsoluteUrl = `${parentSiteUrl}/${cleanedLibraryPath}/${fileName}`;
  //     // const t0 = performance.now();
  //     const response = await this.context.spHttpClient.get(
  //       fileAbsoluteUrl,
  //       SPHttpClient.configurations.v1
  //     );

  //     if (!response.ok) {
  //       throw new Error(`Failed to fetch CSS: ${response.statusText}`);
  //     }

  //     const cssContent = await response.text();
  //     const style = document.createElement("style");
  //     style.textContent = cssContent;
  //     document.head.appendChild(style);
  //     // //console.log(`[${LOG_SOURCE}] ⏱ CSS injected in ${Math.round(performance.now() - t0)}ms | length=${cssContent.length}`);
  //   } catch (error) {
  //     await LoggerService.logError(error, " Error injecting CSS file Header footer Extension");
  //     Log.error(LOG_SOURCE, new Error(`Error injecting CSS file '${libraryPath}/${fileName}': ${error}`));
  //   }
  // }

  public async refreshFooterContacts(): Promise<void> {
    if (this.footerContactsService) {
      await this.footerContactsService.refreshFooterContacts(this._footerElement);
      Log.info(LOG_SOURCE, 'Footer contacts refreshed');
    }
  }


  // private async _injectCssFile(libraryPath: string, fileName: string): Promise<void> {
  //   try {
  //     // const tenantUrl = this.context.pageContext.site.absoluteUrl.split('/sites')[0]; // "https://neweratechnology.sharepoint.com"
  //     // const parentSiteUrl = `${tenantUrl}/sites/DubaiHealth`;
  //     // const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, "");
  //     // const fileServerRelativeUrl = `${parentSiteUrl}/${cleanedLibraryPath}/${fileName}`;
  //     const parentSiteUrl = "/sites/DubaiHealth";
  //     const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, ""); // إزالة أي / من البداية والنهاية
  //     const fileServerRelativeUrl = `${parentSiteUrl}/${cleanedLibraryPath}/${fileName}`;

  //     // const webRelativeUrl = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, "");
  //     // const fileServerRelativeUrl = `${webRelativeUrl}/${libraryPath}/${fileName}`;
  //     const cssContent = await this._sp.web.getFileByServerRelativePath(fileServerRelativeUrl).getText();

  //     const style = document.createElement("style");
  //     style.textContent = cssContent;
  //     document.head.appendChild(style);
  //   } catch (error) {
  //     Log.error(LOG_SOURCE, new Error(`Error injecting CSS file '${libraryPath}/${fileName}': ${error}`));
  //   }
  // }

  private async _renderHeaderFooter(canvasElement: HTMLElement, isSearchPage: boolean = false): Promise<void> {
    try {
      //console.log("🔄 [HeaderFooter] Rendering header and footer...");
      // const tRender = performance.now();

      // console.log("Calling styles.css 1");
      // if (!this._isSystemPage()) {
      //   console.log("Calling styles.css 1");
      //   await this._injectCssFile("Assets/DubaiHealth/css", "styles.css");
      // }

      // More flexible path detection for QuickTour pages
      const siteUrl = this.context.pageContext.site.absoluteUrl;
      const sitePath = new URL(siteUrl).pathname.toLowerCase();
      const currentPath = window.location.pathname.toLowerCase().split('?')[0].split('#')[0];

      // Check if current path is the unified homepage
      const isQuickTourPage = this._isHomePage(currentPath, sitePath);

      // Update body class for CSS-based hiding (QuickTour and star points)
      if (document?.body) {
        document.body.classList.toggle('no-quicktour', !isQuickTourPage);
        document.body.classList.toggle('no-star-points', !isQuickTourPage);
      }

      // Create header element
      this._headerElement = document.createElement('div');
      this._headerElement.className = 'custom-header-container';

      // Create footer element
      this._footerElement = document.createElement('div');
      this._footerElement.className = 'custom-footer-container';

      // Fetch content for header and footer
      // const tH = performance.now();
      const headerHtml = await this._fetchHtmlFile(
        this.properties.headerHtmlLibraryPath || "ExtensionCSS",
        this.properties.headerHtmlFileName || "new_header.html"
      );
      // console.log(`[${LOG_SOURCE}] ⏱ HTML 'header' fetched in ${Math.round(performance.now() - tH)}ms | length=${headerHtml.length}`);

      // const tF = performance.now();
      const footerHtml = await this._fetchHtmlFile(
        this.properties.footerHtmlLibraryPath || "ExtensionCSS",
        this.properties.footerHtmlFileName || "new_footer.html"
      );
      // console.log(`[${LOG_SOURCE}] ⏱ HTML 'footer' fetched in ${Math.round(performance.now() - tF)}ms | length=${footerHtml.length}`);

      // Set the HTML content
      this._headerElement.innerHTML = headerHtml;
      this._footerElement.innerHTML = footerHtml;

      // Update logo links dynamically based on current site collection
      this._updateLogoLinks();

      // Update footer logo links dynamically
      this._updateFooterLogoLinks();

      // Preserve notification button if it exists (to keep Notifications extension badge)
      if (this._notificationButton && this._notificationButton.parentElement) {
        //console.log('🔔 [HeaderFooter] Preserving existing notification button');
        // Find the new placeholder in the header
        const newPlaceholder = this._headerElement.querySelector('.notification')?.closest('button');
        if (newPlaceholder && newPlaceholder.parentElement) {
          // Replace the new button with the preserved one
          newPlaceholder.parentElement.replaceChild(this._notificationButton, newPlaceholder);
          //console.log('✅ [HeaderFooter] Notification button preserved with existing badge');
        }
      } else {
        // First time - save reference to notification button
        const notifBtn = this._headerElement.querySelector('.notification')?.closest('button') as HTMLElement;
        if (notifBtn) {
          this._notificationButton = notifBtn;
          //console.log('💾 [HeaderFooter] Notification button reference saved');
        }
      }

      // Preserve QuickTour button if it exists (to keep QuickTour extension button)
      if (this._quickTourButton && this._quickTourButton.parentElement) {
        //console.log('🎯 [HeaderFooter] Preserving existing QuickTour button');
        // Find the new placeholder in the header
        const newPlaceholder = this._headerElement.querySelector('.tour-button-placeholder') as HTMLElement;
        if (newPlaceholder && newPlaceholder.parentElement) {
          // Clear placeholder and insert preserved button (same pattern as notification)
          newPlaceholder.innerHTML = '';
          newPlaceholder.appendChild(this._quickTourButton);
          //console.log('✅ [HeaderFooter] QuickTour button preserved');
        }
      } else {
        // First time - save reference to QuickTour button (will be set after QuickTour extension injects it)
        // Check for it after a delay to allow QuickTour extension to inject (QuickTour extension injects later)
        setTimeout(() => {
          const tourButton = this._headerElement?.querySelector('.tour-button-placeholder button, .tour-button-placeholder .customTourButton') as HTMLElement;
          if (tourButton && !this._quickTourButton) {
            this._quickTourButton = tourButton;
            //console.log('💾 [HeaderFooter] QuickTour button reference saved');
          }
          else {
            //console.log("----------------------- not found tour button -----------------------");

            // const newTourButton = this._createCustomTourButton(".tour-button-placeholder");
            // this._quickTourButton = newTourButton;
            // console.log('💾 [HeaderFooter] QuickTour button created and reference saved');
          }
        }, 2000); // Wait for QuickTour extension to inject button
      }

      // const tDom = performance.now();
      // Insert header and footer based on page type
      if (isSearchPage) {
        // For search pages, insert header at the beginning of mainContent
        canvasElement.insertBefore(this._headerElement, canvasElement.firstChild);

        // Insert footer before the bottom placeholder or at the end
        const bottomPlaceholder = document.querySelector('.sp-placeholder-bottom') ||
          document.querySelector('[data-sp-placeholder="Bottom"]');
        if (bottomPlaceholder && bottomPlaceholder.parentElement) {
          bottomPlaceholder.parentElement.insertBefore(this._footerElement, bottomPlaceholder);
        } else {
          canvasElement.appendChild(this._footerElement);
        }
        Log.info(LOG_SOURCE, 'Header and footer successfully injected into search page');
      } else {
        // For regular pages, insert header at the beginning of SPCanvas (existing functionality)
        canvasElement.insertBefore(this._headerElement, canvasElement.firstChild);

        // Append footer at the end of SPCanvas (existing functionality)
        canvasElement.appendChild(this._footerElement);
        Log.info(LOG_SOURCE, 'Header and footer successfully injected into SPCanvas');
      }
      // console.log(`[${LOG_SOURCE}] ⏱ DOM insert took ${Math.round(performance.now() - tDom)}ms`);

      // ✅ Check if page is loaded in an iframe - hide header/footer if so
      this._hideIfInIframe();

      // Inject all dynamic content
      // After you set the header HTML into this._topPlaceholder.domElement (new_header.html)
      // const tDyn = performance.now();
      await this._renderHeaderMenu();

      setTimeout(() => {
        this._hideAdminManageCareerButtons();
      }, 200);

      await Promise.allSettled([
        this._injectStarPoints(),
        this._injectUserName(),
        this._injectPrayerTimesAndWeather(),
        this._injectDynamicFooterContent()
      ]);

      this._applyArabicNumerals();
      // console.log(`[${LOG_SOURCE}] ⏱ Dynamic content took ${Math.round(performance.now() - tDyn)}ms`);
      // console.log(`[${LOG_SOURCE}] ⏱ Render total ${Math.round(performance.now() - tRender)}ms`);

      // Mark as initialized to prevent re-rendering
      this._isInitialized = true;
      //console.log('✅ HeaderFooter: Initialization complete, header will not be re-rendered');

      // Setup search redirect functionality after rendering
      this._setupSearchRedirect();
      //console.log('✅ HeaderFooter: Search redirect setup complete');

      // Re-initialize translation buttons (buttons are always present after render, no retry needed)
      this._setupTranslationButtons();
      //console.log('✅ HeaderFooter: Translation buttons setup complete');

      // Setup settings button
      this._setupSettingsButton();

      // Only trigger notification extension on first render (button is now preserved)
      if (!this._notificationButton || !this._notificationButton.querySelector('.notificationBell')) {
        //console.log('🔔 [HeaderFooter] First render - triggering notification extension');
        this._triggerNotificationExtension();
        setTimeout(() => this._triggerNotificationExtension(), 200);
        setTimeout(() => this._triggerNotificationExtension(), 500);
      } else {
        //console.log('🔔 [HeaderFooter] Notification button preserved - extension already attached');
      }

      // Only trigger QuickTour extension on first render (button is now preserved)
      if (!this._quickTourButton || !this._quickTourButton.querySelector('.customTourButton')) {
        //console.log('🎯 [HeaderFooter] First render - triggering QuickTour extension');
        this._triggerQuickTourExtension();
        setTimeout(() => this._triggerQuickTourExtension(), 200);
        setTimeout(() => this._triggerQuickTourExtension(), 500);
      } else {
        //console.log('🎯 [HeaderFooter] QuickTour button preserved - extension already attached');
      }

      // Update QuickTour placeholder visibility (with delayed checks)
      // this._updateQuickTourButtonVisibility(isQuickTourPage);

      // Add delayed checks to ensure button stays visible after QuickTour extension creates it
      // setTimeout(() => {
      //   // this._updateQuickTourButtonVisibility(isQuickTourPage);
      // }, 1000);

      // setTimeout(() => {
      //   // this._updateQuickTourButtonVisibility(isQuickTourPage);
      // }, 2000);

      // setTimeout(() => {
      //   // this._updateQuickTourButtonVisibility(isQuickTourPage);
      // }, 3000);

      // setTimeout(() => {
      //   // this._updateQuickTourButtonVisibility(isQuickTourPage);
      // }, 3000);

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");
      Log.error(LOG_SOURCE, new Error(`Failed to render header and footer: ${error}`));
    }
  }


  private async _renderHeaderMenu(): Promise<void> {
    try {
      // console.log('[HeaderMenu] 🚀 Starting header menu rendering...');

      const siteUrl = this.context.pageContext.site.absoluteUrl;
      const isPolicyHub = Boolean(this._headerElement?.querySelector('.cwb-policy-header'));
      const menuSiteUrl = isPolicyHub ? this.context.pageContext.web.absoluteUrl : `${siteUrl}/English`;
      // console.log('[HeaderMenu] 🌐 Using English site URL:', menuSiteUrl);

      // ✅ Read "HeaderMenuSimpleDropdown" flag from "Site Settings" list
      const simpleMode = isPolicyHub || await this._getHeaderMenuSimpleDropdownFlag(menuSiteUrl);
      //console.log('[HeaderMenu] ⚙️ HeaderMenuSimpleDropdown =', simpleMode);

      const svc = new HeaderMenuService(this.context.spHttpClient, menuSiteUrl);
      const hasDashboardPermission = await this._getDashboardPermissionCheck(menuSiteUrl);
      // console.log('[HeaderMenu] 📡 Fetching menu tree...');

      // In simple mode we only need Parent/Child levels (no SubChild)
      const tree = filterDashboardMenuItems(
        await svc.getMenuTree(simpleMode),
        hasDashboardPermission
      );
      // console.log('[HeaderMenu] 📊 Menu tree received:', tree);
      // console.log('[HeaderMenu] 📊 Tree length:', tree.length);

      const rootDiv = this._headerElement?.querySelector('#dh-header-menu-root') as HTMLElement | null;
      // console.log('[HeaderMenu] 🎯 Looking for container #dh-header-menu-root:', rootDiv);

      if (rootDiv) {
        // console.log('[HeaderMenu] ✅ Container found, rendering menu...');
        if (simpleMode) {
          renderHeaderMenuSimple(tree, rootDiv);
        } else {
          renderHeaderMenu(tree, rootDiv);
        }
        // console.log('[HeaderMenu] ✅ Menu rendering completed');
        // enhanceHeaderDropdowns(rootDiv);
        return;
      }

      // console.warn('[HeaderMenu] ❌ No container found. Add #dh-header-menu-root element to your header HTML.');
      // console.log('[HeaderMenu] 🔍 Available elements in header:', this._headerElement?.querySelectorAll('*'));
    } catch (err) {
      await LoggerService.logError(err, "Header footer Extension");

      // console.error('[HeaderMenu] ❌ Failed to render', err);
    }
  }

  private async _getDashboardPermissionCheck(englishSiteUrl?: string): Promise<boolean> {
    const siteCollectionUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
    const englishUrl = englishSiteUrl || `${siteCollectionUrl}/English`;
    const permissionSiteUrls = [englishUrl, `${englishUrl.replace(/\/$/, '')}/IT`];
    const permissionSiteKey = permissionSiteUrls.join('|');

    if (this._dashboardPermissionWebUrl !== permissionSiteKey || !this._dashboardPermissionCheck) {
      this._dashboardPermissionWebUrl = permissionSiteKey;
      this._dashboardPermissionCheck = new HeaderMenuService(
        this.context.spHttpClient,
        englishUrl
      ).hasDashboardPermission(permissionSiteUrls);
    }

    return this._dashboardPermissionCheck;
  }

  private async _enforceDashboardPagePermission(): Promise<boolean> {
    const currentUrl = new URL(window.location.href);
    if (!/\/SitePages\/Dashboard\.aspx$/i.test(currentUrl.pathname)) {
      return false;
    }

    const siteCollectionUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
    const englishSiteUrl = `${siteCollectionUrl}/English`;
    const hasPermission = await this._getDashboardPermissionCheck(englishSiteUrl);
    if (hasPermission) {
      return false;
    }

    currentUrl.pathname = currentUrl.pathname.replace(/Dashboard\.aspx$/i, 'Home.aspx');
    window.location.replace(currentUrl.toString());
    return true;
  }

  /**
   * Reads the "HeaderMenuSimpleDropdown" key from the "Site Settings" list.
   * Returns true when the value is True/1 (case-insensitive), false otherwise.
   * On any error or missing key, defaults to false (keeps the mega dropdown).
   */
  private async _getHeaderMenuSimpleDropdownFlag(englishSiteUrl: string): Promise<boolean> {
    try {
      const key = 'HeaderMenuSimpleDropdown';
      const url = `${englishSiteUrl}/_api/web/lists/getByTitle('Site Settings')/items` +
        `?$select=Value&$filter=Key eq '${key}'`;

      const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!res.ok) {
        // console.warn('[HeaderMenu] ⚠️ Site Settings request failed:', res.status, res.statusText);
        return false;
      }

      const json = await res.json();
      const rawValue = json?.value?.[0]?.Value;
      if (rawValue === undefined || rawValue === null) {
        return false;
      }

      const normalized = String(rawValue).trim().toLowerCase();
      return normalized === 'true' || normalized === '1';
    } catch (err) {
      // console.warn('[HeaderMenu] ⚠️ Failed to read HeaderMenuSimpleDropdown flag, defaulting to false', err);
      return false;
    }
  }

  /**
   * Verify footer is properly attached inside .SPCanvas before injecting dynamic content
   * Returns true if footer is ready, false otherwise
   * Optimized: Checks immediately first (usually passes), only retries if needed with short delays
   */
  // private _verifyFooterAttachment(maxRetries: number = 3, delayMs: number = 50): Promise<boolean> {
  //   return new Promise((resolve): void => {
  //     let retries = 0;

  //     const check = (): void => {
  //       const canvasElement = document.querySelector('.SPCanvas');
  //       const isFooterAttached = this._footerElement && canvasElement && canvasElement.contains(this._footerElement);

  //       if (isFooterAttached) {
  //         // Only log if it took retries (usually passes on first check)
  //         if (retries > 0) {
  //           console.log(`✅ [HeaderFooter] Footer verified inside .SPCanvas (after ${retries} retries)`);
  //         }
  //         resolve(true);
  //         return;
  //       }

  //       retries++;
  //       if (retries >= maxRetries) {
  //         console.warn(`⚠️ [HeaderFooter] Footer not found in .SPCanvas after ${maxRetries} retries`);
  //         resolve(false);
  //         return;
  //       }

  //       // Short delay for retries (footer should be attached immediately after injection)
  //       setTimeout(check, delayMs);
  //     };

  //     // Check immediately first (no delay) - footer should already be attached
  //     check();
  //   });
  // }

  private _scheduleFooterRetry(reason: string): void {
    if (this._footerFetchAttempts >= this._maxFooterFetchAttempts) {
      Log.warn(LOG_SOURCE, `Footer dynamic data skipped after ${this._footerFetchAttempts} attempts (${reason})`);
      return;
    }

    const delay = 250 * this._footerFetchAttempts;
    Log.warn(LOG_SOURCE, `Footer data not ready (${reason}). Retrying in ${delay}ms...`);
    if (this._footerRetryTimer) {
      clearTimeout(this._footerRetryTimer);
    }
    this._footerRetryTimer = window.setTimeout(() => {
      this._footerRetryTimer = undefined;
      void this._injectDynamicFooterContent();
    }, delay);
  }

  private async _injectDynamicFooterContent(): Promise<void> {
    try {
      this._footerFetchAttempts++;
      Log.info(LOG_SOURCE, `Footer dynamic data attempt #${this._footerFetchAttempts} starting...`);

      const footerRoot = this._footerElement;
      if (!footerRoot) {
        Log.warn(LOG_SOURCE, 'Footer element not available, skipping dynamic footer injection');
        this._scheduleFooterRetry('footer root missing');
        return;
      }

      if (!this.footerMenuService || !this.footerContactsService || !this.footerSocialService) {
        Log.warn(LOG_SOURCE, 'Footer services not initialized, skipping dynamic footer injection');
        this._scheduleFooterRetry('services not initialized');
        return;
      }

      Log.info(LOG_SOURCE, 'Fetching footer menu, contacts, and social links in parallel...');

      const menuPromise = this._fetchFooterDataWithRetry<IFooterMenuItem[]>(
        () => this.footerMenuService!.getFooterMenuItems(),
        'Footer menu data'
      );
      const contactsPromise = this._fetchFooterDataWithRetry<IFooterContactItem[]>(
        () => this.footerContactsService!.getFooterContactItems(),
        'Footer contacts data'
      );
      const socialPromise = this._fetchFooterDataWithRetry<IFooterSocialItem[]>(
        () => this.footerSocialService!.getFooterSocialItems(),
        'Footer social data'
      );

      const [menuResult, contactsResult, socialResult] = await Promise.allSettled([
        menuPromise,
        contactsPromise,
        socialPromise
      ]);

      if (menuResult.status === 'fulfilled') {
        if (menuResult.value && menuResult.value.length > 0) {
          this.footerMenuService.updateFooterMenuInDOM(menuResult.value, this._footerElement);
          Log.info(LOG_SOURCE, `Successfully injected ${menuResult.value.length} footer menu items`);
        } else {
          Log.warn(LOG_SOURCE, 'No footer menu items found, keeping default footer');
        }
      } else {
        const error = menuResult.reason instanceof Error
          ? menuResult.reason
          : new Error(String(menuResult.reason ?? 'Unknown menu error'));
        await LoggerService.logError(error, "Header footer Extension");
        Log.error(LOG_SOURCE, error);
        this._scheduleFooterRetry('menu fetch failed');
      }

      if (contactsResult.status === 'fulfilled') {
        if (contactsResult.value && contactsResult.value.length > 0) {
          this.footerContactsService.updateFooterContactsInDOM(contactsResult.value, this._footerElement);
          Log.info(LOG_SOURCE, `Successfully injected ${contactsResult.value.length} footer contact items`);
        } else {
          Log.warn(LOG_SOURCE, 'No footer contact items found, keeping default contacts');
        }
      } else {
        const error = contactsResult.reason instanceof Error
          ? contactsResult.reason
          : new Error(String(contactsResult.reason ?? 'Unknown contacts error'));
        await LoggerService.logError(error, "Header footer Extension");
        Log.error(LOG_SOURCE, error);
        this._scheduleFooterRetry('contacts fetch failed');
      }

      if (socialResult.status === 'fulfilled') {
        if (socialResult.value && socialResult.value.length > 0) {
          this.footerSocialService.updateFooterSocialInDOM(socialResult.value, '.footer-social', this._footerElement);
          Log.info(LOG_SOURCE, `Successfully injected ${socialResult.value.length} footer social items`);
        } else {
          Log.warn(LOG_SOURCE, 'No footer social items found, keeping default social links');
        }
      } else {
        const error = socialResult.reason instanceof Error
          ? socialResult.reason
          : new Error(String(socialResult.reason ?? 'Unknown social error'));
        await LoggerService.logError(error, "Header footer Extension");
        Log.error(LOG_SOURCE, error);
        this._scheduleFooterRetry('social fetch failed');
      }

      // Reset attempts after a successful pass (even if lists are empty)
      this._footerFetchAttempts = 0;
      if (this._footerRetryTimer) {
        clearTimeout(this._footerRetryTimer);
        this._footerRetryTimer = undefined;
      }
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");
      Log.error(LOG_SOURCE, new Error(`Error injecting dynamic footer content: ${error}`));
      this._scheduleFooterRetry('unexpected error');
    }
  }

  private _withTimeout<T>(promise: Promise<T>, timeoutMs: number, label: string): Promise<T> {
    let timeoutHandle: number | undefined;
    return new Promise<T>((resolve, reject) => {
      timeoutHandle = window.setTimeout(() => {
        reject(new Error(`${label} timed out after ${timeoutMs}ms`));
      }, timeoutMs);

      promise.then(
        (value) => {
          if (timeoutHandle) {
            clearTimeout(timeoutHandle);
          }
          resolve(value);
        },
        (error) => {
          if (timeoutHandle) {
            clearTimeout(timeoutHandle);
          }
          reject(error);
        }
      );
    });
  }

  private async _fetchFooterDataWithRetry<T>(
    fetcher: () => Promise<T>,
    label: string,
    retries: number = 1,
    timeoutMs: number = 8000
  ): Promise<T> {
    let attempt = 0;
    let lastError: unknown = null;

    while (attempt <= retries) {
      try {
        return await this._withTimeout(fetcher(), timeoutMs, label);
      } catch (error) {
        lastError = error;
        attempt++;
        Log.warn(LOG_SOURCE, `${label} attempt ${attempt} failed: ${error}`);
        if (attempt > retries) {
          break;
        }
        await new Promise<void>((resolve) => {
          setTimeout(() => resolve(), 200 * attempt);
        });
      }
    }

    throw lastError instanceof Error ? lastError : new Error(`${label} failed after retries`);
  }


  // public async refreshFooterMenu(): Promise<void> {
  //   if (this.footerMenuService) {
  //     console.log("Refresh 2");
  //     await this.footerMenuService.refreshFooterMenu(this._footerElement);
  //     Log.info(LOG_SOURCE, 'Footer menu refreshed');
  //   }
  // }





  /**
   * Fetches prayer times and injects them into the header/footer
   */
  /**
 * Inject all dynamic content (prayer times and weather)
 */
  private async _injectPrayerTimesAndWeather(): Promise<void> {
    try {
      if (!this.translationService) {
        Log.warn(LOG_SOURCE, 'Translation service not ready, skipping injection');
        return;
      }

      Log.info(LOG_SOURCE, 'Fetching prayer times and weather...');

      // Destructure data from the parallel fetch
      const { prayerTimes, weather } = await this.prayerService.fetchAll();

      // --- Handle Prayer Times ---
      if (prayerTimes) {
        this.prayerTimes = prayerTimes;
        const nextPrayer = this.prayerService.getNextPrayerTime(this.prayerTimes);

        this._updateNextPrayerDisplay(nextPrayer);
        this._updateAllPrayersDisplay();

        Log.info(LOG_SOURCE, 'Prayer times successfully injected');
      } else {
        Log.warn(LOG_SOURCE, 'Failed to fetch prayer times');
        this._displayPrayerTimesError();
      }

      // --- Handle Weather ---
      if (weather) {
        // 1. Update the main weather display (Icon, Temp, Condition)
        this._updateWeatherDisplay(weather);

        // 2. Update Detail Elements (High, Low, Wind, Humidity)
        const selectors = {
          high: '.weather-high',
          low: '.weather-low',
          wind: '.weather-wind',
          humidity: '.weather-humidity'
        };

        const dir = this.translationService.getDirection() || 'ltr';

        // High Temp
        this._updateElementText(selectors.high,
          weather.high !== undefined ? this.translationService.formatTemperature(weather.high) : 'N/A', dir);

        // Low Temp
        this._updateElementText(selectors.low,
          weather.low !== undefined ? this.translationService.formatTemperature(weather.low) : 'N/A', dir);

        // Wind Speed
        this._updateElementText(selectors.wind,
          weather.windSpeed !== undefined ? this.translationService.formatWindSpeed(weather.windSpeed) : 'N/A', dir);

        // Humidity
        this._updateElementText(selectors.humidity,
          weather.humidity !== undefined ? this.translationService.formatHumidity(weather.humidity) : 'N/A', dir);

        Log.info(LOG_SOURCE, 'Weather successfully injected');
      } else {
        Log.warn(LOG_SOURCE, 'Failed to fetch weather');
        this._displayWeatherError();
      }

      // Apply global numeral formatting
      this._applyArabicNumerals();

    } catch (error) {
      await LoggerService.logError(error, "Error injecting prayer times and weather");
      Log.error(LOG_SOURCE, new Error(`Error: ${error}`));
      this._displayPrayerTimesError();
      this._displayWeatherError();
    }
  }

  /** * Helper to reduce repetition in DOM updates
   */
  private _updateElementText(selector: string, text: string, dir: string): void {
    const el = document.querySelector(selector) as HTMLElement;
    if (el) {
      el.textContent = text;
      el.setAttribute('dir', dir);
    }
  }


  /**
   * Truncates and cleans weather condition text to prevent overly long displays
   * @param condition The weather condition text
   * @param maxLength Maximum length for the displayed text (default: 30)
   * @returns Object with truncated text and full text
   */
  private _truncateWeatherCondition(condition: string, maxLength: number = 30): { truncated: string; full: string } {
    if (!condition) return { truncated: '', full: condition };

    // Clean up redundant/repeated phrases (e.g., "Widespread Dust, Blowing Widespread Dust" -> "Widespread Dust")
    let cleaned = condition;

    // Split by comma and check for duplicate phrases
    const parts = condition.split(',').map(p => p.trim());
    if (parts.length > 1) {
      // Check if any part is a duplicate or very similar to another
      const uniqueParts: string[] = [];
      for (const part of parts) {
        const isDuplicate = uniqueParts.some(existing => {
          const lowerPart = part.toLowerCase();
          const lowerExisting = existing.toLowerCase();
          // Check if one contains the other (for cases like "Widespread Dust" and "Blowing Widespread Dust")
          return lowerPart.includes(lowerExisting) || lowerExisting.includes(lowerPart);
        });
        if (!isDuplicate) {
          uniqueParts.push(part);
        }
      }
      // If we removed duplicates, use the first unique part (usually the main condition)
      if (uniqueParts.length < parts.length && uniqueParts.length > 0) {
        cleaned = uniqueParts[0];
      } else if (uniqueParts.length > 0) {
        cleaned = uniqueParts.join(', ');
      }
    }

    // Truncate if still too long
    const full = cleaned;
    let truncated = cleaned;
    if (cleaned.length > maxLength) {
      truncated = cleaned.substring(0, maxLength).trim();
      // Try to truncate at a word boundary
      const lastSpace = truncated.lastIndexOf(' ');
      if (lastSpace > maxLength * 0.7) { // Only use word boundary if it's not too short
        truncated = truncated.substring(0, lastSpace);
      }
      truncated += '...';
    }

    return { truncated, full };
  }

  /**
   * Updates the weather display in the header
   */
  private _updateWeatherDisplay(weather: IWeatherData): void {
    // console.log("🌤️ [DEBUG] Updating weather display with:", weather);

    const weatherTextEl = document.querySelector("[weather-dynamic]") as HTMLElement;

    if (weatherTextEl && weather) {
      // Get emoji based on condition
      const emoji = this._getWeatherEmoji(weather.condition);
      // console.log("🟨 Emoji selected:", emoji);

      // Use original condition for truncation (to properly detect duplicates)
      const originalCondition = weather.condition;
      const formattedTemperature = this.translationService?.formatTemperature(weather.temperature) || `${weather.temperature}°C`;

      // Truncate condition if too long (using original to detect duplicates properly)
      const { truncated: truncatedCondition, full: fullCondition } = this._truncateWeatherCondition(originalCondition);

      // Translate the truncated condition after trimming
      const translatedTruncatedCondition = this.translationService?.translateWeatherCondition(truncatedCondition) || truncatedCondition;
      const capitalizedCondition = this._capitalizeFirstLetter(translatedTruncatedCondition);

      // Format the main weather display with emoji and translation
      const weatherText = `${emoji} ${formattedTemperature} - ${capitalizedCondition}`;
      weatherTextEl.textContent = weatherText;

      // Add title attribute with full condition for hover tooltip (translate full condition too)
      if (truncatedCondition !== fullCondition) {
        const translatedFullCondition = this.translationService?.translateWeatherCondition(fullCondition) || fullCondition;
        weatherTextEl.setAttribute('title', this._capitalizeFirstLetter(translatedFullCondition));
      } else {
        weatherTextEl.removeAttribute('title');
      }

      // Set direction and alignment for Arabic
      if (this.translationService?.isArabic()) {
        weatherTextEl.setAttribute('dir', 'rtl');
        weatherTextEl.style.textAlign = 'right';
      } else {
        weatherTextEl.setAttribute('dir', 'ltr');
        weatherTextEl.style.textAlign = 'left';
      }

      // Add data attributes
      weatherTextEl.setAttribute('data-temperature', weather.temperature.toString());
      weatherTextEl.setAttribute('data-condition', weather.condition);

      // Interactive styling
      weatherTextEl.style.cursor = 'help';
      weatherTextEl.style.position = 'relative';

      Log.info(LOG_SOURCE, `✅ Updated weather display: ${weatherText}`);
    } else if (weatherTextEl && !weather) {
      weatherTextEl.textContent = this.translationService?.t('weatherUnavailable') || 'Weather unavailable';
      weatherTextEl.style.cursor = 'default';
    } else {
      // console.error("❌ [DEBUG] No weather element found with [weather-dynamic] attribute");
    }
  }


  private _getWeatherEmoji(condition: string): string {
    const c = condition.toLowerCase();
    // console.log("🟨 Checking emoji for:", c); // Add this line

    if (c.includes('sunny')) return '☀️';
    if (c.includes('clear')) return '🌤️';
    if (c.includes('partly')) return '⛅️';
    if (c.includes('cloud')) return '☁️';
    if (c.includes('rain')) return '🌧️';
    if (c.includes('storm')) return '⛈️';
    if (c.includes('snow')) return '❄️';
    if (c.includes('fog') || c.includes('mist')) return '🌫️';
    return '🌡️'; // fallback
  }




  /**
   * Displays error message when weather can't be loaded
   */
  //   private _createWeatherTooltip(weatherElement: HTMLElement, weather: IWeatherData): void {
  //   // Remove any existing tooltip
  //   const existingTooltip = weatherElement.querySelector('.weather-tooltip');
  //   if (existingTooltip) {
  //     existingTooltip.remove();
  //   }

  //   // Create tooltip element
  //   const tooltip = document.createElement('div');
  //   tooltip.className = 'weather-tooltip';
  //   tooltip.style.cssText = `
  //     position: absolute;
  //     top: -120px;
  //     left: 50%;
  //     transform: translateX(-50%);
  //     background: rgba(0, 0, 0, 0.9);
  //     color: white;
  //     padding: 12px 16px;
  //     border-radius: 8px;
  //     font-size: 12px;
  //     line-height: 1.4;
  //     white-space: nowrap;
  //     z-index: 1000;
  //     opacity: 0;
  //     visibility: hidden;
  //     transition: opacity 0.3s ease, visibility 0.3s ease;
  //     box-shadow: 0 4px 12px rgba(0, 0, 0, 0.3);
  //     min-width: 200px;
  //     text-align: left;
  //   `;

  //   // Create tooltip arrow
  //   const arrow = document.createElement('div');
  //   arrow.style.cssText = `
  //     position: absolute;
  //     top: 100%;
  //     left: 50%;
  //     transform: translateX(-50%);
  //     width: 0;
  //     height: 0;
  //     border-left: 6px solid transparent;
  //     border-right: 6px solid transparent;
  //     border-top: 6px solid rgba(0, 0, 0, 0.9);
  //   `;
  //   tooltip.appendChild(arrow);

  //   // Build detailed weather content
  //   const weatherDetails = this._buildWeatherTooltipContent(weather);
  //   const contentDiv = document.createElement('div');
  //   contentDiv.innerHTML = weatherDetails;
  //   tooltip.insertBefore(contentDiv, arrow);

  //   // Add tooltip to weather element
  //   weatherElement.appendChild(tooltip);

  //   // Add hover event listeners
  //   weatherElement.addEventListener('mouseenter', () => {
  //     tooltip.style.opacity = '1';
  //     tooltip.style.visibility = 'visible';
  //   });

  //   weatherElement.addEventListener('mouseleave', () => {
  //     tooltip.style.opacity = '0';
  //     tooltip.style.visibility = 'hidden';
  //   });
  // }

  /**
   * Builds the detailed content for the weather tooltip
   */
  // private _buildWeatherTooltipContent(weather: IWeatherData): string {
  //   const currentTime = new Date().toLocaleTimeString('en-US', { 
  //     hour: '2-digit', 
  //     minute: '2-digit',
  //     hour12: true 
  //   });

  //   let content = `
  //     <div style="font-weight: bold; margin-bottom: 8px; color: #fff;">
  //       🌤️ Current Weather - ${currentTime}
  //     </div>
  //     <div style="margin-bottom: 4px;">
  //       <strong>Temperature:</strong> ${weather.temperature}°C
  //     </div>
  //     <div style="margin-bottom: 4px;">
  //       <strong>Condition:</strong> ${this._capitalizeFirstLetter(weather.condition)}
  //     </div>
  //   `;

  //   // Add optional weather details if available
  //   if (weather.feelsLike !== undefined) {
  //     content += `
  //       <div style="margin-bottom: 4px;">
  //         <strong>Feels like:</strong> ${weather.feelsLike}°C
  //       </div>
  //     `;
  //   }

  //   if (weather.humidity !== undefined) {
  //     content += `
  //       <div style="margin-bottom: 4px;">
  //         <strong>Humidity:</strong> ${weather.humidity}%
  //       </div>
  //     `;
  //   }

  //   if (weather.windSpeed !== undefined) {
  //     content += `
  //       <div style="margin-bottom: 4px;">
  //         <strong>Wind Speed:</strong> ${weather.windSpeed} km/h
  //       </div>
  //     `;
  //   }

  //   // Add location info
  //   const location = this.properties.prayerCity || 'Dubai';
  //   content += `
  //     <div style="margin-top: 8px; padding-top: 8px; border-top: 1px solid rgba(255,255,255,0.3); font-size: 11px; color: #ccc;">
  //       📍 ${location}
  //     </div>
  //   `;

  //   return content;
  // }

  /**
   * Helper method to capitalize first letter of each word
   */
  private _capitalizeFirstLetter(str: string): string {
    return str.split(' ')
      .map(word => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
      .join(' ');
  }

  /**
   * Handles weather error gracefully by showing a placeholder instead of error message
   */
  private _displayWeatherError(): void {
    const weatherTextEl = document.querySelector("[weather-dynamic]") as HTMLElement;
    if (weatherTextEl) {
      // Show a neutral placeholder instead of error message
      weatherTextEl.textContent = '🌤️ --';
      weatherTextEl.style.cursor = 'default';

      // Set direction for Arabic
      if (this.translationService?.isArabic()) {
        weatherTextEl.setAttribute('dir', 'rtl');
        weatherTextEl.style.textAlign = 'right';
      } else {
        weatherTextEl.setAttribute('dir', 'ltr');
        weatherTextEl.style.textAlign = 'left';
      }

      // Remove any existing tooltip
      const existingTooltip = weatherTextEl.querySelector('.weather-tooltip');
      if (existingTooltip) {
        existingTooltip.remove();
      }

      // Remove data attributes
      weatherTextEl.removeAttribute('data-temperature');
      weatherTextEl.removeAttribute('data-condition');
      weatherTextEl.removeAttribute('title');
    }
  }

  /**
   * Method to refresh weather data manually (can be called from console for testing)
   */
  public async debugWeatherComponent(): Promise<void> {
    // console.log("🧪 [WEATHER TEST] Starting weather component test...");

    // Test weather service directly
    // console.log("🌤️ [TEST] Testing weather service...");
    const weather = await this.prayerService.fetchWeather();
    // console.log("🌡️ [TEST] Weather result:", weather);

    // Check DOM elements
    // console.log("🔍 [TEST] Checking weather DOM elements...");
    const weatherEl = document.querySelector("[weather-dynamic]");
    // console.log("Weather element found:", !!weatherEl, weatherEl);

    if (weather && weatherEl) {
      // console.log("✅ [TEST] Updating weather display...");
      this._updateWeatherDisplay(weather);
    } else {
      // console.log("❌ [TEST] Missing weather data or element");
    }

    // Test API directly
    // console.log("🔗 [TEST] Testing weather API directly...");
    try {
      // const response = await fetch('https://wttr.in/Dubai?format=j1');
      // const data = await response.json();
      // console.log("🌐 [TEST] Direct API response:", data);
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      // console.error("❌ [TEST] Direct API failed:", error);
    }
  }


  /**
   * Updates the next prayer time display in the header
   */
  private _updateNextPrayerDisplay(nextPrayer: IPrayerInfo | null): void {
    // Target the specific prayer-text span in your header structure
    const prayerTextEl = document.querySelector(".prayer-dynamic");

    if (prayerTextEl && nextPrayer) {
      const time12Hour = this.prayerService.formatTo12Hour(nextPrayer.time);
      const formattedTime = this.translationService?.formatTime(time12Hour) || time12Hour;

      // Use translated prayer name if available
      const prayerName = nextPrayer.translatedName || nextPrayer.name;
      const tomorrowText = nextPrayer.tomorrow ? ` (${this.translationService?.t('tomorrow') || 'Tomorrow'})` : '';

      // Update the prayer text with next prayer info
      prayerTextEl.textContent = `${prayerName} - ${formattedTime}${tomorrowText}`;

      // Set direction and alignment for Arabic
      if (this.translationService?.isArabic()) {
        prayerTextEl.setAttribute('dir', 'rtl');
        (prayerTextEl as HTMLElement).style.textAlign = 'right';
      } else {
        prayerTextEl.setAttribute('dir', 'ltr');
        (prayerTextEl as HTMLElement).style.textAlign = 'left';
      }

      // Optional: Add a data attribute to track which prayer is showing
      prayerTextEl.setAttribute('data-current-prayer', nextPrayer.name.toLowerCase());

      Log.info(LOG_SOURCE, `Updated prayer display: ${prayerName} at ${formattedTime}`);
    } else if (prayerTextEl && !nextPrayer) {
      // Fallback if no prayer data available
      prayerTextEl.textContent = this.translationService?.t('prayerTimesUnavailable') || 'Prayer times unavailable';

      // Set direction for Arabic
      if (this.translationService?.isArabic()) {
        prayerTextEl.setAttribute('dir', 'rtl');
        (prayerTextEl as HTMLElement).style.textAlign = 'right';
      } else {
        prayerTextEl.setAttribute('dir', 'ltr');
        (prayerTextEl as HTMLElement).style.textAlign = 'left';
      }
    }
  }


  /**
   * Updates all prayer times display (could be in footer or a dropdown)
   */
  private _updateAllPrayersDisplay(): void {
    if (!this.prayerTimes) return;

    const allPrayersEl = document.querySelector(".all-prayer-times");
    if (allPrayersEl) {
      const allPrayers = this.prayerService.getAllPrayerTimes(this.prayerTimes);
      const prayerFragment = document.createDocumentFragment();

      allPrayers.forEach((prayer) => {
        const time12Hour: string = this.prayerService.formatTo12Hour(prayer.time);
        const formattedTime = this.translationService?.formatTime(time12Hour) || time12Hour;
        const prayerName = prayer.translatedName || prayer.name;

        const prayerItem = document.createElement('div');
        prayerItem.className = 'prayer-item';
        prayerItem.setAttribute('data-prayer', prayer.name.toLowerCase());
        prayerItem.setAttribute('dir', this.translationService?.getDirection() || 'ltr');

        const emojiElement = document.createElement('span');
        emojiElement.className = 'prayer-emoji';
        emojiElement.textContent = prayer.emoji;

        const nameElement = document.createElement('span');
        nameElement.className = 'prayer-name';
        nameElement.textContent = prayerName;

        const timeElement = document.createElement('span');
        timeElement.className = 'prayer-time';
        timeElement.textContent = formattedTime;

        prayerItem.appendChild(emojiElement);
        prayerItem.appendChild(nameElement);
        prayerItem.appendChild(timeElement);
        prayerFragment.appendChild(prayerItem);
      });

      allPrayersEl.replaceChildren(prayerFragment);
      // allPrayersEl.innerHTML = allPrayers.map((prayer) => {
      //   const time12Hour: string = this.prayerService.formatTo12Hour(prayer.time);
      //   const formattedTime = this.translationService?.formatTime(time12Hour) || time12Hour;
      //   const prayerName = prayer.translatedName || prayer.name;

      //   return `
      //     <div class="prayer-item" data-prayer="${prayer.name.toLowerCase()}" dir="${this.translationService?.getDirection() || 'ltr'}">
      //       <span class="prayer-emoji">${prayer.emoji}</span>
      //       <span class="prayer-name">${prayerName}</span>
      //       <span class="prayer-time">${formattedTime}</span>
      //     </div>
      //   `;
      // }).join('');

      // Set direction for the container
      if (this.translationService?.isArabic()) {
        allPrayersEl.setAttribute('dir', 'rtl');
        (allPrayersEl as HTMLElement).style.textAlign = 'right';
      } else {
        allPrayersEl.setAttribute('dir', 'ltr');
        (allPrayersEl as HTMLElement).style.textAlign = 'left';
      }
    }

    // Also update individual prayer time elements if they exist
    const prayers = ['Fajr', 'Dhuhr', 'Asr', 'Maghrib', 'Isha'];
    prayers.forEach(prayer => {
      const prayerEl = document.querySelector(`.prayer-${prayer.toLowerCase()}`);
      if (prayerEl && this.prayerTimes) {
        const prayerTime = this.prayerTimes[prayer as keyof IPrayerTimes];
        if (prayerTime) {
          const time12Hour = this.prayerService.formatTo12Hour(prayerTime);
          const formattedTime = this.translationService?.formatTime(time12Hour) || time12Hour;
          prayerEl.textContent = formattedTime;

          // Set direction for individual elements
          if (this.translationService?.isArabic()) {
            prayerEl.setAttribute('dir', 'rtl');
          } else {
            prayerEl.setAttribute('dir', 'ltr');
          }
        }
      }
    });
  }



  /**
   * Highlights the current prayer if we're in its time window
   */


  /**
   * Shows a prayer time notification (optional)
   */


  /**
   * Handles prayer times error gracefully by hiding elements instead of showing error messages
   */
  private _displayPrayerTimesError(): void {
    // Hide prayer time elements gracefully instead of showing error messages
    const nextPrayerEl = document.querySelector(".next-prayer-time");
    if (nextPrayerEl) {
      (nextPrayerEl as HTMLElement).style.display = 'none';
    }

    const allPrayersEl = document.querySelector(".all-prayer-times");
    if (allPrayersEl) {
      (allPrayersEl as HTMLElement).style.display = 'none';
    }

    // Also hide parent container if it exists to avoid empty space
    const prayerContainer = document.querySelector(".prayer-times-container");
    if (prayerContainer) {
      (prayerContainer as HTMLElement).style.display = 'none';
    }

    // Log error for debugging but don't show to user
    Log.warn(LOG_SOURCE, 'Prayer times unavailable - elements hidden gracefully');
  }

  /**
   * Public method to manually refresh prayer times
   */
  public async refreshPrayerTimes(): Promise<void> {
    await this._injectPrayerTimesAndWeather(); // Updated to inject both prayer times and weather
  }

  /**
   * Public method to refresh translations when language changes
   */
  public refreshTranslations(): void {
    if (!this.translationService) {
      Log.warn(LOG_SOURCE, 'Translation service not ready, cannot refresh translations');
      return;
    }

    this.translationService.refreshLanguage();
    Log.info(LOG_SOURCE, `Language refreshed to: ${this.translationService.getCurrentLanguage()}`);

    // Re-inject all dynamic content with new translations
    void this._injectPrayerTimesAndWeather();
    void this._injectUserName();
  }

  /**
   * Fetches the HTML content of a file stored in the site.
   * @param libraryPath The document library relative path, e.g. "ExtensionCSS"
   * @param fileName The file name, e.g. "header.html"
   * @returns HTML content as string
   */
  // private async _fetchHtmlFile(libraryPath: string, fileName: string): Promise<string> {
  //   try {
  //     // const tenantUrl = this.context.pageContext.site.absoluteUrl.split('/sites')[0]; // "https://neweratechnology.sharepoint.com"
  //     // const parentSiteUrl = `${tenantUrl}/sites/DubaiHealth`;
  //     // const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, "");
  //     // Construct server relative URL, ensuring no trailing slash issues
  //     // const webRelativeUrl = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, "");
  //     // const fileServerRelativeUrl = `${webRelativeUrl}/${libraryPath}/${fileName}`;
  //     const parentSiteUrl = "/sites/DubaiHealth";
  //     const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, ""); // إزالة أي / من البداية والنهاية
  //     const fileServerRelativeUrl = `${parentSiteUrl}/${cleanedLibraryPath}/${fileName}`;

  //     // Use PnPjs to get the file contents as text
  //     const fileContent = await this._sp.web.getFileByServerRelativePath(fileServerRelativeUrl).getText();

  //     return fileContent;
  //   } catch (error) {
  //     Log.error(LOG_SOURCE, new Error(`Error fetching HTML file '${libraryPath}/${fileName}': ${error}`));
  //     throw error;
  //   }
  // }

  private async _fetchHtmlFile(libraryPath: string, fileName: string): Promise<string> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl; // https://neweratechnology.sharepoint.com
      const parentSiteUrl = tenantUrl;
      const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, "");
      const fileAbsoluteUrl = `${parentSiteUrl}/${cleanedLibraryPath}/${fileName}`;

      const response = await this.context.spHttpClient.get(
        fileAbsoluteUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(`Failed to fetch HTML file. Status: ${response.status}`);
      }

      const fileContent = await response.text();
      return fileContent;
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      Log.error(LOG_SOURCE, new Error(`Error fetching HTML file '${libraryPath}/${fileName}': ${error}`));
      throw error;
    }
  }

  /**
   * Gets the site collection name from the current URL
   * @returns Site collection name (e.g., "Dev-DubaiHealth", "UAT-DubaiHealth", "bisi-DubaiHealth")
   */
  private _getSiteCollectionName(): string {
    // Get site collection name from the current URL path
    const pathname = window.location.pathname;
    const match = pathname.match(/\/sites\/([^\/]+)/);

    if (match && match[1]) {
      return match[1];
    }

    // Fallback: try to detect from server relative URL
    const serverRelativeUrl = this.context.pageContext.web.serverRelativeUrl;
    const serverMatch = serverRelativeUrl.match(/\/sites\/([^\/]+)/);
    if (serverMatch && serverMatch[1]) {
      return serverMatch[1];
    }

    // Default fallback
    return 'MyDH';
  }

  /**
   * Updates header logo links dynamically based on current site collection
   * Detects Dev-DubaiHealth, UAT-DubaiHealth, bisi-DubaiHealth, etc. from the current URL
   */
  private _updateLogoLinks(): void {
    try {
      if (!this._headerElement) {
        return;
      }

      const siteCollection = this._getSiteCollectionName();

      // Update desktop English logo link
      const englishLogo = this._headerElement.querySelector('.navbar-brand.hide-ar') as HTMLAnchorElement;
      if (englishLogo) {
        englishLogo.href = `/sites/${siteCollection}/English/SitePages/Home.aspx`;
      }

      // Update desktop Arabic logo link
      const arabicLogo = this._headerElement.querySelector('.navbar-brand.hide-en') as HTMLAnchorElement;
      if (arabicLogo) {
        arabicLogo.href = `/sites/${siteCollection}/Arabic/SitePages/Home.aspx`;
      }

      // Update mobile English logo link
      const englishMobileLogo = this._headerElement.querySelector('.navbar-brand-mobile.hide-ar') as HTMLAnchorElement;
      if (englishMobileLogo) {
        englishMobileLogo.href = `/sites/${siteCollection}/English/SitePages/Home.aspx`;
      }

      // Update mobile Arabic logo link
      const arabicMobileLogo = this._headerElement.querySelector('.navbar-brand-mobile.hide-en') as HTMLAnchorElement;
      if (arabicMobileLogo) {
        arabicMobileLogo.href = `/sites/${siteCollection}/Arabic/SitePages/Home.aspx`;
      }

      // Update star points (Rewards) English link
      const englishStarPoints = this._headerElement.querySelector('.star-points-link.hide-ar') as HTMLAnchorElement;
      if (englishStarPoints) {
        englishStarPoints.href = `/sites/${siteCollection}/English/SitePages/Rewards.aspx`;
        englishStarPoints.setAttribute('Title', 'Rewards');
      }

      // Update star points (Rewards) Arabic link
      const arabicStarPoints = this._headerElement.querySelector('.star-points-link.hide-en') as HTMLAnchorElement;
      if (arabicStarPoints) {
        arabicStarPoints.href = `/sites/${siteCollection}/Arabic/SitePages/Rewards.aspx`;
        arabicStarPoints.setAttribute('Title', 'المكافآت');
      }

      Log.info(LOG_SOURCE, `✅ Header logo links updated for site collection: ${siteCollection}`);
    } catch (error) {
      Log.error(LOG_SOURCE, new Error(`Error updating header logo links: ${error}`));
    }
  }

  /**
   * Updates footer logo links dynamically based on current site collection
   */
  private _updateFooterLogoLinks(): void {
    try {
      if (!this._footerElement) {
        return;
      }

      const siteCollection = this._getSiteCollectionName();

      // Update footer English logo link
      const englishFooterLogo = this._footerElement.querySelector('.footer-logo.hide-ar') as HTMLAnchorElement;
      if (englishFooterLogo) {
        englishFooterLogo.href = `/sites/${siteCollection}/English/SitePages/Home.aspx`;
      }

      // Update footer Arabic logo link
      const arabicFooterLogo = this._footerElement.querySelector('.footer-logo.hide-en') as HTMLAnchorElement;
      if (arabicFooterLogo) {
        arabicFooterLogo.href = `/sites/${siteCollection}/Arabic/SitePages/Home.aspx`;
      }

      Log.info(LOG_SOURCE, `✅ Footer logo links updated for site collection: ${siteCollection}`);
    } catch (error) {
      Log.error(LOG_SOURCE, new Error(`Error updating footer logo links: ${error}`));
    }
  }

  // Add these debugging and test methods to your HeaderFooterExtensionApplicationCustomizer class

  // Add these debugging and test methods to your HeaderFooterExtensionApplicationCustomizer class
  // Make sure to import: import { SPHttpClient, SPHttpClientConfiguration } from '@microsoft/sp-http';

  /**
   * Comprehensive test suite for FooterMenuService
   * Run in browser console: spExtension.testFooterMenuService()
   */
  public async testFooterMenuService(): Promise<void> {
    console.group("FooterMenuService Test Suite");

    try {
      // Test 1: Basic API connectivity
      //console.log("Test 1: Testing API connectivity...");
      await this._testApiConnectivity();

      // Test 2: Fetch menu items
      //console.log("Test 2: Fetching menu items...");
      const menuItems = await this.footerMenuService.getFooterMenuItems();
      //console.log(`Fetched ${menuItems.length} items`);

      // Test 3: Validate data structure
      //console.log("Test 3: Validating data structure...");
      this._validateMenuItemsStructure(menuItems);

      // Test 4: Test Show field filtering
      //console.log("Test 4: Testing Show field filtering...");
      await this._testShowFieldFiltering();

      // Test 5: Test Order field sorting
      //console.log("Test 5: Testing Order field sorting...");
      this._testOrderSorting(menuItems);

      // Test 6: Test HTML generation
      //console.log("Test 6: Testing HTML generation...");
      this._testHtmlGeneration(menuItems);

      // Test 7: Test DOM injection
      //console.log("Test 7: Testing DOM injection...");
      this._testDomInjection(menuItems);

      // Test 8: Test external links
      //console.log("Test 8: Testing external links handling...");
      this._testExternalLinks(menuItems);

      //console.log("All tests completed!");

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      // console.error("Test suite failed:", error);
    }

    console.groupEnd();
  }

  /**
   * Test API connectivity and raw data
   */
  private async _testApiConnectivity(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = `${tenantUrl}/English`;

      // Test with all items (ignoring Show filter)
      const apiUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('FooterTopMenu')/items?` +
        `$select=Id,English_Title,Arabic_Title,English_Link,Arabic_Link,Order,Show,IsExternal&` +
        `$orderby=Order asc`;

      //console.log("Testing API URL:", apiUrl);

      const response = await this.context.spHttpClient.get(
        apiUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const allItems: any[] = data.value || [];

        //console.log(`Raw API Response: ${allItems.length} total items`);
        console.table(allItems);

        // Show filtering analysis
        // const showTrue = allItems.filter((item: any) => item.Show === true || item.Show === 1);
        // const showFalse = allItems.filter((item: any) => item.Show === false || item.Show === 0);

        //console.log(`Items with Show=true: ${showTrue.length}`);
        //console.log(`Items with Show=false: ${showFalse.length}`);

        // Order analysis
        // const orders = allItems.map((item: any) => item.Order).sort((a: number, b: number) => a - b);
        //console.log("Order values:", orders);

      } else {
        throw new Error(`API call failed: ${response.status} - ${response.statusText}`);
      }

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      // console.error("API connectivity test failed:", error);
      throw error;
    }
  }

  /**
   * Validate menu items data structure
   */
  private _validateMenuItemsStructure(menuItems: IFooterMenuItem[]): void {
    //console.log("Validating data structure for each item...");

    menuItems.forEach((item: IFooterMenuItem, index: number) => {
      const issues: string[] = [];

      // Check required fields
      if (!item.English_Title) issues.push("Missing English_Title");
      if (!item.Arabic_Title) issues.push("Missing Arabic_Title");
      if (!item.English_Link) issues.push("Missing English_Link");
      if (!item.Arabic_Link) issues.push("Missing Arabic_Link");
      if (item.Order === undefined || item.Order === null) issues.push("Missing Order");
      if (item.Show === undefined || item.Show === null) issues.push("Missing Show");
      if (item.IsExternal === undefined || item.IsExternal === null) issues.push("Missing IsExternal");

      // Check data types
      if (typeof item.Order !== 'number') issues.push("Order is not a number");
      if (typeof item.Show !== 'boolean' && item.Show !== 0 && item.Show !== 1) issues.push("Show is not boolean/0/1");
      if (typeof item.IsExternal !== 'boolean' && item.IsExternal !== 0 && item.IsExternal !== 1) issues.push("IsExternal is not boolean/0/1");

      if (issues.length > 0) {
        // console.warn(`Item ${index + 1} (ID: ${item.Id}) has issues:`, issues);
      } else {
        //console.log(`Item ${index + 1} (ID: ${item.Id}) is valid`);
      }

      // console.log(`Item ${index + 1} details:`, {
      //   Id: item.Id,
      //   Order: item.Order,
      //   Show: item.Show,
      //   IsExternal: item.IsExternal,
      //   English_Title: item.English_Title,
      //   Arabic_Title: item.Arabic_Title,
      //   English_Link: item.English_Link?.substring(0, 50) + "...",
      //   Arabic_Link: item.Arabic_Link?.substring(0, 50) + "..."
      // });
    });
  }

  /**
   * Test Show field filtering by fetching all items and comparing
   */
  private async _testShowFieldFiltering(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = `${tenantUrl}/English`;

      // Fetch all items without Show filter
      const allItemsUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('FooterTopMenu')/items?` +
        `$select=Id,English_Title,Arabic_Title,English_Link,Arabic_Link,Order,Show,IsExternal&` +
        `$orderby=Order asc`;

      const allResponse = await this.context.spHttpClient.get(allItemsUrl, SPHttpClient.configurations.v1
      );
      const allData = await allResponse.json();
      const allItems: any[] = allData.value || [];

      // Get filtered items using our service
      const filteredItems = await this.footerMenuService.getFooterMenuItems();

      //console.log(`Total items in list: ${allItems.length}`);
      //console.log(`Filtered items (Show=true): ${filteredItems.length}`);

      // Manual filtering check
      const manuallyFiltered = allItems.filter((item: any) => item.Show === true || item.Show === 1);

      if (manuallyFiltered.length === filteredItems.length) {
        //console.log("Show field filtering is working correctly");
      } else {
        // console.error("Show field filtering issue detected!");
        //console.log("Manual filter result:", manuallyFiltered.length);
        //console.log("Service filter result:", filteredItems.length);
      }

      // Show hidden items
      const hiddenItems = allItems.filter((item: any) => item.Show === false || item.Show === 0);
      //console.log(`Hidden items (Show=false): ${hiddenItems.length}`);
      if (hiddenItems.length > 0) {
        // console.log("Hidden items:", hiddenItems.map((item: any) => ({
        // Id: item.Id,
        // English_Title: item.English_Title,
        // Show: item.Show
        // })));
      }

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      // console.error("Show field filtering test failed:", error);
    }
  }

  /**
   * Test Order field sorting
   */
  private _testOrderSorting(menuItems: IFooterMenuItem[]): void {
    //console.log("Testing Order field sorting...");

    const orders = menuItems.map((item: IFooterMenuItem) => item.Order);
    const sortedOrders = [...orders].sort((a: number, b: number) => a - b);

    const isCorrectlySorted = JSON.stringify(orders) === JSON.stringify(sortedOrders);

    if (isCorrectlySorted) {
      //console.log("Items are correctly sorted by Order field");
    } else {
      // console.error("Items are NOT correctly sorted by Order field");
      //console.log("Current order:", orders);
      //console.log("Expected order:", sortedOrders);
    }

    // Check for duplicate orders
    const duplicates = orders.filter((order: number, index: number) => orders.indexOf(order) !== index);
    if (duplicates.length > 0) {
      // console.warn("Duplicate Order values found:", Array.from(new Set(duplicates)));
    } else {
      //console.log("All Order values are unique");
    }
  }

  /**
   * Test HTML generation
   */
  private _testHtmlGeneration(menuItems: IFooterMenuItem[]): void {
    //console.log("Testing HTML generation...");

    const html = this.footerMenuService.generateFooterMenuHtml(menuItems);
    //console.log("Generated HTML length:", html.length);

    // Create a temporary div to parse the HTML
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = html;

    const liElements = tempDiv.querySelectorAll('li');
    //console.log(`Generated ${liElements.length} menu items in HTML`);

    // Check each menu item
    liElements.forEach((li: Element, index: number) => {
      const enLink = li.querySelector('.hide-ar') as HTMLAnchorElement;
      const arLink = li.querySelector('.hide-en') as HTMLAnchorElement;

      if (enLink && arLink) {
        //console.log(`Item ${index + 1}: Both English and Arabic links present`);
        //console.log(`  EN: "${enLink.textContent}" -> ${enLink.getAttribute('href')}`);
        //console.log(`  AR: "${arLink.textContent}" -> ${arLink.getAttribute('href')}`);

        // Check external links
        const hasTargetBlank = enLink.getAttribute('target') === '_blank' || arLink.getAttribute('target') === '_blank';
        const correspondingItem = menuItems[index];
        if (correspondingItem && correspondingItem.IsExternal && !hasTargetBlank) {
          // console.warn(`Item ${index + 1}: Should be external but no target="_blank" found`);
        }
      } else {
        // console.error(`Item ${index + 1}: Missing English or Arabic link`);
      }
    });
  }

  /**
   * Test DOM injection
   */
  private _testDomInjection(menuItems: IFooterMenuItem[]): void {
    //console.log("Testing DOM injection...");

    const footerLinksContainer = document.querySelector('.footer-links');

    if (!footerLinksContainer) {
      // console.error("Footer links container not found in DOM");
      return;
    }

    //console.log("Footer links container found");

    // Store original content
    const originalContent = footerLinksContainer.innerHTML;

    // Test injection
    this.footerMenuService.updateFooterMenuInDOM(menuItems, this._footerElement);

    // Check if content changed
    const newContent = footerLinksContainer.innerHTML;

    if (newContent !== originalContent) {
      //console.log("DOM content successfully updated");

      // Count new items
      const newLiElements = footerLinksContainer.querySelectorAll('li');
      //console.log(`DOM now contains ${newLiElements.length} menu items`);

      if (newLiElements.length === menuItems.length) {
        //console.log("DOM item count matches data count");
      } else {
        // console.error("DOM item count doesn't match data count");
      }
    } else {
      // console.warn("DOM content unchanged after injection");
    }
  }

  /**
   * Test external links handling
   */
  private _testExternalLinks(menuItems: IFooterMenuItem[]): void {
    //console.log("Testing external links handling...");

    // const externalItems = menuItems.filter((item: IFooterMenuItem) => item.IsExternal);
    // const internalItems = menuItems.filter((item: IFooterMenuItem) => !item.IsExternal);

    //console.log(`External items: ${externalItems.length}`);
    //console.log(`Internal items: ${internalItems.length}`);

    // Check DOM after injection
    const footerLinks = document.querySelectorAll('.footer-links a');

    footerLinks.forEach((link: Element, index: number) => {
      const anchor = link as HTMLAnchorElement;
      const hasTargetBlank = anchor.getAttribute('target') === '_blank';
      const hasRel = anchor.getAttribute('rel');

      if (hasTargetBlank) {
        //console.log(`Link ${index + 1} has target="_blank"`);
        if (hasRel && hasRel.includes('noopener')) {
          //console.log(`Link ${index + 1} has security attributes`);
        } else {
          // console.warn(`Link ${index + 1} missing security attributes`);
        }
      }
    });
  }

  /**
   * Quick debug method to refresh and test
   */
  public async debugFooterMenu(): Promise<void> {
    console.group("Quick Footer Menu Debug");

    try {
      //console.log("Refreshing footer menu...");
      //await this.refreshFooterMenu();

      //console.log("Current footer menu state:");
      const footerLinks = document.querySelectorAll('.footer-links li');
      footerLinks.forEach((li: Element, index: number) => {
        li.querySelector('.hide-ar');
        li.querySelector('.hide-en');
        // console.log(`${index + 1}. EN: "${enLink?.textContent}" | AR: "${arLink?.textContent}"`);
      });

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      // console.error("Debug failed:", error);
    }

    console.groupEnd();
  }

  /**
   * Test with simulated data
   */
  // public testWithSimulatedData(): void {
  //   console.group("Testing with Simulated Data");

  //   const simulatedData: IFooterMenuItem[] = [
  //     {
  //       Id: 1,
  //       English_Title: "Test About",
  //       Arabic_Title: "اختبار حول",
  //       English_Link: "/en/about",
  //       Arabic_Link: "/ar/about",
  //       Order: 1,
  //       Show: true,
  //       IsExternal: false
  //     },
  //     {
  //       Id: 2,
  //       English_Title: "External Link",
  //       Arabic_Title: "رابط خارجي",
  //       English_Link: "https://google.com",
  //       Arabic_Link: "https://google.com",
  //       Order: 2,
  //       Show: true,
  //       IsExternal: true
  //     }
  //   ];

  //   console.log("Testing with simulated data:");
  //   console.table(simulatedData);

  //   this._testHtmlGeneration(simulatedData);
  //   this._testDomInjection(simulatedData);

  //   console.groupEnd();
  // }




  // private async _injectStarPoints(): Promise<void> {
  //   try {
  //     const userEmail = this.context.pageContext.user.email;
  //     const items = await this._sp.web.lists.getByTitle("StarPoints").items
  //       .filter(`UserEmail eq '${userEmail}'`)();

  //     interface IStarPointItem {
  //       Points?: number;
  //       [key: string]: any;
  //     }

  //     const typedItems: IStarPointItem[] = items as IStarPointItem[];
  //     const totalPoints: number = typedItems.reduce((sum: number, item: IStarPointItem) => sum + (item.Points || 0), 0);

  //     const starPointsEl = document.querySelector(".star-points");
  //     if (starPointsEl) {
  //       starPointsEl.textContent = `⭐ ${totalPoints} `;
  //     } else {
  //       console.warn("Star points placeholder not found in header");
  //     }
  //   } catch (err) {
  //     console.error("Failed to inject star points:", err);
  //   }
  // }
  /**
   * Resolve the current user's email, falling back to UserPrincipalName when the
   * email is empty (mirrors QuickLinks/MyRewards handling for users with no email).
   * 1) Try pageContext.user.email
   * 2) Fall back to /_api/web/currentuser (Email, then UserPrincipalName)
   */
  /**
   * Waits for a CSS selector to appear in the DOM, up to `timeoutMs`.
   * Resolves with the element when found, or null on timeout.
   */
  private _waitForElement<T extends Element>(selector: string, timeoutMs = 5000): Promise<T | null> {
    return new Promise(resolve => {
      const existing = document.querySelector<T>(selector);
      if (existing) { resolve(existing); return; }

      const observer = new MutationObserver(() => {
        const el = document.querySelector<T>(selector);
        if (el) { observer.disconnect(); resolve(el); }
      });
      observer.observe(document.body, { childList: true, subtree: true });

      setTimeout(() => { observer.disconnect(); resolve(null); }, timeoutMs);
    });
  }

  private async _resolveUserEmail(siteUrl: string): Promise<string> {
    const contextEmail = (this.context.pageContext.user.email || '').trim();
    if (contextEmail) {
      return contextEmail;
    }

    try {
      const res = await this.context.spHttpClient.get(
        `${siteUrl}/_api/web/currentuser`,
        SPHttpClient.configurations.v1
      );
      if (!res.ok) {
        // console.warn('[HeaderFooter] currentuser fetch failed:', res.status, res.statusText);
        return '';
      }
      const data = await res.json();
      return (data?.Email || data?.UserPrincipalName || '').trim();
    } catch (err) {
      // console.warn('[HeaderFooter] Failed to resolve current user email:', err);
      return '';
    }
  }

  private async _injectStarPoints(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = `${tenantUrl}/English`;

      // Resolve the email with a UserPrincipalName fallback for users with no email
      const userEmail = await this._resolveUserEmail(parentSiteUrl);
      if (!userEmail) {
        return;
      }
      const escapedEmail = userEmail.replace(/'/g, "''");

      const apiUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('Star Points')/items?$filter=UserEmail eq '${escapedEmail}'&$select=Points,Activity_Date`;

      const response = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
      if (!response.ok) {
        Log.warn(LOG_SOURCE, `[StarPoints] API request failed: ${response.status} ${response.statusText}`);
        return;
      }
      const json = await response.json();
      if (!json?.value) {
        Log.warn(LOG_SOURCE, '[StarPoints] Unexpected API response: missing value array');
        return;
      }

      interface IStarPointItem {
        Points?: number;
      }

      const items: IStarPointItem[] = json.value;
      const totalPoints: number = items.reduce((sum, item) => sum + (item.Points || 0), 0);

      // Update all star points elements (both English and Arabic)
      // Wait for the element to appear in the DOM (header may still be rendering)
      const starPointsPlaceholder = await this._waitForElement('.star-points');
      if (!starPointsPlaceholder) {
        return;
      }
      const starPointsElements = document.querySelectorAll(".star-points");
      if (starPointsElements.length > 0) {
        starPointsElements.forEach(el => {
          // Check if this is the Arabic element
          const isArabic = el.classList.contains('star-points-ar');

          // For Arabic: hide number if 0, otherwise show in Eastern Arabic digits
          // For English: always show the number
          let pointsDisplay = '';
          if (isArabic) {
            if (totalPoints > 0) {
              const pointsText = this._toEasternArabicDigits(totalPoints.toString());
              pointsDisplay = ` ${pointsText} `;
            }
            // If 0, pointsDisplay remains empty (only star icon shows)
          } else {
            // English: always show the number
            pointsDisplay = ` ${totalPoints.toString()} `;
          }

          el.innerHTML = `<svg width="18" height="18" viewBox="0 0 18 18" fill="none" xmlns="http://www.w3.org/2000/svg">
<path fill-rule="evenodd" clip-rule="evenodd" d="M9.54515 0.355137L11.8553 5.25975C11.9402 5.44501 12.1119 5.57573 12.3131 5.60826L17.4786 6.39475C17.7122 6.44004 17.9019 6.61008 17.9723 6.83728C18.0428 7.06448 17.9826 7.31202 17.8156 7.48148L14.0778 11.2992C13.9335 11.4488 13.8686 11.658 13.9029 11.8631L14.7853 17.2538C14.8334 17.4855 14.7442 17.7243 14.5559 17.8677C14.3676 18.011 14.1136 18.0335 13.9031 17.9254L9.28285 15.3803C9.10684 15.2827 8.89297 15.2827 8.71697 15.3803L4.09674 17.9254C3.88618 18.0335 3.63226 18.011 3.44394 17.8677C3.25562 17.7243 3.16638 17.4855 3.21452 17.2538L4.0969 11.8631C4.13123 11.658 4.06636 11.4488 3.92203 11.2992L0.184191 7.48148C0.0172658 7.31202 -0.0429376 7.06449 0.0275142 6.83729C0.0979661 6.6101 0.287656 6.44006 0.521173 6.39477L5.68674 5.60827C5.88793 5.57574 6.05964 5.44502 6.14455 5.25975L8.45466 0.355137C8.55008 0.139252 8.76388 -7.62939e-06 8.99991 -7.62939e-06C9.23594 -7.62939e-06 9.44974 0.139252 9.54515 0.355137Z" fill="#F6AB27"/>
<path fill-rule="evenodd" clip-rule="evenodd" d="M11.2934 4.06863C9.80346 4.8653 8.42764 5.85906 7.20306 7.02311C5.8979 8.27258 4.79071 9.71359 3.91961 11.2966L0.183089 7.48242C0.0161716 7.31286 -0.0438699 7.06519 0.0268687 6.83802C0.0976072 6.61084 0.287642 6.44104 0.521315 6.39622L5.6855 5.60794C5.88641 5.57457 6.0581 5.44464 6.14481 5.26035L8.45375 0.353802C8.5502 0.138549 8.76408 1.52588e-05 8.99996 1.52588e-05C9.23583 1.52588e-05 9.44971 0.138549 9.54617 0.353802L11.2934 4.06863Z" fill="#F4CD1E"/>
</svg>${pointsDisplay}`;
        });
      } else {
        // console.warn("Star points placeholder not found in header");
      }
      this._applyArabicNumerals();
    } catch (err) {
      await LoggerService.logError(err, "Header footer Extension");

      // console.error("Failed to inject star points:", err);
    }
  }

  private async _injectUserName(): Promise<void> {
    try {
      const fullName = this.context.pageContext.user.displayName || "User";
      const firstName = fullName.split(' ')[0];
      const userEmail = this.context.pageContext.user.email;
      const fallbackPhotoUrl = `${this.context.pageContext.site.absoluteUrl}/Assets/DubaiHealth/images/user.svg`;

      const userNameEl = await this._waitForElement<HTMLElement>(".header-top-link .DynamicUsername");
      if (!userNameEl) {
        Log.warn(LOG_SOURCE, '[UserName] .DynamicUsername element not found in header');
        return;
      }

      const welcomeText = this.translationService?.t('welcome') || 'Welcome';
      const isArabic = this.translationService?.isArabic();

      // Set name text
      let usernameTextSpan = userNameEl.querySelector('.username-text') as HTMLElement;
      if (!usernameTextSpan) {
        usernameTextSpan = document.createElement('span');
        usernameTextSpan.className = 'username-text';
        userNameEl.appendChild(usernameTextSpan);
      }
      usernameTextSpan.textContent = `${welcomeText} ${firstName}`;

      // Remove existing image container
      userNameEl.querySelector('.profile-image-container')?.remove();

      // Use SharePoint's userphoto endpoint — returns a default avatar when no photo is set, never 404s
      const photoUrl = userEmail
        ? `/_layouts/15/userphoto.aspx?size=M&accountname=${encodeURIComponent(userEmail)}`
        : fallbackPhotoUrl;

      // Build image structure
      const imageContainerDiv = document.createElement('div');
      imageContainerDiv.className = 'profile-image-container';
      const imageWrapperSpan = document.createElement('span');
      imageWrapperSpan.className = 'profile-image-wrapper';
      const profileImg = document.createElement('img');
      profileImg.src = photoUrl;
      profileImg.alt = 'Profile';
      profileImg.className = 'profile-image';
      profileImg.onerror = () => { profileImg.src = fallbackPhotoUrl; };
      imageWrapperSpan.appendChild(profileImg);
      imageContainerDiv.appendChild(imageWrapperSpan);
      userNameEl.appendChild(imageContainerDiv);

      // Direction
      if (isArabic) {
        userNameEl.setAttribute('dir', 'rtl');
        userNameEl.style.textAlign = 'right';
        userNameEl.classList.replace('profile-image-ltr', 'profile-image-rtl') || userNameEl.classList.add('profile-image-rtl');
      } else {
        userNameEl.setAttribute('dir', 'ltr');
        userNameEl.style.textAlign = 'left';
        userNameEl.classList.replace('profile-image-rtl', 'profile-image-ltr') || userNameEl.classList.add('profile-image-ltr');
      }
    } catch (err) {
      await LoggerService.logError(err, "Header footer Extension");
      // console.error("Failed to inject user name and pic:", err);
    }
  }

  /**
   * Trigger the Notifications extension to re-initialize
   * by dispatching a custom event or triggering DOM changes
   */
  private _triggerNotificationExtension(): void {
    const notificationIcon = document.querySelector('.notification');
    if (notificationIcon) {
      //console.log('🔔 [HeaderFooter] Triggering notification extension re-initialization');

      // Dispatch a custom event that the Notifications extension can listen for
      const event = new CustomEvent('notification-bell-ready', {
        bubbles: true,
        detail: { timestamp: Date.now() }
      });
      notificationIcon.dispatchEvent(event);

      // Also trigger a mutation by temporarily adding/removing a class
      notificationIcon.classList.add('ready');
      setTimeout(() => {
        notificationIcon.classList.remove('ready');
      }, 10);

      //console.log('✅ [HeaderFooter] Notification extension trigger dispatched');
    } else {
      // console.warn('⚠️ [HeaderFooter] Notification icon not found');
    }
  }

  /**
   * Trigger the QuickTour extension to re-initialize
   * by dispatching a custom event or triggering DOM changes
   */
  private _triggerQuickTourExtension(): void {
    const tourPlaceholder = document.querySelector('.tour-button-placeholder');
    if (tourPlaceholder) {
      //console.log('🎯 [HeaderFooter] Triggering QuickTour extension re-initialization');

      // Dispatch a custom event that the QuickTour extension can listen for
      const event = new CustomEvent('quicktour-placeholder-ready', {
        bubbles: true,
        detail: { timestamp: Date.now() }
      });
      tourPlaceholder.dispatchEvent(event);

      // Also trigger a mutation by temporarily adding/removing a class
      tourPlaceholder.classList.add('ready');
      setTimeout(() => {
        tourPlaceholder.classList.remove('ready');
      }, 10);

      //console.log('✅ [HeaderFooter] QuickTour extension trigger dispatched');
    } else {
      // console.warn('⚠️ [HeaderFooter] QuickTour placeholder not found');
    }
  }

  /**
   * Setup translation and notification button click handlers
   */
  private _setupTranslationButtons(): void {
    const arabicButton = document.getElementById('tr-ar') as HTMLButtonElement;
    const englishButton = document.getElementById('tr-en') as HTMLButtonElement;
    const notificationButton = document.querySelector('.notification')?.closest('button') as HTMLButtonElement;

    // Apply visibility logic before setting up listeners
    this._updateLanguageToggleVisibility(arabicButton, englishButton);

    // Check if already set up (using a data attribute marker)
    if (arabicButton && !arabicButton.dataset.listenerAttached) {
      arabicButton.addEventListener('click', (e) => {
        //console.log('🌐 [Translation] Arabic button clicked!');
        e.preventDefault();
        e.stopPropagation();

        const currentUrl = window.location.href;
        if (currentUrl.toLowerCase().includes('/english')) {
          const newUrl = currentUrl.replace(/\/english/gi, '/Arabic');
          //console.log('🌐 [Translation] Switching to Arabic:', newUrl);
          window.location.href = newUrl;
        } else {
          // console.warn('🌐 [Translation] English segment not found in URL');
        }
      });
      arabicButton.dataset.listenerAttached = 'true';
      //console.log('✅ [Translation] Arabic button listener attached');
    }

    if (englishButton && !englishButton.dataset.listenerAttached) {
      englishButton.addEventListener('click', (e) => {
        //console.log('🌐 [Translation] English button clicked!');
        e.preventDefault();
        e.stopPropagation();

        const currentUrl = window.location.href;
        if (currentUrl.toLowerCase().includes('/arabic')) {
          const newUrl = currentUrl.replace(/\/arabic/gi, '/English');
          //console.log('🌐 [Translation] Switching to English:', newUrl);
          window.location.href = newUrl;
        } else {
          // console.warn('🌐 [Translation] Arabic segment not found in URL');
        }
      });
      englishButton.dataset.listenerAttached = 'true';
      //console.log('✅ [Translation] English button listener attached');
    }

    // Notification button - let the Notifications extension handle clicks
    // The Notifications extension injects itself on the .notification element
    if (notificationButton) {
      notificationButton.setAttribute('Title', window.location.href.toLowerCase().includes('/english') ? 'Notifications' : 'الإشعارات');
      //console.log('✅ [Notification] Button found - Notifications extension will handle clicks');
    }

    if (arabicButton) {
      arabicButton.setAttribute('Title', 'Arabic');
    }

    if (englishButton) {
      englishButton.setAttribute('Title', 'English');
    }
  }

  /**
   * Update language toggle visibility based on URL and alternate language availability
   */
  private _updateLanguageToggleVisibility(arabicButton: HTMLButtonElement | null, englishButton: HTMLButtonElement | null): void {
    const w = window as any;

    const setVisible = (el: HTMLElement | null, visible: boolean): void => {
      if (!el) {
        return;
      }
      if (visible) {
        el.style.removeProperty('display');
      } else {
        el.style.setProperty('display', 'none', 'important');
      }
    };

    const isAdminUrl = (): boolean => {
      try {
        const path = (window.location.pathname || '').toLowerCase();
        if (/(^|\/)admin(\/|$)/i.test(path)) {
          return true;
        }
        const segments = path.split('/').filter(Boolean);
        return segments.indexOf('admin') !== -1;
      } catch {
        return false;
      }
    };

    (() => {
      if (isAdminUrl()) {
        w.__dhcLanguageToggleAvailable = false;
        setVisible(arabicButton, false);
        setVisible(englishButton, false);
        //console.log('🌐 [Translation] Hiding buttons on Admin URL');
        return;
      }

      var currentUrl = window.location.href;
      var isEnglish = currentUrl.toLowerCase().includes('/english');
      var isArabic = currentUrl.toLowerCase().includes('/arabic');

      if (!isEnglish && !isArabic) {
        w.__dhcLanguageToggleAvailable = false;
        setVisible(arabicButton, false);
        setVisible(englishButton, false);
        //console.log('🌐 [Translation] Hiding buttons - no language segment in URL');
        return;
      }

      var altUrl = isEnglish
        ? currentUrl.replace(/\/english/i, '/Arabic')
        : currentUrl.replace(/\/arabic/i, '/English');

      var cacheKey = `dhc_lang_exists_${altUrl}`;

      const applyResult = (exists: boolean): void => {
        // console.log("In Apply result");
        // console.log("is Exists: ", exists);
        w.__dhcLanguageToggleAvailable = exists;
        if (isEnglish) {
          setVisible(englishButton, false);
          setVisible(arabicButton, exists);
        } else {
          setVisible(arabicButton, false);
          setVisible(englishButton, exists);
        }
        //console.log(`🌐 [Translation] Alt page ${exists ? 'exists' : 'not found'} — button ${exists ? 'shown' : 'hidden'}`);
      };

      // Start hidden — avoids flash-then-disappear on pages without an alternate
      setVisible(arabicButton, false);
      setVisible(englishButton, false);

      // Check session cache first — instant on repeat visits within the same session
      var cached = sessionStorage.getItem(cacheKey);

      if (cached !== null) {
        applyResult(cached === '1');
        return;
      }

      // First visit to this page — probe and cache
      fetch(altUrl, { method: 'HEAD', credentials: 'same-origin' })
        .then((res) => {
          var exists = res.ok || res.status === 403; // 403 = page exists but restricted
          sessionStorage.setItem(cacheKey, exists ? '1' : '0');
          applyResult(exists);
        })
        .catch(() => {
          // Network error — default to showing the button
          sessionStorage.setItem(cacheKey, '1');
          applyResult(true);
          //console.log('🌐 [Translation] Probe failed, defaulting to show button');
        });
    })();
  }

  /**
   * Setup settings gear button click handler
   * Triggers the native SharePoint settings button functionality
   */
  private _setupSettingsButton(): void {
    const settingsButton = document.querySelector('.settings-gear-btn') as HTMLButtonElement;

    if (settingsButton) {
      settingsButton.setAttribute('Title', window.location.href.toLowerCase().includes('/english') ? 'Settings' : 'الإعدادات');
    }

    if (!settingsButton) {
      //console.log('⚙️ [HeaderFooter] Settings button not found in header');
      return;
    }

    if (settingsButton.getAttribute('data-settings-initialized') === 'true') {
      //console.log('⚙️ [HeaderFooter] Settings button already initialized');

      return;
    }

    settingsButton.setAttribute('data-settings-initialized', 'true');

    settingsButton.addEventListener('click', (e: MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      //console.log('⚙️ [HeaderFooter] Custom settings button clicked');

      const spSettingsButton = document.querySelector('#O365_MainLink_Settings') as HTMLElement | null;
      if (spSettingsButton) {
        //console.log('⚙️ [HeaderFooter] Desktop detected - triggering native SharePoint settings');
        spSettingsButton.click();
        return;
      }

      const spAltSettingsButton = document.querySelector('[aria-label="Settings"], [title="Settings"], [data-automation-id="Settings"], [data-automation-id="settings"]') as HTMLElement | null;
      if (spAltSettingsButton) {
        //console.log('⚙️ [HeaderFooter] Found alternate native settings trigger - clicking it');
        spAltSettingsButton.click();
        return;
      }

      const panelContainer = document.getElementById('O365fpcontainerid') as HTMLElement | null;
      if (panelContainer) {
        //console.log('⚙️ [HeaderFooter] Existing settings panel container found - showing modal');
        panelContainer.style.display = 'block';
        panelContainer.style.visibility = 'visible';
        panelContainer.setAttribute('aria-hidden', 'false');
        panelContainer.removeAttribute('hidden');

        const focusTarget = panelContainer.querySelector('#O365fp_firstFocusable') as HTMLElement | null;
        if (focusTarget) {
          focusTarget.focus();
        }
        return;
      }

      //console.log('⚙️ [HeaderFooter] No native settings trigger found - falling back to site contents view');
      const webUrl = this.context.pageContext.web.absoluteUrl;
      window.location.href = `${webUrl}/_layouts/15/viewlsts.aspx?view=14`;
    });

    //console.log('✅ [HeaderFooter] Settings button click handler initialized (desktop + mobile ready)');
  }

  /**
   * Set up document-level observer to detect when SPCanvas is recreated
   * This is critical for handling page edits/publishes
   */
  private _setupSPCanvasRecreationObserver(): void {
    // Clean up existing observer
    if (this._documentObserver) {
      this._documentObserver.disconnect();
    }

    this._documentObserver = new MutationObserver((mutations) => {
      // Skip if already initialized and properly attached to avoid infinite loops
      if (this._isInitialized) {
        const isSearchPage = window.location.pathname.toLowerCase().includes('/search.aspx');
        const containerElement = isSearchPage
          ? document.querySelector('section.mainContent') as HTMLElement
          : document.querySelector('.SPCanvas') as HTMLElement;

        if (containerElement) {
          const isHeaderAttached = this._headerElement && containerElement.contains(this._headerElement);
          const isFooterAttached = this._footerElement && containerElement.contains(this._footerElement);
          if (isHeaderAttached && isFooterAttached) {
            // Already initialized and properly attached, skip observer callbacks
            return;
          }
        }
      }

      let shouldReCheck = false;

      mutations.forEach((mutation) => {
        mutation.addedNodes.forEach((node) => {
          if (node.nodeType === Node.ELEMENT_NODE) {
            const element = node as HTMLElement;

            // Check if SPCanvas was added/recreated (regular pages)
            if (element.matches && element.matches('.SPCanvas')) {
              //console.log('🔄 [HeaderFooter] SPCanvas recreated, triggering re-check');
              shouldReCheck = true;
            }

            // Check if section.mainContent was added/recreated (search pages)
            if (element.matches && element.matches('section.mainContent')) {
              //console.log('🔄 [HeaderFooter] Search page container (section.mainContent) recreated, triggering re-check');
              shouldReCheck = true;
            }

            // Check if any child is a SPCanvas
            const canvases = element.querySelectorAll?.('.SPCanvas');
            if (canvases && canvases.length > 0) {
              //console.log('🔄 [HeaderFooter] SPCanvas found in added subtree, triggering re-check');
              shouldReCheck = true;
            }

            // Check if any child is section.mainContent (search pages)
            const searchContainers = element.querySelectorAll?.('section.mainContent');
            if (searchContainers && searchContainers.length > 0) {
              //console.log('🔄 [HeaderFooter] Search page container found in added subtree, triggering re-check');
              shouldReCheck = true;
            }
          }
        });

        // Check if SPCanvas was removed (indicates page edit mode or reconstruction)
        mutation.removedNodes.forEach((node) => {
          if (node.nodeType === Node.ELEMENT_NODE) {
            const element = node as HTMLElement;

            if (element.matches && element.matches('.SPCanvas')) {
              //console.log('🔄 [HeaderFooter] SPCanvas removed, will re-check when it returns');
              // Don't set shouldReCheck here, wait for it to be added back
            }

            // Check if search page container was removed
            if (element.matches && element.matches('section.mainContent')) {
              //console.log('🔄 [HeaderFooter] Search page container removed, will re-check when it returns');
              // Don't set shouldReCheck here, wait for it to be added back
            }
          }
        });
      });

      if (shouldReCheck) {
        // Use a shorter timeout to allow SharePoint to finish its DOM updates
        setTimeout(() => {
          //console.log('🔄 [HeaderFooter] Re-checking header/footer after SPCanvas recreation');
          this._checkForSPCanvas();
        }, 200);
      }
    });

    // Observe the entire document body for SPCanvas changes
    this._documentObserver.observe(document.body, {
      childList: true,
      subtree: true,
      attributes: false,
      characterData: false
    });

    //console.log('✅ [HeaderFooter] Document-level observer started for SPCanvas recreation');
  }

  /**
   * Check if page is loaded in an iframe and hide header/footer if so
   */
  private _hideIfInIframe(): void {
    const urlParams = new URLSearchParams(window.location.search);
    if (urlParams.get('inIframe') === 'true') {
      Log.info(LOG_SOURCE, '⚠️ HeaderFooter extension - hiding header/footer (page loaded in iframe)');

      if (this._headerElement) {
        this._headerElement.style.display = 'none';
      }

      if (this._footerElement) {
        this._footerElement.style.display = 'none';
      }
    }
  }

  protected onDispose(): void {
    if (this.properties.standalone === true) {
      this.context.placeholderProvider.changedEvent.remove(this, this.renderStandalone);
      this.standaloneHeader?.dispose();
      this.standaloneFooter?.dispose();
      this.standaloneCss?.remove();
      return;
    }
    // Clean up when the extension gets disposed
    if (this._observer) {
      this._observer.disconnect();
    }

    // Clean up document observer
    if (this._documentObserver) {
      this._documentObserver.disconnect();
    }

    // Clean up direction observer
    if (this._directionObserver) {
      this._directionObserver.disconnect();
    }

    // Clean up QuickTour visibility observer
    // if (this._quickTourVisibilityObserver) {
    //   this._quickTourVisibilityObserver.disconnect();
    // }

    // Clear direction check interval
    if (this._directionCheckInterval) {
      clearInterval(this._directionCheckInterval);
    }

    // Remove direction style element
    if (this._directionStyleElement && this._directionStyleElement.parentNode) {
      this._directionStyleElement.parentNode.removeChild(this._directionStyleElement);
    }

    // Clear prayer times refresh timer
    if (this.prayerRefreshTimer) {
      clearInterval(this.prayerRefreshTimer);
    }

    if (this.footerContactsService) {
      this.footerContactsService.clearCache();
    }

    // Clear footer menu cache
    if (this.footerMenuService) {
      this.footerMenuService.clearCache();
    }

    if (this._headerElement && this._headerElement.parentNode) {
      this._headerElement.parentNode.removeChild(this._headerElement);
    }

    if (this._footerElement && this._footerElement.parentNode) {
      this._footerElement.parentNode.removeChild(this._footerElement);
    }

    Log.info(LOG_SOURCE, 'Disposed header/footer extension with prayer times');

    if (this._isExternalLinkListenerAttached) {
      document.removeEventListener('click', this._handleExternalLinkClick, true);
      this._isExternalLinkListenerAttached = false;
    }

    const externalPopup = document.getElementById('dh-external-link-popup-overlay-EX');
    if (externalPopup) {
      externalPopup.remove();
    }
  }

  /**
   * Initializes the TrustedSites fetch, popup HTML injection, and global click interceptor
   */
  private async _initExternalLinkInterceptor(): Promise<void> {
    await this._fetchTrustedSites();
    this._injectExternalLinkPopup();

    if (!this._isExternalLinkListenerAttached) {
      // Capture phase (true) ensures we intercept clicks before SPFx router or default navigation
      document.addEventListener('click', this._handleExternalLinkClick, true);
      this._isExternalLinkListenerAttached = true;
    }
  }

  /**
   * Reads the "TrustedSites" key from the "Site Settings" list on the English site
   * (with a fallback to the current web if needed).
   */
  private async _fetchTrustedSites(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
      const englishSiteUrl = `${tenantUrl}/English`;
      const key = 'TrustedSites';

      let url = `${englishSiteUrl}/_api/web/lists/getByTitle('Site Settings')/items?$select=Key,Value&$filter=Key eq '${key}'&$top=1`;
      let res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);

      // Fallback to current web if not found on /English
      if (!res.ok) {
        const currentWebUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
        url = `${currentWebUrl}/_api/web/lists/getByTitle('Site Settings')/items?$select=Key,Value&$filter=Key eq '${key}'&$top=1`;
        res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      }

      if (!res.ok) {
        Log.warn(LOG_SOURCE, `[TrustedSites] Site Settings request failed: ${res.status}`);
        return;
      }

      const json = await res.json();
      const rawValue: string | undefined = json?.value?.[0]?.Value;
      if (!rawValue) {
        return;
      }

      // Supports comma, semicolon, newline, or space-separated domains/URLs in the Value column
      this._trustedDomains = String(rawValue)
        .split(/[,;\n\r\s]+/)
        .map((domain: string) => {
          let cleaned = domain.trim().toLowerCase();
          cleaned = cleaned.replace(/^https?:\/\//, '').replace(/^www\./, '');
          return cleaned.split('/')[0]; // Keep hostname only
        })
        .filter((domain: string) => domain.length > 0);

      Log.info(LOG_SOURCE, `Loaded ${this._trustedDomains.length} trusted domains`);
    } catch (err) {
      await LoggerService.logError(err, 'Header footer Extension - Fetch TrustedSites');
    }
  }

  /**
   * Injects the external link popup HTML into document.body using your exact HTML & CSS classes
   */
  private _injectExternalLinkPopup(): void {
    if (document.getElementById('dh-external-link-popup-overlay-EX')) {
      return;
    }

    const overlay = document.createElement('div');
    overlay.id = 'dh-external-link-popup-overlay-EX';
    overlay.style.cssText = `
      display: none;
      position: fixed;
      top: 0;
      left: 0;
      width: 100vw;
      height: 100vh;
      background: rgba(0, 0, 0, 0.45);
      z-index: 999999;
      align-items: center;
      justify-content: center;
    `;

    overlay.innerHTML = `
      <div class="p-5 popup-scroll-inner">
        <div class="dialog-container">
          <div class="d-flex w-100 justify-content-end">
            <button type="button" class="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup-EX">×</button>
          </div>
          <div class="dialog-content">
            <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
							<g opacity="0.3">
								<rect x="10.5723" y="10.5715" width="64.8571" height="64.8571" rx="32.4286" stroke="#FABC4C" stroke-width="2"></rect>
							</g>
							<g opacity="0.1">
								<rect x="1.28516" y="1.28564" width="83.4286" height="83.4286" rx="41.7143" stroke="#FABC4C" stroke-width="2"></rect>
							</g>
							<path d="M42 32.1667V36.5001H43.5V32.1667H42ZM42 40.8334V53.8334H43.5V40.8334H42Z" fill="#FABC4C"></path>
							<path d="M22.084 42.9999C22.084 31.4736 31.4744 22.0833 43.0007 22.0833C54.5269 22.0833 63.9173 31.4736 63.9173 42.9999C63.9173 54.5262 54.5269 63.9166 43.0007 63.9166C31.4744 63.9166 22.084 54.5262 22.084 42.9999Z" stroke="#FABC4C" stroke-width="1.5"></path>
						</svg>
            <div id="dialogTitle-EX" class="my-2 success-title">You are being redirected to an external website.</div>
            <p id="dialogMessage-EX" class="success-subtitle">If you wish to proceed, please click "Continue."</p>
            <button type="button" class="btn-done actionBTNSuccess" id="ContinueBTNExternalPopup">CONTINUE</button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(overlay);

    const closePopup = (): void => {
      overlay.style.display = 'none';
      this._pendingExternalUrl = '';
    };

    // Close ('×') button
    const closeBtn = overlay.querySelector('#CloseBTNSuccessPopup-EX');
    if (closeBtn) {
      closeBtn.addEventListener('click', closePopup);
    }

    // Continue button
    const continueBtn = overlay.querySelector('#ContinueBTNExternalPopup');
    if (continueBtn) {
      continueBtn.addEventListener('click', () => {
        const targetUrl = this._pendingExternalUrl;
        const targetWindow = this._pendingExternalTarget;
        closePopup();

        if (targetUrl) {
          if (targetWindow === '_blank') {
            window.open(targetUrl, '_blank', 'noopener,noreferrer');
          } else {
            window.location.href = targetUrl;
          }
        }
      });
    }

    // Close when clicking outside the dialog container
    overlay.addEventListener('click', (e: MouseEvent) => {
      if (e.target === overlay || (e.target as HTMLElement).classList.contains('popup-scroll-inner')) {
        closePopup();
      }
    });
  }

  /**
   * Intercepts clicks on any <a> element on the page and checks if its domain is external & untrusted
   */
  private _handleExternalLinkClick = (event: MouseEvent): void => {
    const target = event.target as HTMLElement | null;
    if (!target) return;

    // Ignore clicks inside the popup itself
    if (target.closest('#dh-external-link-popup-overlay-EX')) {
      return;
    }

    const anchor = target.closest('a') as HTMLAnchorElement | null;
    if (!anchor) return;

    const rawHref = anchor.getAttribute('href')?.trim();
    if (
      !rawHref ||
      rawHref.startsWith('#') ||
      rawHref.toLowerCase().startsWith('javascript:') ||
      rawHref.toLowerCase().startsWith('mailto:') ||
      rawHref.toLowerCase().startsWith('tel:')
    ) {
      return;
    }

    try {
      const linkUrl = new URL(anchor.href, window.location.origin);
      if (linkUrl.protocol !== 'http:' && linkUrl.protocol !== 'https:') {
        return;
      }

      const currentHostname = window.location.hostname.toLowerCase().replace(/^www\./, '');
      const linkHostname = linkUrl.hostname.toLowerCase().replace(/^www\./, '');

      // 1. Internal link check (matches current hostname or is a subdomain of it)
      if (linkHostname === currentHostname || linkHostname.endsWith(`.${currentHostname}`)) {
        return;
      }

      // 2. TrustedSites check (matches any domain in TrustedSites or is a subdomain of it)
      const isTrusted = this._trustedDomains.some(
        (trustedDomain) =>
          linkHostname === trustedDomain || linkHostname.endsWith(`.${trustedDomain}`)
      );

      if (isTrusted) {
        return;
      }

      // 3. External & untrusted link -> prevent navigation and display popup
      event.preventDefault();
      event.stopPropagation();

      this._pendingExternalUrl = linkUrl.href;
      this._pendingExternalTarget = anchor.getAttribute('target') || '_self';

      // Ensure popup exists in case body was manipulated
      this._injectExternalLinkPopup();

      const popupOverlay = document.getElementById('dh-external-link-popup-overlay-EX');
      if (popupOverlay) {
        // Optional: Update text dynamically if on Arabic subsite
        const isArabic =
          document.body.classList.contains('arabic-mode') ||
          document.documentElement.lang === 'ar' ||
          window.location.href.toLowerCase().includes('/arabic');

        const titleEl = popupOverlay.querySelector('#dialogTitle-EX');
        const msgEl = popupOverlay.querySelector('#dialogMessage-EX');
        const continueBtn = popupOverlay.querySelector('#ContinueBTNExternalPopup');

        if (titleEl && msgEl && continueBtn) {
          if (isArabic) {
            titleEl.textContent = 'أنت على وشك مغادرة موقعنا لموقع خارجي';
            msgEl.textContent = 'إذا كنت ترغب في المتابعة، انقر فوق متابعة';
            continueBtn.textContent = 'المتابعة';
          } else {
            titleEl.textContent = 'You are being redirected to an external website.';
            msgEl.textContent = 'If you wish to proceed, please click "Continue."';
            continueBtn.textContent = 'CONTINUE';
          }
        }

        popupOverlay.style.display = 'flex';
      }
    } catch {
      // Ignore invalid/malformed URLs
    }
  };




  // private _createCustomTourButton(elementSelector: string): HTMLElement | undefined {
  //   try {
  //     // First check if the button already exists
  //     // const existingButton = document.querySelector(elementSelector + ' .' + styles.profileTourButton) ||
  //     //   document.querySelector(elementSelector + ' .' + styles.customTourButton);

  //     // if (existingButton) {
  //     //   // console.log('QuickTour: Tour button already exists, not creating a duplicate');
  //     //   this._buttonCreated = true;
  //     //   return existingButton as HTMLElement;
  //     // }

  //     const parentElement = document.querySelector(elementSelector);

  //     if (!parentElement) {
  //       console.error(`QuickTour: Element not found: ${elementSelector}`);
  //       return undefined;
  //     }

  //     // Create button with simplified design
  //     const customButton = document.createElement('button');

  //     if (elementSelector === '.tour-button-placeholder') {
  //       // Force the button to render in the placeholder with simple design
  //       customButton.className = "customTourButton_1ef2efd1";
  //       customButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg>';
  //       customButton.title = this._getLocalizedText('tourButtonTitle');
  //       customButton.style.cssText = `
  //       background: none !important;
  //       border: none !important;
  //       color: white !important;
  //       font-size: 16px !important;
  //       cursor: pointer;
  //       padding: 0 !important;
  //       margin: 0 !important;
  //       border-radius: 0 !important;
  //       transition: none !important;
  //       display: inline-flex !important;
  //       align-items: center;
  //       justify-content: center;
  //       outline: none !important;
  //       box-shadow: none !important;
  //       width: auto !important;
  //       height: auto !important;
  //       min-width: unset !important;
  //       min-height: unset !important;
  //       line-height: 1 !important;
  //     `;

  //       // Remove all hover effects for simple design
  //       customButton.onmouseover = null;
  //       customButton.onmouseout = null;

  //       // Force append to the specific placeholder
  //       parentElement.innerHTML = ''; // Clear any existing content
  //       parentElement.appendChild(customButton);

  //       // console.log('QuickTour: Button forced into placeholder');
  //     } else {
  //       // Standard button for other locations
  //       customButton.className = "customTourButton_1ef2efd1";
  //       customButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg>';
  //       customButton.title = this._getLocalizedText('tourButtonTitleShort');
  //       customButton.style.cssText = `
  //       background: none !important;
  //       border: none !important;
  //       color: inherit !important;
  //       font-size: 16px !important;
  //       cursor: pointer;
  //       padding: 0 !important;
  //       margin: 0 !important;
  //       outline: none !important;
  //       box-shadow: none !important;
  //     `;
  //       parentElement.appendChild(customButton);
  //     }

  //     this._quickTourButton = customButton;
  //     // this._buttonCreated = true;
  //     // console.log('QuickTour: Tour button created successfully in:', elementSelector);

  //     return customButton;
  //   } catch (error) {
  //     console.error('QuickTour: Failed to create custom tour button:', error);
  //     return undefined;
  //   }
  // }

  // private _getLocalizedText(key: string): string {
  //   const translations: { [key: string]: { en: string; ar: string } } = {
  //     // Button titles
  //     'tourButtonTitle': {
  //       en: "Take a tour of the site",
  //       ar: "جولة في الموقع"
  //     },
  //     'tourButtonTitleShort': {
  //       en: "Take a tour",
  //       ar: "جولة"
  //     },
  //     'showTourAgain': {
  //       en: "Show tour again",
  //       ar: "عرض الجولة مرة أخرى"
  //     },

  //     // Tour step titles and content
  //     'welcomeTitle': {
  //       en: 'Welcome',
  //       ar: 'مرحبا'
  //     },
  //     'welcomeIntro': {
  //       en: "Welcome to the Dubai Health portal! Let us guide you through the main features and sections available to you.",
  //       ar: "مرحباً بك في بوابة صحة دبي! دعنا نرشدك عبر الميزات والأقسام الرئيسية المتاحة لك."
  //     },
  //     'logoTitle': {
  //       en: 'Dubai Health Logo',
  //       ar: 'شعار صحة دبي'
  //     },
  //     'logoIntro': {
  //       en: "This is the Dubai Health logo, your gateway home. Click it anytime to return to the main homepage from anywhere in the portal.",
  //       ar: "هذا هو شعار صحة دبي، بوابتك للصفحة الرئيسية. انقر عليه في أي وقت للعودة إلى الصفحة الرئيسية من أي مكان في البوابة."
  //     },
  //     'navigationTitle': {
  //       en: 'Navigation Menu',
  //       ar: 'قائمة التنقل'
  //     },
  //     'navigationIntro': {
  //       en: "Your main navigation menu with key sections: Home, Workspaces, My Workspace, and Dashboard. Use these to navigate between different areas of the portal.",
  //       ar: "قائمة التنقل الرئيسية مع الأقسام الرئيسية: الرئيسية، مساحات العمل، مساحة العمل الخاصة بي، ولوحة التحكم. استخدم هذه للتنقل بين المناطق المختلفة في البوابة."
  //     },
  //     'searchTitle': {
  //       en: 'Search',
  //       ar: 'البحث'
  //     },
  //     'searchIntro': {
  //       en: "Use this search box to quickly find content, documents, people, and information across the entire Dubai Health portal.",
  //       ar: "استخدم مربع البحث هذا للعثور بسرعة على المحتوى والوثائق والأشخاص والمعلومات عبر بوابة صحة دبي بأكملها."
  //     },
  //     'prayerTitle': {
  //       en: 'Prayer Times',
  //       ar: 'أوقات الصلاة'
  //     },
  //     'prayerIntro': {
  //       en: "Stay connected with your faith. View current and upcoming prayer times for Dubai, helping you plan your day around your spiritual commitments.",
  //       ar: "ابق متصلاً بإيمانك. اعرض أوقات الصلاة الحالية والقادمة لدبي، مما يساعدك على تخطيط يومك حول التزاماتك الروحية."
  //     },
  //     'weatherTitle': {
  //       en: 'Weather',
  //       ar: 'الطقس'
  //     },
  //     'weatherIntro': {
  //       en: "Check current weather conditions in Dubai including temperature, humidity, and wind information to plan your day accordingly.",
  //       ar: "تحقق من الأحوال الجوية الحالية في دبي بما في ذلك درجة الحرارة والرطوبة ومعلومات الرياح لتخطيط يومك وفقاً لذلك."
  //     },
  //     'quickTourTitle': {
  //       en: 'Quick Tour',
  //       ar: 'جولة سريعة'
  //     },
  //     'quickTourIntro': {
  //       en: "This is the Quick Tour button that you're using right now! You can always click it to restart this guided tour and explore the portal features again.",
  //       ar: "هذا هو زر الجولة السريعة الذي تستخدمه الآن! يمكنك دائماً النقر عليه لإعادة تشغيل هذه الجولة المرشدة واستكشاف ميزات البوابة مرة أخرى."
  //     },
  //     'starPointsTitle': {
  //       en: 'Star Points & Rewards',
  //       ar: 'النقاط النجمية والمكافآت'
  //     },
  //     'starPointsIntro': {
  //       en: "Track your star points and view available rewards. Earn points through various activities and redeem them for exciting rewards and benefits.",
  //       ar: "تتبع نقاطك النجمية واعرض المكافآت المتاحة. اكسب النقاط من خلال أنشطة مختلفة واستبدلها بمكافآت ومزايا مثيرة."
  //     },
  //     'translationTitle': {
  //       en: 'Language Switcher',
  //       ar: 'مبدل اللغة'
  //     },
  //     'translationIntro': {
  //       en: "Switch between Arabic and English languages instantly. The portal supports both languages to ensure you can access information in your preferred language.",
  //       ar: "تبديل بين اللغتين العربية والإنجليزية فوراً. تدعم البوابة كلا اللغتين لضمان وصولك للمعلومات باللغة المفضلة لديك."
  //     },
  //     'profileTitle': {
  //       en: 'Profile & Settings',
  //       ar: 'الملف الشخصي والإعدادات'
  //     },
  //     'profileIntro': {
  //       en: "Access your profile information and account settings. Here you can also securely logout when you're finished using the portal.",
  //       ar: "الوصول إلى معلومات ملفك الشخصي وإعدادات الحساب. يمكنك أيضاً تسجيل الخروج بأمان عند الانتهاء من استخدام البوابة."
  //     },
  //     'newsTitle': {
  //       en: 'Latest News',
  //       ar: 'آخر الأخبار'
  //     },
  //     'newsIntro': {
  //       en: "Stay informed with the latest news and updates from Dubai Health. This section features filtering options to sort news, a 'View All' button to see more articles, and interactive features like comments and likes to engage with the content.",
  //       ar: "ابق مطلعاً على آخر الأخبار والتحديثات من صحة دبي. يحتوي هذا القسم على خيارات تصفية لترتيب الأخبار، وزر 'عرض الكل' لرؤية المزيد من المقالات، وميزات تفاعلية مثل التعليقات والإعجابات للتفاعل مع المحتوى."
  //     },
  //     'quickLinksTitle': {
  //       en: 'Quick Links',
  //       ar: 'الروابط السريعة'
  //     },
  //     'quickLinksIntro': {
  //       en: "Your productivity hub! Quick links provide instant access to frequently used applications and tools. Features include a 'View All' option to see more links and the ability to favorite links for even quicker access to your most-used resources.",
  //       ar: "مركز الإنتاجية الخاص بك! توفر الروابط السريعة وصولاً فورياً للتطبيقات والأدوات المستخدمة بكثرة. تشمل الميزات خيار 'عرض الكل' لرؤية المزيد من الروابط وإمكانية إضافة الروابط للمفضلة للوصول الأسرع لمواردك الأكثر استخداماً."
  //     },
  //     'eventsTitle': {
  //       en: 'Upcoming Events',
  //       ar: 'الأحداث القادمة'
  //     },
  //     'eventsIntro': {
  //       en: "Discover upcoming events, conferences, training sessions, and important dates within Dubai Health. Stay engaged with professional development and team activities.",
  //       ar: "اكتشف الأحداث القادمة والمؤتمرات وجلسات التدريب والتواريخ المهمة في صحة دبي. ابق منخرطاً في التطوير المهني وأنشطة الفريق."
  //     },
  //     // Notifications
  //     'notificationsTitle': {
  //       en: 'Notifications',
  //       ar: 'الإشعارات'
  //     },
  //     'notificationsIntro': {
  //       en: 'See your latest notifications and alerts. Click here to review updates and actions that need your attention.',
  //       ar: 'اطّلع على أحدث الإشعارات والتنبيهات. انقر هنا لمراجعة التحديثات والإجراءات التي تتطلب انتباهك.'
  //     },

  //     // Intro.js labels
  //     'doneLabel': {
  //       en: "Got it!",
  //       ar: "فهمت!"
  //     },
  //     'nextLabel': {
  //       en: "Next",
  //       ar: "التالي"
  //     },
  //     'finishLabel': {
  //       en: "Finish",
  //       ar: "إنهاء"
  //     },
  //     'prevLabel': {
  //       en: "Back",
  //       ar: "السابق"
  //     },
  //     'skipLabel': {
  //       en: "Skip",
  //       ar: "تخطي"
  //     }
  //   };

  //   const translation = translations[key];
  //   if (!translation) {
  //     console.warn(`Translation not found for key: ${key}`);
  //     return key;
  //   }
  //   const currentUrl = window.location.href;
  //   const language = this._getUrlLanguage(currentUrl);

  //   return language === 'ar' ? translation.ar : translation.en;
  // }


}
