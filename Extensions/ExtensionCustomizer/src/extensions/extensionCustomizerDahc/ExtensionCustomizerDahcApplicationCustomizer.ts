import { Log } from '@microsoft/sp-core-library';
import {
  ApplicationCustomizerContext,
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';


const LOG_SOURCE: string = 'ExtensionCustomizerDahcApplicationCustomizer';
import { SPComponentLoader } from '@microsoft/sp-loader';
import "@pnp/sp/webs";
import "@pnp/sp/files";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { SPHttpClient } from '@microsoft/sp-http';

import { FooterMenuService, IFooterMenuItem } from './services/FooterMenuService';
import { FooterContactsService, IFooterContactItem } from './services/FooterContactsService';
import { FooterSocialService, IFooterSocialItem } from './services/FooterSocialService';
import { HeaderMenuService, renderHeaderMenu, highlightActiveMenuItemUpdated, filterDashboardMenuItems } from './services/HeaderMenuService';
import { SideNavBurgerButtonService } from './services/SideNavBurgerButtonService';
import { PrayerTimesService, IPrayerTimes, IWeatherData, IPrayerInfo } from './services/PrayerTimesService';
import { TranslationService } from './services/TranslationService';
import { LoggerService } from './services/logService';

declare global {
  interface Window {
    translationScriptLoaded?: boolean;
  }
}

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface IExtensionCustomizerDahcApplicationCustomizerProperties {
  headerHtmlLibraryPath: string;
  headerHtmlFileName: string;
  footerHtmlLibraryPath: string;
  footerHtmlFileName: string;
  prayerCity?: string;
  prayerCountry?: string;
  prayerMethod?: number;
  prayerRefreshInterval?: number;
}


/** A Custom Action which can be run during execution of a Client Side Application */
export default class ExtensionCustomizerDahcApplicationCustomizer
  extends BaseApplicationCustomizer<IExtensionCustomizerDahcApplicationCustomizerProperties> {
  protected readonly context: ApplicationCustomizerContext;

  private _headerElement: HTMLElement | undefined;
  private _footerElement: HTMLElement | undefined;
  private _observer: MutationObserver | undefined;
  private _documentObserver: MutationObserver | undefined;
  private _isInitialized: boolean = false;
  private _lastUrl: string = '';
  private _dashboardPermissionWebUrl: string = '';
  private _dashboardPermissionCheck: Promise<boolean> | undefined;
  private _isRenderingHeaderFooter: boolean = false;
  // private _notificationButton: HTMLElement | undefined; // Keep notification button stable
  // Prayer times properties
  private prayerService: PrayerTimesService;
  private prayerTimes: IPrayerTimes | null = null;
  private prayerRefreshTimer: number | undefined;
  private translationService: TranslationService;

  private footerMenuService?: FooterMenuService; // Disabled - FooterMenu not loaded
  private footerContactsService?: FooterContactsService; // Disabled - FooterContacts not loaded
  private footerSocialService?: FooterSocialService; // Disabled - FooterSocial not loaded
  private sideNavBurgerButtonService: SideNavBurgerButtonService;

  /** MODE 2: System pages + lists + photo gallery (بدون SitePages / Canvas pages) */
  private _isExtensionTargetPage(): boolean {
    const path = window.location.pathname.toLowerCase();

    // ❌ لا تشتغل على صفحات SitePages (modern pages مع Canvas / SPCanvas)
    const isSitePage = path.includes("/sitepages/");

    // ✅ System / settings / site contents / permissions / appinv / RecycleBin / إلخ
    const isLayoutsPage = path.includes("/_layouts/15/");

    // ✅ List / Library views & forms (AllItems, EditForm, DispForm, gallery views)
    const isListOrLibraryPage =
      path.endsWith("allitems.aspx") ||
      path.endsWith("editform.aspx") ||
      path.endsWith("dispform.aspx") ||
      path.includes("/forms/") ||        // /Photos/Forms/Thumbnails.aspx, إلخ
      path.includes("/picture library/") ||
      path.includes("/photos/") ||
      (/\/lists\/[^/]+\/[^/]+\.aspx$/.test(path) && !path.includes("/sitepages/"));

    // MODE 2:
    // - ممنوع SitePages
    // - مسموح أي layouts (بما فيها RecycleBin) أو lists/galleries
    if (isSitePage) {
      return false;
    }

    return isLayoutsPage || isListOrLibraryPage;
  }

  /** Pages where global framework CSS (e.g. bootstrap) can break native SharePoint admin layouts */
  private _isSensitiveLayoutsPageForGlobalCss(): boolean {
    const path = window.location.pathname.toLowerCase();

    return path.includes("/_layouts/15/") && (
      path.endsWith("recyclebin.aspx") ||
      path.includes("/recyclebin.aspx") ||
      path.endsWith("deletedweb.aspx") ||
      path.endsWith("deletedwebdeletesubwebs.aspx") ||
      path.endsWith("mngsiteadmin.aspx") ||
      path.endsWith("storman.aspx") ||
      path.endsWith("siteanalytics.aspx")
    );
  }

  /** Check if current page needs SiteContents.css */
  private _isSiteContentsOrListPage(): boolean {
    const path = window.location.pathname.toLowerCase();

    // Site contents pages
    const isSiteContents = path.includes("/viewlsts.aspx") ||
      path.includes("/sitecontents") ||
      path.includes("/_layouts/15/viewlsts.aspx");

    // List / Library pages
    const isListOrLibraryPage =
      path.includes("/lists/") ||
      path.endsWith("/allitems.aspx") ||
      path.endsWith("/editform.aspx") ||
      path.endsWith("/dispform.aspx") ||
      path.includes("/forms/") ||
      path.includes("/picture library/") ||
      path.includes("/photos/");

    return isSiteContents || isListOrLibraryPage || this._isSensitiveLayoutsPageForGlobalCss();
  }

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, "✅ ExtensionCustomizer initialized (MODE 2)");
    LoggerService.init(this.context);

    const config = {
      siteUrl: this.context.pageContext.web.absoluteUrl,
      spHttpClient: this.context.spHttpClient,
      context: this.context
    };

    // Services (كل شي شغال)
    // this.footerMenuService = new FooterMenuService(config); // Disabled - FooterMenu not loaded
    // this.footerContactsService = new FooterContactsService(config); // Disabled - FooterContacts not loaded
    // this.footerSocialService = new FooterSocialService(config); // Disabled - FooterSocial not loaded
    this.translationService = TranslationService.getInstance();

    // 🔎 قرّر إذا هالصفحة من ضمن MODE 2 أو لأ
    if (!this._isExtensionTargetPage()) {
      // 👇 ولا شي: لا هيدر، لا فوتر، لا prayer، ولا observers → ما منقرّب عالصفحات العادية
      // لكن ممكن نحتاج preview على صفحات list/library حتى لو ما كانت MODE 2
      const path = window.location.pathname.toLowerCase();
      const isListOrLibraryPage = path.includes('/lists/') ||
        path.endsWith('/allitems.aspx') ||
        path.includes('/forms/') ||
        path.includes('/viewlsts.aspx');
      if (isListOrLibraryPage) {
        // Initialize preview even if header/footer aren't shown
        this._initializePreviewPopup();
      }
      Log.info(LOG_SOURCE, "Skipping header/footer on this page (not in MODE 2)");
      return;
    }

    // Shared header/footer/sidenav styles must be loaded on every target page.
    // SPComponentLoader.loadCss(`${this._getSharedAssetsBaseUrl()}/css/styles.css`);

    // Page-specific list/site contents styles.
    if (this._isSiteContentsOrListPage()) {
      SPComponentLoader.loadCss(`${this._getSharedAssetsBaseUrl()}/css/SiteContents.css`);
    }

    // 🌐 بس على الصفحات المسموحة:
    this._enforceSharePointLanguage();
    this._forceDirectionFromUrl();

    if (await this._enforceDashboardPagePermission()) {
      return Promise.resolve();
    }
    // CSS framework can conflict with native SharePoint admin pages (RecycleBin, etc.)
    // if (!this._isSensitiveLayoutsPageForGlobalCss()) {
    //   SPComponentLoader.loadCss("https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css");
    // }

    // Font Awesome is generally safe and used by header icons
    SPComponentLoader.loadCss("https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css");


    // ⏱ Prayer / Weather refresh
    // this._initializePrayerService(); // Commented out - prayer and weather removed from DOM

    // © Dynamic year in footer
    this._applyDynamicYear();

    // 🧷 رندر الهيدر والفوتر + كل الـdynamic injections
    await this._renderHeaderFooter();
    this._hideBreadcrumbForSystemPages();

    // 🔁 موبايل + منيو toggle
    // this._initializeMobileAndMenuToggle(); // Commented out - search removed from DOM
    this._watchSystemPagesForRebuild();
    SPComponentLoader.loadCss("data:text/css," + encodeURIComponent(`
    
     
.od-Files-topBar {
    display: none;
}
div#breadcrumb-container {
    display: none;
}
        .ms-HubNav-enhancedMegaMenu {
    line-height: 20px;
    display: none;
}
    `));
    return;
  }
  private _watchSystemPagesForRebuild(): void {
    const target = document.body;

    const observer = new MutationObserver(() => {
      const systemWrapper =
        document.querySelector(".sp-App-bodyMain") ||
        document.querySelector("#spPageCanvasContent");

      if (!systemWrapper) return;

      // لا تعيد الحقن إذا كانوا موجودين أصلاً
      setTimeout(() => {
        const headerExists = systemWrapper.querySelector(".custom-header-container");
        const footerExists = systemWrapper.querySelector(".custom-footer-container");

        if (!headerExists || !footerExists) {
          if (this._isRenderingHeaderFooter) {
            return;
          }

          console.log("🔄 System page rebuilt — reinjecting header/footer...");
          void this._renderHeaderFooter();
        }
      }, 4000);

    });

    observer.observe(target, {
      childList: true,
      subtree: true
    });

    console.log("👁️ Mutation observer active for system pages");
  }

  private _removeExistingHeaderFooter(container: HTMLElement): void {
    container.querySelectorAll(".custom-header-container, .custom-footer-container")
      .forEach(element => element.remove());
  }

  private async _renderHeaderFooter(p0?: HTMLElement): Promise<void> {
    if (this._isRenderingHeaderFooter) {
      return;
    }

    this._isRenderingHeaderFooter = true;
    try {
      // نجيب HTML من المكتبة
      const headerHtml = await this._fetchHtmlFile(
        this.properties.headerHtmlLibraryPath || "ExtensionCSS",
        this.properties.headerHtmlFileName || "new_header.html"
      );

      const footerHtml = await this._fetchHtmlFile(
        this.properties.footerHtmlLibraryPath || "ExtensionCSS",
        this.properties.footerHtmlFileName || "new_footer.html"
      );

      // 🎯 احصل على الكونتينر الصحيح لمود System Pages
      const container = document.querySelector(".sp-App-bodyMain") as HTMLElement;

      if (!container) {
        console.warn("⚠️ sp-App-bodyMain not found, fallback to body");
        return;
      }

      // 🧹 Remove any previous instances to avoid duplicates when SP re-renders
      this._removeExistingHeaderFooter(container);

      // 🟦 Header
      this._headerElement = document.createElement("div");
      this._headerElement.className = "custom-header-container";
      this._headerElement.innerHTML = headerHtml;

      // 🟨 Footer
      this._footerElement = document.createElement("div");
      this._footerElement.className = "custom-footer-container site-content-footer";
      this._footerElement.innerHTML = footerHtml;

      // Update logo links dynamically based on current site collection
      this._updateLogoLinks();

      // Update footer logo links dynamically
      this._updateFooterLogoLinks();

      // ✔️ ضيف الهادر فوق الكونتينت
      container.prepend(this._headerElement);

      // ✔️ ضيف الفوتر آخر الكونتينت
      container.appendChild(this._footerElement);

      // 🟥 Hide breadcrumb
      const breadcrumb = document.querySelector(".ms-breadcrumb");
      if (breadcrumb) breadcrumb.setAttribute("style", "display:none !important");

      Log.info(LOG_SOURCE, "✅ Header & Footer rendered inside .sp-App-bodyMain");

      // ⬇⬇⬇ هون نستعمل كل الـ Services تبعك ⬇⬇⬇
      this._initializeTranslationService();
      this._setupSettingsButton();
      this._removeUnwantedIcons(); // Remove star points, notification, translation buttons, prayer, and weather from DOM
      // this._initializePrayerService(); // Commented out - prayer and weather removed from DOM
      this._setupDOMObserver();
      this._applyDynamicYear();

      await this._renderHeaderMenu();

      // Initialize burger button for side navigation
      this.sideNavBurgerButtonService = new SideNavBurgerButtonService();
      this.sideNavBurgerButtonService.initialize(this._headerElement || null);

      await this._injectUserName();
      // await this._injectPrayerTimesAndWeather(); // Commented out - prayer and weather removed from DOM
      // await this._injectDynamicFooterMenu(); // Disabled - FooterMenu not loaded
      // await this._injectDynamicFooterContacts(); // Disabled - FooterContacts not loaded
      // await this._injectDynamicFooterSocial(); // Disabled - FooterSocial not loaded

      this._applyDynamicYear();

      // Initialize preview popup functionality
      this._initializePreviewPopup();

      this._isInitialized = true;
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");
      Log.error(LOG_SOURCE, new Error(`Failed to render header and footer: ${error}`));
    } finally {
      this._isRenderingHeaderFooter = false;
    }
  }

  // private async _renderHeaderFooter(p0?: HTMLElement): Promise<void> {
  //   try {
  //     // نجيب HTML من المكتبة
  //     const headerHtml = await this._fetchHtmlFile(
  //       this.properties.headerHtmlLibraryPath || "ExtensionCSS",
  //       this.properties.headerHtmlFileName || "new_header.html"
  //     );

  //     const footerHtml = await this._fetchHtmlFile(
  //       this.properties.footerHtmlLibraryPath || "ExtensionCSS",
  //       this.properties.footerHtmlFileName || "new_footer.html"
  //     );

  //     // 🟦 Header
  //     this._headerElement = document.createElement("div");
  //     this._headerElement.className = "custom-header-container";
  //     this._headerElement.innerHTML = headerHtml;
  //     document.body.prepend(this._headerElement);

  //     // 🟨 Footer
  //     this._footerElement = document.createElement("div");
  //     this._footerElement.className = "custom-footer-container";
  //     this._footerElement.innerHTML = footerHtml;
  //     document.body.appendChild(this._footerElement);

  //     Log.info(LOG_SOURCE, "✅ Header & Footer rendered for MODE 2 page");

  //     // ⬇⬇⬇ هون نستعمل كل الـServices والـData ⬇⬇⬇
  //     this._initializeTranslationService();
  //     this._initializePrayerService();
  //     this._setupDOMObserver();
  //     this._applyDynamicYear();
  //     // منيو الهيدر (HeaderMenuService)
  //     await this._renderHeaderMenu();

  //     // Username + profile image
  //     await this._injectUserName();

  //     // Prayer times + Weather
  //     await this._injectPrayerTimesAndWeather();

  //     // Footer menu / contacts / social from lists
  //     await this._injectDynamicFooterMenu();
  //     await this._injectDynamicFooterContacts();
  //     await this._injectDynamicFooterSocial();

  //     // Dynamic year (مرة تانية للتأكيد بعد ما الفوتر يكون بالروم)
  //     this._applyDynamicYear();

  //     this._isInitialized = true;

  //   } catch (error) {
  //     await LoggerService.logError(error, "Header footer Extension");
  //     Log.error(LOG_SOURCE, new Error(`Failed to render header and footer: ${error}`));
  //   }
  // }
  private _hideBreadcrumbForSystemPages(): void {
    const isSystemPage =
      location.pathname.toLowerCase().includes('/_layouts') ||
      location.pathname.toLowerCase().includes('/sitecontents') ||
      location.pathname.toLowerCase().includes('/settings') ||
      location.pathname.toLowerCase().includes('/_catalogs') ||
      location.pathname.toLowerCase().includes('/forms');

    if (!isSystemPage) return;

    const tryHide = () => {
      const breadcrumb = document.querySelector('.ms-breadcrumb, div[data-automation-id="Breadcrumb"]') as HTMLElement;
      if (breadcrumb) {
        breadcrumb.style.display = 'none';
      }
    };

    // Run multiple times because Microsoft re-renders UI several times
    setTimeout(tryHide, 100);
    setTimeout(tryHide, 500);
    setTimeout(tryHide, 1500);
  }

  /**
 * Minimal but effective browser translation prevention
 */
  // private _preventBrowserTranslation(): void {
  //   // Add meta tag immediately (before page renders)
  //   const meta = document.createElement('meta');
  //   meta.name = 'google';
  //   meta.content = 'notranslate';
  //   document.head.insertBefore(meta, document.head.firstChild);

  //   // Add notranslate class to body and html
  //   document.documentElement.classList.add('notranslate');
  //   document.body?.classList.add('notranslate');

  //   // Set translate="no" on html and body
  //   document.documentElement.setAttribute('translate', 'no');
  //   document.body?.setAttribute('translate', 'no');

  //   // Apply to all SharePoint containers immediately
  //   const applyToSharePoint = (): void => {
  //     const selectors = [
  //       '#SuiteNavWrapper',
  //       '.ms-CommandBar',
  //       '#DeltaTopNavigation',
  //       '.SPCanvas',
  //       '[data-automation-id="CanvasZone"]'
  //     ];

  //     selectors.forEach(selector => {
  //       document.querySelectorAll(selector).forEach(el => {
  //         el.classList.add('notranslate');
  //         el.setAttribute('translate', 'no');
  //       });
  //     });
  //   };

  //   // Apply immediately and after DOM ready
  //   applyToSharePoint();

  //   // Re-apply on mutation for dynamically loaded elements
  //   const observer = new MutationObserver(() => {
  //     applyToSharePoint();
  //   });

  //   observer.observe(document.body, {
  //     childList: true,
  //     subtree: true
  //   });

  //   console.log('🌐 [Translation] Browser translation prevention active');
  // }

  // private _initCelebrationCarousel(): void {
  //   let initialized = false;

  //   const maybeInit = (): void => {
  //     if (initialized) return;
  //     const w = window as unknown as { initCelebrateGallery?: () => void };
  //     const el = document.getElementById('TeamCelebration');
  //     if (el && typeof w.initCelebrateGallery === 'function') {
  //       initialized = true;
  //       w.initCelebrateGallery();
  //     }
  //   };

  //   const observer = new MutationObserver(() => {
  //     maybeInit();
  //     if (initialized) observer.disconnect();
  //   });
  //   observer.observe(document.body, { childList: true, subtree: true });

  //   // Immediate attempt in case element already exists
  //   maybeInit();
  // }

  // private _initOffersCarousel(): void {
  //   let initialized = false;

  //   const maybeInit = (): void => {
  //     if (initialized) return;
  //     const w = window as unknown as { initOffersCarousel?: () => void };
  //     const el = document.getElementById('offersCarousel');
  //     if (el && typeof w.initOffersCarousel === 'function') {
  //       initialized = true;
  //       w.initOffersCarousel();
  //     }
  //   };

  //   const observer = new MutationObserver(() => {
  //     maybeInit();
  //     if (initialized) observer.disconnect();
  //   });
  //   observer.observe(document.body, { childList: true, subtree: true });

  //   // Immediate attempt in case element already exists
  //   maybeInit();
  // }


  // private _initializeFooterSocialService(): void {
  //   const tenantUrl = this.context.pageContext.site.absoluteUrl;
  //   const parentSiteUrl = `${tenantUrl}/English`;

  //   this.footerSocialService = new FooterSocialService({
  //     spHttpClient: this.context.spHttpClient,
  //     siteUrl: parentSiteUrl
  //   });

  //   Log.info(LOG_SOURCE, `Footer social service initialized for ${parentSiteUrl}`);
  // }
  // private _initializeFooterContactsService(): void {
  //   const tenantUrl = this.context.pageContext.site.absoluteUrl;
  //   const parentSiteUrl = `${tenantUrl}/English`;

  //   this.footerContactsService = new FooterContactsService({
  //     spHttpClient: this.context.spHttpClient,
  //     siteUrl: parentSiteUrl
  //   });

  //   Log.info(LOG_SOURCE, `Footer contacts service initialized for ${parentSiteUrl}`);
  // }

  // private _initializeFooterMenuService(): void {
  //   const tenantUrl = this.context.pageContext.site.absoluteUrl;
  //   const parentSiteUrl = `${tenantUrl}/English`;

  //   this.footerMenuService = new FooterMenuService({
  //     spHttpClient: this.context.spHttpClient,
  //     siteUrl: parentSiteUrl
  //   });

  //   Log.info(LOG_SOURCE, `Footer menu service initialized for ${parentSiteUrl}`);
  // }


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
    const map: Record<string, string> = {
      '0': '٠', '1': '١', '2': '٢', '3': '٣', '4': '٤', '5': '٥', '6': '٦', '7': '٧', '8': '٨', '9': '٩'
    };
    return western.replace(/\d/g, d => map[d]);
  };
  private _initializeTranslationService(): void {
    this.translationService = TranslationService.getInstance();
    Log.info(LOG_SOURCE, `Translation service initialized for language: ${this.translationService.getCurrentLanguage()}`);
  }

  /**
   * Setup settings gear button click handler
   * Triggers the native SharePoint settings button functionality
   */
  private _setupSettingsButton(): void {
    const settingsButton = document.querySelector('.settings-gear-btn') as HTMLButtonElement;

    if (!settingsButton) {
      console.log('⚙️ Settings button not found in header');
      return;
    }

    // Prevent double initialization
    if (settingsButton.getAttribute('data-settings-initialized') === 'true') {
      console.log('⚙️ Settings button already initialized');
      return;
    }

    settingsButton.setAttribute('data-settings-initialized', 'true');

    settingsButton.addEventListener('click', () => {
      console.log('⚙️ Custom settings button clicked');

      // Find the native SharePoint settings button and click it
      const spSettingsButton = document.querySelector('#O365_MainLink_Settings') as HTMLButtonElement;

      if (spSettingsButton) {
        console.log('⚙️ Triggering native SharePoint settings button');
        spSettingsButton.click();
      } else {
        console.warn('⚠️ SharePoint settings button (#O365_MainLink_Settings) not found');
      }
    });

    console.log('✅ Settings button click handler initialized');
  }

  /**
   * Remove unwanted icons from DOM (star points, notification, translation buttons, prayer, weather, search, header divider)
   * Completely removes elements instead of hiding them
   */
  private _removeUnwantedIcons(): void {
    // Inject CSS to hide ::before pseudo-element for settings button only
    const style = document.createElement('style');
    style.id = 'hide-settings-before';
    style.textContent = `
      .settings-gear-btn::before,
      button.settings-gear-btn::before,
      .d-flex.header-top-link.settings-gear-btn::before {
        display: none !important;
      }
    `;
    document.head.appendChild(style);

    const removeElements = (): void => {
      // Remove star points link containers
      document.querySelectorAll('a.star-points-link, a.header-top-link.star-points-link').forEach(el => {
        el.remove();
      });

      // Remove notification button
      document.querySelectorAll('button.header-top-link:has(.notification)').forEach(el => {
        el.remove();
      });

      // Remove translation buttons
      const trAr = document.getElementById('tr-ar');
      const trEn = document.getElementById('tr-en');
      if (trAr) trAr.remove();
      if (trEn) trEn.remove();

      // Remove prayer and weather elements
      document.querySelectorAll('.prayer-weather, .prayer-dynamic, .prayer-dropdown-container, .weather-dropdown-container, [weather-dynamic]').forEach(el => {
        el.remove();
      });

      // Remove tour button placeholder
      document.querySelectorAll('.tour-button-placeholder').forEach(el => {
        el.remove();
      });

      // Remove search elements
      document.querySelectorAll('.search-and-prayer, .search-mobile, .search-close, .search-btn, form[role="search"], input[type="search"]').forEach(el => {
        el.remove();
      });

      // Remove header divider line
      document.querySelectorAll('.header-divider-line').forEach(el => {
        el.remove();
      });
    };

    // Run immediately and after delays to catch dynamically loaded elements
    removeElements();
    setTimeout(removeElements, 100);
    setTimeout(removeElements, 500);

    console.log('✅ [ExtensionCustomizer] Removed star points, notification, translation buttons, prayer, weather, search, and header divider from DOM');
  }

  /**
   * Initialize popup functionality for preview buttons in list views
   */
  private _initializePreviewPopup(): void {
    // Use event delegation on document to handle dynamically loaded content
    document.addEventListener('click', (event: MouseEvent) => {
      const target = event.target as HTMLElement;
      if (!target) return;

      // Ensure click originated from a formatter cell that has the preview marker
      const formatterElement = target.closest('.sp-field-customFormatter') as HTMLElement;
      if (!formatterElement) return;

      const hasMarker =
        formatterElement.textContent?.includes('PreviewMarker') ||
        !!formatterElement.querySelector('[data-preview-marker="true"]');

      // Keep legacy support for older formatters that relied on data attributes or title text
      const hasLegacyPreview = formatterElement.getAttribute('data-preview') === 'true';

      if (!hasMarker && !hasLegacyPreview) {
        return;
      }

      // Try multiple selectors to find the row/item container
      let rowElement: HTMLElement | null = null;
      let itemId: string | null = null;

      // Try modern SharePoint list structure (cf-column)
      const cfColumn = target.closest('cf-column[row-key]') as HTMLElement;
      if (cfColumn) {
        rowElement = cfColumn;
        itemId = cfColumn.getAttribute('row-key');
      }

      // Try alternative selectors for different SharePoint list views
      if (!rowElement) {
        const listRow = target.closest('[data-item-id], [data-list-item-index], .ms-List-cell, .ms-DetailsRow') as HTMLElement;
        if (listRow) {
          rowElement = listRow;
          itemId = listRow.getAttribute('data-item-id') ||
            listRow.getAttribute('data-list-item-index') ||
            listRow.querySelector('[data-item-id]')?.getAttribute('data-item-id') ||
            null;
        }
      }

      // Try finding item ID from nearby elements
      if (!itemId && rowElement) {
        const idElement = rowElement.querySelector('[data-item-id], [data-list-item-index], [row-key]');
        itemId = idElement?.getAttribute('data-item-id') ||
          idElement?.getAttribute('data-list-item-index') ||
          idElement?.getAttribute('row-key') ||
          null;
      }

      if (!itemId) {
        // Try to extract from URL if it's a link
        if (target.tagName === 'A' || target.closest('a')) {
          const link = (target.tagName === 'A' ? target : target.closest('a')) as HTMLAnchorElement;
          const urlMatch = link.href?.match(/[?&]ID=(\d+)/i) || link.href?.match(/[?&]itemId=(\d+)/i);
          if (urlMatch) {
            itemId = urlMatch[1];
          }
        }
      }

      if (!itemId) {
        console.log('⚠️ [PreviewPopup] Could not find item ID');
        return;
      }

      // Prevent default navigation
      event.preventDefault();
      event.stopPropagation();

      const formattedDiv = formatterElement;

      // Determine target page name from formatting (default OfferDetails.aspx)
      let pagePath =
        formattedDiv?.getAttribute('title') ||
        formattedDiv?.getAttribute('data-preview-page') ||
        rowElement?.getAttribute('data-preview-page') ||
        rowElement?.querySelector('[data-preview-page]')?.getAttribute('data-preview-page') ||
        rowElement?.getAttribute('title') ||
        'OfferDetails.aspx';

      if (!pagePath || pagePath === 'null' || pagePath === 'undefined') {
        pagePath = 'OfferDetails.aspx';
      }

      // Normalize page path
      pagePath = pagePath.trim();
      pagePath = pagePath.replace(/^['"]+|['"]+$/g, '');
      if (!pagePath.endsWith('.aspx') && !pagePath.includes('?')) {
        pagePath += '.aspx';
      }

      let previewUrl: string | null = null;

      const webAbsoluteUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      if (pagePath.startsWith('http://') || pagePath.startsWith('https://')) {
        previewUrl = pagePath;
      } else if (pagePath.startsWith('/')) {
        previewUrl = `${webAbsoluteUrl}${pagePath}`;
      } else {
        // Build relative to current web (always include /SitePages)
        previewUrl = `${webAbsoluteUrl}/SitePages/${pagePath.replace(/^\/+/, '')}`;
      }

      const separator = previewUrl.includes('?') ? '&' : '?';
      previewUrl = `${previewUrl}${separator}CustomID=${encodeURIComponent(itemId)}&inIframe=true`;

      console.log('✅ [PreviewPopup] Opening preview:', { previewUrl, itemId, pagePath });
      this._showPreviewPopup(previewUrl, itemId);
    }, true); // Use capture phase to catch events earlier

    Log.info(LOG_SOURCE, "✅ Preview popup functionality initialized");
  }

  /**
   * Show preview popup modal
   */
  private _showPreviewPopup(previewUrl: string, itemId: string): void {
    try {
      // Remove existing popup if any
      const existingPopup = document.getElementById('preview-popup-overlay');
      if (existingPopup) {
        existingPopup.remove();
      }

      // Create overlay with inline styles as fallback
      const overlay = document.createElement('div');
      overlay.id = 'preview-popup-overlay';
      overlay.className = 'preview-popup-overlay';
      overlay.style.cssText = 'position: fixed; top: 0; left: 0; width: 100%; height: 100%; background-color: rgba(0, 0, 0, 0.5); z-index: 99999; display: flex; align-items: center; justify-content: center;';

      // Create modal container with inline styles as fallback
      const modal = document.createElement('div');
      modal.className = 'preview-popup-modal';
      modal.style.cssText = 'position: relative; background-color: #fff; width: 90%; max-width: 900px; height: 90%; max-height: 700px; border-radius: 8px; box-shadow: 0 4px 20px rgba(0, 0, 0, 0.3); display: flex; flex-direction: column;';

      // Create close button with inline styles as fallback
      const closeButton = document.createElement('button');
      closeButton.innerHTML = '×';
      closeButton.className = 'preview-popup-close';
      closeButton.style.cssText = 'position: absolute; top: 10px; right: 10px; background-color: #f44336; color: #fff; border: none; border-radius: 50%; width: 35px; height: 35px; cursor: pointer; font-size: 24px; font-weight: bold; display: flex; align-items: center; justify-content: center; line-height: 1; z-index: 100000;';
      closeButton.onclick = () => overlay.remove();

      // Create iframe with dynamic URL and inline styles as fallback
      const iframe = document.createElement('iframe');
      iframe.src = previewUrl;
      iframe.title = 'Preview';
      iframe.className = 'preview-popup-iframe';
      iframe.style.cssText = 'width: 100%; height: 100%; border: none; border-radius: 8px; flex: 1;';

      // Assemble modal
      modal.appendChild(closeButton);
      modal.appendChild(iframe);
      overlay.appendChild(modal);

      // Close on overlay click
      overlay.onclick = (e) => {
        if (e.target === overlay) {
          overlay.remove();
        }
      };

      // Close on Escape key
      const escapeHandler = (e: KeyboardEvent): void => {
        if (e.key === 'Escape') {
          overlay.remove();
          document.removeEventListener('keydown', escapeHandler);
        }
      };
      document.addEventListener('keydown', escapeHandler);

      // Add to body
      document.body.appendChild(overlay);

      Log.info(LOG_SOURCE, `✅ Preview popup opened for item ID: ${itemId}`);
    } catch (error) {
      Log.error(LOG_SOURCE, new Error(`Failed to show preview popup: ${error}`));
    }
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
      console.log(`🌐 [SharePoint UI] Set SPO_Language to ar-sa for Arabic subsite`);
    } else if (path.includes('/english')) {
      localStorage.setItem('SPO_Language', 'en-us');
      sessionStorage.setItem('SPO_Language', 'en-us');
      console.log(`🌐 [SharePoint UI] Set SPO_Language to en-us for English subsite`);
    } else {
      // Default to English for root or other paths
      localStorage.setItem('SPO_Language', 'en-us');
      sessionStorage.setItem('SPO_Language', 'en-us');
      console.log(`🌐 [SharePoint UI] Set SPO_Language to en-us for default path`);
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
      console.log(`🌐 [Direction] Forced dir="${direction}" based on URL`);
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
    console.log(`🌐 [SharePoint UI] Reinforced SPO_Language to "${spoLanguage}" for ${language} subsite`);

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
          console.log(`🌐 [Direction] Applied dir="${direction}" to:`, element.className);
        }
      });
    });

    console.log(`🌐 [Direction] Applied dir="${direction}" to ${targetSelectors.length} parent CanvasZone containers`);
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
              console.warn(`🌐 [Direction] Detected dir change to "${currentDir}" on ${target.tagName}, forcing back to "${expectedDirection}"`);
              target.setAttribute('dir', expectedDirection);
            }

            // ✅ Ensure translate="no" is always maintained
            if (currentTranslate !== 'no') {
              console.warn(`🌐 [Translation] Detected translate="${currentTranslate}" on ${target.tagName}, forcing back to "no"`);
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
                if (zone instanceof HTMLElement) {
                  const currentDir = zone.getAttribute('dir');
                  if (currentDir !== expectedDirection) {
                    zone.setAttribute('dir', expectedDirection);
                    console.log(`🌐 [Direction] Applied dir="${expectedDirection}" to new CanvasZone`);
                  }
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

    console.log(`🌐 [Direction] MutationObserver active - watching for direction changes and new elements`);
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
      console.log(`🌐 [Translation] Added meta tag to prevent Google Translate`);
    }

    console.log(`🌐 [Direction] Injected CSS to enforce dir="${direction}" on CanvasZone containers`);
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
        console.warn(`🌐 [SharePoint UI] Periodic check: Correcting SPO_Language from "${currentSPOLanguage}" to "${expectedSPOLanguage}"`);
        localStorage.setItem('SPO_Language', expectedSPOLanguage);
        sessionStorage.setItem('SPO_Language', expectedSPOLanguage);
      }

      // Check HTML element direction
      if (htmlElement.getAttribute('dir') !== expectedDirection) {
        console.warn(`🌐 [Direction] Periodic check: Correcting HTML dir to "${expectedDirection}"`);
        htmlElement.setAttribute('dir', expectedDirection);
      }

      // ✅ Check HTML element translation
      if (htmlElement.getAttribute('translate') !== 'no') {
        console.warn(`🌐 [Translation] Periodic check: Correcting HTML translate to "no"`);
        htmlElement.setAttribute('translate', 'no');
      }

      // Check body element direction
      if (bodyElement && bodyElement.getAttribute('dir') !== expectedDirection) {
        console.warn(`🌐 [Direction] Periodic check: Correcting body dir to "${expectedDirection}"`);
        bodyElement.setAttribute('dir', expectedDirection);
      }

      // ✅ Check body element translation
      if (bodyElement && bodyElement.getAttribute('translate') !== 'no') {
        console.warn(`🌐 [Translation] Periodic check: Correcting body translate to "no"`);
        bodyElement.setAttribute('translate', 'no');
      }

      // Check all CanvasZone parent containers
      const canvasZones = document.querySelectorAll('[data-automation-id="CanvasZone"], .CanvasZone');
      canvasZones.forEach((zone) => {
        if (zone instanceof HTMLElement && zone.getAttribute('dir') !== expectedDirection) {
          zone.setAttribute('dir', expectedDirection);
          console.log(`🌐 [Direction] Periodic check: Corrected CanvasZone dir to "${expectedDirection}"`);
        }
      });
    }, 2000);

    console.log(`🌐 [Direction] Periodic direction check active for HTML, body, and CanvasZone containers (every 2 seconds)`);
  }

  /**
   * Safely access translation service with fallback
   */
  // private getSafeTranslationService(): TranslationService | null {
  //   return this.translationService || null;
  // }


  private _initializePrayerService(): void {
    // Initialize prayer service with configuration from properties
    const prayerConfig = {
      city: 'Dubai',
      country: 'UAE',
      method: 2
    };

    this.prayerService = new PrayerTimesService(prayerConfig);

    // Set up automatic refresh timer (default: every hour)
    const refreshInterval = (this.properties.prayerRefreshInterval || 60) * 60 * 1000;
    this.prayerRefreshTimer = window.setInterval(() => {
      void this._injectPrayerTimesAndWeather();
    }, refreshInterval);

    Log.info(LOG_SOURCE, `Prayer service initialized for ${prayerConfig.city}, ${prayerConfig.country}`);
  }

  private _setupDOMObserver(): void {
    // Observe for SPCanvas so we can inject header/footer when available
    this._observer = new MutationObserver(this._checkForSPCanvas.bind(this));
    this._observer.observe(document.body, { childList: true, subtree: true });

    // Defer DOM-based logic slightly after page load
    setTimeout(() => {
      console.log("🚀 [Logo] Starting logo injection process...");

      // ✅ Inject logo dynamically from site settings using MutationObserver
      const self = this; // Capture the class instance reference

      const $: any = (window as any)['jQuery'];
      console.log("🔍 [Logo] jQuery available:", !!$);

      if (!$) {
        console.error("❌ [Logo] jQuery not available, cannot proceed with logo injection.");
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
              console.warn("⚠️ [Logo] No logo URL in site settings.");
              console.warn("⚠️ [Logo] API response structure:", {
                hasData: !!data,
                hasDataD: !!data?.d,
                dataDKeys: data?.d ? Object.keys(data.d) : 'no d property',
                fullResponse: data
              });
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
                const possibleLogos = document.querySelectorAll('[id*="logo"], [class*="logo"]');
                console.log(`🔍 [Logo] Available logo-like elements:`,
                  Array.from(possibleLogos).map(el => ({
                    tagName: el.tagName,
                    id: el.id,
                    className: el.className,
                    selector: `${el.tagName.toLowerCase()}${el.id ? '#' + el.id : ''}${el.className ? '.' + el.className.split(' ').join('.') : ''}`
                  }))
                );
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
                  console.error(`❌ [Logo] Error during replacement for ${selector}:`, replaceError);
                }
              };

              img.onerror = () => {
                console.error(`❌ [Logo] Failed to load logo image for ${selector}:`, fullLogoUrl);
                console.error(`❌ [Logo] Image load error details:`, {
                  src: img.src,
                  complete: img.complete,
                  naturalWidth: img.naturalWidth,
                  naturalHeight: img.naturalHeight
                });
              };
            };

            console.log("🔄 [Logo] Starting logo replacement for all elements...");

            // Replace multiple logo elements (like common2.js does)
            const selectors = ["#logo", "#logo2", "#logo3", "#logo4", ".footer-logo img"];
            selectors.forEach(selector => {
              // console.log(`🔄 [Logo] Processing selector: ${selector}`);
              createAndReplaceLogo(selector);
            });

            console.log("✅ [Logo] Logo replacement process completed for all selectors");
          },
          error: function (xhr: any, status: string, error: string): void {
            console.error("❌ [Logo] AJAX request failed");
            console.error("❌ [Logo] Error details:", {
              status: status,
              error: error,
              xhr: xhr,
              responseText: xhr.responseText,
              statusCode: xhr.status,
              statusText: xhr.statusText
            });

            // Log the URL that failed
            console.error("❌ [Logo] Failed URL:", apiUrl);

            // Log current page context
            console.error("❌ [Logo] Page context:", {
              currentUrl: window.location.href,
              siteUrl: self.context.pageContext.site.absoluteUrl,
              languagePath: languagePath
            });
          }
        });
      };

      // Check if logo element already exists
      const logoElement = document.getElementById('logo');
      // console.log("🔍 [Logo] Logo element found:", !!logoElement);
      // console.log("🔍 [Logo] Logo element:", logoElement);

      if (logoElement) {
        console.log("✅ [Logo] Logo element already exists, proceeding immediately...");
        performLogoInjection();
      } else {
        console.log("⏳ [Logo] Logo element not found, setting up MutationObserver...");

        // Create MutationObserver to watch for logo element
        const logoObserver = new MutationObserver((mutations: MutationRecord[]) => {
          for (const mutation of mutations) {
            // Check if any added nodes contain a logo element
            for (const node of Array.from(mutation.addedNodes)) {
              if (node.nodeType === Node.ELEMENT_NODE) {
                const element = node as Element;
                // Check if the added element itself is a logo or contains one
                if (element.id === 'logo' || element.querySelector('#logo')) {
                  console.log("🎯 [Logo] MutationObserver detected logo element:", element);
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
            console.warn("⚠️ [Logo] Fallback timeout reached, no logo found after 10 seconds");
            console.warn("🔍 [Logo] Available elements with 'logo' in id:",
              Array.from(document.querySelectorAll('[id*="logo"]')).map(el => el.id));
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
      // this._initializeMobileAndMenuToggle(); // Commented out - search removed from DOM



    }, 500);

    // Initial check for SPCanvas presence
    this._checkForSPCanvas();

    // Set up BreadCrumb-style navigation detection
    this._setupNavigationDetection();
  }

  /**
   * Handle navigation updates - re-render if elements are missing
   */
  private _handleNavigationUpdate(): void {
    const currentUrl = window.location.href;

    if (currentUrl === this._lastUrl) {
      return; // No actual navigation occurred
    }

    console.log('🔄 HeaderFooter: URL changed from', this._lastUrl, 'to', currentUrl);
    this._lastUrl = currentUrl;

    // Force direction based on new URL (override browser settings)
    this._forceDirectionFromUrl();

    // Check if header/footer still exist in the DOM
    const canvasElement = document.querySelector('.SPCanvas');
    const isHeaderAttached = this._headerElement && canvasElement && canvasElement.contains(this._headerElement);
    const isFooterAttached = this._footerElement && canvasElement && canvasElement.contains(this._footerElement);

    if (!isHeaderAttached || !isFooterAttached) {
      console.log('⚠️ [HeaderFooter] Elements missing after navigation, re-rendering entire extension');

      // Clean up everything
      this._headerElement?.remove();
      this._footerElement?.remove();
      this._isInitialized = false;

      // Disconnect and restart observer
      if (this._observer) {
        this._observer.disconnect();
        this._observer = undefined;
      }

      this._observer = new MutationObserver(this._checkForSPCanvas.bind(this));
      this._observer.observe(document.body, { childList: true, subtree: true });

      // Trigger immediate re-check
      this._checkForSPCanvas();
      return;
    }

    // Update header state without re-rendering
    this._updateHeaderState();
  }

  /**
   * Update header state based on current page without re-rendering
   */
  private _updateHeaderState(): void {
    if (!this._headerElement) {
      console.log('🔄 HeaderFooter: No header element found, skipping state update');
      return;
    }

    console.log('🔄 HeaderFooter: Updating header state for new page...');

    // Update dynamic content that might change based on page
    this._updatePrayerTimes();
    this._updateUserName();

    // Update any page-specific header content without re-rendering the entire header
    this._updatePageSpecificContent();
  }

  /**
   * Update page-specific content in header without re-rendering
   */
  private _updatePageSpecificContent(): void {
    // Update any dynamic elements that might change based on page context
    const currentPage = window.location.pathname.split('/').pop() || '';
    console.log('🔄 HeaderFooter: Updating content for page:', currentPage);

    // Add any page-specific logic here without touching the main header structure
    // This preserves the translation and notification functionality
  }

  /**
   * Update prayer times without re-rendering header
   */
  private _updatePrayerTimes(): void {
    if (this.prayerService && this.prayerTimes) {
      // Update prayer times display without re-rendering
      console.log('🔄 HeaderFooter: Updating prayer times...');
      // Implementation would update existing prayer time elements
    }
  }

  /**
   * Update user name display without re-rendering header
   */
  private _updateUserName(): void {
    // Update user name display without re-rendering
    console.log('🔄 HeaderFooter: Updating user name...');
    // Implementation would update existing user name elements
  }

  /**
   * Set up comprehensive navigation detection like BreadCrumb extension
   */
  private _setupNavigationDetection(): void {
    console.log('🔄 HeaderFooter: Setting up navigation detection...');

    // Store initial URL
    this._lastUrl = window.location.href;

    // Intercept history API calls
    const originalPushState = history.pushState;
    const originalReplaceState = history.replaceState;

    history.pushState = function (state: unknown, title: string, url?: string | URL | null) {
      originalPushState.call(this, state, title, url);
      setTimeout(() => {
        const event = new CustomEvent('headerfooter-navigation');
        document.dispatchEvent(event);
      }, 100);
    } as typeof history.pushState;

    history.replaceState = function (state: unknown, title: string, url?: string | URL | null) {
      originalReplaceState.call(this, state, title, url);
      setTimeout(() => {
        const event = new CustomEvent('headerfooter-navigation');
        document.dispatchEvent(event);
      }, 100);
    } as typeof history.replaceState;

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
      const newUrl = window.location.href;
      if (newUrl !== currentUrl) {
        console.log('🔄 HeaderFooter: URL changed via DOM mutation:', currentUrl, '→', newUrl);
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




  private _checkForSPCanvas(): void {
    // Prevent concurrent rendering
    if (this._isRenderingHeaderFooter) {
      console.log('⏸️ [ExtensionCustomizer] Render already in progress, skipping');
      return;
    }

    // Look for the SPCanvas element
    const canvasElement = document.querySelector('.SPCanvas');

    if (!canvasElement) {
      return;
    }

    // Check if header/footer are properly attached to the current SPCanvas
    const isHeaderAttached = this._headerElement && canvasElement.contains(this._headerElement);
    const isFooterAttached = this._footerElement && canvasElement.contains(this._footerElement);
    const isProperlyAttached = isHeaderAttached && isFooterAttached;

    // If already initialized and properly attached, skip re-rendering
    if (this._isInitialized && isProperlyAttached) {
      console.log('✅ [HeaderFooter] Header and footer already properly attached, skipping render');
      return;
    }

    // If elements exist but are not properly attached, we need to re-render
    if (this._isInitialized && !isProperlyAttached) {
      console.log('🔄 [HeaderFooter] Elements exist but not properly attached, re-rendering');
      this._isInitialized = false; // Reset flag to allow re-rendering
      // Stop the old observer since we're re-rendering
      if (this._observer) {
        this._observer.disconnect();
        this._observer = undefined;
      }
    }

    // Render header/footer
    if (!this._isInitialized) {
      Log.info(LOG_SOURCE, 'SPCanvas element found, injecting header and footer');

      // Stop the observer since we found what we need
      if (this._observer) {
        this._observer.disconnect();
        this._observer = undefined;
      }
      // If header/footer already exist, remove them before re-rendering
      this._headerElement?.remove();
      this._footerElement?.remove();
      // Render our header and footer
      void this._renderHeaderFooter(canvasElement as HTMLElement);
    }
  }

  // // In your class HeaderFooterExtensionApplicationCustomizer
  // private _setupSearchRedirect(): void {
  //   console.log("🔁 [Search Init] Running search setup for:", window.location.href);

  //   // Refresh language detection on navigation
  //   if (this.translationService) {
  //     this.translationService.refreshLanguage();
  //     console.log("🌐 [Language] Refreshed language detection to:", this.translationService.getCurrentLanguage());
  //   }

  //   const waitForSearchElements = (): void => {
  //     const searchBoxEn = document.querySelector("input.hide-ar[type='search']") as HTMLInputElement;
  //     const searchBoxAr = document.querySelector("input.hide-en[type='search']") as HTMLInputElement;
  //     const searchBtn = document.querySelector(".search-btn");

  //     if ((searchBoxEn || searchBoxAr) && searchBtn) {
  //       console.log("✅ [Search] Elements found and binding...");

  //       // Function to handle search
  //       const performSearch = (input: HTMLInputElement): void => {
  //         const query = input.value.trim();
  //         if (query) {
  //           console.log("🔍 [Search Triggered] Query:", query);
  //           window.location.href = `/_layouts/15/search.aspx?q=${encodeURIComponent(query)}`;
  //         } else {
  //           this._showSearchAlert();
  //         }
  //       };

  //       // Bind click event to button
  //       searchBtn.addEventListener("click", (e) => {
  //         e.preventDefault();

  //         // Determine which search box is currently visible
  //         let activeSearchBox: HTMLInputElement | null = null;

  //         // Check if we're in Arabic mode (English elements are hidden)
  //         const isArabicMode = document.body.classList.contains('arabic-mode') ||
  //           document.documentElement.lang === 'ar' ||
  //           searchBoxEn?.offsetParent === null;

  //         if (isArabicMode && searchBoxAr) {
  //           activeSearchBox = searchBoxAr;
  //         } else if (searchBoxEn) {
  //           activeSearchBox = searchBoxEn;
  //         } else if (searchBoxAr) {
  //           activeSearchBox = searchBoxAr;
  //         }

  //         console.log("🔍 [Search] Active search box:", activeSearchBox?.id || 'unknown', "Arabic mode:", isArabicMode);

  //         if (activeSearchBox) {
  //           performSearch(activeSearchBox);
  //         }
  //       });

  //       // Bind Enter key event to English search box
  //       if (searchBoxEn) {
  //         searchBoxEn.addEventListener("keypress", (e) => {
  //           if (e.key === "Enter") {
  //             e.preventDefault();
  //             performSearch(searchBoxEn);
  //           }
  //         });
  //       }

  //       // Bind Enter key event to Arabic search box
  //       if (searchBoxAr) {
  //         searchBoxAr.addEventListener("keypress", (e) => {
  //           if (e.key === "Enter") {
  //             e.preventDefault();
  //             performSearch(searchBoxAr);
  //           }
  //         });
  //       }

  //       // ✅ Initialize mobile search toggle after search elements are ready
  //       this._initializeMobileAndMenuToggle();


  //     } else {
  //       console.log("⏳ [Search] Elements not found yet, retrying...");
  //       setTimeout(waitForSearchElements, 300);
  //     }
  //   };

  //   waitForSearchElements();
  // }

  // /**
  //  * Shows a simple search modal inspired by modern UI design
  //  */
  // private _showSearchAlert(): void {
  //   // Remove any existing search modals
  //   const existingModal = document.querySelector('.search-alert-modal');
  //   if (existingModal) {
  //     existingModal.remove();
  //   }

  //   // Check if we're in Arabic mode
  //   const isArabicMode = document.body.classList.contains('arabic-mode') ||
  //     document.documentElement.lang === 'ar' ||
  //     window.location.href.includes('/Arabic/');

  //   const alertMessage = isArabicMode ? 'يرجى إدخال مصطلح البحث' : 'Please enter a search term';
  //   const okButtonText = isArabicMode ? 'موافق' : 'OK';

  //   const searchIcon = `
  //     <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
  //       <circle cx="11" cy="11" r="8" stroke="#2A638B" stroke-width="2"/>
  //       <path d="M21 21L16.65 16.65" stroke="#2A638B" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
  //     </svg>
  //   `;

  //   // Create the modal
  //   const modal = document.createElement('div');
  //   modal.className = 'search-alert-modal';
  //   modal.innerHTML = `
  //     <div class="search-modal-overlay">
  //       <div class="search-modal-content">
  //         <div class="search-modal-body">
  //           <div class="search-modal-icon">${searchIcon}</div>
  //           <p class="search-modal-message">${alertMessage}</p>
  //           <button class="search-modal-ok-btn">${okButtonText}</button>
  //         </div>
  //       </div>
  //     </div>
  //   `;

  //   // Add styles for the modal
  //   const modalStyles = `
  //     position: fixed;
  //     top: 0;
  //     left: 0;
  //     width: 100%;
  //     height: 100%;
  //     z-index: 10000;

  //     opacity: 0;
  //     visibility: hidden;
  //     transition: all 0.3s ease;
  //   `;

  //   const overlayStyles = `
  //     position: absolute;
  //     top: 0;
  //     left: 0;
  //     width: 100%;
  //     height: 100%;
  //     background: rgba(0, 0, 0, 0.4);
  //     display: flex;
  //     align-items: center;
  //     justify-content: center;
  //     padding: 20px;
  //   `;

  //   const contentStyles = `
  //     background: #ffffff;
  //     border-radius: 12px;
  //     box-shadow: 0 20px 40px rgba(26, 71, 120, 0.2);
  //     max-width: 320px;
  //     width: 100%;
  //     transform: scale(0.9);
  //     transition: transform 0.3s ease;
  //     overflow: hidden;
  //     border: 1px solid #e5e7eb;
  //   `;

  //   const bodyStyles = `
  //     padding: 32px 24px 24px 24px;
  //     text-align: center;
  //   `;

  //   const iconStyles = `
  //     margin-bottom: 16px;
  //     display: flex;
  //     justify-content: center;
  //     align-items: center;
  //   `;

  //   const messageStyles = `
  //     margin: 0 0 24px 0;
  //     font-size: 16px;
  //     color: #374151;
  //     line-height: 1.5;
  //     font-weight: 400;
  //     ${isArabicMode ? 'direction: rtl; text-align: center;' : ''}
  //   `;

  //   const buttonStyles = `
  //     background: linear-gradient(135deg, #2A638B 0%, #1B4778 100%);
  //     color: white;
  //     border: none;
  //     border-radius: 8px;
  //     padding: 12px 24px;
  //     font-size: 14px;
  //     font-weight: 500;
  //     cursor: pointer;
  //     transition: all 0.2s ease;
  //     min-width: 100px;
  //     box-shadow: 0 2px 8px rgba(42, 99, 139, 0.3);
  //   `;

  //   // Apply styles to modal elements
  //   modal.style.cssText = modalStyles;

  //   const overlay = modal.querySelector('.search-modal-overlay') as HTMLElement;
  //   const content = modal.querySelector('.search-modal-content') as HTMLElement;
  //   const body = modal.querySelector('.search-modal-body') as HTMLElement;
  //   const icon = modal.querySelector('.search-modal-icon') as HTMLElement;
  //   const message = modal.querySelector('.search-modal-message') as HTMLElement;
  //   const okBtn = modal.querySelector('.search-modal-ok-btn') as HTMLElement;

  //   if (overlay) overlay.style.cssText = overlayStyles;
  //   if (content) content.style.cssText = contentStyles;
  //   if (body) body.style.cssText = bodyStyles;
  //   if (icon) icon.style.cssText = iconStyles;
  //   if (message) message.style.cssText = messageStyles;
  //   if (okBtn) {
  //     okBtn.style.cssText = buttonStyles;

  //     // Add hover effects
  //     okBtn.onmouseenter = () => {
  //       okBtn.style.background = 'linear-gradient(135deg, #1B4778 0%, #0f2d4d 100%)';
  //       okBtn.style.transform = 'translateY(-1px)';
  //       okBtn.style.boxShadow = '0 4px 12px rgba(42, 99, 139, 0.4)';
  //     };
  //     okBtn.onmouseleave = () => {
  //       okBtn.style.background = 'linear-gradient(135deg, #2A638B 0%, #1B4778 100%)';
  //       okBtn.style.transform = 'translateY(0)';
  //       okBtn.style.boxShadow = '0 2px 8px rgba(42, 99, 139, 0.3)';
  //     };
  //   }

  //   // Add to DOM
  //   document.body.appendChild(modal);

  //   // Animate in
  //   requestAnimationFrame(() => {
  //     modal.style.opacity = '1';
  //     modal.style.visibility = 'visible';
  //     if (content) {
  //       content.style.transform = 'scale(1)';
  //     }
  //   });

  //   // Close modal functionality
  //   const closeModal = (): void => {
  //     this._hideSearchAlert(modal);

  //     // Focus the appropriate search box after closing modal
  //     setTimeout(() => {
  //       const searchBoxEn = document.querySelector("input.hide-ar[type='search']") as HTMLInputElement;
  //       const searchBoxAr = document.querySelector("input.hide-en[type='search']") as HTMLInputElement;

  //       if (isArabicMode && searchBoxAr) {
  //         searchBoxAr.focus();
  //       } else if (searchBoxEn) {
  //         searchBoxEn.focus();
  //       }
  //     }, 300);
  //   };

  //   // OK button click
  //   if (okBtn) {
  //     okBtn.addEventListener('click', closeModal);
  //   }

  //   // Click outside to close
  //   if (overlay) {
  //     overlay.addEventListener('click', (e) => {
  //       if (e.target === overlay) {
  //         closeModal();
  //       }
  //     });
  //   }

  //   // ESC key to close
  //   const handleEscape = (e: KeyboardEvent): void => {
  //     if (e.key === 'Escape') {
  //       closeModal();
  //       document.removeEventListener('keydown', handleEscape);
  //     }
  //   };
  //   document.addEventListener('keydown', handleEscape);
  // }

  // /**
  //  * Hides the search modal with animation
  //  */
  // private _hideSearchAlert(modalElement: HTMLElement): void {
  //   const content = modalElement.querySelector('.search-modal-content') as HTMLElement;

  //   modalElement.style.opacity = '0';
  //   modalElement.style.visibility = 'hidden';
  //   if (content) {
  //     content.style.transform = 'scale(0.9)';
  //   }

  //   setTimeout(() => {
  //     if (modalElement.parentNode) {
  //       modalElement.parentNode.removeChild(modalElement);
  //     }
  //   }, 300);
  // }

  /**
   * Initialize mobile search toggle functionality with navy-space overlay
   */
  private _initializeMobileAndMenuToggle(): void {
    const w = window as any;

    // Only initialize once
    if (w.__dhcMobileAndMenuInitialized) return;
    w.__dhcMobileAndMenuInitialized = true;

    const initialize = (): void => {
      const searchBtn = document.querySelector('.search-mobile') as HTMLElement | null;
      const menuBtn = document.querySelector('.side-menu-logo') as HTMLElement | null;
      const form = document.querySelector('.search-and-prayer form') as HTMLElement | null;
      const prayerWeather = document.querySelector('.prayer-weather') as HTMLElement | null;
      const navySpace = document.querySelector('.navy-space') as HTMLElement | null;
      const sideLogo = document.querySelector('.side-menu-logo img') as HTMLElement | null;
      const closeSearch = document.querySelector('.search-close') as HTMLElement | null;

      if (!searchBtn || !menuBtn || !form || !prayerWeather || !navySpace || !sideLogo || !closeSearch) {
        // Retry if elements are not loaded yet
        setTimeout(initialize, 300);
        return;
      }

      let active: 'search' | 'menu' | null = null;

      const hideAll = (): void => {
        form.style.setProperty('display', 'none', 'important');
        prayerWeather.style.setProperty('display', 'none', 'important');
        navySpace.style.setProperty('display', 'none', 'important');
        active = null;
      };

      // Search toggle
      searchBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (active !== 'search') {
          hideAll();
          form.style.setProperty('display', 'flex', 'important');
          form.style.position = 'absolute';
          form.style.bottom = '-3px';
          navySpace.style.setProperty('display', 'none', 'important');
          active = 'search';
        } else {
          hideAll();
        }
      });

      // Menu toggle
      menuBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (active !== 'menu') {
          hideAll();
          prayerWeather.style.setProperty('display', 'flex', 'important');
          navySpace.style.setProperty('display', 'block', 'important');
          sideLogo.style.setProperty('filter', 'brightness(1)')
          active = 'menu';
        } else {
          hideAll();
          sideLogo.style.setProperty('filter', 'brightness(20)')
        }
      });

      closeSearch.addEventListener('click', (e) => {
        e.stopPropagation();
        form.style.setProperty('display', 'none', 'important');
        active = null;
      });

      // Click outside to hide
      document.addEventListener('click', (e) => {
        if (!active) return;

        const target = e.target as Node;
        const clickedOutside =
          !form.contains(target) &&
          !prayerWeather.contains(target) &&
          !navySpace.contains(target) &&
          !searchBtn.contains(target) &&
          !menuBtn.contains(target);

        if (clickedOutside) {
          hideAll();
          sideLogo.style.setProperty('filter', 'brightness(20)')
        }
      });

      // Escape key to hide
      document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape' && active) {
          hideAll();
        }
      });
    };

    // Start initialization
    initialize();
  }



  /* 
  // COMMENTED OUT TOAST VERSION FOR FUTURE USE
  private _showSearchAlertToast(): void {
    // Remove any existing search alerts
    const existingAlert = document.querySelector('.search-alert-toast');
    if (existingAlert) {
      existingAlert.remove();
    }

    // Check if we're in Arabic mode
    const isArabicMode = document.body.classList.contains('arabic-mode') ||
      document.documentElement.lang === 'ar' ||
      window.location.href.includes('/Arabic/');

    const alertMessage = isArabicMode ? 'يرجى إدخال مصطلح البحث' : 'Please enter a search term';
    const searchIcon = `
    <svg width="20" height="20" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M21 21L16.514 16.506L21 21ZM19 10.5C19 15.194 15.194 19 10.5 19C5.806 19 2 15.194 2 10.5C2 5.806 5.806 2 10.5 2C15.194 2 19 5.806 19 10.5Z" 
            stroke="#F59E0B" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
  `;

    // Create the alert toast
    const alertToast = document.createElement('div');
    alertToast.className = 'search-alert-toast';
    alertToast.innerHTML = `
    <div class="search-alert-content">
      <div class="search-alert-icon">${searchIcon}</div>
      <div class="search-alert-message">${alertMessage}</div>
      <button class="search-alert-close">&times;</button>
    </div>
  `;

    // Add styles for the toast
    alertToast.style.cssText = `
    position: fixed;
    top: 20px;
    right: 20px;
    z-index: 10000;
    max-width: 400px;
    background: linear-gradient(135deg, #ffffff 0%, #f8fafc 100%);
    border: 1px solid #e2e8f0;
    border-left: 4px solid #F59E0B;
    border-radius: 12px;
    box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04);
    transform: translateX(450px);
    transition: all 0.4s cubic-bezier(0.175, 0.885, 0.32, 1.275);
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    backdrop-filter: blur(10px);
  `;

    const contentStyles = `
    display: flex;
    align-items: center;
    padding: 16px 20px;
    gap: 12px;
  `;

    const iconStyles = `
    flex-shrink: 0;
    width: 20px;
    height: 20px;
    display: flex;
    align-items: center;
    justify-content: center;
  `;

    const messageStyles = `
    flex: 1;
    color: #374151;
    font-size: 14px;
    font-weight: 500;
    line-height: 1.4;
    ${isArabicMode ? 'direction: rtl; text-align: right;' : ''}
  `;

    const closeStyles = `
    flex-shrink: 0;
    background: none;
    border: none;
    color: #9ca3af;
    font-size: 18px;
    font-weight: bold;
    cursor: pointer;
    width: 24px;
    height: 24px;
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    transition: all 0.2s ease;
    margin-left: 8px;
  `;

    // Apply styles to child elements
    const content = alertToast.querySelector('.search-alert-content') as HTMLElement;
    const icon = alertToast.querySelector('.search-alert-icon') as HTMLElement;
    const message = alertToast.querySelector('.search-alert-message') as HTMLElement;
    const closeBtn = alertToast.querySelector('.search-alert-close') as HTMLElement;

    if (content) content.style.cssText = contentStyles;
    if (icon) icon.style.cssText = iconStyles;
    if (message) message.style.cssText = messageStyles;
    if (closeBtn) {
      closeBtn.style.cssText = closeStyles;

      // Add hover effect for close button
      closeBtn.onmouseenter = () => {
        closeBtn.style.backgroundColor = '#f3f4f6';
        closeBtn.style.color = '#ef4444';
      };
      closeBtn.onmouseleave = () => {
        closeBtn.style.backgroundColor = 'transparent';
        closeBtn.style.color = '#9ca3af';
      };
    }

    // Add to DOM
    document.body.appendChild(alertToast);

    // Animate in
    requestAnimationFrame(() => {
      alertToast.style.transform = 'translateX(0)';
    });

    // Auto-hide after 4 seconds
    const autoHideTimer = setTimeout(() => {
      this._hideSearchAlertToast(alertToast);
    }, 4000);

    // Close button functionality
    if (closeBtn) {
      closeBtn.addEventListener('click', () => {
        clearTimeout(autoHideTimer);
        this._hideSearchAlertToast(alertToast);
      });
    }

    // Focus the appropriate search box after showing alert
    setTimeout(() => {
      const searchBoxEn = document.querySelector("input.hide-ar[type='search']") as HTMLInputElement;
      const searchBoxAr = document.querySelector("input.hide-en[type='search']") as HTMLInputElement;

      if (isArabicMode && searchBoxAr) {
        searchBoxAr.focus();
      } else if (searchBoxEn) {
        searchBoxEn.focus();
      }
    }, 500);
  }

  private _hideSearchAlertToast(alertElement: HTMLElement): void {
    alertElement.style.transform = 'translateX(450px)';
    alertElement.style.opacity = '0';

    setTimeout(() => {
      if (alertElement.parentNode) {
        alertElement.parentNode.removeChild(alertElement);
      }
    }, 400);
  }
  */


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
  //     // console.log(`[${LOG_SOURCE}] ⏱ CSS injected in ${Math.round(performance.now() - t0)}ms | length=${cssContent.length}`);
  //   } catch (error) {
  //     await LoggerService.logError(error, " Error injecting CSS file Header footer Extension");
  //     Log.error(LOG_SOURCE, new Error(`Error injecting CSS file '${libraryPath}/${fileName}': ${error}`));
  //   }
  // }

  public async refreshFooterContacts(): Promise<void> {
    if (this.footerContactsService) {
      await this.footerContactsService.refreshFooterContacts();
      Log.info(LOG_SOURCE, 'Footer contacts refreshed');
    }
  }



  // private async _renderHeaderFooter(canvasElement: HTMLElement): Promise<void> {
  //   try {
  //     // const tRender = performance.now();
  //     await this._injectCssFile("Assets/DubaiHealth/css", "styles.css");

  //     // Create header element
  //     this._headerElement = document.createElement('div');
  //     this._headerElement.className = 'custom-header-container';

  //     // Create footer element
  //     this._footerElement = document.createElement('div');
  //     this._footerElement.className = 'custom-footer-container';

  //     // Fetch content for header and footer
  //     // const tH = performance.now();
  //     const headerHtml = await this._fetchHtmlFile(
  //       this.properties.headerHtmlLibraryPath || "ExtensionCSS",
  //       this.properties.headerHtmlFileName || "new_header.html"
  //     );
  //     // console.log(`[${LOG_SOURCE}] ⏱ HTML 'header' fetched in ${Math.round(performance.now() - tH)}ms | length=${headerHtml.length}`);

  //     // const tF = performance.now();
  //     const footerHtml = await this._fetchHtmlFile(
  //       this.properties.footerHtmlLibraryPath || "ExtensionCSS",
  //       this.properties.footerHtmlFileName || "new_footer.html"
  //     );
  //     // console.log(`[${LOG_SOURCE}] ⏱ HTML 'footer' fetched in ${Math.round(performance.now() - tF)}ms | length=${footerHtml.length}`);

  //     // Set the HTML content
  //     this._headerElement.innerHTML = headerHtml;
  //     this._footerElement.innerHTML = footerHtml;

  //     // Preserve notification button if it exists (to keep Notifications extension badge)
  //     if (this._notificationButton && this._notificationButton.parentElement) {
  //       console.log('🔔 [HeaderFooter] Preserving existing notification button');
  //       // Find the new placeholder in the header
  //       const newPlaceholder = this._headerElement.querySelector('.notification')?.closest('button');
  //       if (newPlaceholder && newPlaceholder.parentElement) {
  //         // Replace the new button with the preserved one
  //         newPlaceholder.parentElement.replaceChild(this._notificationButton, newPlaceholder);
  //         console.log('✅ [HeaderFooter] Notification button preserved with existing badge');
  //       }
  //     } else {
  //       // First time - save reference to notification button
  //       const notifBtn = this._headerElement.querySelector('.notification')?.closest('button') as HTMLElement;
  //       if (notifBtn) {
  //         this._notificationButton = notifBtn;
  //         console.log('💾 [HeaderFooter] Notification button reference saved');
  //       }
  //     }

  //     // const tDom = performance.now();
  //     // Insert header at the beginning of SPCanvas
  //     canvasElement.insertBefore(this._headerElement, canvasElement.firstChild);

  //     // Append footer at the end of SPCanvas
  //     canvasElement.appendChild(this._footerElement);
  //     // console.log(`[${LOG_SOURCE}] ⏱ DOM insert took ${Math.round(performance.now() - tDom)}ms`);

  //     Log.info(LOG_SOURCE, 'Header and footer successfully injected into SPCanvas');

  //     // Inject all dynamic content
  //     // After you set the header HTML into this._topPlaceholder.domElement (new_header.html)
  //     // const tDyn = performance.now();
  //     await this._renderHeaderMenu();

  //     await this._injectStarPoints();
  //     await this._injectUserName();
  //     await this._injectPrayerTimesAndWeather();
  //     await this._injectDynamicFooterMenu();
  //     await this._injectDynamicFooterContacts();
  //     await this._injectDynamicFooterSocial();
  //     // console.log(`[${LOG_SOURCE}] ⏱ Dynamic content took ${Math.round(performance.now() - tDyn)}ms`);
  //     // console.log(`[${LOG_SOURCE}] ⏱ Render total ${Math.round(performance.now() - tRender)}ms`);

  //     // Mark as initialized to prevent re-rendering
  //     this._isInitialized = true;
  //     console.log('✅ HeaderFooter: Initialization complete, header will not be re-rendered');

  //     // Setup search redirect functionality after rendering
  //     this._setupSearchRedirect();
  //     console.log('✅ HeaderFooter: Search redirect setup complete');

  //     // Re-initialize translation buttons with retries
  //     this._setupTranslationButtons();
  //     // Retry after short delays to ensure buttons are ready
  //     setTimeout(() => this._setupTranslationButtons(), 100);
  //     setTimeout(() => this._setupTranslationButtons(), 300);
  //     console.log('✅ HeaderFooter: Translation buttons setup scheduled');

  //     // Only trigger notification extension on first render (button is now preserved)
  //     if (!this._notificationButton || !this._notificationButton.querySelector('.notificationBell')) {
  //       console.log('🔔 [HeaderFooter] First render - triggering notification extension');
  //       this._triggerNotificationExtension();
  //       setTimeout(() => this._triggerNotificationExtension(), 200);
  //       setTimeout(() => this._triggerNotificationExtension(), 500);
  //     } else {
  //       console.log('🔔 [HeaderFooter] Notification button preserved - extension already attached');
  //     }

  //   } catch (error) {
  //     await LoggerService.logError(error, "Header footer Extension");
  //     Log.error(LOG_SOURCE, new Error(`Failed to render header and footer: ${error}`));
  //   }
  // }


  private async _renderHeaderMenu(): Promise<void> {
    try {
      // console.log('[HeaderMenu] 🚀 Starting header menu rendering...');

      // Always use the English site for the menu
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const englishSiteUrl = `${tenantUrl}/English`;
      
      // console.log('[HeaderMenu] 🌐 Using English site URL:', englishSiteUrl);

      const svc = new HeaderMenuService(this.context.spHttpClient, englishSiteUrl);
      const hasDashboardPermission = await this._getDashboardPermissionCheck(englishSiteUrl);

      // console.log('[HeaderMenu] 📡 Fetching menu tree...');

      const tree = filterDashboardMenuItems(
        await svc.getMenuTree(),
        hasDashboardPermission
      );
      // console.log('[HeaderMenu] 📊 Menu tree received:', tree);
      // console.log('[HeaderMenu] 📊 Tree length:', tree.length);

      const rootDiv = this._headerElement?.querySelector('#dh-header-menu-root') as HTMLElement | null;
      // console.log('[HeaderMenu] 🎯 Looking for container #dh-header-menu-root:', rootDiv);

      if (rootDiv) {
        // console.log('[HeaderMenu] ✅ Container found, rendering menu...');
        renderHeaderMenu(tree, rootDiv);
        // console.log('[HeaderMenu] ✅ Menu rendering completed');
        // enhanceHeaderDropdowns(rootDiv);
        return;
      }

      console.warn('[HeaderMenu] ❌ No container found. Add #dh-header-menu-root element to your header HTML.');
      // console.log('[HeaderMenu] 🔍 Available elements in header:', this._headerElement?.querySelectorAll('*'));
    } catch (err) {
      await LoggerService.logError(err, "Header footer Extension");

      console.error('[HeaderMenu] ❌ Failed to render', err);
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
  private _verifyFooterAttachment(maxRetries: number = 3, delayMs: number = 50): Promise<boolean> {
    return new Promise((resolve): void => {
      let retries = 0;

      const check = (): void => {
        const isFooterAttached = this._footerElement && document.body.contains(this._footerElement);

        if (isFooterAttached) {
          if (retries > 0) {
            console.log(`✅ [HeaderFooter] Footer verified in document.body (after ${retries} retries)`);
          }
          resolve(true);
          return;
        }

        retries++;
        if (retries >= maxRetries) {
          console.warn(`⚠️ [HeaderFooter] Footer not found in document.body after ${maxRetries} retries`);
          resolve(false);
          return;
        }

        setTimeout(check, delayMs);
      };

      check();
    });
  }


  private async _injectDynamicFooterSocial(): Promise<void> {
    // Disabled - FooterSocial not loaded
    return;
    /*try {
      // Wait for footer to be attached to .SPCanvas before injecting
      const isReady = await this._verifyFooterAttachment();
      if (!isReady) {
        Log.warn(LOG_SOURCE, 'Footer not ready, skipping social links injection');
        return;
      }

      Log.info(LOG_SOURCE, 'Fetching dynamic footer social links...');
      const socialItems: IFooterSocialItem[] = await this.footerSocialService.getFooterSocialItems();
      if (socialItems && socialItems.length > 0) {
        this.footerSocialService.updateFooterSocialInDOM(socialItems);
        Log.info(LOG_SOURCE, `Successfully injected ${socialItems.length} footer social items`);
      } else {
        Log.warn(LOG_SOURCE, 'No footer social items found, keeping default social links');
      }
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      Log.error(LOG_SOURCE, new Error(`Error injecting dynamic footer social: ${error}`));
    }*/
  }

  private async _injectDynamicFooterMenu(): Promise<void> {
    // Disabled - FooterMenu not loaded
    return;
    /*try {
      // Wait for footer to be attached to .SPCanvas before injecting
      const isReady = await this._verifyFooterAttachment();
      if (!isReady) {
        Log.warn(LOG_SOURCE, 'Footer not ready, skipping footer menu injection');
        return;
      }

      Log.info(LOG_SOURCE, 'Fetching dynamic footer menu...');

      const menuItems: IFooterMenuItem[] = await this.footerMenuService.getFooterMenuItems();

      if (menuItems && menuItems.length > 0) {
        this.footerMenuService.updateFooterMenuInDOM(menuItems);
        Log.info(LOG_SOURCE, `Successfully injected ${menuItems.length} footer menu items`);
      } else {
        Log.warn(LOG_SOURCE, 'No footer menu items found, keeping default footer');
      }
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      Log.error(LOG_SOURCE, new Error(`Error injecting dynamic footer menu: ${error}`));
      // Keep the default footer menu if there's an error
    }*/
  }

  private async _injectDynamicFooterContacts(): Promise<void> {
    // Disabled - FooterContacts not loaded
    return;
    /*try {
      // Wait for footer to be attached to .SPCanvas before injecting
      const isReady = await this._verifyFooterAttachment();
      if (!isReady) {
        Log.warn(LOG_SOURCE, 'Footer not ready, skipping footer contacts injection');
        return;
      }

      Log.info(LOG_SOURCE, 'Fetching dynamic footer contacts...');

      const contactItems: IFooterContactItem[] = await this.footerContactsService.getFooterContactItems();

      if (contactItems && contactItems.length > 0) {
        this.footerContactsService.updateFooterContactsInDOM(contactItems);
        Log.info(LOG_SOURCE, `Successfully injected ${contactItems.length} footer contact items`);
      } else {
        Log.warn(LOG_SOURCE, 'No footer contact items found, keeping default contacts');
      }
    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      Log.error(LOG_SOURCE, new Error(`Error injecting dynamic footer contacts: ${error}`));
      // Keep the default footer contacts if there's an error
    }*/
  }


  public async refreshFooterMenu(): Promise<void> {
    if (this.footerMenuService) {
      await this.footerMenuService.refreshFooterMenu();
      Log.info(LOG_SOURCE, 'Footer menu refreshed');
    }
  }





  /**
   * Fetches prayer times and injects them into the header/footer
   * Inject all dynamic content (prayer times and weather)
   */
  private async _injectPrayerTimesAndWeather(): Promise<void> {
    try {
      if (!this.translationService) {
        Log.warn(LOG_SOURCE, 'Translation service not ready, skipping prayer times and weather injection');
        return;
      }

      Log.info(LOG_SOURCE, 'Fetching prayer times and weather...');

      // Fetch both prayer times and weather data
      const { prayerTimes, weather } = await this.prayerService.fetchAll();
      // console.log("🟦 WEATHER READY", weather);

      if (prayerTimes) {
        this.prayerTimes = prayerTimes;

        // Get next prayer
        const nextPrayer = this.prayerService.getNextPrayerTime(this.prayerTimes);

        // Update next prayer time in the DOM
        this._updateNextPrayerDisplay(nextPrayer);

        // Update all prayer times display
        this._updateAllPrayersDisplay();

        Log.info(LOG_SOURCE, 'Prayer times successfully injected');
      } else {
        Log.warn(LOG_SOURCE, 'Failed to fetch prayer times');
        this._displayPrayerTimesError();
      }

      if (weather) {
        // Select the element by attribute
        // const weatherEl = document.querySelector('[weather-dynamic]') as HTMLElement;

        if (weather) {
          this._updateWeatherDisplay(weather);
          Log.info(LOG_SOURCE, 'Weather successfully injected');
        }


        // Fill the dropdown values with translations
        const highEl = document.querySelector('.weather-high') as HTMLElement;
        const lowEl = document.querySelector('.weather-low') as HTMLElement;
        const windEl = document.querySelector('.weather-wind') as HTMLElement;
        const humidityEl = document.querySelector('.weather-humidity') as HTMLElement;

        if (highEl) {
          const highTemp = weather.high;
          highEl.textContent = highTemp !== undefined ? (this.translationService?.formatTemperature(highTemp) || `${highTemp}°C`) : 'N/A';
          highEl.setAttribute('dir', this.translationService?.getDirection() || 'ltr');
        }
        if (lowEl) {
          const lowTemp = weather.low;
          lowEl.textContent = lowTemp !== undefined ? (this.translationService?.formatTemperature(lowTemp) || `${lowTemp}°C`) : 'N/A';
          lowEl.setAttribute('dir', this.translationService?.getDirection() || 'ltr');
        }
        if (windEl) {
          const windSpeed = weather.windSpeed;
          windEl.textContent = windSpeed !== undefined ? (this.translationService?.formatWindSpeed(windSpeed) || `${windSpeed} km/h`) : 'N/A';
          windEl.setAttribute('dir', this.translationService?.getDirection() || 'ltr');
        }
        if (humidityEl) {
          const humidity = weather.humidity;
          humidityEl.textContent = humidity !== undefined ? (this.translationService?.formatHumidity(humidity) || `${humidity}%`) : 'N/A';
          humidityEl.setAttribute('dir', this.translationService?.getDirection() || 'ltr');
        }
      }
      else {
        Log.warn(LOG_SOURCE, 'Failed to fetch weather');
        this._displayWeatherError();
      }

    } catch (error) {
      await LoggerService.logError(error, " Error injecting prayer times and weather => Header footer Extension");

      Log.error(LOG_SOURCE, new Error(`Error injecting prayer times and weather: ${error}`));
      this._displayPrayerTimesError();
      this._displayWeatherError();
    }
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

      // Use translated condition if available, otherwise use original
      const displayCondition = weather.translatedCondition || weather.condition;
      const formattedTemperature = this.translationService?.formatTemperature(weather.temperature) || `${weather.temperature}°C`;

      // Format the main weather display with emoji and translation
      const weatherText = `${emoji} ${formattedTemperature} - ${this._capitalizeFirstLetter(displayCondition)}`;
      weatherTextEl.textContent = weatherText;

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
      console.error("❌ [DEBUG] No weather element found with [weather-dynamic] attribute");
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
   * Enhanced error display for weather
   */
  private _displayWeatherError(): void {
    const weatherTextEl = document.querySelector("[weather-dynamic]") as HTMLElement;
    if (weatherTextEl) {
      const errorMessage = this.translationService?.t('weatherUnavailable') || 'Weather unavailable';
      weatherTextEl.textContent = `🌤️ ${errorMessage}`;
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

      console.error("❌ [TEST] Direct API failed:", error);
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
   * Displays error message when prayer times can't be loaded
   */
  private _displayPrayerTimesError(): void {
    const nextPrayerEl = document.querySelector(".next-prayer-time");
    if (nextPrayerEl) {
      const errorMessage = this.translationService?.t('prayerTimesUnavailable') || 'Prayer times unavailable';
      nextPrayerEl.innerHTML = `
        <span class="prayer-error" dir="${this.translationService?.getDirection() || 'ltr'}">🕐 ${errorMessage}</span>
      `;
    }

    const allPrayersEl = document.querySelector(".all-prayer-times");
    if (allPrayersEl) {
      const errorMessage = this.translationService?.t('unableToLoadPrayerTimes') || 'Unable to load prayer times. Please try again later.';
      allPrayersEl.innerHTML = `
        <div class="prayer-error" dir="${this.translationService?.getDirection() || 'ltr'}">${errorMessage}</div>
      `;
    }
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
  //     const parentSiteUrl = `/sites/DubaiHealth`;
  //     // const cleanedLibraryPath = libraryPath.replace(/^\/|\/$/g, "");
  //     // Construct server relative URL, ensuring no trailing slash issues
  //     // const webRelativeUrl = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, "");
  //     const fileServerRelativeUrl = `${parentSiteUrl}/${libraryPath}/${fileName}`;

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

  private _getSharedAssetsBaseUrl(): string {
    return `${window.location.origin}/sites/${this._getSiteCollectionName()}/Assets/DubaiHealth`;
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
      }

      // Update star points (Rewards) Arabic link
      const arabicStarPoints = this._headerElement.querySelector('.star-points-link.hide-en') as HTMLAnchorElement;
      if (arabicStarPoints) {
        arabicStarPoints.href = `/sites/${siteCollection}/Arabic/SitePages/Rewards.aspx`;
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
    console.warn("FooterMenuService is disabled - tests cannot run");
    console.groupEnd();
    return;
    /*try {
      // Test 1: Basic API connectivity
      console.log("Test 1: Testing API connectivity...");
      await this._testApiConnectivity();

      // Test 2: Fetch menu items
      console.log("Test 2: Fetching menu items...");
      const menuItems = await this.footerMenuService.getFooterMenuItems();
      console.log(`Fetched ${menuItems.length} items`);

      // Test 3: Validate data structure
      console.log("Test 3: Validating data structure...");
      this._validateMenuItemsStructure(menuItems);

      // Test 4: Test Show field filtering
      console.log("Test 4: Testing Show field filtering...");
      await this._testShowFieldFiltering();

      // Test 5: Test Order field sorting
      console.log("Test 5: Testing Order field sorting...");
      this._testOrderSorting(menuItems);

      // Test 6: Test HTML generation
      console.log("Test 6: Testing HTML generation...");
      this._testHtmlGeneration(menuItems);

      // Test 7: Test DOM injection
      console.log("Test 7: Testing DOM injection...");
      this._testDomInjection(menuItems);

      // Test 8: Test external links
      console.log("Test 8: Testing external links handling...");
      this._testExternalLinks(menuItems);

      console.log("All tests completed!");

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      console.error("Test suite failed:", error);
    }

    console.groupEnd();*/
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

      console.log("Testing API URL:", apiUrl);

      const response = await this.context.spHttpClient.get(
        apiUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        const allItems: any[] = data.value || [];

        console.log(`Raw API Response: ${allItems.length} total items`);
        console.table(allItems);

        // Show filtering analysis
        const showTrue = allItems.filter((item: any) => item.Show === true || item.Show === 1);
        const showFalse = allItems.filter((item: any) => item.Show === false || item.Show === 0);

        console.log(`Items with Show=true: ${showTrue.length}`);
        console.log(`Items with Show=false: ${showFalse.length}`);

        // Order analysis
        const orders = allItems.map((item: any) => item.Order).sort((a: number, b: number) => a - b);
        console.log("Order values:", orders);

      } else {
        throw new Error(`API call failed: ${response.status} - ${response.statusText}`);
      }

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      console.error("API connectivity test failed:", error);
      throw error;
    }
  }

  /**
   * Validate menu items data structure
   */
  private _validateMenuItemsStructure(menuItems: IFooterMenuItem[]): void {
    console.log("Validating data structure for each item...");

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
        console.warn(`Item ${index + 1} (ID: ${item.Id}) has issues:`, issues);
      } else {
        console.log(`Item ${index + 1} (ID: ${item.Id}) is valid`);
      }

      console.log(`Item ${index + 1} details:`, {
        Id: item.Id,
        Order: item.Order,
        Show: item.Show,
        IsExternal: item.IsExternal,
        English_Title: item.English_Title,
        Arabic_Title: item.Arabic_Title,
        English_Link: item.English_Link?.substring(0, 50) + "...",
        Arabic_Link: item.Arabic_Link?.substring(0, 50) + "..."
      });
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
      // Disabled - FooterMenuService not loaded
      const filteredItems: IFooterMenuItem[] = [];
      // const filteredItems = await this.footerMenuService.getFooterMenuItems();

      console.log(`Total items in list: ${allItems.length}`);
      console.log(`Filtered items (Show=true): ${filteredItems.length}`);

      // Manual filtering check
      const manuallyFiltered = allItems.filter((item: any) => item.Show === true || item.Show === 1);

      if (manuallyFiltered.length === filteredItems.length) {
        console.log("Show field filtering is working correctly");
      } else {
        console.error("Show field filtering issue detected!");
        console.log("Manual filter result:", manuallyFiltered.length);
        console.log("Service filter result:", filteredItems.length);
      }

      // Show hidden items
      const hiddenItems = allItems.filter((item: any) => item.Show === false || item.Show === 0);
      console.log(`Hidden items (Show=false): ${hiddenItems.length}`);
      if (hiddenItems.length > 0) {
        console.log("Hidden items:", hiddenItems.map((item: any) => ({
          Id: item.Id,
          English_Title: item.English_Title,
          Show: item.Show
        })));
      }

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      console.error("Show field filtering test failed:", error);
    }
  }

  /**
   * Test Order field sorting
   */
  private _testOrderSorting(menuItems: IFooterMenuItem[]): void {
    console.log("Testing Order field sorting...");

    const orders = menuItems.map((item: IFooterMenuItem) => item.Order);
    const sortedOrders = [...orders].sort((a: number, b: number) => a - b);

    const isCorrectlySorted = JSON.stringify(orders) === JSON.stringify(sortedOrders);

    if (isCorrectlySorted) {
      console.log("Items are correctly sorted by Order field");
    } else {
      console.error("Items are NOT correctly sorted by Order field");
      console.log("Current order:", orders);
      console.log("Expected order:", sortedOrders);
    }

    // Check for duplicate orders
    const duplicates = orders.filter((order: number, index: number) => orders.indexOf(order) !== index);
    if (duplicates.length > 0) {
      console.warn("Duplicate Order values found:", Array.from(new Set(duplicates)));
    } else {
      console.log("All Order values are unique");
    }
  }

  /**
   * Test HTML generation
   */
  private _testHtmlGeneration(menuItems: IFooterMenuItem[]): void {
    console.log("Testing HTML generation...");
    console.warn("FooterMenuService is disabled - cannot test HTML generation");
    return;
    /*const html = this.footerMenuService.generateFooterMenuHtml(menuItems);
    console.log("Generated HTML length:", html.length);

    // Create a temporary div to parse the HTML
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = html;

    const liElements = tempDiv.querySelectorAll('li');
    console.log(`Generated ${liElements.length} menu items in HTML`);

    // Check each menu item
    liElements.forEach((li: Element, index: number) => {
      const enLink = li.querySelector('.hide-ar') as HTMLAnchorElement;
      const arLink = li.querySelector('.hide-en') as HTMLAnchorElement;

      if (enLink && arLink) {
        console.log(`Item ${index + 1}: Both English and Arabic links present`);
        console.log(`  EN: "${enLink.textContent}" -> ${enLink.getAttribute('href')}`);
        console.log(`  AR: "${arLink.textContent}" -> ${arLink.getAttribute('href')}`);

        // Check external links
        const hasTargetBlank = enLink.getAttribute('target') === '_blank' || arLink.getAttribute('target') === '_blank';
        const correspondingItem = menuItems[index];
        if (correspondingItem && correspondingItem.IsExternal && !hasTargetBlank) {
          console.warn(`Item ${index + 1}: Should be external but no target="_blank" found`);
        }
      } else {
        console.error(`Item ${index + 1}: Missing English or Arabic link`);
      }
    });*/
  }

  /**
   * Test DOM injection
   */
  private _testDomInjection(menuItems: IFooterMenuItem[]): void {
    console.log("Testing DOM injection...");
    console.warn("FooterMenuService is disabled - cannot test DOM injection");
    return;
    /*const footerLinksContainer = document.querySelector('.footer-links');

    if (!footerLinksContainer) {
      console.error("Footer links container not found in DOM");
      return;
    }

    console.log("Footer links container found");

    // Store original content
    const originalContent = footerLinksContainer.innerHTML;

    // Test injection
    this.footerMenuService.updateFooterMenuInDOM(menuItems);

    // Check if content changed
    const newContent = footerLinksContainer.innerHTML;

    if (newContent !== originalContent) {
      console.log("DOM content successfully updated");

      // Count new items
      const newLiElements = footerLinksContainer.querySelectorAll('li');
      console.log(`DOM now contains ${newLiElements.length} menu items`);

      if (newLiElements.length === menuItems.length) {
        console.log("DOM item count matches data count");
      } else {
        console.error("DOM item count doesn't match data count");
      }
    } else {
      console.warn("DOM content unchanged after injection");
    }*/
  }

  /**
   * Test external links handling
   */
  private _testExternalLinks(menuItems: IFooterMenuItem[]): void {
    console.log("Testing external links handling...");

    const externalItems = menuItems.filter((item: IFooterMenuItem) => item.IsExternal);
    const internalItems = menuItems.filter((item: IFooterMenuItem) => !item.IsExternal);

    console.log(`External items: ${externalItems.length}`);
    console.log(`Internal items: ${internalItems.length}`);

    // Check DOM after injection
    const footerLinks = document.querySelectorAll('.footer-links a');

    footerLinks.forEach((link: Element, index: number) => {
      const anchor = link as HTMLAnchorElement;
      const hasTargetBlank = anchor.getAttribute('target') === '_blank';
      const hasRel = anchor.getAttribute('rel');

      if (hasTargetBlank) {
        console.log(`Link ${index + 1} has target="_blank"`);
        if (hasRel && hasRel.includes('noopener')) {
          console.log(`Link ${index + 1} has security attributes`);
        } else {
          console.warn(`Link ${index + 1} missing security attributes`);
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
      console.log("Refreshing footer menu...");
      await this.refreshFooterMenu();

      console.log("Current footer menu state:");
      const footerLinks = document.querySelectorAll('.footer-links li');
      footerLinks.forEach((li: Element, index: number) => {
        const enLink = li.querySelector('.hide-ar') as HTMLAnchorElement;
        const arLink = li.querySelector('.hide-en') as HTMLAnchorElement;
        console.log(`${index + 1}. EN: "${enLink?.textContent}" | AR: "${arLink?.textContent}"`);
      });

    } catch (error) {
      await LoggerService.logError(error, "Header footer Extension");

      console.error("Debug failed:", error);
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
  //   private async _injectStarPoints(): Promise<void> {
  //     try {
  //       const userEmail = this.context.pageContext.user.email;
  //       const tenantUrl = this.context.pageContext.site.absoluteUrl; // https://neweratechnology.sharepoint.com
  //       const parentSiteUrl = `${tenantUrl}/English`;

  //       // Force fetch from English site regardless of current location
  //       // 🔁 Replace with your real tenant
  //       const apiUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('StarPoints')/items?$filter=UserEmail eq '${userEmail}'&$select=Points,Activity_Date`;

  //       const response = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
  //       const json = await response.json();

  //       interface IStarPointItem {
  //         Points?: number;
  //       }

  //       const items: IStarPointItem[] = json.value;
  //       const totalPoints: number = items.reduce((sum, item) => sum + (item.Points || 0), 0);

  //       // Update all star points elements (both English and Arabic)
  //       const starPointsElements = document.querySelectorAll(".star-points");
  //       if (starPointsElements.length > 0) {
  //         starPointsElements.forEach(el => {
  //           // Check if this is the Arabic element
  //           const isArabic = el.classList.contains('star-points-ar');

  //           // For Arabic: hide number if 0, otherwise show in Eastern Arabic digits
  //           // For English: always show the number
  //           let pointsDisplay = '';
  //           if (isArabic) {
  //             if (totalPoints > 0) {
  //               const pointsText = this._toEasternArabicDigits(totalPoints.toString());
  //               pointsDisplay = ` ${pointsText} `;
  //             }
  //             // If 0, pointsDisplay remains empty (only star icon shows)
  //           } else {
  //             // English: always show the number
  //             pointsDisplay = ` ${totalPoints.toString()} `;
  //           }

  //           el.innerHTML = `<svg width="18" height="18" viewBox="0 0 18 18" fill="none" xmlns="http://www.w3.org/2000/svg">
  // <path fill-rule="evenodd" clip-rule="evenodd" d="M9.54515 0.355137L11.8553 5.25975C11.9402 5.44501 12.1119 5.57573 12.3131 5.60826L17.4786 6.39475C17.7122 6.44004 17.9019 6.61008 17.9723 6.83728C18.0428 7.06448 17.9826 7.31202 17.8156 7.48148L14.0778 11.2992C13.9335 11.4488 13.8686 11.658 13.9029 11.8631L14.7853 17.2538C14.8334 17.4855 14.7442 17.7243 14.5559 17.8677C14.3676 18.011 14.1136 18.0335 13.9031 17.9254L9.28285 15.3803C9.10684 15.2827 8.89297 15.2827 8.71697 15.3803L4.09674 17.9254C3.88618 18.0335 3.63226 18.011 3.44394 17.8677C3.25562 17.7243 3.16638 17.4855 3.21452 17.2538L4.0969 11.8631C4.13123 11.658 4.06636 11.4488 3.92203 11.2992L0.184191 7.48148C0.0172658 7.31202 -0.0429376 7.06449 0.0275142 6.83729C0.0979661 6.6101 0.287656 6.44006 0.521173 6.39477L5.68674 5.60827C5.88793 5.57574 6.05964 5.44502 6.14455 5.25975L8.45466 0.355137C8.55008 0.139252 8.76388 -7.62939e-06 8.99991 -7.62939e-06C9.23594 -7.62939e-06 9.44974 0.139252 9.54515 0.355137Z" fill="#F6AB27"/>
  // <path fill-rule="evenodd" clip-rule="evenodd" d="M11.2934 4.06863C9.80346 4.8653 8.42764 5.85906 7.20306 7.02311C5.8979 8.27258 4.79071 9.71359 3.91961 11.2966L0.183089 7.48242C0.0161716 7.31286 -0.0438699 7.06519 0.0268687 6.83802C0.0976072 6.61084 0.287642 6.44104 0.521315 6.39622L5.6855 5.60794C5.88641 5.57457 6.0581 5.44464 6.14481 5.26035L8.45375 0.353802C8.5502 0.138549 8.76408 1.52588e-05 8.99996 1.52588e-05C9.23583 1.52588e-05 9.44971 0.138549 9.54617 0.353802L11.2934 4.06863Z" fill="#F4CD1E"/>
  // </svg>${pointsDisplay}`;
  //         });
  //       } else {
  //         console.warn("Star points placeholder not found in header");
  //       }
  //     } catch (err) {
  //       await LoggerService.logError(err, "Header footer Extension");

  //       console.error("Failed to inject star points:", err);
  //     }
  //   }

  private async _injectUserName(): Promise<void> {
    try {
      // Get the user's display name from the context
      const fullName = this.context.pageContext.user.displayName || "User";

      // Extract the first name (everything before the first space)
      const firstName = fullName.split(' ')[0];

      // Get the user's photo from SharePoint (Office 365 profile photo endpoint)
      const userEmail = this.context.pageContext.user.email;
      const photoUrl = userEmail
        ? `${this.context.pageContext.web.absoluteUrl}/_layouts/15/userphoto.aspx?size=S&accountname=${encodeURIComponent(userEmail)}`
        : `${this.context.pageContext.site.absoluteUrl}/Assets/images/user.svg`;

      // Find the element where you want to inject the name and pic
      const userNameEl = document.querySelector(".header-top-link .DynamicUsername") as HTMLElement;
      if (userNameEl) {
        const welcomeText = this.translationService?.t('welcome') || 'Welcome';
        const isArabic = this.translationService?.isArabic();

        // Find or create the username text span
        let usernameTextSpan = userNameEl.querySelector('.username-text') as HTMLElement;
        if (!usernameTextSpan) {
          usernameTextSpan = document.createElement('span');
          usernameTextSpan.className = 'username-text';
          userNameEl.appendChild(usernameTextSpan);
        }

        // Set the name text in the span
        usernameTextSpan.textContent = `${welcomeText} ${firstName}`;

        // Remove existing image container if any
        const existingImageContainer = userNameEl.querySelector('.profile-image-container');
        if (existingImageContainer) {
          existingImageContainer.remove();
        }

        // Create div container for the image
        const imageContainerDiv = document.createElement('div');
        imageContainerDiv.className = 'profile-image-container';

        // Create span wrapper for the image
        const imageWrapperSpan = document.createElement('span');
        imageWrapperSpan.className = 'profile-image-wrapper';

        // Create and append the profile image
        const profileImg = document.createElement('img');
        profileImg.src = photoUrl;
        profileImg.alt = 'Profile';
        profileImg.className = 'profile-image';

        // Build the structure: div > span > img
        imageWrapperSpan.appendChild(profileImg);
        imageContainerDiv.appendChild(imageWrapperSpan);
        userNameEl.appendChild(imageContainerDiv);

        // Set direction and margin class for Arabic
        if (isArabic) {
          userNameEl.setAttribute('dir', 'rtl');
          userNameEl.style.textAlign = 'right';
          userNameEl.classList.remove('profile-image-ltr');
          userNameEl.classList.add('profile-image-rtl');
        } else {
          userNameEl.setAttribute('dir', 'ltr');
          userNameEl.style.textAlign = 'left';
          userNameEl.classList.remove('profile-image-rtl');
          userNameEl.classList.add('profile-image-ltr');
        }
      } else {
        console.warn("User name placeholder not found in header");
      }
    } catch (err) {
      await LoggerService.logError(err, "Header footer Extension");

      console.error("Failed to inject user name and pic:", err);
    }
  }

  /**
   * Trigger the Notifications extension to re-initialize
   * by dispatching a custom event or triggering DOM changes
   */
  // private _triggerNotificationExtension(): void {
  //   const notificationIcon = document.querySelector('.notification');
  //   if (notificationIcon) {
  //     console.log('🔔 [HeaderFooter] Triggering notification extension re-initialization');

  //     // Dispatch a custom event that the Notifications extension can listen for
  //     const event = new CustomEvent('notification-bell-ready', {
  //       bubbles: true,
  //       detail: { timestamp: Date.now() }
  //     });
  //     notificationIcon.dispatchEvent(event);

  //     // Also trigger a mutation by temporarily adding/removing a class
  //     notificationIcon.classList.add('ready');
  //     setTimeout(() => {
  //       notificationIcon.classList.remove('ready');
  //     }, 10);

  //     console.log('✅ [HeaderFooter] Notification extension trigger dispatched');
  //   } else {
  //     console.warn('⚠️ [HeaderFooter] Notification icon not found');
  //   }
  // }

  // /**
  //  * Setup translation and notification button click handlers
  //  */
  // private _setupTranslationButtons(): void {
  //   const arabicButton = document.getElementById('tr-ar') as HTMLButtonElement;
  //   const englishButton = document.getElementById('tr-en') as HTMLButtonElement;
  //   const notificationButton = document.querySelector('.notification')?.closest('button') as HTMLButtonElement;

  //   // Check if already set up (using a data attribute marker)
  //   if (arabicButton && !arabicButton.dataset.listenerAttached) {
  //     arabicButton.addEventListener('click', (e) => {
  //       console.log('🌐 [Translation] Arabic button clicked!');
  //       e.preventDefault();
  //       e.stopPropagation();

  //       const currentUrl = window.location.href;
  //       if (currentUrl.toLowerCase().includes('/english')) {
  //         const newUrl = currentUrl.replace(/\/english/gi, '/Arabic');
  //         console.log('🌐 [Translation] Switching to Arabic:', newUrl);
  //         window.location.href = newUrl;
  //       } else {
  //         console.warn('🌐 [Translation] English segment not found in URL');
  //       }
  //     });
  //     arabicButton.dataset.listenerAttached = 'true';
  //     console.log('✅ [Translation] Arabic button listener attached');
  //   }

  //   if (englishButton && !englishButton.dataset.listenerAttached) {
  //     englishButton.addEventListener('click', (e) => {
  //       console.log('🌐 [Translation] English button clicked!');
  //       e.preventDefault();
  //       e.stopPropagation();

  //       const currentUrl = window.location.href;
  //       if (currentUrl.toLowerCase().includes('/arabic')) {
  //         const newUrl = currentUrl.replace(/\/arabic/gi, '/English');
  //         console.log('🌐 [Translation] Switching to English:', newUrl);
  //         window.location.href = newUrl;
  //       } else {
  //         console.warn('🌐 [Translation] Arabic segment not found in URL');
  //       }
  //     });
  //     englishButton.dataset.listenerAttached = 'true';
  //     console.log('✅ [Translation] English button listener attached');
  //   }

  //   // Notification button - let the Notifications extension handle clicks
  //   // The Notifications extension injects itself on the .notification element
  //   if (notificationButton) {
  //     console.log('✅ [Notification] Button found - Notifications extension will handle clicks');
  //   }
  // }

  // /**
  //  * Set up document-level observer to detect when SPCanvas is recreated
  //  * This is critical for handling page edits/publishes
  //  */
  // private _setupSPCanvasRecreationObserver(): void {
  //   // Clean up existing observer
  //   if (this._documentObserver) {
  //     this._documentObserver.disconnect();
  //   }

  //   this._documentObserver = new MutationObserver((mutations) => {
  //     let shouldReCheck = false;

  //     mutations.forEach((mutation) => {
  //       mutation.addedNodes.forEach((node) => {
  //         if (node.nodeType === Node.ELEMENT_NODE) {
  //           const element = node as HTMLElement;

  //           // Check if SPCanvas was added/recreated
  //           if (element.matches && element.matches('.SPCanvas')) {
  //             console.log('🔄 [HeaderFooter] SPCanvas recreated, triggering re-check');
  //             shouldReCheck = true;
  //           }

  //           // Check if any child is a SPCanvas
  //           const canvases = element.querySelectorAll?.('.SPCanvas');
  //           if (canvases && canvases.length > 0) {
  //             console.log('🔄 [HeaderFooter] SPCanvas found in added subtree, triggering re-check');
  //             shouldReCheck = true;
  //           }
  //         }
  //       });

  //       // Check if SPCanvas was removed (indicates page edit mode or reconstruction)
  //       mutation.removedNodes.forEach((node) => {
  //         if (node.nodeType === Node.ELEMENT_NODE) {
  //           const element = node as HTMLElement;

  //           if (element.matches && element.matches('.SPCanvas')) {
  //             console.log('🔄 [HeaderFooter] SPCanvas removed, will re-check when it returns');
  //             // Don't set shouldReCheck here, wait for it to be added back
  //           }
  //         }
  //       });
  //     });

  //     if (shouldReCheck) {
  //       // Use a shorter timeout to allow SharePoint to finish its DOM updates
  //       setTimeout(() => {
  //         console.log('🔄 [HeaderFooter] Re-checking header/footer after SPCanvas recreation');
  //         this._checkForSPCanvas();
  //       }, 200);
  //     }
  //   });

  //   // Observe the entire document body for SPCanvas changes
  //   this._documentObserver.observe(document.body, {
  //     childList: true,
  //     subtree: true,
  //     attributes: false,
  //     characterData: false
  //   });

  //   console.log('✅ [HeaderFooter] Document-level observer started for SPCanvas recreation');
  // }

  protected onDispose(): void {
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
  }

}
