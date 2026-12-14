// import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { SPComponentLoader } from '@microsoft/sp-loader';
import * as ReactDOM from 'react-dom';
import { SideNavBurgerButtonService } from './services/SideNavBurgerButtonService';
import { SideMenuService } from './services/SideMenuService';
import { normalizeUrlSlashes } from './services/LinkUtils';
import './SideNavBurgerButton.css';
import PolicyHubNavigation, { PolicyHubSettings } from './PolicyHubNavigation';

// const LOG_SOURCE: string = 'SideNavApplicationCustomizer';

export interface ISideNavApplicationCustomizerProperties extends PolicyHubSettings {
  // Add any properties if needed
}

export default class SideNavApplicationCustomizer
  extends BaseApplicationCustomizer<ISideNavApplicationCustomizerProperties> {

  private _burgerService: SideNavBurgerButtonService | undefined;
  private _originalPushState?: History['pushState'];
  private _originalReplaceState?: History['replaceState'];
  private _popStateHandler?: () => void;
  private _applyScheduledTimeoutId?: number;
  private _isApplying: boolean = false;
  private _lastAppliedHref?: string;

  private policyNavigation?: PolicyHubNavigation;

  public async onInit(): Promise<void> {
    const settings = this.properties;
    if (settings.policyHub !== false) {
      const navigation = new PolicyHubNavigation(this.context, settings, this);
      navigation.prepareLayout();
      if (settings.policyHub === true || await navigation.detectTemplate()) {
        if (!this.isDisposed) {
          this.policyNavigation = navigation;
          navigation.start();
        } else {
          navigation.restoreAppBar();
        }
        return;
      }
      navigation.restoreAppBar();
      if (this.isDisposed) return;
    }
    // Log.info(LOG_SOURCE, '✅ SideNav extension initialized');
    // console.log('[SideNav] ✅ Extension onInit called');

    // from taher side
    this.addEventforallListTabPanels();
    this.addEventForMoreViewsButton();
    this._hideNDevelopmentApprovedITemsView();

    this._installGlobalNavigationGuard();

    // Load Workspace.css for workspace pages (after styles.css to ensure it overrides)
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const href = normalizeUrlSlashes(window.location.pathname).toLowerCase();

    if (this._isWorkspacePage(href)) {
      this._loadWorkspaceCss(tenantUrl);
    }

    // Apply for current page
    this._applyForCurrentPage().catch(error => {
      // console.error('[SideNav] ❌ Failed to initialize burger menu', error);
    });

    // Hook into SharePoint navigation events
    this.context.application.navigatedEvent.add(this, this._applyForCurrentPage);

    return Promise.resolve();
  }

  private _installGlobalNavigationGuard(): void {
    if (typeof window === 'undefined') {
      return;
    }

    if (!this._originalPushState) {
      this._originalPushState = window.history.pushState.bind(window.history);
    }
    if (!this._originalReplaceState) {
      this._originalReplaceState = window.history.replaceState.bind(window.history);
    }

    const forceCleanup = (): void => {
      this._forceCloseOverlayArtifacts();
      this._scheduleApplyForCurrentPage();
    };

    window.history.pushState = ((...args: Parameters<History['pushState']>) => {
      const ret = (this._originalPushState as History['pushState'])(...args);
      forceCleanup();
      return ret;
    }) as History['pushState'];

    window.history.replaceState = ((...args: Parameters<History['replaceState']>) => {
      const ret = (this._originalReplaceState as History['replaceState'])(...args);
      forceCleanup();
      return ret;
    }) as History['replaceState'];

    if (this._popStateHandler) {
      window.removeEventListener('popstate', this._popStateHandler);
    }
    this._popStateHandler = () => forceCleanup();
    window.addEventListener('popstate', this._popStateHandler);
  }

  private _scheduleApplyForCurrentPage(): void {
    if (this._applyScheduledTimeoutId) {
      window.clearTimeout(this._applyScheduledTimeoutId);
    }

    // Debounce re-application to avoid double-firing alongside SharePoint navigatedEvent.
    this._applyScheduledTimeoutId = window.setTimeout(() => {
      this._applyScheduledTimeoutId = undefined;
      this._applyForCurrentPage().catch(() => {
        // ignore
      });
    }, 50);
  }

  private _forceCloseOverlayArtifacts(): void {
    try {
      // 1. Unmount React from the container (triggers componentWillUnmount)
      const reactContainer = document.getElementById('dh-sidenav-react-container');
      if (reactContainer) {
        try { ReactDOM.unmountComponentAtNode(reactContainer); } catch (_e) { /* ignore */ }
        if (reactContainer.parentElement) {
          reactContainer.parentElement.removeChild(reactContainer);
        }
      }

      // 2. The overlay uses createPortal(... , document.body), so the visible
      //    overlay DOM lives directly on <body>, NOT inside #dh-sidenav-react-container.
      //    Remove ALL portaled overlay elements.
      document.querySelectorAll('.dh-sidenav-overlay-container').forEach(el => {
        if (el.parentElement) {
          el.parentElement.removeChild(el);
        }
      });

      // 3. Also remove any backdrop that might be lingering
      document.querySelectorAll('.dh-sidenav-backdrop').forEach(el => {
        if (el.parentElement) {
          el.parentElement.removeChild(el);
        }
      });

      // 4. Restore scroll
      document.body.style.overflow = '';
      document.body.classList.remove('sidenav-open');

      // 5. Reset burger state (button is static from header HTML)
      const burgerButton = document.getElementById('dh-sidenav-burger-button');
      if (burgerButton) {
        burgerButton.classList.remove('active');
        burgerButton.setAttribute('aria-expanded', 'false');
      }
    } catch (e) {
      // ignore
    }
  }

  private _loadWorkspaceCss(tenantUrl: string): void {
    // Wait for styles.css to be loaded first, then load Workspace.css to ensure it overrides
    const checkAndLoad = (): void => {
      // Check if Workspace.css is already loaded
      const workspaceCssLink = document.querySelector('link[href*="Workspace.css"]') as HTMLLinkElement | null;
      if (workspaceCssLink) {
        // console.log('[SideNav] 📦 Workspace.css already loaded');
        return;
      }

      // Find styles.css link element
      const stylesCssLink = document.querySelector('link[href*="styles.css"]') as HTMLLinkElement | null;

      // If styles.css exists, insert Workspace.css right after it to ensure proper cascade order
      if (stylesCssLink) {
        const workspaceUrl = `${tenantUrl}/Assets/DubaiHealth/css/Workspace.css`;
        const link = document.createElement('link');
        link.rel = 'stylesheet';
        link.href = workspaceUrl;
        link.type = 'text/css';

        // Insert after styles.css to ensure Workspace.css overrides
        if (stylesCssLink.nextSibling) {
          stylesCssLink.parentNode?.insertBefore(link, stylesCssLink.nextSibling);
        } else {
          stylesCssLink.parentNode?.appendChild(link);
        }

        // console.log('[SideNav] 📦 Workspace.css loaded after styles.css (will override)');

        // Verify the order after a short delay
        setTimeout(() => this._verifyCssOrder(), 500);
      } else if (document.readyState === 'complete') {
        // If styles.css not found but page is complete, load normally
        SPComponentLoader.loadCss(`${tenantUrl}/Assets/DubaiHealth/css/Workspace.css`);
        // console.log('[SideNav] 📦 Workspace.css loaded (styles.css not found)');
      } else {
        // Wait a bit more for styles.css to load
        setTimeout(checkAndLoad, 100);
      }
    };

    // Start checking after a small delay to ensure other CSS has started loading
    setTimeout(checkAndLoad, 200);
  }

  private _verifyCssOrder(): void {
    const allLinks = Array.from(document.querySelectorAll('link[rel="stylesheet"]')) as HTMLLinkElement[];
    const stylesIndex = allLinks.findIndex(link => link.href.includes('styles.css'));
    const workspaceIndex = allLinks.findIndex(link => link.href.includes('Workspace.css'));

    if (stylesIndex !== -1 && workspaceIndex !== -1) {
      if (workspaceIndex > stylesIndex) {
        // console.log('[SideNav] ✅ VERIFIED: Workspace.css is after styles.css (order is correct)');
        // console.log(`[SideNav] 📊 CSS Order: styles.css at index ${stylesIndex}, Workspace.css at index ${workspaceIndex}`);
      } else {
        // console.warn('[SideNav] ⚠️ WARNING: Workspace.css is before styles.css (may not override correctly)');
        // console.log(`[SideNav] 📊 CSS Order: styles.css at index ${stylesIndex}, Workspace.css at index ${workspaceIndex}`);
      }
    } else {
      // console.log('[SideNav] 📊 CSS Verification: styles.css found:', stylesIndex !== -1, 'Workspace.css found:', workspaceIndex !== -1);
    }
  }

  private _applyForCurrentPage = async (): Promise<void> => {
    const hrefFull = normalizeUrlSlashes(window.location.pathname).split('#')[0];
    const href = hrefFull.toLowerCase();

    // Deduplicate/re-entrancy guard: History hooks + navigatedEvent can fire together.
    if (this._isApplying && this._lastAppliedHref === href) {
      return;
    }
    this._isApplying = true;
    this._lastAppliedHref = href;

    try {
      // console.log('[SideNav] 🔄 _applyForCurrentPage called for:', href);
      // console.log('[SideNav] 🌐 Current URL:', window.location.href);
      // console.log('[SideNav] 🌐 Web URL:', this.context.pageContext.web.absoluteUrl);

      // Hard guarantee: if an overlay survived for any reason, remove it before re-initializing.
      this._forceCloseOverlayArtifacts();

      // Always close menu on navigation (in case it was open from previous page)
      this._disposeBurgerService();

      // Dynamically detect if we're on a workspace page or root home
      const isWorkspaceTarget = this._isWorkspacePage(href);
      const isRootHomeTarget = this._isRootSitePage(href);
      // console.log('[SideNav] 🔍 Target page check result:', { isWorkspaceTarget, isRootHomeTarget, isTarget: true });

      // Ensure Workspace.css is only applied for workspace pages
      if (isWorkspaceTarget) {
        this._loadWorkspaceCss(this.context.pageContext.site.absoluteUrl);
      } else if (isRootHomeTarget) {
        const workspaceCssLink = document.querySelector('link[href*="Workspace.css"]') as HTMLLinkElement | null;
        if (workspaceCssLink) {
          workspaceCssLink.remove();
        }
      }

      if (isRootHomeTarget) {
        document.body.classList.add('dh-sidenav-root-home');
      } else {
        document.body.classList.remove('dh-sidenav-root-home');
      }

      // console.log('[SideNav] ✅ Target page detected:', { href, isWorkspaceTarget, isRootHomeTarget });
      // const isArabic = href.includes('/arabic/');
      // console.log('[SideNav] 🌐 Is Arabic site:', isArabic);

      const isSiteContentsTarget = this._isSiteContentsPage(href);

      await this._waitForDOMReady();
      const headerElement = await this._waitForHeaderElement();
      if (!headerElement) {
        // console.warn('[SideNav] ⚠️ Header element not found, cannot initialize burger button');
        return;
      }

      // console.log('[SideNav] 📍 Header element found, initializing burger service');

      // IMPORTANT: During SPA navigation, SPFx pageContext.web.absoluteUrl can lag behind
      // window.location. Derive the current web URL from the URL path so we fetch the correct
      // workspace/root menu immediately.
      const normalizedPathname = normalizeUrlSlashes(window.location.pathname);
      const derivedWebUrlMatch = normalizedPathname.match(/^(.*)\/(sitepages)\//i);
      const derivedWebUrl = derivedWebUrlMatch ? `${window.location.origin}${derivedWebUrlMatch[1]}` : this.context.pageContext.web.absoluteUrl;
      const currentWebUrl = derivedWebUrl.replace(/\/$/, '');

      // Initialize burger service
      this._burgerService = new SideNavBurgerButtonService();

      // On Site Contents pages, use SharePoint's built-in left navigation DOM (Edit navigation supported).
      this._burgerService.setUseSharePointLeftNavMode(isSiteContentsTarget);

      // Workspace pages use Side Menu list; root home pages do NOT
      if (isWorkspaceTarget) {
        const englishSiteUrl = currentWebUrl.replace(/\/Arabic\//i, '/English/');
        // console.log('[SideNav] 📍 Using English site for Side Menu data:', englishSiteUrl);
        const menuService = new SideMenuService({
          spHttpClient: this.context.spHttpClient,
          siteUrl: englishSiteUrl
        });
        this._burgerService.setMenuService(menuService);
      }

      this._burgerService.setRootHomeMode(isRootHomeTarget);

      const langRootMatch = currentWebUrl.match(/^(.*\/)(English|Arabic)(\/|$)/i);
      const langRootUrl = (langRootMatch ? `${langRootMatch[1]}${langRootMatch[2]}` : this.context.pageContext.site.absoluteUrl).replace(/\/$/, '');
      const rootEnglishUrl = langRootUrl.replace(/\/Arabic$/i, '/English').replace(/\/$/, '');

      const workspaceTitle = isWorkspaceTarget ? this.context.pageContext.web.title : undefined;
      const workspaceWebUrl = isWorkspaceTarget ? currentWebUrl : undefined;
      const workspaceUrl = workspaceWebUrl ? `${workspaceWebUrl}/SitePages/Home.aspx` : undefined;
      this._burgerService.setHeaderMenuContext({
        spHttpClient: this.context.spHttpClient,
        rootEnglishUrl,
        workspaceTitle,
        workspaceUrl
      });
      this._burgerService.initialize(headerElement);
    } finally {
      this._isApplying = false;
    }
  };

  private _isSiteContentsPage(href: string): boolean {
    // Modern Site Contents commonly: /_layouts/15/viewlsts.aspx
    // Some tenants may have /SiteContents.aspx or /sitecontents.
    // Also treat list/library view pages under Site Contents as Site Contents targets
    // so we use SharePoint's native left nav DOM (Edit navigation supported).
    // Examples:
    //   /English/Lists/News/Pending.aspx
    //   /English/Lists/News/Pending%20Items.aspx?viewid=...
    //   /English/Shared%20Documents/Forms/AllItems.aspx
    const path = (href || '').split('?')[0].split('#')[0];
    const isSitePages = /\/sitepages\//i.test(path);
    if (isSitePages) {
      return false;
    }

    const isModernSiteContents =
      path.includes('/_layouts/15/viewlsts.aspx') ||
      path.includes('/viewlsts.aspx') ||
      path.includes('/sitecontents');

    const isListViewOrFormPage = /\/lists\/[^/]+\/[^/]+\.aspx$/i.test(path);
    const isLibraryFormsPage = /\/forms\/[^/]+\.aspx$/i.test(path);

    return isModernSiteContents || isListViewOrFormPage || isLibraryFormsPage;
  }

  private _isRootSitePage(href: string): boolean {
    // Matches any root site page only:
    // /sites/<tenant>/<English|Arabic>/SitePages/<Page>.aspx
    // (Workspace pages have an extra segment after English/Arabic and are handled by _isWorkspacePage)
    const rootSitePatternEn = /\/english\/sitepages\/[^/]+\.aspx$/i;
    const rootSitePatternAr = /\/arabic\/sitepages\/[^/]+\.aspx$/i;
    return rootSitePatternEn.test(href) || rootSitePatternAr.test(href);
  }

  private _waitForDOMReady(): Promise<void> {
    return new Promise(resolve => {
      if (document.readyState === 'complete') {
        // Add a small delay to ensure all scripts have run
        setTimeout(resolve, 200);
        return;
      }

      const checkReady = (): void => {
        if (document.readyState === 'complete') {
          setTimeout(resolve, 200);
        } else {
          setTimeout(checkReady, 50);
        }
      };

      checkReady();
    });
  }

  private async _waitForHeaderElement(): Promise<HTMLElement | null> {
    const selectors = [
      '.custom-header-container',
      '#dh-header-menu-root',
      '.od-SuiteNav-navigation',
      '.sp-App-bodyHeader',
      'header'
    ];

    const maxAttempts = 40;
    for (let attempt = 0; attempt < maxAttempts; attempt++) {
      for (const selector of selectors) {
        const el = document.querySelector(selector) as HTMLElement | null;
        if (el) {
          if (selector === '#dh-header-menu-root') {
            return el.parentElement as HTMLElement;
          }
          return el;
        }
      }
      await this._delay(250);
    }

    return null;
  }

  private _disposeBurgerService(): void {
    if (this._burgerService) {
      this._burgerService.dispose();
      this._burgerService = undefined;
    }
  }

  private _isWorkspacePage(href: string): boolean {
    // Updated pattern to support nested paths (e.g., /english/admin/Cases/sitepages/)
    // Matches: /english/.../sitepages/ where ... can be one or more path segments
    // More explicit pattern: /english/ followed by at least one segment, then /sitepages/
    const englishWorkspacePattern = /\/english\/[^/]+(\/[^/]+)*\/sitepages\//i;
    const arabicWorkspacePattern = /\/arabic\/[^/]+(\/[^/]+)*\/sitepages\//i;
    const englishMatch = englishWorkspacePattern.test(href);
    const arabicMatch = arabicWorkspacePattern.test(href);
    const result = englishMatch || arabicMatch;
    // console.log('[SideNav] 🔍 _isWorkspacePage check:', {
    //   href,
    //   englishMatch,
    //   arabicMatch,
    //   result
    // });
    return result;
  }

  private _delay(ms: number): Promise<void> {
    return new Promise(resolve => setTimeout(resolve, ms));
  }


  // from taher side
  private _hideNDevelopmentApprovedITemsView(): void {

    // console.log("from hideNDevelopmentApprovedITemsView");
    const button = document.querySelector('button[title="NDevelopment Approved Items"]') as HTMLElement | null;

    // console.log("button", button);
    button?.remove();

  }

  // from taher side
  private addEventForMoreViewsButton(): void {
    // console.log("add addtional click event to More details button");
    const moreDetailsButton = document.querySelector('button[title="More views"]') as HTMLElement | null;
    if (moreDetailsButton) {
      moreDetailsButton.addEventListener('click', () => {
        // console.log("in more views");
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

  // from taher side
  private addEventforallListTabPanels(): void {

    const buttons: NodeListOf<HTMLButtonElement> =
      document.querySelectorAll('button[aria-controls="listTabPanel"]');

    buttons.forEach((button: HTMLButtonElement) => {
      button.addEventListener('click', (event: MouseEvent) => {
        // const target = event.currentTarget as HTMLButtonElement;

        // console.log('Clicked tab:', target.textContent?.trim());
        // ✅ add your custom logic here

        this._hideNDevelopmentApprovedITemsView();
      });
    });

  }

  protected onDispose(): void {
    this.policyNavigation?.dispose();
    this._disposeBurgerService();
    // Log.info(LOG_SOURCE, 'SideNav extension disposed');
    // console.log('[SideNav] 🗑️ Extension disposed');
  }
}
