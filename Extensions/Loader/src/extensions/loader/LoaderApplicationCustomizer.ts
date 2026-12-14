import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';

import * as strings from 'LoaderApplicationCustomizerStrings';

const LOG_SOURCE: string = 'LoaderApplicationCustomizer';

type IDahcLoaderWindow = Window & {
  __dahcLoaderVisible?: boolean;
};

/**
 * Simple loader configuration
 */
export interface ILoaderApplicationCustomizerProperties {
  enabled: boolean;
  minDisplayTime: number;
  maxDisplayTime: number;
  readySelector?: string;
  postReadyDelay?: number;
  readyPollInterval?: number;
}

/**
 * Simple Dynamic Loader - Works only on SitePages
 */
export default class LoaderApplicationCustomizer
  extends BaseApplicationCustomizer<ILoaderApplicationCustomizerProperties> {

  private _loaderElement: HTMLElement | undefined;
  private _isLoading: boolean = false;
  private _minDisplayTimer: number | undefined;
  private _maxDisplayTimer: number | undefined;
  private _readyCheckInterval: number | undefined;
  private _postReadyDelayTimer: number | undefined;
  private _canHide: boolean = false;
  private _pageLoaded: boolean = false;
  private _readyMatchStreak: number = 0;

  private readonly _requiredReadyMatchStreak: number = 3;

  private _markLoaderVisible(isVisible: boolean): void {
    (window as IDahcLoaderWindow).__dahcLoaderVisible = isVisible;
  }

  private _notifyLoaderHidden(): void {
    window.dispatchEvent(new CustomEvent('dahc:loader:hidden'));
  }

  private _trace(_eventName: string, _extra?: Record<string, unknown>, _level: 'log' | 'warn' = 'log'): void {
    // Tracing is disabled; keep the hook so lifecycle call sites stay unchanged.
  }

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    try {
      // Check if loader is enabled (default: true)
      const enabled = this.properties?.enabled !== false;
      if (!enabled) {
        Log.info(LOG_SOURCE, 'Loader is disabled');
        return Promise.resolve();
      }


      // Check if current page should show loader
      if (!this._shouldShowLoader()) {
        Log.info(LOG_SOURCE, 'Loader not applicable for current page');
        return Promise.resolve();
      }

      // Show loader IMMEDIATELY - first thing on page
      this._showLoaderImmediately();

    } catch (error) {
      const normalizedError = error instanceof Error ? error : new Error(String(error));
      Log.error(LOG_SOURCE, normalizedError);
    }

    return Promise.resolve();
  }


  /**
   * Determine if loader should be shown on current page
   */
  private _shouldShowLoader(): boolean {
    const currentUrl = window.location.pathname.toLowerCase();
    
    Log.info(LOG_SOURCE, `Checking loader applicability for: ${currentUrl}`);

    // Check if it's a SitePage
    if (!this._isSitePage(currentUrl)) {
      Log.info(LOG_SOURCE, 'Not a SitePage - loader disabled');
      return false;
    }

    // Check for admin pages (additional safety)
    if (this._isAdminPage(currentUrl)) {
      Log.info(LOG_SOURCE, 'Admin page detected - loader disabled');
      return false;
    }

    Log.info(LOG_SOURCE, 'Loader is applicable for current page');
    return true;
  }

  /**
   * Check if current page is a SitePage
   */
  private _isSitePage(url: string): boolean {
    // SitePages typically have /SitePages/ in the URL
    const isSitePage = url.includes('/sitepages/') && !url.includes('/_layouts/');
    
    // Additional checks for MDS (Minimal Download Strategy)
    const isMdsSitePage = url.includes('/_layouts/15/start.aspx#') && 
                         (url.includes('/sitepages/') || url.includes('sitepages'));
    
    return isSitePage || isMdsSitePage;
  }

  /**
   * Check if current page is an admin page
   */
  private _isAdminPage(url: string): boolean {
    const adminPatterns = [
      '/_layouts/',
      '/_admin/',
      '/_catalogs/',
      '/lists/',
      '/sitecontents.aspx',
      '/settings.aspx',
      '/permissions.aspx',
      '/users.aspx',
      '/groups.aspx',
      '/webpartpage.aspx',
      '/viewlsts.aspx',
      '/recyclebin.aspx',
      '/search.aspx'
    ];

    return adminPatterns.some(pattern => url.includes(pattern));
  }

  /**
   * Show loader immediately - first thing on page
   */
  private _showLoaderImmediately(): void {
    // Avoid duplicate overlays when onInit is invoked more than once.
    const existingLoaders = document.querySelectorAll('#dahc-simple-loader');
    existingLoaders.forEach((node) => {
      if (node.parentNode) {
        node.parentNode.removeChild(node);
      }
    });

    if (this._isLoading) {
      this._cleanup();
    }

    this._markLoaderVisible(true);
    this._isLoading = true;

    // Create and show loader instantly
    this._loaderElement = this._createLoaderElement();
    
    // Add to page immediately
    document.body.appendChild(this._loaderElement);
    
    // Show loader with NO fade-in delay - instant visibility
    const overlay = this._loaderElement.querySelector('.dahc-loader-overlay') as HTMLElement;
    if (overlay) {
      overlay.style.opacity = '1';
    }

    this._trace('loader_shown');
    
    // Set up event listeners
    this._setupEventListeners();
    
    // Set up timers and monitoring
    this._setupTimers();
    this._monitorPageLoad();
    
    Log.info(LOG_SOURCE, 'Loader shown immediately - first thing on page');
  }

  /**
   * Create the simple loader HTML element
   */
  private _createLoaderElement(): HTMLElement {
    const loader = document.createElement('div');
    loader.id = 'dahc-simple-loader';
    loader.innerHTML = `
      <div class="dahc-loader-overlay" style="
        position: fixed;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background-color: #ffffff;
        z-index: 9999;
        display: flex;
        justify-content: center;
        align-items: center;
        opacity: 1;
        transition: opacity 0.3s ease-in-out;
      ">
        <div class="dahc-spinner" style="
          width: 60px;
          height: 60px;
          border: 4px solid #ECF2F5;
          border-top: 4px solid #002F70;
          border-radius: 50%;
          animation: dahc-spin 1s linear infinite;
        "></div>
      </div>
      <style>
        @keyframes dahc-spin {
          0% { transform: rotate(0deg); }
          100% { transform: rotate(360deg); }
        }
      </style>
    `;
    
    return loader;
  }

  /**
   * Set up timers for minimum and maximum display time
   */
  private _setupTimers(): void {
    const minTime = this.properties?.minDisplayTime || 3000;
    const maxTime = this.properties?.maxDisplayTime || 7000;
    
    // Minimum display time
    this._minDisplayTimer = setTimeout(() => {
      this._canHide = true;
      this._trace('min_display_elapsed');
      this._checkHideLoader();
    }, minTime);
    
    // Maximum display time: remove loader no matter what
    this._maxDisplayTimer = setTimeout(() => {
      this._trace('max_display_timeout_fired', {
        action: 'remove_loader_immediately'
      }, 'warn');
      this._forceHideLoader();
    }, maxTime);
  }

  /**
   * Page is considered ready only when both header and page canvas content are present.
   */
  private _isPageVisiblyReady(): boolean {
    const readySelector = this.properties?.readySelector || '.custom-header-container';
    const customReady = !!document.querySelector(readySelector);

    const contentSelectors = [
      '#spPageCanvasContent .CanvasZone',  // standard modern SP
      '.SPCanvas .CanvasZone',             // subsites / hub pages
      '[data-automation-id="CanvasZone"]', // layout-agnostic fallback
    ];
    const contentReady = contentSelectors.some((selector) => !!document.querySelector(selector));

    return customReady && contentReady;
  }

  /**
   * Force hide loader (maxDisplayTime reached)
   */
  private _forceHideLoader(): void {
    const readySelector = this.properties?.readySelector || '.custom-header-container';
    const readySelectorMatches = document.querySelectorAll(readySelector).length;
    const customHeaderContainerMatches = document.querySelectorAll('.custom-header-container').length;

    Log.warn(LOG_SOURCE, 'Force hiding loader due to maxDisplayTime');
    this._trace('max_display_timeout_removal_started', {
      readySelectorMismatchLikely: readySelectorMatches === 0 && customHeaderContainerMatches > 0,
      likelyCause: readySelectorMatches === 0 && customHeaderContainerMatches > 0
        ? 'Configured/default ready selector is not matching rendered header HTML'
        : 'Page did not satisfy loader readiness before maxDisplayTime'
    }, 'warn');

    // Remove any orphan loader overlays that may have been injected by a previous init.
    // Do this directly instead of using the normal fade-out path because maxDisplayTime
    // must remove the loader immediately, regardless of page state.
    const existingLoaders = document.querySelectorAll('#dahc-simple-loader');
    existingLoaders.forEach((node) => {
      if (node.parentNode) {
        node.parentNode.removeChild(node);
      }
    });

    this._trace('max_display_timeout_dom_nodes_removed', {
      remainingLoaderMatches: document.querySelectorAll('#dahc-simple-loader').length
    }, 'warn');

    this._loaderElement = undefined;
    this._cleanup();
  }

  /**
   * Monitor page load completion
   */
  private _monitorPageLoad(): void {
    const readySelector = this.properties?.readySelector || '.custom-header-container';
    const pollInterval = this.properties?.readyPollInterval || 150;
    const postReadyDelay = this.properties?.postReadyDelay ?? 1000;

    // Clear any previous interval before creating a new one.
    if (this._readyCheckInterval) {
      clearInterval(this._readyCheckInterval);
      this._readyCheckInterval = undefined;
    }

    // Keep load listener for diagnostics only; readiness is gated by concrete DOM signals.
    const onWindowLoad = (): void => {
      Log.info(LOG_SOURCE, 'window.load fired while waiting for loader readiness');
      window.removeEventListener('load', onWindowLoad);
    };

    if (document.readyState !== 'complete') {
      window.addEventListener('load', onWindowLoad);
    }

    this._readyCheckInterval = window.setInterval(() => {
      // Only hide when the actual custom header extension has rendered.
      // Do NOT use #SPPageChrome or readyState here — SharePoint SSR injects those
      // elements in the initial server-rendered HTML before any JS runs, so they
      // appear within the first poll and cause a false-positive ready signal.
      const pageReady = this._isPageVisiblyReady();

      if (!pageReady) {
        this._readyMatchStreak = 0;
        return;
      }

      this._readyMatchStreak += 1;
      if (this._readyMatchStreak < this._requiredReadyMatchStreak) {
        return;
      }

      if (this._readyCheckInterval) {
        clearInterval(this._readyCheckInterval);
        this._readyCheckInterval = undefined;
      }

      window.removeEventListener('load', onWindowLoad);

      this._trace('page_ready_detected', {
        readyMatchStreak: this._readyMatchStreak,
        postReadyDelay
      });

      if (!this._pageLoaded) {
        this._postReadyDelayTimer = window.setTimeout(() => {
          this._onPageLoaded();
        }, postReadyDelay);
      }
    }, pollInterval);

    Log.info(LOG_SOURCE, `Monitoring loader readiness using selector: ${readySelector}`);
  }

  /**
   * Handle page load completion
   */
  private _onPageLoaded(): void {
    if (this._pageLoaded) {
      return;
    }

    this._pageLoaded = true;
    
    // Check if we can hide
    this._checkHideLoader();
    
    Log.info(LOG_SOURCE, 'Page loaded');
  }

  /**
   * Check if loader can be hidden
   */
  private _checkHideLoader(): void {
    if (this._canHide && this._pageLoaded) {
      this._hideLoader();
    }
  }

  /**
   * Hide the loader
   */
  private _hideLoader(): void {
    if (!this._isLoading) return;

    this._trace('hide_loader_called');
    
    const overlay = this._loaderElement?.querySelector('.dahc-loader-overlay') as HTMLElement;
    if (overlay) {
      overlay.style.opacity = '0';
      
      // Remove element after fade-out
      setTimeout(() => {
        this._cleanup();
      }, 300);
      return;
    }

    // If overlay is missing for any reason, still force cleanup.
    this._cleanup();
    
    Log.info(LOG_SOURCE, 'Loader hidden');
  }

  /**
   * Set up event listeners
   */
  private _setupEventListeners(): void {
    // NOTE: We deliberately do NOT listen to beforeunload here.
    // On hard reload, beforeunload fires before the page navigates away and would
    // call _cleanup(), removing the loader mid-load and leaving a blank page.
    // The browser handles DOM cleanup on navigation automatically.
  }

  /**
   * Clean up resources
   */
  private _cleanup(): void {
    this._trace('cleanup_started');

    this._isLoading = false;
    this._canHide = false;
    this._pageLoaded = false;
    this._readyMatchStreak = 0;
    
    // Clear timers
    if (this._minDisplayTimer) {
      clearTimeout(this._minDisplayTimer);
      this._minDisplayTimer = undefined;
    }
    
    if (this._maxDisplayTimer) {
      clearTimeout(this._maxDisplayTimer);
      this._maxDisplayTimer = undefined;
    }

    if (this._readyCheckInterval) {
      clearInterval(this._readyCheckInterval);
      this._readyCheckInterval = undefined;
    }

    if (this._postReadyDelayTimer) {
      clearTimeout(this._postReadyDelayTimer);
      this._postReadyDelayTimer = undefined;
    }
    
    // Remove loader element
    if (this._loaderElement && this._loaderElement.parentNode) {
      this._loaderElement.parentNode.removeChild(this._loaderElement);
      this._loaderElement = undefined;
    }

    this._markLoaderVisible(false);
    this._notifyLoaderHidden();
    this._trace('cleanup_completed');
    
    Log.info(LOG_SOURCE, 'Loader cleaned up');
  }
}
