// import { Log } from '@microsoft/sp-core-library';
import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { SPHttpClient } from '@microsoft/sp-http';
import SideNavOverlay from '../components/SideNavOverlay';
import { SideMenuService, ISideMenuItem } from './SideMenuService';
import { HeaderMenuSideNavService, IHeaderMenuNode } from './HeaderMenuSideNavService';
import { normalizeUrlSlashes } from './LinkUtils';

// const LOG_SOURCE: string = 'SideNavBurgerButtonService';

/**
 * Service to manage the burger button for toggling side navigation
 * This service injects a burger button into the header and renders a React overlay
 * for the side navigation panel
 */
export class SideNavBurgerButtonService {
  private _burgerButton: HTMLElement | null = null;
  private _reactContainer: HTMLElement | null = null;
  private _isInitialized: boolean = false;
  private _isNavOpen: boolean = false;
  private _didCreateBurgerButton: boolean = false;
  private _headerElement: HTMLElement | null = null;
  private _headerObserver?: MutationObserver;
  private _navLinkCloseHandler?: (event: MouseEvent) => void;
  private _beforeUnloadHandler?: () => void;
  private _editButtonObserver?: MutationObserver;
  private _isCreatingButton: boolean = false;
  private _lastButtonCreationTime: number = 0;
  private _menuService?: SideMenuService;
  private _menuItems: ISideMenuItem[] = [];
  private _spHttpClient?: SPHttpClient;
  private _rootEnglishUrl?: string;
  private _workspaceTitle?: string;
  private _workspaceUrl?: string;
  private _isRootHomeMode: boolean = false;
  private _headerMenuItems: IHeaderMenuNode[] = [];
  private _headerMenuItemsPromise?: Promise<IHeaderMenuNode[]>;

  private _useSharePointLeftNavMode: boolean = false;
  private _closeButton: HTMLElement | null = null;
  private _leftPaneObserver?: MutationObserver;
  private _isCleaningLeftPane: boolean = false;

  private _burgerClickHandler?: (e: MouseEvent) => void;
  private _documentBurgerClickHandler?: (e: MouseEvent) => void;

  /**
   * Set the menu service for fetching menu items
   */
  public setMenuService(menuService: SideMenuService): void {
    this._menuService = menuService;
  }

  private _ensureLeftPaneVisible(sideNav: HTMLElement): void {
    const removeHiddenClass = (): void => {
      if (this._isCleaningLeftPane) {
        return;
      }
      this._isCleaningLeftPane = true;
      // SharePoint uses both 'LeftPaneDisplayNone' and 'is-leftPaneDisplayNone' on different wrappers.
      const hiddenClasses = ['LeftPaneDisplayNone', 'is-leftPaneDisplayNone'];
      hiddenClasses.forEach(cls => {
        sideNav.classList.remove(cls);
        sideNav.querySelectorAll('.' + cls).forEach(el => {
          el.classList.remove(cls);
        });
      });

      this._removeNativeCloseButton(sideNav);
      this._insertCloseButton(sideNav);
      this._isCleaningLeftPane = false;
    };

    removeHiddenClass();

    if (this._leftPaneObserver) {
      this._leftPaneObserver.disconnect();
    }

    this._leftPaneObserver = new MutationObserver(() => {
      if (!this._isNavOpen) {
        return;
      }
      // Prevent recursive observer loops by disconnecting while we mutate.
      if (this._leftPaneObserver) {
        this._leftPaneObserver.disconnect();
      }
      removeHiddenClass();
      this._ensureCloseButton();
      this._leftPaneObserver?.observe(sideNav, {
        childList: true,
        subtree: true,
        attributes: true,
        attributeFilter: ['class']
      });
    });

    // Observe only inside the nav to avoid expensive global mutation loops.
    this._leftPaneObserver.observe(sideNav, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['class']
    });
  }

  public setRootHomeMode(isRootHome: boolean): void {
    this._isRootHomeMode = !!isRootHome;
  }

  public setUseSharePointLeftNavMode(useSharePointLeftNavMode: boolean): void {
    this._useSharePointLeftNavMode = !!useSharePointLeftNavMode;
  }

  public setHeaderMenuContext(context: {
    spHttpClient: SPHttpClient;
    rootEnglishUrl: string;
    workspaceTitle?: string;
    workspaceUrl?: string;
  }): void {
    const nextRootEnglishUrl = (context.rootEnglishUrl || '').replace(/\/$/, '');
    const rootChanged = !!this._rootEnglishUrl && this._rootEnglishUrl !== nextRootEnglishUrl;

    this._spHttpClient = context.spHttpClient;
    this._rootEnglishUrl = nextRootEnglishUrl;
    this._workspaceTitle = context.workspaceTitle;
    this._workspaceUrl = context.workspaceUrl;

    // If the root site changed (e.g., language/site change), invalidate cached header menu.
    if (rootChanged) {
      this._headerMenuItems = [];
      this._headerMenuItemsPromise = undefined;
    }
  }

  private async _getHeaderMenuItems(): Promise<IHeaderMenuNode[]> {
    if (!this._spHttpClient || !this._rootEnglishUrl) {
      return [];
    }

    if (this._headerMenuItems.length > 0) {
      return this._headerMenuItems;
    }

    if (this._headerMenuItemsPromise) {
      return this._headerMenuItemsPromise;
    }

    this._headerMenuItemsPromise = (async () => {
      try {
        const svc = new HeaderMenuSideNavService(this._spHttpClient as SPHttpClient, this._rootEnglishUrl as string);
        const tree = await svc.getMenuTree();
        this._headerMenuItems = tree;
        return tree;
      } finally {
        // Ensure future refreshes can happen if needed.
        this._headerMenuItemsPromise = undefined;
      }
    })();

    return this._headerMenuItemsPromise;
  }

  /**
   * Initialize the burger button in the header
   * Only initializes on workspace pages (subsites under English/Arabic)
   * @param headerElement - The header element where the button should be placed
   */
  public initialize(headerElement: HTMLElement | null): void {
    // const currentUrl = normalizeUrlSlashes(window.location.pathname).toLowerCase();
    // const isArabic = currentUrl.includes('/arabic/');
    
    // // console.log('[SideNavBurgerButton] 🔵 initialize() called', { 
    //   isInitialized: this._isInitialized, 
    //   hasHeaderElement: !!headerElement,
    //   currentUrl,
    //   isArabic
    // });
    
    // Always initialize on every page; the burger button is owned by the header HTML.
    
    if (this._isInitialized) {
      // Log.info(LOG_SOURCE, 'Burger button already initialized');
      // // console.log('[SideNavBurgerButton] ⚠️ Already initialized, skipping');
      return;
    }

    if (!headerElement) {
      // Log.warn(LOG_SOURCE, 'Header element not provided, cannot initialize burger button');
      // console.error('[SideNavBurgerButton] ❌ No header element provided');
      return;
    }

    this._headerElement = headerElement;
    // // console.log('[SideNavBurgerButton] 📍 Header element set, starting initialization...');
    this._createBurgerButton();
    this._addClassNames();
    this._setupBackdropClickHandler();
    this._setupNavLinkCloseHandler();
    this._setupBeforeUnloadHandler();
    this._setupNavigationHandler();
    this._preventNavCloseOnEdit();
    this._ensureCloseButton();
    this._isInitialized = true;
    // Log.info(LOG_SOURCE, '✅ Burger button initialized successfully');
    // // console.log('[SideNavBurgerButton] ✅ Initialization complete');
  }

  private _wireBurgerButtonHandlers(): void {
    if (!this._burgerButton) {
      return;
    }

    // Remove previously-attached handlers from earlier navigations/re-inits
    if (this._burgerClickHandler) {
      this._burgerButton.removeEventListener('click', this._burgerClickHandler, true);
    }
    if (this._documentBurgerClickHandler) {
      document.removeEventListener('click', this._documentBurgerClickHandler, true);
    }

    this._burgerClickHandler = (e: MouseEvent): void => {
      // // console.log('[SideNavBurgerButton] 🖱️ BUTTON CLICKED!!!', e);
      e.preventDefault();
      e.stopPropagation();
      this._toggleSideNav();
    };

    // Use capture to win against SharePoint handlers
    this._burgerButton.onclick = this._burgerClickHandler;
    this._burgerButton.addEventListener('click', this._burgerClickHandler, true);

    this._documentBurgerClickHandler = (e: MouseEvent): void => {
      const target = e.target as HTMLElement;
      const clickedButton = target.closest('#dh-sidenav-burger-button');

      if (clickedButton) {
        // console.log('[SideNavBurgerButton] ✅ Document handler detected button click - toggling!');
        e.preventDefault();
        e.stopPropagation();
        e.stopImmediatePropagation();
        this._toggleSideNav();
      }
    };
    document.addEventListener('click', this._documentBurgerClickHandler, true);

    // Make sure the button and its children are clickable
    (this._burgerButton as HTMLElement).style.pointerEvents = 'auto';
    const svg = (this._burgerButton as HTMLElement).querySelector('svg') as SVGElement | null;
    if (svg) {
      (svg as unknown as HTMLElement).style.pointerEvents = 'auto';
    }

    (this._burgerButton as HTMLElement).style.zIndex = '200000';
    (this._burgerButton as HTMLElement).style.position = 'relative';
    (this._burgerButton as HTMLElement).style.cursor = 'pointer';

    // Store reference for debugging
    (window as unknown as { __dhBurgerButton?: HTMLElement }).__dhBurgerButton = this._burgerButton;
  }

  /**
   * Setup handler to close menu on navigation (SharePoint client-side navigation)
   */
  private _setupNavigationHandler(): void {
    // Listen for popstate (browser back/forward)
    window.addEventListener('popstate', () => {
      if (this._isNavOpen) {
        // console.log('[SideNavBurgerButton] 🔄 Navigation detected (popstate), closing menu');
        this._closeSideNav();
      }
    });

    // Listen for hashchange (anchor navigation)
    window.addEventListener('hashchange', () => {
      if (this._isNavOpen) {
        // console.log('[SideNavBurgerButton] 🔄 Hash change detected, closing menu');
        this._closeSideNav();
      }
    });
  }

  /**
   * Setup click handler for backdrop to close side nav
   */
  private _setupBackdropClickHandler(): void {
    // console.log('[SideNavBurgerButton] 🔵 _setupBackdropClickHandler() called');
    
    document.body.addEventListener('click', (event: MouseEvent) => {
      if (!this._isNavOpen) {
        return;
      }

      const target = event.target as HTMLElement;

      if (this._useSharePointLeftNavMode) {
        const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
        if (sideNav?.contains(target) || this._burgerButton?.contains(target)) {
          return;
        }

        const editPanel = document.querySelector('[data-automationid="EditNavigation"], .ms-Panel[data-automationid*="Edit"], [role="dialog"][aria-label*="Edit"], .ms-Panel-main');
        if (editPanel && editPanel.contains(target)) {
          return;
        }

        this._toggleSideNav();
        return;
      }
      
      // Don't close if clicking inside React overlay container or on burger button
      const overlayContainer = document.querySelector('.dh-sidenav-overlay-container');
      if (overlayContainer?.contains(target) || this._burgerButton?.contains(target)) {
        return;
      }

      // Don't close if Edit panel is active
      const editPanel = document.querySelector('[data-automationid="EditNavigation"], .ms-Panel[data-automationid*="Edit"], [role="dialog"][aria-label*="Edit"], .ms-Panel-main');
      if (editPanel && editPanel.contains(target)) {
        return;
      }
      
      // Click is on backdrop - close the side nav
      this._toggleSideNav();
    });
    
    // // console.log('[SideNavBurgerButton] ✅ Backdrop click handler set up');
  }

  /**
   * Close nav when clicking any nav link/button
   */
  private _setupNavLinkCloseHandler(): void {
    // console.log('[SideNavBurgerButton] 🔵 _setupNavLinkCloseHandler() called');
    
    if (this._navLinkCloseHandler) {
      document.removeEventListener('click', this._navLinkCloseHandler, true);
      // console.log('[SideNavBurgerButton] 🗑️ Removed old nav link close handler');
    }

    this._navLinkCloseHandler = (event: MouseEvent): void => {
      if (!this._isNavOpen) return;
      const target = event.target as HTMLElement | null;
      if (!target) return;

      // Check if clicking Edit button - close and quickly reopen
      const editButtonSelectors = [
        'button[data-edit-button="true"]',
        'button[data-automationid="navEditLink"]',
        '#LeftNavEditLink',
        'button.ms-Nav-link[name="Edit"]'
      ];
      
      const isEditButton = editButtonSelectors.some(selector => 
        target.matches(selector) || target.closest(selector)
      );

      // Check for our custom menu links - look anywhere in the document, not just in overlay
      const menuLink = target.closest('a.dh-sidenav-menu-link');
      const overlayContainer = document.querySelector('.dh-sidenav-overlay-container');
      // Also check for SharePoint nav links if overlay exists
      const sharePointLink = overlayContainer ? target.closest('a.ms-Nav-link, button.ms-Nav-link, .LeftNav-notificationLink') : null;
      const clickable = menuLink || sharePointLink;
      
      const isEditInClickable = clickable && editButtonSelectors.some(selector => clickable.querySelector(selector));

      if (isEditButton || isEditInClickable) {
        // Log.info(LOG_SOURCE, 'Edit button clicked - closing and reopening nav');
        this._closeSideNav();
        setTimeout(() => {
          this._toggleSideNav();
          // Log.info(LOG_SOURCE, 'Nav reopened after Edit click');
        }, 100);
        return;
      }

      if (this._useSharePointLeftNavMode) {
        const spClickable = target.closest('.Files-leftNav a.ms-Nav-link, .Files-leftNav button.ms-Nav-link, .Files-leftNav .LeftNav-notificationLink');
        if (spClickable) {
          // // console.log('[SideNavBurgerButton] 🔗 SharePoint left nav link clicked, closing menu');
          this._closeSideNav();
        }
        return;
      }

      // For menu links, close immediately and synchronously
      if (menuLink) {
        // const anchorLink = menuLink as HTMLAnchorElement;
        // // console.log('[SideNavBurgerButton] 🔗 Menu link clicked, closing menu immediately', anchorLink.href);
        this._closeSideNav();
        return;
      }

      // For SharePoint nav links, close normally
      if (sharePointLink) {
        // // console.log('[SideNavBurgerButton] 🔗 SharePoint nav link clicked, closing menu');
        this._closeSideNav();
      }
    };

    document.addEventListener('click', this._navLinkCloseHandler, true);
    // // console.log('[SideNavBurgerButton] ✅ Nav link close handler set up');
  }

  /**
   * Ensure nav closes before navigation/unload
   */
  private _setupBeforeUnloadHandler(): void {
    if (this._beforeUnloadHandler) {
      window.removeEventListener('beforeunload', this._beforeUnloadHandler);
    }

    this._beforeUnloadHandler = () => {
      this._closeSideNav();
    };

    window.addEventListener('beforeunload', this._beforeUnloadHandler);
  }

  /**
   * Mark the Edit button so nav doesn't close when clicked
   */
  private _preventNavCloseOnEdit(): void {
    const setupEditButtonMarker = (): void => {
      const editButton = document.querySelector(
        'button[data-automationid="navEditLink"], #LeftNavEditLink, button.ms-Nav-link[name="Edit"]'
      ) as HTMLButtonElement;

      if (editButton) {
        if (editButton.getAttribute('data-edit-button') === 'true') {
          return;
        }

        editButton.setAttribute('data-edit-button', 'true');
        
        const navItem = editButton.closest('li.ms-Nav-navItem');
        const compositeLink = editButton.closest('div.ms-Nav-compositeLink');
        
        if (navItem) {
          navItem.setAttribute('data-contains-edit-button', 'true');
        }
        
        if (compositeLink) {
          compositeLink.setAttribute('data-contains-edit-button', 'true');
        }

        // Log.info(LOG_SOURCE, 'Edit button marked - navigation will not close on Edit click');
      } else {
        setTimeout(setupEditButtonMarker, 300);
      }
    };

    setupEditButtonMarker();

    if (this._editButtonObserver) {
      this._editButtonObserver.disconnect();
    }

    this._editButtonObserver = new MutationObserver(() => {
      const editButton = document.querySelector(
        'button[data-automationid="navEditLink"], #LeftNavEditLink, button.ms-Nav-link[name="Edit"]'
      ) as HTMLButtonElement;

      if (editButton && editButton.getAttribute('data-edit-button') !== 'true') {
        setupEditButtonMarker();
      }
    });

    this._editButtonObserver.observe(document.body, {
      childList: true,
      subtree: true
    });
  }

  /**
   * Observe header changes to re-inject burger button if removed
   */
  private _observeHeaderForBurgerButton(): void {
    if (!this._headerElement) {
      return;
    }

    if (this._headerObserver) {
      this._headerObserver.disconnect();
    }

    this._headerObserver = new MutationObserver(() => {
      if (this._isCreatingButton) {
        return;
      }

      const timeSinceLastCreation = Date.now() - this._lastButtonCreationTime;
      if (timeSinceLastCreation < 500) {
        return;
      }

      const buttonExists = document.getElementById('dh-sidenav-burger-button');
      const isButtonAttached = buttonExists && this._headerElement?.contains(buttonExists);
      
      if (!buttonExists || !isButtonAttached) {
        if (!this._isCreatingButton && timeSinceLastCreation >= 500) {
          // Log.warn(LOG_SOURCE, 'Burger button removed from DOM, re-initializing...');
          this._createBurgerButton(true);
        }
      }
    });

    this._headerObserver.observe(this._headerElement, {
      childList: true,
      subtree: true
    });
  }

  /**
   * Create and inject the burger button before the header menu
   */
  private _createBurgerButton(force: boolean = false): void {
    // // console.log('[SideNavBurgerButton] 🔵 _createBurgerButton() called', { force, hasHeaderElement: !!this._headerElement });
    
    if (this._isCreatingButton) {
      // // console.log('[SideNavBurgerButton] ⏸️ Already creating button, skipping to prevent loop');
      return;
    }

    if (!this._headerElement) {
      // console.error('[SideNavBurgerButton] ❌ No header element in _createBurgerButton');
      return;
    }

    const existingButton = document.getElementById('dh-sidenav-burger-button');
    if (existingButton) {
      // // console.log('[SideNavBurgerButton] ⚠️ Button already exists in DOM, reusing it');
      this._burgerButton = existingButton as HTMLButtonElement;
      this._didCreateBurgerButton = false;
      this._wireBurgerButtonHandlers();
      this._observeHeaderForBurgerButton();
      return;
    }

    // Do NOT create/inject a burger button. It must exist in the header HTML.
    // console.warn('[SideNavBurgerButton] ⚠️ Static burger button not found (#dh-sidenav-burger-button).');
    this._observeHeaderForBurgerButton();
    return;
  }

  /**
   * Toggle the side navigation visibility
   */
  private _toggleSideNav(): void {
    // Call async version but don't wait (fire and forget)
    this._toggleSideNavAsync().catch(error => {
      // console.error('[SideNavBurgerButton] Error toggling side nav:', error);
      // Revert state on error
      this._isNavOpen = !this._isNavOpen;
    });
  }

  private _ensureCloseButton(): void {
    if (!this._useSharePointLeftNavMode) {
      return;
    }

    const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
    if (sideNav) {
      // Force only our custom close button in SharePoint-left-nav mode.
      this._removeNativeCloseButton(sideNav);
      this._insertCloseButton(sideNav);
      return;
    }

    const observer = new MutationObserver(() => {
      const nav = document.querySelector('.Files-leftNav') as HTMLElement | null;
      if (nav) {
        this._removeNativeCloseButton(nav);
        this._insertCloseButton(nav);
        observer.disconnect();
      }
    });
    observer.observe(document.body, { childList: true, subtree: true });
  }

  private _removeNativeCloseButton(sideNav: HTMLElement): void {
    // SharePoint native close button(s) — multiple possible selectors across SP versions
    const selectors = [
      'button[data-automationid="LeftNavPaneCloseButton"]',
      'button.LeftPane-CloseButton',
      'button.sp-ReactLeftNav-CloseButton',
      '.LeftPane-CommandSection',
      '.sp-ReactLeftNav-CommandSection'
    ];
    selectors.forEach(sel => {
      sideNav.querySelectorAll(sel).forEach(el => {
        (el as HTMLElement).style.display = 'none';
        (el as HTMLElement).style.visibility = 'hidden';
      });
    });
  }

  private _insertCloseButton(sideNav: HTMLElement): void {
    const existing = sideNav.querySelector('.dh-sidenav-close-button') as HTMLButtonElement | null;
    this._closeButton = existing || document.createElement('button');

    if (!existing) {
      this._closeButton.className = 'dh-sidenav-close-button';
      this._closeButton.setAttribute('aria-label', 'Close side navigation');
      this._closeButton.setAttribute('type', 'button');

      this._closeButton.innerHTML = `
        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path d="M19 6.41L17.59 5L12 10.59L6.41 5L5 6.41L10.59 12L5 17.59L6.41 19L12 13.41L17.59 19L19 17.59L13.41 12L19 6.41Z" fill="currentColor"/>
        </svg>
      `;

      const leftPane = sideNav.querySelector('.LeftPane') as HTMLElement | null;
      if (leftPane) {
        leftPane.insertBefore(this._closeButton, leftPane.firstChild);
      } else {
        sideNav.insertBefore(this._closeButton, sideNav.firstChild);
      }
    }

    // SharePoint can re-render the left nav and strip event listeners.
    // Always (re)wire the click handler on the existing element.
    const btn = this._closeButton as HTMLButtonElement;
    const wiredAttr = 'data-dh-sidenav-wired';
    if (btn.getAttribute(wiredAttr) !== '1') {
      btn.setAttribute(wiredAttr, '1');

      const handler = (e: MouseEvent): void => {
        e.preventDefault();
        e.stopPropagation();
        e.stopImmediatePropagation();
        // // console.log('[SideNavBurgerButton] ✖ Close button clicked');
        // Force _isNavOpen true so _closeSideNav doesn't bail out early.
        this._isNavOpen = true;
        this._closeSideNav();
      };

      btn.onclick = handler as any;
      btn.addEventListener('click', handler, true);
    }
  }

  /**
   * Detect if current page is Arabic
   */
  private _isArabic(): boolean {
    const currentUrl = window.location.href.toLowerCase();
    return currentUrl.includes('/arabic');
  }

  /**
   * Fetch menu items from SharePoint list
   */
  private async _fetchMenuItems(): Promise<ISideMenuItem[]> {
    if (!this._menuService) {
      // Log.warn(LOG_SOURCE, 'Menu service not set, cannot fetch menu items');
      return [];
    }

    try {
      const items = await this._menuService.getSideMenuItems();
      this._menuItems = items;
      // Log.info(LOG_SOURCE, `Fetched ${items.length} menu items`);
      return items;
    } catch (error) {
      // Log.error(LOG_SOURCE, new Error(`Error fetching menu items: ${error}`));
      // console.error('[SideNavBurgerButton] Error fetching menu items:', error);
      return [];
    }
  }

  /**
   * Open the side navigation using React overlay
   */
  private async _openSideNav(): Promise<void> {
    // // console.log('[SideNavBurgerButton] 🔓 Opening side nav...');

    // Safety fallback: if we're on Site Contents, force SharePoint-left-nav mode.
    // This prevents rendering the React overlay with empty menu items on system pages.
    if (!this._useSharePointLeftNavMode) {
      const hasSharePointLeftNav = !!document.querySelector('.Files-leftNav');
      const shouldUseSharePointNav = hasSharePointLeftNav && this._isSiteContentsPage();

      if (shouldUseSharePointNav) {
        this._useSharePointLeftNavMode = true;
        document.body.classList.remove('dh-sidenav-extension-enabled');
      }
    }

    if (this._useSharePointLeftNavMode) {
      const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
      if (!sideNav) {
        // Log.warn(LOG_SOURCE, 'Side navigation (.Files-leftNav) not found');
        return;
      }

      document.body.classList.add('dh-sidenav-sp-leftnav-mode');
      this._ensureLeftPaneVisible(sideNav);
      sideNav.style.display = 'block';
      sideNav.style.visibility = 'visible';
      sideNav.style.transform = 'translateX(0)';
      document.body.classList.add('sidenav-open');
      document.body.style.overflow = 'hidden';
      (sideNav.style as any).zIndex = '10000';

      this._ensureCloseButton();

      if (this._burgerButton) {
        this._burgerButton.classList.add('active');
        this._burgerButton.setAttribute('aria-expanded', 'true');
      }

      // Log.info(LOG_SOURCE, 'Side navigation opened via SharePoint left nav');
      return;
    }
    
    // Fetch side menu items only for workspace pages.
    // Root home mode must NOT read Side Menu list.
    if (!this._isRootHomeMode) {
      if (this._menuItems.length === 0) {
        await this._fetchMenuItems();
      }
    } else {
      this._menuItems = [];
    }

    // Create React container if it doesn't exist
    if (!this._reactContainer) {
      this._reactContainer = document.createElement('div');
      this._reactContainer.id = 'dh-sidenav-react-container';
      document.body.appendChild(this._reactContainer);
    }

    const isArabic = this._isArabic();

    // Header menu is shown in the mobile section of the overlay.
    // Cache it so open/close doesn't refetch/rebuild every time.
    const headerMenuItems = await this._getHeaderMenuItems();

    // Render React component with menu items
    const overlayElement = React.createElement(SideNavOverlay, {
      isOpen: true,
      onClose: () => this._closeSideNav(),
      menuItems: this._menuItems,
      isArabic: isArabic,
      spHttpClient: this._spHttpClient,
      rootEnglishUrl: this._rootEnglishUrl,
      workspaceTitle: this._workspaceTitle,
      workspaceUrl: this._workspaceUrl,
      isRootHomeMode: this._isRootHomeMode,
      headerMenuItems
    });

    ReactDOM.render(overlayElement, this._reactContainer);

    if (this._burgerButton) {
      this._burgerButton.classList.add('active');
      this._burgerButton.setAttribute('aria-expanded', 'true');
    }

    // Log.info(LOG_SOURCE, 'Side navigation opened via React overlay');
    // console.log('[SideNavBurgerButton] ✅ Side navigation opened with', this._menuItems.length, 'menu items');
  }

  /**
   * Toggle the side navigation (async to handle menu fetching)
   */
  private async _toggleSideNavAsync(): Promise<void> {
    this._isNavOpen = !this._isNavOpen;

    if (this._isNavOpen) {
      await this._openSideNav();
    } else {
      this._closeSideNav();
    }
  }

  /**
   * Close the side navigation and unmount React component
   */
  private _closeSideNav(): void {
    const closeSharePointLeftNavMode = (): void => {
      // IMPORTANT: Remove body classes FIRST so CSS !important rules stop overriding inline styles.
      document.body.classList.remove('dh-sidenav-sp-leftnav-mode');
      document.body.classList.remove('sidenav-open');
      document.body.style.overflow = '';

      if (this._leftPaneObserver) {
        this._leftPaneObserver.disconnect();
        this._leftPaneObserver = undefined;
      }

      const nav = document.querySelector('.Files-leftNav') as HTMLElement | null;
      if (nav) {
        // Restore SharePoint's own left pane hidden state.
        // We remove these classes on open to force the pane visible; on close, put them back
        // so SP doesn't keep a smaller/secondary pane visible behind our forced styles.
        const hiddenClasses = ['LeftPaneDisplayNone', 'is-leftPaneDisplayNone'];
        hiddenClasses.forEach(cls => {
          nav.classList.add(cls);
          nav.querySelectorAll('.LeftPane, .LeftPane__inner, .LeftPane__content, .Files-leftNav, .ms-Nav, .sp-ReactLeftNav, .sp-ReactLeftNav-LeftPane, .sp-ReactLeftNav-Nav').forEach(el => {
            (el as HTMLElement).classList.add(cls);
          });
        });

        nav.style.transform = 'translateX(-100%)';
        nav.style.visibility = 'hidden';
        nav.style.display = 'none';
      }

      if (this._burgerButton) {
        this._burgerButton.classList.remove('active');
        this._burgerButton.setAttribute('aria-expanded', 'false');
      }

      // Log.info(LOG_SOURCE, 'Side navigation closed');
      // console.log('[SideNavBurgerButton] ✅ Side navigation closed');
    };

    if (this._useSharePointLeftNavMode) {
      // console.log('[SideNavBurgerButton] 🔒 Closing side nav...');
      this._isNavOpen = false;
      closeSharePointLeftNavMode();
      return;
    }

    if (!this._isNavOpen) {
      // Already closed, but ensure React component is unmounted
      if (this._reactContainer) {
        try {
          ReactDOM.unmountComponentAtNode(this._reactContainer);
        } catch (e) {
          // Ignore errors if already unmounted
        }
      }
      return;
    }

    // // console.log('[SideNavBurgerButton] 🔒 Closing side nav...');
    this._isNavOpen = false;

    if (this._reactContainer) {
      try {
        ReactDOM.unmountComponentAtNode(this._reactContainer);
        // // console.log('[SideNavBurgerButton] ✅ React component unmounted');
      } catch (e) {
        // console.warn('[SideNavBurgerButton] ⚠️ Error unmounting React component:', e);
      }
    }

    if (this._burgerButton) {
      this._burgerButton.classList.remove('active');
      this._burgerButton.setAttribute('aria-expanded', 'false');
    }

    // Log.info(LOG_SOURCE, 'Side navigation closed and React component unmounted');
    // // console.log('[SideNavBurgerButton] ✅ Side navigation closed');
  }

  /**
   * Add class names to elements for external CSS styling
   */
  private _addClassNames(): void {
    if (!this._useSharePointLeftNavMode) {
      document.body.classList.add('dh-sidenav-extension-enabled');
    } else {
      document.body.classList.remove('dh-sidenav-extension-enabled');
    }
    // Log.info(LOG_SOURCE, 'Class names added for external CSS styling');
  }

  private _isSiteContentsPage(): boolean {
    const path = normalizeUrlSlashes(window.location.pathname || '').toLowerCase();

    // Match system / list / library pages that are NOT SitePages.
    // These pages have SharePoint's native left nav (.Files-leftNav) and should use DOM mode.
    // Examples:
    //   /_layouts/15/viewlsts.aspx          (Site Contents)
    //   /Lists/Vacancies/AllItems.aspx       (List view)
    //   /Shared Documents/Forms/AllItems.aspx (Library view)
    //   /_layouts/15/RecycleBin.aspx         (Recycle bin)
    //   /_layouts/15/Doc.aspx                (Notebook etc.)
    const isSitePages = /\/sitepages\//i.test(path);
    if (isSitePages) {
      return false;
    }

    const noQueryPath = path.split('?')[0].split('#')[0];

    // List view pages often use custom .aspx view pages:
    //   /English/Lists/News/Pending.aspx
    //   /English/Lists/News/Pending%20Items.aspx
    const isListsViewPage = /\/lists\/[^/]+\/[^/]+\.aspx$/i.test(noQueryPath);

    // Library views/forms typically live under */Forms/*.aspx:
    //   /English/Shared%20Documents/Forms/AllItems.aspx
    const isLibraryFormsPage = /\/forms\/[^/]+\.aspx$/i.test(noQueryPath);

    return (
      noQueryPath.includes('viewlsts.aspx') ||
      noQueryPath.includes('/sitecontents') ||
      noQueryPath.includes('allitems.aspx') ||
      noQueryPath.includes('/_layouts/15/') ||
      isListsViewPage ||
      isLibraryFormsPage
    );
  }

  /**
   * Dispose and clean up
   */
  public dispose(): void {
    // // console.log('[SideNavBurgerButton] 🗑️ dispose() called, closing menu if open');
    
    // Close menu first if it's open
    if (this._isNavOpen) {
      this._closeSideNav();
    }
    
    if (this._burgerButton) {
      this._burgerButton.onclick = null;
    }

    if (this._burgerClickHandler && this._burgerButton) {
      this._burgerButton.removeEventListener('click', this._burgerClickHandler, true);
      this._burgerClickHandler = undefined;
    }

    if (this._documentBurgerClickHandler) {
      document.removeEventListener('click', this._documentBurgerClickHandler, true);
      this._documentBurgerClickHandler = undefined;
    }
    
    if (this._didCreateBurgerButton && this._burgerButton && this._burgerButton.parentElement) {
      this._burgerButton.parentElement.removeChild(this._burgerButton);
      this._burgerButton = null;
    } else {
      // Static button is owned by the header HTML; keep it in DOM.
      this._burgerButton = null;
    }

    this._didCreateBurgerButton = false;

    if (this._reactContainer) {
      try {
        ReactDOM.unmountComponentAtNode(this._reactContainer);
      } catch (e) {
        // console.warn('[SideNavBurgerButton] ⚠️ Error unmounting React component in dispose:', e);
      }
      if (this._reactContainer.parentElement) {
        this._reactContainer.parentElement.removeChild(this._reactContainer);
      }
      this._reactContainer = null;
    }

    if (this._headerObserver) {
      this._headerObserver.disconnect();
      this._headerObserver = undefined;
    }

    if (this._navLinkCloseHandler) {
      document.removeEventListener('click', this._navLinkCloseHandler, true);
      this._navLinkCloseHandler = undefined;
    }

    if (this._beforeUnloadHandler) {
      window.removeEventListener('beforeunload', this._beforeUnloadHandler);
      this._beforeUnloadHandler = undefined;
    }

    if (this._editButtonObserver) {
      this._editButtonObserver.disconnect();
      this._editButtonObserver = undefined;
    }

    if (this._leftPaneObserver) {
      this._leftPaneObserver.disconnect();
      this._leftPaneObserver = undefined;
    }

    if (this._closeButton && this._closeButton.parentElement) {
      this._closeButton.parentElement.removeChild(this._closeButton);
      this._closeButton = null;
    }

    document.body.classList.remove('sidenav-open');
    document.body.classList.remove('dh-sidenav-extension-enabled');
    document.body.classList.remove('dh-sidenav-sp-leftnav-mode');
    this._isInitialized = false;
    this._isNavOpen = false;
    this._headerElement = null;
    this._menuItems = [];
    this._headerMenuItems = [];
    this._headerMenuItemsPromise = undefined;
    // Log.info(LOG_SOURCE, 'Burger button disposed');
  }
}
