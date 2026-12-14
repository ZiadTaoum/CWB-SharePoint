import { Log } from '@microsoft/sp-core-library';

const LOG_SOURCE: string = 'SideNavBurgerButtonService';

/**
 * Service to manage the burger button for toggling side navigation
 */
export class SideNavBurgerButtonService {
  private _burgerButton: HTMLElement | null = null;
  private _closeButton: HTMLElement | null = null;
  private _isInitialized: boolean = false;
  private _isNavOpen: boolean = false;
  private _headerElement: HTMLElement | null = null;
  private _headerObserver?: MutationObserver;
  private _navLinkCloseHandler?: (event: MouseEvent) => void;
  private _beforeUnloadHandler?: () => void;
  private _editButtonObserver?: MutationObserver;

  /**
   * Initialize the burger button in the header
   * @param headerElement - The header element where the button should be placed
   */
  public initialize(headerElement: HTMLElement | null): void {
    if (this._isInitialized) {
      Log.info(LOG_SOURCE, 'Burger button already initialized');
      return;
    }

    if (!headerElement) {
      Log.warn(LOG_SOURCE, 'Header element not provided, cannot initialize burger button');
      return;
    }

    this._headerElement = headerElement;
    this._createBurgerButton();
    this._createCloseButton();
    this._addClassNames();
    this._setupBackdropClickHandler();
    this._setupNavLinkCloseHandler();
    this._setupBeforeUnloadHandler();
    this._preventNavCloseOnEdit();
    this._isInitialized = true;
    Log.info(LOG_SOURCE, '✅ Burger button initialized successfully');
  }

  /**
   * Setup click handler for backdrop to close side nav
   */
  private _setupBackdropClickHandler(): void {
    // Use event delegation on body to handle backdrop clicks
    document.body.addEventListener('click', (event: MouseEvent) => {
      if (!this._isNavOpen) return;

      const target = event.target as HTMLElement;
      const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
      
      // Don't close if clicking inside side nav or on burger button
      if (sideNav?.contains(target) || this._burgerButton?.contains(target)) {
        return;
      }

      // Don't close if Edit panel is active (but allow Edit button click to close/reopen)
      const editPanel = document.querySelector('[data-automationid="EditNavigation"], .ms-Panel[data-automationid*="Edit"], [role="dialog"][aria-label*="Edit"], .ms-Panel-main');
      if (editPanel && editPanel.contains(target)) {
        Log.info(LOG_SOURCE, 'Edit panel active - skipping backdrop close');
        return;
      }
      
      // Click is on backdrop - close the side nav
      this._toggleSideNav();
    });
  }

  /**
   * Close nav when clicking any nav link/button
   * Special handling for Edit button: close and quickly reopen
   */
  private _setupNavLinkCloseHandler(): void {
    if (this._navLinkCloseHandler) {
      document.removeEventListener('click', this._navLinkCloseHandler, true);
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

      // Check if the clickable element is the Edit button
      const clickable = target.closest('.Files-leftNav a.ms-Nav-link, .Files-leftNav button.ms-Nav-link, .Files-leftNav .LeftNav-notificationLink');
      const isEditInClickable = clickable && editButtonSelectors.some(selector => clickable.querySelector(selector));

      if (isEditButton || isEditInClickable) {
        Log.info(LOG_SOURCE, 'Edit button clicked - closing and reopening nav');
        // Close the nav first
        this._closeSideNav();
        // Quickly reopen after a short delay (allows Edit panel to initialize)
        setTimeout(() => {
          this._toggleSideNav();
          Log.info(LOG_SOURCE, 'Nav reopened after Edit click');
        }, 100); // 100ms delay - quick enough to feel instant
        return;
      }

      // For other nav links, close normally
      if (clickable) {
        this._closeSideNav();
      }
    };

    document.addEventListener('click', this._navLinkCloseHandler, true);
  }

  /**
   * Ensure nav closes before navigation/unload
   */
  private _setupBeforeUnloadHandler(): void {
    if (this._beforeUnloadHandler) {
      window.removeEventListener('beforeunload', this._beforeUnloadHandler);
    }

    this._beforeUnloadHandler = () => {
      this._closeSideNav(true);
    };

    window.addEventListener('beforeunload', this._beforeUnloadHandler);
  }

  /**
   * Check if the target is related to Edit button or Edit panel
   */
  private _isEditButtonOrPanel(target: HTMLElement | null): boolean {
    if (!target) return false;

    const editButtonSelectors = [
      'button[data-edit-button="true"]',
      'button[data-automationid="navEditLink"]',
      '#LeftNavEditLink',
      'button.ms-Nav-link[name="Edit"]'
    ];

    // Check if target itself is Edit button
    if (editButtonSelectors.some(selector => target.matches(selector))) {
      return true;
    }

    // Check if target is inside Edit button
    if (editButtonSelectors.some(selector => target.closest(selector))) {
      return true;
    }

    // Check if target is in container marked with Edit button
    if (target.closest('[data-contains-edit-button="true"]')) {
      return true;
    }

    // Check if Edit panel/dialog is open and target is inside it
    const editPanel = document.querySelector('[data-automationid="EditNavigation"], .ms-Panel[data-automationid*="Edit"], [role="dialog"][aria-label*="Edit"], .ms-Panel-main');
    if (editPanel && editPanel.contains(target)) {
      return true;
    }

    return false;
  }

  /**
   * Prevent navigation from closing when Edit button is clicked
   * This allows the Edit button to work normally while preventing nav close
   * We only mark the button - no event listeners that could interfere with SharePoint's handlers
   */
  private _preventNavCloseOnEdit(): void {
    const setupEditButtonMarker = (): void => {
      // Find the Edit button using multiple selectors
      const editButton = document.querySelector(
        'button[data-automationid="navEditLink"], #LeftNavEditLink, button.ms-Nav-link[name="Edit"]'
      ) as HTMLButtonElement;

      if (editButton) {
        // Check if already marked
        if (editButton.getAttribute('data-edit-button') === 'true') {
          return;
        }

        // Mark the Edit button so our nav close handler can identify it
        // We don't add any event listeners - just mark it
        editButton.setAttribute('data-edit-button', 'true');
        
        // Also mark parent elements for easier identification
        const navItem = editButton.closest('li.ms-Nav-navItem');
        const compositeLink = editButton.closest('div.ms-Nav-compositeLink');
        
        if (navItem) {
          navItem.setAttribute('data-contains-edit-button', 'true');
        }
        
        if (compositeLink) {
          compositeLink.setAttribute('data-contains-edit-button', 'true');
        }

        Log.info(LOG_SOURCE, 'Edit button marked - navigation will not close on Edit click');
      } else {
        // Retry if button not found yet
        setTimeout(setupEditButtonMarker, 300);
      }
    };

    // Try immediately
    setupEditButtonMarker();

    // Also use MutationObserver to catch dynamically loaded Edit button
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

    // Observe the document for navigation changes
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
      const buttonExists = !!document.getElementById('dh-sidenav-burger-button');
      if (!buttonExists) {
        Log.warn(LOG_SOURCE, 'Burger button removed from DOM, re-initializing...');
        this._createBurgerButton(true);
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
    if (!this._headerElement) return;

    // If button already exists in DOM and not forced, skip re-creating
    if (!force && document.getElementById('dh-sidenav-burger-button')) {
      this._burgerButton = document.getElementById('dh-sidenav-burger-button') as HTMLButtonElement;
      return;
    }

    // Remove old button reference if it exists
    if (this._burgerButton && this._burgerButton.parentElement) {
      this._burgerButton.parentElement.removeChild(this._burgerButton);
    }

    // Find the header menu root container
    const menuRoot = this._headerElement.querySelector('#dh-header-menu-root') as HTMLElement | null;
    
    if (!menuRoot) {
      Log.warn(LOG_SOURCE, 'Header menu root (#dh-header-menu-root) not found, burger button will be placed at end of header');
    }

    // Create burger button
    this._burgerButton = document.createElement('button');
    this._burgerButton.id = 'dh-sidenav-burger-button';
    this._burgerButton.className = 'dh-sidenav-burger-button';
    this._burgerButton.setAttribute('aria-label', 'Toggle side navigation');
    this._burgerButton.setAttribute('aria-expanded', 'false');
    this._burgerButton.setAttribute('type', 'button');

    // Burger icon SVG
    this._burgerButton.innerHTML = `
      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path fill-rule="evenodd" clip-rule="evenodd" d="M4 18H20C20.55 18 21 17.55 21 17C21 16.45 20.55 16 20 16H4C3.45 16 3 16.45 3 17C3 17.55 3.45 18 4 18ZM4 13H20C20.55 13 21 12.55 21 12C21 11.45 20.55 11 20 11H4C3.45 11 3 11.45 3 12C3 12.55 3.45 13 4 13ZM3 7C3 7.55 3.45 8 4 8H20C20.55 8 21 7.55 21 7C21 6.45 20.55 6 20 6H4C3.45 6 3 6.45 3 7Z" fill="currentColor"/>
      </svg>
    `;

    // Add click event
    this._burgerButton.addEventListener('click', () => this._toggleSideNav());

    // Insert before menu root, or append to header if menu root not found
    if (menuRoot && menuRoot.parentElement) {
      menuRoot.parentElement.insertBefore(this._burgerButton, menuRoot);
      Log.info(LOG_SOURCE, 'Burger button placed before header menu');
    } else {
      this._headerElement.appendChild(this._burgerButton);
      Log.info(LOG_SOURCE, 'Burger button appended to header (menu root not found)');
    }

    this._observeHeaderForBurgerButton();
  }

  /**
   * Create and inject the close (X) button in the side navigation
   */
  private _createCloseButton(): void {
    // Find the side navigation container
    const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
    
    if (!sideNav) {
      // If side nav doesn't exist yet, wait for it
      const observer = new MutationObserver(() => {
        const nav = document.querySelector('.Files-leftNav') as HTMLElement | null;
        if (nav && !this._closeButton) {
          this._insertCloseButton(nav);
          observer.disconnect();
        }
      });
      
      observer.observe(document.body, {
        childList: true,
        subtree: true
      });
      
      // Also try immediately in case it already exists
      setTimeout(() => {
        const nav = document.querySelector('.Files-leftNav') as HTMLElement | null;
        if (nav && !this._closeButton) {
          this._insertCloseButton(nav);
          observer.disconnect();
        }
      }, 1000);
      
      return;
    }
    
    this._insertCloseButton(sideNav);
  }

  /**
   * Insert the close button into the side navigation
   */
  private _insertCloseButton(sideNav: HTMLElement): void {
    // Check if close button already exists
    if (sideNav.querySelector('.dh-sidenav-close-button')) {
      return;
    }

    // Create close button
    this._closeButton = document.createElement('button');
    this._closeButton.className = 'dh-sidenav-close-button';
    this._closeButton.setAttribute('aria-label', 'Close side navigation');
    this._closeButton.setAttribute('type', 'button');

    // X icon SVG
    this._closeButton.innerHTML = `
      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M19 6.41L17.59 5L12 10.59L6.41 5L5 6.41L10.59 12L5 17.59L6.41 19L12 13.41L17.59 19L19 17.59L13.41 12L19 6.41Z" fill="currentColor"/>
      </svg>
    `;

    // Add click event to close side nav
    this._closeButton.addEventListener('click', () => {
      this._closeSideNav();
    });

    // Insert at the beginning of the side nav (top)
    const leftPane = sideNav.querySelector('.LeftPane') as HTMLElement | null;
    if (leftPane) {
      leftPane.insertBefore(this._closeButton, leftPane.firstChild);
    } else {
      sideNav.insertBefore(this._closeButton, sideNav.firstChild);
    }

    Log.info(LOG_SOURCE, 'Close button added to side navigation');
  }

  /**
   * Toggle the side navigation visibility
   */
  private _toggleSideNav(): void {
    const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
    
    if (!sideNav) {
      Log.warn(LOG_SOURCE, 'Side navigation (.Files-leftNav) not found');
      return;
    }

    this._isNavOpen = !this._isNavOpen;

    if (this._isNavOpen) {
      // Open side nav - overlay mode
      sideNav.style.display = 'block';
      sideNav.style.visibility = 'visible';
      document.body.classList.add('sidenav-open');
      
      // Prevent body scroll when overlay is open
      document.body.style.overflow = 'hidden';
      
      if (this._burgerButton) {
        this._burgerButton.classList.add('active');
        this._burgerButton.setAttribute('aria-expanded', 'true');
      }

      Log.info(LOG_SOURCE, 'Side navigation opened (overlay mode)');
      return;
    }

    this._closeSideNav(false, sideNav);
  }

  /**
   * Close the side navigation without toggling state
   */
  private _closeSideNav(force: boolean = false, sideNav?: HTMLElement): void {
    const nav = sideNav ?? (document.querySelector('.Files-leftNav') as HTMLElement | null);
    if (!nav) {
      return;
    }

    const navIsVisible = this._isNavVisible(nav);

    if (!this._isNavOpen && !force && !navIsVisible) {
      return;
    }

    this._isNavOpen = false;
    nav.style.transform = 'translateX(-100%)';
    nav.style.visibility = 'hidden';
    document.body.classList.remove('sidenav-open');
    document.body.style.overflow = '';

    if (this._burgerButton) {
      this._burgerButton.classList.remove('active');
      this._burgerButton.setAttribute('aria-expanded', 'false');
    }

    setTimeout(() => {
      if (!this._isNavOpen) {
        nav.style.display = 'none';
      }
    }, 300);

    Log.info(LOG_SOURCE, 'Side navigation closed');
  }

  /**
   * Determine if the SharePoint nav is currently visible even if our toggle state disagrees
   */
  private _isNavVisible(nav: HTMLElement): boolean {
    const style = window.getComputedStyle(nav);
    if (style.display !== 'none' && style.visibility !== 'hidden' && style.transform !== 'matrix(1, 0, 0, 1, -100, 0)') {
      return true;
    }

    return nav.offsetParent !== null;
  }

  /**
   * Add class names to elements for external CSS styling
   * Styles should be loaded externally via SideNavBurgerButton.css
   */
  private _addClassNames(): void {
    // Add class to body for side nav state management
    document.body.classList.add('dh-sidenav-enabled');
    
    // Add class to side nav container when it exists
    const sideNav = document.querySelector('.Files-leftNav') as HTMLElement | null;
    if (sideNav) {
      sideNav.classList.add('dh-sidenav-overlay');
    }
    
    Log.info(LOG_SOURCE, 'Class names added for external CSS styling');
  }

  /**
   * Dispose and clean up
   */
  public dispose(): void {
    if (this._burgerButton && this._burgerButton.parentElement) {
      this._burgerButton.parentElement.removeChild(this._burgerButton);
      this._burgerButton = null;
    }

    if (this._closeButton && this._closeButton.parentElement) {
      this._closeButton.parentElement.removeChild(this._closeButton);
      this._closeButton = null;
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

    document.body.classList.remove('sidenav-open');
    document.body.classList.remove('dh-sidenav-enabled');
    this._isInitialized = false;
    this._isNavOpen = false;
    Log.info(LOG_SOURCE, 'Burger button disposed');
  }
}

