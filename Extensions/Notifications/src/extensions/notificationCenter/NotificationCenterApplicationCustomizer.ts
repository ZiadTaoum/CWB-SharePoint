import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { spfi, SPFI } from '@pnp/sp';
import { SPFx } from '@pnp/sp';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import "@pnp/sp/site-groups/web";

import "@pnp/sp/site-groups";
import { ToastService } from './services/ToastService';
import { LoggerService } from './services/logService';


// import { logToList } from "./services/SpLogger"; // disabled: avoid WebPartLogs REST writes (400s)

export interface INotificationCenterApplicationCustomizerProperties { }

export default class NotificationCenterApplicationCustomizer
  extends BaseApplicationCustomizer<INotificationCenterApplicationCustomizerProperties> {

  private _sp: SPFI;
  private _englishSiteSp: SPFI; // New SP instance for English site
  private _careerAdminSp: SPFI; // SP instance for Career admin site (ManageCareer)
  private _toastService: ToastService;
  private _currentSiteLanguage: string; // Add this to track current site language
  private _isInitialized: boolean = false; // Track initialization state
  private _assetsBaseUrl: string | null = null;
  private _currentUserNameId: string = "";
  private _pollIntervalId: number | undefined;
  private _bellObserver: MutationObserver | undefined; // Tracks the bell-anchor observer so navigation re-inits don't leak observers.
  private _bellObserverTimeoutId: number | undefined;  // Fallback disconnect timer for the bell observer.
  private _shownNotificationIds: Set<number> = new Set<number>();
  private _canShowToasts: boolean = false;
  private _toastWaitIntervalId: number | undefined;
  private _loaderHiddenHandler: ((event: Event) => void) | undefined;
  private _pendingToastActions: Array<() => void> = [];
  private _lastEditCheckTimestamp: string = new Date(Date.now() - 15 * 60 * 1000).toISOString();
  // Remembers the last Modified timestamp we already cleared receipts for, keyed by item Id.
  // Prevents an endless clear -> Modified bump -> re-detect -> clear loop.
  private _processedEditSignatures: Map<number, string> = new Map<number, string>();
  private static readonly WATCHED_FIELDS = [
  "Title",
  "NotificationText",
  "NotificationDetails",
  "SendToAll",
  "Language"
];

  // Caches to avoid repeated siteGroups calls which caused many 404s
  private _groupMembersCache: Map<number, number[] | null> = new Map();
  private _isGroupCache: Map<number, boolean> = new Map();
  // Optional in-flight map to de-dupe concurrent requests
  private _groupMembersInFlight: Map<number, Promise<number[] | null>> = new Map();
  private _isGroupInFlight: Map<number, Promise<boolean>> = new Map();
  // Cache for available groups on each site to prevent 404s
  private _availableGroupsCache: Map<string, Set<number>> = new Map();

  public async onInit(): Promise<void> {

    // Skip when running inside iframe preview
    const urlParams = new URLSearchParams(window.location.search);
    if (urlParams.get('inIframe') === 'true') {
      //console.log('⚠️ Notifications extension skipped - page loaded in iframe');
      
      // Listen for notification updates/deletions from the All Notifications listing web part
    window.addEventListener('career:notifications:updated', () => {
      const badge: HTMLElement = (this as any)._notificationBadge;
      if (badge) {
        void this._updateBadgeCount(badge);
      }
      const panel: HTMLElement = (this as any)._notificationPanel;
      if (panel?.style.display === 'block') {
        void this._loadNotifications(panel);
      }
    });
      
      return Promise.resolve();
    }

    // Initialize regular SP instance
    this._sp = spfi().using(SPFx(this.context));

    // Initialize English site SP instance
    const tenantUrl = this.context.pageContext.site.absoluteUrl;
    const baseSiteUrl = tenantUrl.replace(/\/(arabic|english)(\/.*)?$/i, '').replace(/\/$/, '');
    const parentSiteUrl = `${baseSiteUrl}/English`;
    this._englishSiteSp = spfi(parentSiteUrl).using(SPFx(this.context));

    // Initialize Career admin SP instance
    const manageCareerUrl = `${baseSiteUrl}/English/admin/ManageCareer`;
    this._careerAdminSp = spfi(manageCareerUrl).using(SPFx(this.context));
    LoggerService.init(this.context);
    // Determine current site language based on URL
    this._currentSiteLanguage = this._getCurrentSiteLanguage();
    // console.log(`🌐 Current site language: ${this._currentSiteLanguage}`);

    this._toastService = ToastService.getInstance();
    this._initializeToastGate();
    const user: any = await this._sp.web.currentUser();
    (this as any)._currentUserId = user.Id;
    this._currentUserNameId = (user && user.UserId && user.UserId.NameId != null) ? String(user.UserId.NameId) : "";
    (this as any)._currentUserNameId = this._currentUserNameId;

    // Initialize notification bell
    this._waitForBellAnchor();

    // Watch for dynamically rendered notifications and add collapse arrows
    this.setupNotificationCollapseObserver();

    // Hook into SharePoint navigation events to re-initialize on page changes
    this.context.application.navigatedEvent.add(this, () => {
      //console.log("🔄 Navigation detected in notifications, re-initializing...");
      this._isInitialized = false; // Reset initialization state
      this._stopPolling();
      this._waitForBellAnchor();
    });

    return Promise.resolve();
  }

  private _isCareerPortalContext(): boolean {
    try {
      const href = (typeof window !== 'undefined' && window.location?.href) ? window.location.href.toLowerCase() : '';
      return href.includes('/english/career') || href.includes('/arabic/career');
    } catch {
      return false;
    }
  }

  private _getCareerNotificationsPageUrl(): string {
    const base = this._getAssetsBaseUrl();
    const href = (typeof window !== 'undefined' && window.location?.href) ? window.location.href.toLowerCase() : '';
    const isArabicCareer = href.includes('/arabic/career') || (this._currentSiteLanguage || '').toLowerCase() === 'arabic';
    return `${base}/${isArabicCareer ? 'Arabic' : 'English'}/Career/SitePages/Notifications.aspx`;
  }

  private async _getCareerUserNameId(): Promise<string> {
    if (this._currentUserNameId) {
      return this._currentUserNameId;
    }

    try {
      const user: any = await this._sp.web.currentUser();
      if (user && user.UserId && user.UserId.NameId != null) {
        this._currentUserNameId = String(user.UserId.NameId);
        (this as any)._currentUserNameId = this._currentUserNameId;
        return this._currentUserNameId;
      }
    } catch {
      // ignore
    }

    try {
      const res = await fetch(`${this.context.pageContext.web.absoluteUrl}/_api/web/currentuser`, {
        headers: { 'Accept': 'application/json;odata=verbose' }
      });
      if (res.ok) {
        const data = await res.json();
        const u = data.d || data;
        if (u && u.UserId && u.UserId.NameId != null) {
          this._currentUserNameId = String(u.UserId.NameId);
          (this as any)._currentUserNameId = this._currentUserNameId;
          return this._currentUserNameId;
        }
      }
    } catch {
      // ignore
    }

    return "";
  }

  private _stopPolling(): void {
    if (this._pollIntervalId !== undefined) {
      clearInterval(this._pollIntervalId);
      this._pollIntervalId = undefined;
    }
  }

  private _initializeToastGate(): void {
    if (!this._isLoaderBlockingToasts()) {
      this._unlockToastsAndFlush();
      return;
    }

    this._canShowToasts = false;

    if (!this._loaderHiddenHandler) {
      this._loaderHiddenHandler = () => {
        this._unlockToastsAndFlush();
      };
      window.addEventListener('dahc:loader:hidden', this._loaderHiddenHandler as EventListener);
    }

    if (this._toastWaitIntervalId !== undefined) {
      return;
    }

    this._toastWaitIntervalId = window.setInterval(() => {
      if (!this._isLoaderBlockingToasts()) {
        this._unlockToastsAndFlush();
      }
    }, 250);
  }

  private _isLoaderBlockingToasts(): boolean {
    const loaderFlag = !!(window as any).__dahcLoaderVisible;
    const loaderElement = document.getElementById('dahc-simple-loader');
    return loaderFlag || !!loaderElement;
  }

  private _unlockToastsAndFlush(): void {
    this._canShowToasts = true;

    if (this._toastWaitIntervalId !== undefined) {
      clearInterval(this._toastWaitIntervalId);
      this._toastWaitIntervalId = undefined;
    }

    if (this._loaderHiddenHandler) {
      window.removeEventListener('dahc:loader:hidden', this._loaderHiddenHandler as EventListener);
      this._loaderHiddenHandler = undefined;
    }

    if (this._pendingToastActions.length === 0) {
      return;
    }

    const pending = [...this._pendingToastActions];
    this._pendingToastActions = [];
    pending.forEach((showToast) => {
      try {
        showToast();
      } catch {
        // Keep toast queue resilient.
      }
    });
  }

  private _runOrQueueToast(action: () => void): void {
    if (this._canShowToasts && !this._isLoaderBlockingToasts()) {
      action();
      return;
    }

    this._pendingToastActions.push(action);
    this._initializeToastGate();
  }

  // Add method to determine current site language
  private _getCurrentSiteLanguage(): string {
    const currentUrl = this.context.pageContext.site.absoluteUrl.toLowerCase();
    // console.log(`🔍 Checking site URL for language detection: ${currentUrl}`);

    if (currentUrl.includes('/arabic')) {
      // console.log(`✅ Detected Arabic site`);
      return 'Arabic';
    } else if (currentUrl.includes('/english')) {
      // console.log(`✅ Detected English site`);
      return 'English';
    }

    // Also check the current page URL as fallback
    const pageUrl = window.location.href.toLowerCase();
    // console.log(`🔍 Fallback: Checking page URL: ${pageUrl}`);

    if (pageUrl.includes('/arabic')) {
      // console.log(`✅ Detected Arabic site from page URL`);
      return 'Arabic';
    } else if (pageUrl.includes('/english')) {
      // console.log(`✅ Detected English site from page URL`);
      return 'English';
    }

    // Default fallback
    // console.log(`⚠️ Could not detect language, defaulting to English`);
    return 'English';
  }

  private _getAssetsBaseUrl(): string {
    if (this._assetsBaseUrl) {
      return this._assetsBaseUrl;
    }

    // Prefer the site collection root so assets always resolve to the main site
    // (e.g. https://.../sites/Dev-DubaiHealth) regardless of the subweb
    // (English, Arabic, Template01, etc.) the user is currently in.
    const siteUrl = this.context?.pageContext?.site?.absoluteUrl;
    if (siteUrl) {
      const normalizedSiteUrl = siteUrl.replace(/\/(arabic|english)(\/.*)?$/i, '').replace(/\/$/, '');
      this._assetsBaseUrl = normalizedSiteUrl || siteUrl;
      return this._assetsBaseUrl;
    }

    // Fallback to the current web URL and strip known language paths if present
    const webUrl = this.context?.pageContext?.web?.absoluteUrl || '';

    const fallback = (typeof window !== 'undefined' && window.location?.origin) ? window.location.origin : '';
    const baseUrl = webUrl || fallback;

    const normalizedUrl = baseUrl.replace(/\/(arabic|english)(\/.*)?$/i, '').replace(/\/$/, '');
    this._assetsBaseUrl = normalizedUrl || baseUrl;

    return this._assetsBaseUrl;
  }

  private async log(
    level: "Error" | "Warning" | "Info" | "Debug",
    message: string,
    details?: any,
    stack?: string
  ) {
    // WebPartLogs disabled -> keep a safe console-only logger for local debugging
    try {
      // const payloadDetails = (typeof details === 'string') ? { message: details } : (details || {});
      // console[level === 'Error' ? 'error' : (level === 'Warning' ? 'warn' : 'log')](
      //   `[WebPartLog ${level}] NotificationCenter: ${message}`,
      //   {
      //     ...payloadDetails,
      //     pageUrl: typeof window !== 'undefined' ? window.location.href : '',
      //     userEmail: this.context?.pageContext?.user?.email,
      //     userDisplayName: this.context?.pageContext?.user?.displayName
      //   },
      //   stack
      // );
    } catch {
      // never throw from logger
    }
  }

  private _waitForBellAnchor(): void {
    // Disconnect any observer from a previous navigation so we never stack
    // multiple document.body observers across SPA navigations.
    this._disconnectBellObserver();

    const tryInject = () => {
      const bellAnchor = document.querySelector('.notification')?.parentElement as HTMLElement;
      if (bellAnchor && !this._isInitialized) {
        //console.log('🔔 Bell anchor found, injecting notification badge...');
        this._injectBadge(bellAnchor);
        this._isInitialized = true;

        // Disconnect observer once initialized
        this._disconnectBellObserver();
        return true;
      }
      return false;
    };

    // Try immediate injection first
    if (tryInject()) {
      return;
    }

    //console.log('🔔 Bell icon not found, starting MutationObserver...');

    // Set up MutationObserver to watch for notification elements
    const observer = new MutationObserver((mutations) => {
      mutations.forEach((mutation) => {
        if (mutation.type === 'childList' && mutation.addedNodes.length > 0) {
          // Check if any added nodes contain our target elements
          mutation.addedNodes.forEach((node) => {
            if (node.nodeType === Node.ELEMENT_NODE) {
              const element = node as Element;
              // Check if this element or its children contain our notification bell
              if (element.classList?.contains('notification') ||
                element.querySelector?.('.notification')) {
                //console.log('🔔 MutationObserver detected notification bell');
                tryInject();
              }
            }
          });
        }
      });
    });

    // Track on the instance so a later navigation can disconnect it.
    this._bellObserver = observer;

    // Start observing the document body for changes
    observer.observe(document.body, {
      childList: true,
      subtree: true,
      attributes: false,
      characterData: false
    });

    // Fallback: disconnect observer after 30 seconds to prevent memory leaks
    this._bellObserverTimeoutId = window.setTimeout(() => {
      if (this._bellObserver && !this._isInitialized) {
        // console.warn('🔔 Bell icon not found after 30 seconds, disconnecting observer');
        this._disconnectBellObserver();
      }
    }, 30000);
  }

  // Disconnect and clear the bell-anchor observer and its fallback timer.
  // Safe to call repeatedly; used on navigation and once the badge is injected.
  private _disconnectBellObserver(): void {
    if (this._bellObserver) {
      this._bellObserver.disconnect();
      this._bellObserver = undefined;
    }
    if (this._bellObserverTimeoutId !== undefined) {
      clearTimeout(this._bellObserverTimeoutId);
      this._bellObserverTimeoutId = undefined;
    }
  }

  private _injectBadge(bellAnchor: HTMLElement): void {
    if (bellAnchor.querySelector('.spfx-notification-badge')) {
      //console.log('🔔 Badge already exists, skipping injection');
      return;
    }

    //console.log('🔔 Injecting notification badge into bell anchor...');
    //console.log('🔔 Bell anchor element:', bellAnchor);

    const badge = document.createElement('span');
    badge.className = 'spfx-notification-badge';
    badge.style.position = 'absolute';
    badge.style.top = '-8px';
    badge.style.right = '-13px';
    badge.style.backgroundColor = 'red';
    badge.style.color = 'white';
    badge.style.borderRadius = '50%';
    badge.style.fontSize = '12px';
    badge.style.fontWeight = 'bold';
    badge.style.minWidth = '20px';
    badge.style.textAlign = 'center';
    badge.style.display = 'none';
    badge.style.zIndex = '10';
    badge.style.pointerEvents = 'none';
    badge.setAttribute('role', 'status');
    badge.setAttribute('aria-live', 'polite');

    // Create panel
    const panel = document.createElement('div');
    panel.className = 'spfx-notification-panel';
    panel.style.position = 'absolute';
    panel.style.top = '30px';
    panel.style.right = '0px';
    panel.style.backgroundColor = 'white';
    panel.style.border = '1px solid #ccc';
    panel.style.borderRadius = '6px';
    panel.style.padding = '10px';
    panel.style.width = '320px';
    panel.style.boxShadow = '0 4px 8px rgba(0,0,0,0.2)';
    panel.style.zIndex = '9999';
    panel.style.display = 'none';
    panel.style.maxHeight = '400px';
    panel.style.overflowY = 'auto';

    // Make the bell clickable to show panel
    bellAnchor.addEventListener('click', (e) => {
      //console.log('🔔 Bell clicked!', e);
      e.stopPropagation();
      const isVisible = panel.style.display === 'block';
      panel.style.display = isVisible ? 'none' : 'block';

      if (!isVisible) {
        //console.log('🔔 Loading notifications panel...');
        void this._loadNotifications(panel);
      }
    });

    // Close panel when clicking outside
    document.addEventListener('click', (e) => {
      if (!bellAnchor.contains(e.target as Node) && !panel.contains(e.target as Node)) {
        panel.style.display = 'none';
      }
    });

    // Mount all elements
    bellAnchor.style.position = 'relative';
    bellAnchor.appendChild(badge);
    bellAnchor.appendChild(panel);

    (this as any)._notificationBadge = badge;
    (this as any)._notificationPanel = panel;

    this._pollNotifications(badge);
  }

  private async _getAvailableGroups(spInstance: SPFI, siteUrl: string): Promise<Set<number>> {
    if (this._availableGroupsCache.has(siteUrl)) {
      return this._availableGroupsCache.get(siteUrl)!;
    }

    try {
      const groups = await spInstance.web.siteGroups.select("Id")() as { Id: number }[]; // 
      const groupIds = new Set<number>(groups.map(g => g.Id)); // 
      this._availableGroupsCache.set(siteUrl, groupIds);
      return groupIds;
    } catch (error) {
      await LoggerService.logError(error, "Notification Extension");

      const emptySet = new Set<number>();
      this._availableGroupsCache.set(siteUrl, emptySet);
      return emptySet;
    }
  }

  // Helper: try to read group members from a given SP instance (returns null on not-found / error)
  private async _tryGetGroupMembersFrom(spInstance: SPFI, groupId: number): Promise<number[] | null> {
    try {
      // Get the site URL for this SP instance
      const siteUrl = (spInstance as any)?.baseUrl || 'unknown';

      // Check if this group exists on this site first
      const availableGroups = await this._getAvailableGroups(spInstance, siteUrl);
      if (!availableGroups.has(groupId)) {
        // Group doesn't exist on this site, skip the API call
        return null;
      }

      const users = await spInstance.web.siteGroups.getById(groupId).users.select("Id")();
      if (!Array.isArray(users)) return null;
      return users.map((u: any) => u.Id);
    } catch (e: any) {
      await LoggerService.logError(e, "Notification Extension");

      // Completely silent - no logging for any errors to avoid console noise
      return null;
    }
  }

  // Helper method to resolve group members - try English site, current web, then site-collection root
  private async _getGroupMembers(groupId: number): Promise<number[]> {
    // Return cached value if available
    if (this._groupMembersCache.has(groupId)) {
      return this._groupMembersCache.get(groupId) || [];
    }

    // De-duplicate concurrent lookups
    if (this._groupMembersInFlight.has(groupId)) {
      return (await this._groupMembersInFlight.get(groupId)) || [];
    }

    const promise = (async () => {
      try {
        const abs = this.context.pageContext.site.absoluteUrl;
        const u = new URL(abs);
        const segs = u.pathname.split('/').filter(Boolean);
        const siteCollectionPath = segs.length >= 2 ? [segs[0], segs[1]].join('/') : segs.join('/');
        const siteCollectionUrl = `${u.origin}/${siteCollectionPath}`;

        const candidates: SPFI[] = [
          this._englishSiteSp, // most likely (explicit English web)
          this._sp,            // current web binding
          spfi(siteCollectionUrl).using(SPFx(this.context)) // site-collection root
        ];

        for (const spInstance of candidates) {
          if (!spInstance) continue;
          const members = await this._tryGetGroupMembersFrom(spInstance, groupId);
          if (members && members.length > 0) {
            this._groupMembersCache.set(groupId, members);
            return members;
          }
          if (Array.isArray(members) && members.length === 0) {
            // group exists but no members
            this._groupMembersCache.set(groupId, []);
            return [];
          }
        }

        // Not found
        this._groupMembersCache.set(groupId, []);
        return [];
      } catch (error) {
        await LoggerService.logError(error, "Notification Extension");

        // console.warn(`Could not resolve members for group ID ${groupId}:`, error);
        this._groupMembersCache.set(groupId, []);
        return [];
      } finally {
        this._groupMembersInFlight.delete(groupId);
      }
    })();

    this._groupMembersInFlight.set(groupId, promise);
    return (await promise) || [];
  }

  // Helper method to check if a target is a group - try multiple webs similar to above
  private async _isTargetAGroup(targetId: number): Promise<boolean> {
    // Check cache first
    if (this._isGroupCache.has(targetId)) return this._isGroupCache.get(targetId) || false;
    if (this._isGroupInFlight.has(targetId)) return (await this._isGroupInFlight.get(targetId)) ?? false;

    const promise = (async () => {
      try {
        const abs = this.context.pageContext.site.absoluteUrl;
        const u = new URL(abs);
        const segs = u.pathname.split('/').filter(Boolean);
        const siteCollectionPath = segs.length >= 2 ? [segs[0], segs[1]].join('/') : segs.join('');
        const siteCollectionUrl = `${u.origin}/${siteCollectionPath}`;

        const candidates: { name: string; sp: SPFI; url: string }[] = [
          { name: 'english', sp: this._englishSiteSp, url: (this._englishSiteSp as any)?.baseUrl || `${u.origin}/English` },
          { name: 'current', sp: this._sp, url: (this._sp as any)?.baseUrl || abs },
          { name: 'siteCollection', sp: spfi(siteCollectionUrl).using(SPFx(this.context)), url: siteCollectionUrl }
        ];

        for (const c of candidates) {
          if (!c.sp) continue;
          try {
            // Check if this group exists on this site first
            const availableGroups = await this._getAvailableGroups(c.sp, c.url);
            if (!availableGroups.has(targetId)) {
              // Group doesn't exist on this site, skip the API call
              continue;
            }

            const g = await c.sp.web.siteGroups.getById(targetId).select("Id", "Title")();
            if (g && g.Id) {
              // Found the group on this web
              this._isGroupCache.set(targetId, true);
              return true;
            }
          } catch (error: any) {
            await LoggerService.logError(error, "Notification Extension");

            // Completely silent - no logging for any errors to avoid console noise
            // Continue to next candidate
          }
        }

        // Not found on any candidate web -> cache false with no logging
        this._isGroupCache.set(targetId, false);
        return false;
      } finally {
        this._isGroupInFlight.delete(targetId);
      }
    })();

    this._isGroupInFlight.set(targetId, promise);
    return await promise;
  }

  // Helper method to expand all target users (including group members)
  private async _expandTargetUsers(targetUsers: any[]): Promise<number[]> {
    const allUserIds: Set<number> = new Set();

    for (const target of targetUsers) {
      try {
        // Always add the target ID first (fallback)
        allUserIds.add(target.Id);

        // Check if this target is a group
        const isGroup = await this._isTargetAGroup(target.Id);

        if (isGroup) {
          // console.log(`Expanding group: ${target.Title || target.Id} (ID: ${target.Id})`);
          const groupMembers = await this._getGroupMembers(target.Id);
          groupMembers.forEach(userId => allUserIds.add(userId));
        } else {
          // console.log(`Target ${target.Title || target.Id} (ID: ${target.Id}) is a user`);
        }
      } catch (error) {
        await LoggerService.logError(error, "Notification Extension");

        // console.warn(`Error processing target user/group ${target.Id}:`, error);
        // Still add the ID as fallback
        allUserIds.add(target.Id);
      }
    }

    // console.log(`Expanded target users: ${Array.from(allUserIds).join(', ')}`);
    return Array.from(allUserIds);
  }

  // Helper method to check if notification should be shown on current site
  private _shouldShowNotificationOnCurrentSite(notification: any): boolean {
    // console.log(`🔍 Checking notification "${notification.Title}" - Language field value:`, notification.Language, `Current site: ${this._currentSiteLanguage}`);

    // If Language field is empty/null/undefined, show on both sites (backward compatibility)
    if (!notification.Language ||
      notification.Language === '' ||
      notification.Language === null ||
      notification.Language === undefined ||
      notification.Language.toString().trim() === '') {
      // console.log(`✅ Showing notification (no language set) on ${this._currentSiteLanguage} site`);
      return true;
    }

    // Get the actual language value - handle both string and object cases
    let notificationLanguageValue = '';
    if (typeof notification.Language === 'string') {
      notificationLanguageValue = notification.Language;
    } else if (notification.Language && typeof notification.Language === 'object') {
      // Handle case where Language might be an object with a value property
      notificationLanguageValue = notification.Language.Value || notification.Language.toString();
    } else {
      notificationLanguageValue = notification.Language.toString();
    }

    // Clean and compare
    const notificationLanguage = notificationLanguageValue.toLowerCase().trim();
    const currentLanguage = this._currentSiteLanguage.toLowerCase().trim();

    const shouldShow = notificationLanguage === currentLanguage;
    // console.log(`${shouldShow ? '✅' : '❌'} Language match: "${notificationLanguage}" === "${currentLanguage}" = ${shouldShow}`);

    return shouldShow;
  }

  // Enhanced method to fetch notifications - UPDATED to include Language filtering
  private async _fetchNotificationsForUser(userId: number): Promise<any[]> {
    if (this._isCareerPortalContext()) {
      try {
        const nameId = await this._getCareerUserNameId();
        const targetUserId = nameId || (userId ? String(userId) : '');
        if (!targetUserId) {
          return [];
        }

        const filterClause = (nameId && userId && String(userId) !== nameId)
          ? `(UserID eq '${nameId}') or (UserID eq '${userId}')`
          : `UserID eq '${targetUserId}'`;

        const items = await this._careerAdminSp.web.lists.getByTitle("Notifications").items
          .select("Id", "Title", "JobID", "UserID", "Status", "IsView", "Created")
          .filter(filterClause)
          .orderBy("Created", false)
          .top(100)();
        return items;
      } catch (err) {
        await LoggerService.logError(err, "Notification Extension");
        return [];
      }
    }
    try {
      // console.log(`🔍 Fetching notifications for user ID: ${userId} from English site for ${this._currentSiteLanguage} site`);

      const items = await this._englishSiteSp.web.lists.getByTitle("Notifications").items
        .select("Id", "IsRead", "NotificationText", "Title", "Created", "NotificationDetails", "SendToAll", "Language", "TargetUsers/Id", "TargetUsers/Title", "ReadByUsers/Id")
        .expand("TargetUsers", "ReadByUsers")
        .orderBy("Created", false)
        .top(100)();

      // console.log(`📋 Found ${items.length} total notifications from English site`);

      // Filter notifications that apply to this user AND this site
      const userNotifications: any[] = [];

      for (const item of items) {
        try {
          // First check if notification should be shown on current site
          if (!this._shouldShowNotificationOnCurrentSite(item)) {
            // console.log(`🚫 Skipping notification "${item.Title}" - not for ${this._currentSiteLanguage} site (Language: ${item.Language || 'empty'})`);
            continue;
          }

          // Include SendToAll notifications
          if (item.SendToAll) {
            // console.log(`📢 Including SendToAll notification for ${this._currentSiteLanguage}: ${item.Title}`);
            userNotifications.push(item);
            continue;
          }

          // Check if user is directly targeted or member of targeted group
          if (item.TargetUsers && item.TargetUsers.length > 0) {
            // console.log(`🎯 Checking targeted notification for ${this._currentSiteLanguage}: ${item.Title} with ${item.TargetUsers.length} targets`);

            // Simple check first - is user directly in TargetUsers?
            const directlyTargeted = item.TargetUsers.some((target: any) => target.Id === userId);

            if (directlyTargeted) {
              // console.log(`✅ User directly targeted in ${this._currentSiteLanguage} notification: ${item.Title}`);
              userNotifications.push(item);
            } else {
              // Try group expansion
              try {
                const expandedUserIds = await this._expandTargetUsers(item.TargetUsers);
                if (expandedUserIds.includes(userId)) {
                  // console.log(`✅ User found through group expansion in ${this._currentSiteLanguage} notification: ${item.Title}`);
                  userNotifications.push(item);
                } else {
                  // console.log(`❌ User not found in expanded targets for ${this._currentSiteLanguage} notification: ${item.Title}`);
                }
              } catch (expansionError) {
                await LoggerService.logError(expansionError, "Notification Extension");

                // console.warn(`⚠️ Group expansion failed for ${this._currentSiteLanguage} notification ${item.Title}, checking direct targeting only:`, expansionError);
                // Fallback to direct targeting only
                if (directlyTargeted) {
                  userNotifications.push(item);
                }
              }
            }
          } else {
            // console.log(`⚪ Notification ${item.Title} has no targets, skipping`);
          }
        } catch (itemError) {
          await LoggerService.logError(itemError, "Notification Extension");

          // console.error(`❌ Error processing notification ${item.Id}:`, itemError);
          // Continue with other notifications
        }
      }

      // console.log(`✅ Returning ${userNotifications.length} ${this._currentSiteLanguage} notifications for user ${userId} from English site`);
      return userNotifications;
    } catch (err) {
      await LoggerService.logError(err, "Notification Extension");

      // console.error(`❌ Error fetching ${this._currentSiteLanguage} notifications from English site:`, err);

      // Fallback to original simple query on English site with language filter
      // console.log(`🔄 Attempting fallback query for ${this._currentSiteLanguage} on English site...`);
      try {
        // Create filter for language - include items where Language is null/empty OR matches current site
        const languageFilter = `(Language eq null) or (Language eq '') or (substringof('${this._currentSiteLanguage}', Language))`;
        const targetFilter = `(TargetUsers/Id eq ${userId}) or (SendToAll eq 1)`;
        const combinedFilter = `(${languageFilter}) and (${targetFilter})`;

        const fallbackItems = await this._englishSiteSp.web.lists.getByTitle("Notifications").items
          .select("Id", "IsRead", "NotificationText", "Title", "Created", "NotificationDetails", "SendToAll", "Language", "TargetUsers/Id", "ReadByUsers/Id")
          .filter(combinedFilter)
          .expand("TargetUsers", "ReadByUsers")
          .orderBy("Created", false)
          .top(100)();

        // console.log(`✅ Fallback query returned ${fallbackItems.length} ${this._currentSiteLanguage} notifications from English site`);
        return fallbackItems;
      } catch (fallbackError) {
        await LoggerService.logError(fallbackError, "Notification Extension");

        // console.error(`❌ Fallback query also failed for ${this._currentSiteLanguage} on English site:`, fallbackError);
        return [];
      }
    }
  }

  // UPDATED: Enhanced method to check if notification is unread (handles both SendToAll and group-targeted notifications)
  private _isNotificationUnreadForUser(notification: any, userId: number): boolean {
    if (this._isCareerPortalContext()) {
      return !notification?.IsView;
    }
    // For both SendToAll and group-targeted notifications, check if user is NOT in ReadByUsers
    const readByUsers = notification.ReadByUsers || [];
    return !readByUsers.some((user: any) => user.Id === userId);
  }

  // Add this helper method to check if all targets have read the notification - UPDATED to use English site
  private async _checkAllTargetsHaveRead(notificationId: number): Promise<boolean> {
    try {
      const notification = await this._englishSiteSp.web.lists.getByTitle("Notifications").items
        .getById(notificationId)
        .select("Id", "SendToAll", "ReadByUsers/Id", "TargetUsers/Id")
        .expand("ReadByUsers", "TargetUsers")();

      // For SendToAll notifications, we'll never auto-mark as IsRead=true
      // since we can't track all possible recipients
      if (notification.SendToAll) {
        return false;
      }

      const readByUserIds = notification.ReadByUsers?.map((u: any) => u.Id) || [];
      const targetUserIds = await this._expandTargetUsers(notification.TargetUsers || []);

      // Check if all target users have read the notification
      const allTargetsHaveRead = targetUserIds.every(userId =>
        readByUserIds.includes(userId)
      );

      return allTargetsHaveRead;
    } catch (error) {
      await LoggerService.logError(error, "Notification Extension");

      // console.error(`Error checking if all targets have read notification ${notificationId}:`, error);
      return false;
    }
  }

  private _normalizeFieldValue(field: string, value: any): string {
    if (field === "TargetUsersId") {
      const lookupValues = Array.isArray(value) ? value : value?.results;
      const ids = Array.isArray(lookupValues)
        ? lookupValues.map((v: any) => Number(v.Id ?? v)).sort((a: number, b: number) => a - b)
        : [];
      return JSON.stringify(ids);
    }

    if (value && typeof value === 'object') {
      return String(value.Value ?? value.value ?? value.Html ?? value.Text ?? JSON.stringify(value)).trim();
    }

    return value === null || value === undefined ? "" : String(value).trim();
  }

  private async _hasMeaningfulChange(itemId: number): Promise<boolean> {
    //console.log(`[NotificationCenter] Checking versions for item ${itemId}`);
    try {
      const liveItem = await this._englishSiteSp.web.lists.getByTitle("Notifications").items
        .getById(itemId)
        .select("Id", "Modified", "Title", "NotificationText", "NotificationDetails", "SendToAll", "Language")();
      // console.log(`[NotificationCenter] Live item ${itemId} from English/Notifications:`, {
      //   modified: liveItem.Modified,
      //   title: liveItem.Title,
      //   notificationText: liveItem.NotificationText,
      //   notificationDetails: liveItem.NotificationDetails,
      //   sendToAll: liveItem.SendToAll,
      //   language: liveItem.Language
      // });

      const versionsQuery = this._englishSiteSp.web.lists.getByTitle("Notifications").items
        .getById(itemId)
        .versions;

      let versions: any[];
      try {
        versions = await versionsQuery
          .select(
  "Title",
  "NotificationText",
  "NotificationDetails",
  "SendToAll",
  "Language",
  "VersionLabel"
)
          .orderBy("VersionLabel", false)
          .top(2)();
      } catch (versionQueryError) {
        // Some SharePoint versions endpoints reject lookup Id fields.
        // console.warn(`[NotificationCenter] Full version query failed for item ${itemId}; retrying scalar fields`, versionQueryError);
        versions = await versionsQuery
          .select("Title", "NotificationText", "NotificationDetails", "SendToAll", "Language", "VersionLabel")
          .orderBy("VersionLabel", false)
          .top(2)();
      }

      //console.log(`[NotificationCenter] Versions returned for item ${itemId}:`, versions);

      if (!versions || versions.length < 2) {
        // console.warn(`[NotificationCenter] Cannot compare item ${itemId}: fewer than two versions`);
        return false;
      }

      const [current, previous] = versions;
      const changedFromLiveFields = NotificationCenterApplicationCustomizer.WATCHED_FIELDS.filter(
        f => this._normalizeFieldValue(f, liveItem[f]) !== this._normalizeFieldValue(f, current[f])
      );
      const changedFromVersionsFields = NotificationCenterApplicationCustomizer.WATCHED_FIELDS.filter(
        f => this._normalizeFieldValue(f, current[f]) !== this._normalizeFieldValue(f, previous[f])
      );
      //console.log(`[NotificationCenter] Live-vs-newest changed fields for item ${itemId}:`, changedFromLiveFields);
      //console.log(`[NotificationCenter] Version-vs-version changed fields for item ${itemId}:`, changedFromVersionsFields);
      return changedFromLiveFields.length > 0 || changedFromVersionsFields.length > 0;
    } catch (err) {
      // console.error(`[NotificationCenter] Version check failed for item ${itemId}`, err);
      await LoggerService.logError(err, "Notification Extension - version check");
      return false;
    }
    
  }

private async _clearReadReceiptsForEditedItems(): Promise<void> {
  if (this._isCareerPortalContext()) {
    //console.log('[NotificationCenter] Receipt reset skipped in Career context');
    return;
  }

  const nowIso = new Date().toISOString();
  // console.log('[NotificationCenter] Receipt reset scan started', {
  //   since: this._lastEditCheckTimestamp,
  //   until: nowIso
  // });

  try {
    const candidates = await this._englishSiteSp.web.lists
      .getByTitle("Notifications")
      .items
      .select("Id", "Created", "Modified", "ReadByUsers/Id")
      .expand("ReadByUsers")
      .filter(`Modified ge datetime'${this._lastEditCheckTimestamp}'`)
      .top(500)();

    // console.log('[NotificationCenter] Edited notification candidates:', candidates);

    for (const item of candidates) {
      if (item.Created === item.Modified) {
        //console.log(`[NotificationCenter] Item ${item.Id} skipped: Created equals Modified`);
        continue;
      }

      if (!item.ReadByUsers || item.ReadByUsers.length === 0) {
        //console.log(`[NotificationCenter] Item ${item.Id} skipped: ReadByUsers is empty`);
        continue;
      }

      // Idempotency guard: if we already cleared receipts for this item at its
      // current Modified timestamp, skip it. This breaks the clear -> Modified
      // bump -> re-detect -> clear infinite loop.
      if (this._processedEditSignatures.get(item.Id) === item.Modified) {
        //console.log(`[NotificationCenter] Item ${item.Id} skipped: already processed at ${item.Modified}`);
        continue;
      }

      const changed = await this._hasMeaningfulChange(item.Id);

      // console.log(
      //   `Notification ${item.Id}:`,
      //   {
      //     created: item.Created,
      //     modified: item.Modified,
      //     readByUsers: item.ReadByUsers.map((u: any) => u.Id),
      //     meaningfulChange: changed
      //   }
      // );

      if (!changed) {
        continue;
      }

      //console.log(`[NotificationCenter] Clearing ReadByUsers for notification ${item.Id}`);

      try {
        await this._englishSiteSp.web.lists
          .getByTitle("Notifications")
          .items
          .getById(item.Id)
          .update({
            ReadByUsersId: []
          });
        //console.log(`[NotificationCenter] ReadByUsers cleared for notification ${item.Id}`);

        // Record the item's NEW Modified (bumped by the clear above) so the
        // next scan recognizes this edit as already handled and does not
        // re-clear it in an endless loop.
        try {
          const refreshed = await this._englishSiteSp.web.lists
            .getByTitle("Notifications")
            .items
            .getById(item.Id)
            .select("Id", "Modified")();
          this._processedEditSignatures.set(item.Id, refreshed.Modified);
        } catch {
          // If we can't read back the new Modified, fall back to the pre-update
          // value. Worst case this item is re-evaluated once more, but
          // _hasMeaningfulChange will then return false (receipts are empty).
          this._processedEditSignatures.set(item.Id, item.Modified);
        }
      } catch (updateError) {
        // console.error(`[NotificationCenter] Failed to clear ReadByUsers for notification ${item.Id}`, updateError);
        await LoggerService.logError(updateError, `Notification Extension - clear item ${item.Id}`);
      }
    }
  } catch (err) {
    // console.error('[NotificationCenter] Receipt reset scan failed', err);
    await LoggerService.logError(
      err,
      "Notification Extension - edited items query"
    );
  } finally {
    this._lastEditCheckTimestamp = nowIso;
    // console.log('[NotificationCenter] Receipt reset scan finished', {
    //   nextSince: this._lastEditCheckTimestamp
    // });
  }

  
}



  // UPDATED to use English site
  private async _markNotificationAsRead(notificationId: number): Promise<void> {
    if (this._isCareerPortalContext()) {
      try {
        await this._careerAdminSp.web.lists.getByTitle("Notifications").items
          .getById(notificationId)
          .update({ IsView: true });

        const badge: HTMLElement = (this as any)._notificationBadge;
        if (badge) {
          this._updateBadgeCount(badge);
        }
      } catch (err) {
        await LoggerService.logError(err, "Notification Extension");
      }
      return;
    }
    try {
      const userId = (this as any)._currentUserId;
      // console.log(`🔥 Attempting to mark notification ${notificationId} as read for user ${userId} on English site...`);

      const notification = await this._englishSiteSp.web.lists.getByTitle("Notifications").items
        .getById(notificationId)
        .select("Id", "SendToAll", "ReadByUsers/Id", "TargetUsers/Id", "IsRead")
        .expand("ReadByUsers", "TargetUsers")();

      // console.log("📝 Fetched notification from English site:", notification);

      const currentReadUsers = Array.isArray(notification.ReadByUsers) ? notification.ReadByUsers : [];
      const userAlreadyRead = currentReadUsers.some((user: any) => user.Id === userId);

      if (!userAlreadyRead) {
        const updatedReadUsers = [...currentReadUsers.map((u: any) => u.Id), userId];

        // First update the ReadByUsers
        await this._englishSiteSp.web.lists.getByTitle("Notifications").items
          .getById(notificationId)
          .update({
            ReadByUsersId: updatedReadUsers
          });

        // console.log("✅ Successfully updated ReadByUsers for notification on English site.");

        // Check if all targets have now read the notification
        const allTargetsHaveRead = await this._checkAllTargetsHaveRead(notificationId);

        if (allTargetsHaveRead && !notification.IsRead) {
          // Update IsRead to true only if all targets have read it
          await this._englishSiteSp.web.lists.getByTitle("Notifications").items
            .getById(notificationId)
            .update({
              IsRead: true
            });
          // console.log("✅ All targets have read - marked notification as IsRead=true on English site");
        }

        // Update badge count
        const badge: HTMLElement = (this as any)._notificationBadge;
        if (badge) {
          this._updateBadgeCount(badge);
        }
      } else {
        // console.log("ℹ️ Notification already marked as read for this user on English site.");
      }

    } catch (err) {
      await LoggerService.logError(err, "Notification Extension");

      // console.error(`❌ Error marking notification ${notificationId} as read on English site:`, err);
    }
  }

  // UPDATED: Simplified mark all notifications as read method - uses English site
  private async _markAllNotificationsAsRead(): Promise<void> {
    const t0 = Date.now(); // LOG: measure duration
    try {
      const userId = (this as any)._currentUserId;

      if (this._isCareerPortalContext()) {
        const items = await this._fetchNotificationsForUser(userId);
        const unreadItems = items.filter(item => this._isNotificationUnreadForUser(item, userId));
        await Promise.all(unreadItems.map(async item => {
          try {
            await this._careerAdminSp.web.lists.getByTitle("Notifications").items
              .getById(item.Id)
              .update({ IsView: true });
          } catch (e) {
            await LoggerService.logError(e, "Notification Extension");
          }
        }));

        const badge: HTMLElement = (this as any)._notificationBadge;
        if (badge) {
          await this._updateBadgeCount(badge);
        }

        // FIX: Reload panel immediately if it is currently open
        const panel: HTMLElement = (this as any)._notificationPanel;
        if (panel?.style.display === 'block') {
          await this._loadNotifications(panel);
        }
        return;
      }

      // LOG: clicked mark all read
      await this.log("Info", "Mark all read clicked", { userId, language: this._currentSiteLanguage });

      const items = await this._fetchNotificationsForUser(userId);

      // Filter only unread notifications
      const unreadItems = items.filter(item => this._isNotificationUnreadForUser(item, userId));

      // LOG: how many will be updated
      await this.log("Info", "Unread notifications found", { count: unreadItems.length, language: this._currentSiteLanguage });

      // console.log(`🔍 Marking ${unreadItems.length} ${this._currentSiteLanguage} notifications as read for user ${userId} on English site...`);

      // Update all unread notifications by adding user to ReadByUsers
      await Promise.all(unreadItems.map(async item => {
        try {
          // First update ReadByUsers
          await this._englishSiteSp.web.lists.getByTitle("Notifications").items
            .getById(item.Id)
            .update({ ReadByUsersId: [...(item.ReadByUsers || []).map((u: any) => u.Id), userId] });

          // For non-SendToAll notifications, check if all targets have read
          if (!item.SendToAll) {
            const targetUserIds = await this._expandTargetUsers(item.TargetUsers || []);
            const allTargetsHaveRead = targetUserIds.every(targetId =>
              [...(item.ReadByUsers || []).map((u: any) => u.Id), userId].includes(targetId)
            );

            if (allTargetsHaveRead && !item.IsRead) {
              await this._englishSiteSp.web.lists.getByTitle("Notifications").items
                .getById(item.Id)
                .update({ IsRead: true });
            }
          }

          // LOG: per-item success
          await this.log("Debug", "Marked notification as read", { id: item.Id, language: this._currentSiteLanguage });

        } catch (itemErr: any) {
          await LoggerService.logError(itemErr, "Notification Extension");

          // console.error("Item update failed:", itemErr);

          // LOG: per-item failure but continue
          await this.log("Warning", "Failed to mark single notification as read", { id: item.Id, language: this._currentSiteLanguage }, itemErr?.stack || String(itemErr));
        }
      }));

      // console.log(`✅ Marked ${unreadItems.length} ${this._currentSiteLanguage} notifications as read for user ${userId} on English site.`);

      // LOG: overall success with timing
      await this.log("Info", "Marked all notifications as read", {
        count: unreadItems.length,
        ms: Date.now() - t0,
        language: this._currentSiteLanguage
      });

      // Update badge
      const badge: HTMLElement = (this as any)._notificationBadge;
      if (badge) {
        this._updateBadgeCount(badge);
      }

      // Reload panel
      const panel: HTMLElement = (this as any)._notificationPanel;
      if (panel?.style.display === 'block') {
        this._loadNotifications(panel);
      }

    } catch (err: any) {
      await LoggerService.logError(err, "Notification Extension");

      // console.error(`❌ Error marking all ${this._currentSiteLanguage} notifications as read on English site:`, err);

      // LOG: overall failure
      await this.log("Error", "Mark all read failed", { language: this._currentSiteLanguage }, err?.stack || String(err));

      this._runOrQueueToast(() => this._toastService?.showErrorToast?.('Failed to mark all notifications as read'));
    }
  }

  // small helper to return localized "X unread" string and flag for rtl
  private _localizeUnreadText(count: number): { text: string; isRtl: boolean } {
    const isArabic = (this._currentSiteLanguage || '').toString().toLowerCase().includes('arabic');
    if (isArabic) {
      return { text: `${count} غير مقروء`, isRtl: true };
    }
    return { text: `${count} unread`, isRtl: false };
  }

  // Keep displayed numbers in Western digits on both language sites.
  private _formatNumber(num: number): string {
    return num.toString();
  }

  // Helper method to format date with Arabic support
  private _formatDate(dateStr: string): string {
    if (!dateStr) return '';

    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return '';

    const isArabic = (this._currentSiteLanguage || '').toString().toLowerCase().includes('arabic');

    // Convert to Dubai timezone (Asia/Dubai - GMT+4)
    const dubaiDate = new Date(date.toLocaleString('en-US', { timeZone: 'Asia/Dubai' }));

    const day = dubaiDate.getDate();
    const monthIndex = dubaiDate.getMonth();
    const year = dubaiDate.getFullYear();

    const monthsEnglish = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const monthsArabic = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];

    if (isArabic) {
      return `${day} ${monthsArabic[monthIndex]} ${year}`;
    } else {
      return `${day} ${monthsEnglish[monthIndex]} ${year}`;
    }
  }

  // Enhanced badge count method
  private async _updateBadgeCount(badge: HTMLElement): Promise<void> {
    try {
      const userId = (this as any)._currentUserId;
      const items = await this._fetchNotificationsForUser(userId);

      if (items.length === 0) {
        badge.innerHTML = '';
        badge.style.display = 'none';
        return;
      }

      // Count unread notifications using unified logic
      const unreadCount = items.filter(item => this._isNotificationUnreadForUser(item, userId)).length;

      if (unreadCount > 0) {
        badge.textContent = this._formatNumber(unreadCount);
        const localized = this._localizeUnreadText(unreadCount);
        badge.title = localized.text;
        badge.setAttribute('aria-label', localized.text);
        badge.style.display = 'inline-block';
        badge.style.direction = localized.isRtl ? 'rtl' : 'ltr';
      } else {
        badge.style.display = 'none';
        badge.title = '';
        badge.removeAttribute('aria-label');
      }
    } catch (err) {
      await LoggerService.logError(err, "Notification Extension");

      // console.error('Error updating badge count:', err);
    }
  }

  // UPDATED: Enhanced polling method with unified logic
  private _pollNotifications(badge: HTMLElement): void {
    this._stopPolling();

    const fetchNotifications = async () => {
      try {
        await this._clearReadReceiptsForEditedItems();

        const userId = (this as any)._currentUserId;
        const items = await this._fetchNotificationsForUser(userId);

        // Filter for unread notifications using unified logic
        const unreadItems = items.filter(item => this._isNotificationUnreadForUser(item, userId));

        // Detect new notifications by comparing IDs
        const newNotifications = unreadItems
          .filter(item => !this._shownNotificationIds.has(item.Id))
          .sort((a: any, b: any) => new Date(b.Created).getTime() - new Date(a.Created).getTime());

        // Show toasts for new notifications
        if (newNotifications.length > 0) {
          newNotifications.forEach(notification => {
            this._runOrQueueToast(() => this._toastService.showNotificationToast(notification));
          });

          // Mark these notifications as shown
          newNotifications.forEach(item => this._shownNotificationIds.add(item.Id));
        }

        // Update badge count and localized tooltip
        if (unreadItems.length > 0) {
          badge.textContent = this._formatNumber(unreadItems.length);
          const localized = this._localizeUnreadText(unreadItems.length);
          badge.title = localized.text;
          badge.setAttribute('aria-label', localized.text);
          badge.style.direction = localized.isRtl ? 'rtl' : 'ltr';
          badge.style.display = 'inline-block';
        } else {
          badge.style.display = 'none';
          badge.title = '';
          badge.removeAttribute('aria-label');
        }

      } catch (err) {
        await LoggerService.logError(err, "Notification Extension");

        // console.error('Error polling notifications:', err);
      }
    };

    // Initial fetch
    fetchNotifications();

    // Set up polling (every 20 seconds)
    this._pollIntervalId = window.setInterval(fetchNotifications, 20000);
  }

  // Enhanced load notifications method
  private async _loadNotifications(panel: HTMLElement): Promise<void> {
    try {
      const userId = (this as any)._currentUserId;
      const items = await this._fetchNotificationsForUser(userId);

      if (items.length === 0) {
        panel.innerHTML = `<div class="notification-center-empty">No notifications.</div>`;
        return;
      }

      // Count unread notifications using unified logic
      const unreadCount = items.filter(item => this._isNotificationUnreadForUser(item, userId)).length;

      const isArabic = (this._currentSiteLanguage || '').toString().toLowerCase().includes('arabic');
      const notificationIconUrl = `${this._getAssetsBaseUrl()}/Assets/DubaiHealth/images/NotificationPanelIcon.svg`;

      const isCareer = this._isCareerPortalContext();
      const viewAllUrl = this._getCareerNotificationsPageUrl();

      // Add header with "Mark All as Read" button (localized)
      const headerHtml = isArabic ? `
        <div class="notification-center-header" dir="rtl">
            <div class="notification-center-header-content">
                <div>
                    <h3 class="notification-center-title">
                      <span class="nc-title-icon" aria-hidden="true">
                        <img src="${notificationIconUrl}" width="20" height="17" alt="" />
                      </span>

                      الإشعارات
                    </h3>
                    <div class="notification-center-summary">
                        <div>${this._formatNumber(unreadCount)} غير مقروء</div>
                    </div>
                </div>
                ${isCareer ? `
                <button 
                    id="view-all-career-notifications-btn"
                    class="notification-center-mark-all-btn"
                >عرض الكل</button>
                ` : ''}
                ${unreadCount > 0 ? `
                <button 
                    id="mark-all-read-btn"
                    class="notification-center-mark-all-btn"
                >تمييز الكل كمقروء</button>
                ` : ''}
            </div>
        </div>
        ` : `
        <div class="notification-center-header">
            <div class="notification-center-header-content">
                <div>
                    <h3 class="notification-center-title">
                      <span class="nc-title-icon" aria-hidden="true">
                        <img src="${notificationIconUrl}" width="20" height="17" alt="" />
                      </span>

                      Notifications
                    </h3>
                    <div class="notification-center-summary">
                        <div>${unreadCount} unread</div>
                    </div>
                </div>
                ${isCareer ? `
                <button 
                    id="view-all-career-notifications-btn"
                    class="notification-center-mark-all-btn"
                >View all</button>
                ` : ''}
                ${unreadCount > 0 ? `
                <button 
                    id="mark-all-read-btn"
                    class="notification-center-mark-all-btn"
                >Mark All Read</button>
                ` : ''}
            </div>
        </div>
        `;

      const notificationsHtml = items.map(item => {
        const date = this._formatDate(item.Created);
        const isUnread = this._isNotificationUnreadForUser(item, userId);
        const isSendToAll = isCareer ? false : item.SendToAll;
        // Determine CSS classes based on notification state
        const itemClass = `notification-center-item ${isUnread ? 'notification-center-item-unread' : ''} ${isSendToAll ? 'notification-center-item-announcement' : ''}`;
        const titleClass = `notification-center-item-title ${isUnread ? (isSendToAll ? 'notification-center-item-title-announcement-unread' : 'notification-center-item-title-unread') : ''}`;

        // Unread dot markup
        const unreadDot = isUnread && isSendToAll
          ? '<span class="notification-center-unread-indicator notification-center-unread-indicator-announcement"></span>'
          : (isUnread && !isSendToAll
            ? '<span class="notification-center-unread-indicator notification-center-unread-indicator-regular"></span>'
            : '');

        return `
      <div 
        class="${itemClass}"
        data-id="${item.Id}"
        data-unread="${isUnread}"
        data-sendtoall="${isSendToAll}"
      >
        <div class="notification-center-item-content">
          <div class="notification-center-item-main">
            <div class="notification-center-item-title-row">
              <div class="${titleClass}">
  ${isCareer ? (item.Title || 'Notification') : (item.NotificationText || item.Title || 'Notification')}
</div>
              <div class="notification-center-item-date-group">
                <div class="notification-center-item-meta notification-center-item-date-inline">
                  <span>${date}</span>
                </div>
                ${unreadDot}
              </div>
            </div>
          </div>
        </div>
        ${isCareer ? (item.Status && item.Status.toString().trim() ? `
          <div class="notification-center-item-details" style="display:block;">
            ${item.Status}
          </div>
        ` : '') : (item.NotificationDetails && item.NotificationDetails.trim() ? `
          <div class="notification-center-item-details" style="display:block;">
            ${item.NotificationDetails}
          </div>
        ` : '')}
      </div>
      `;
      }).join('');

      // Wrap all notifications in a single container div (excluding the header)
      const notificationsWrapper = `<div class="notification-center-items-wrapper">${notificationsHtml}</div>`;
      panel.innerHTML = headerHtml + notificationsWrapper;

      // Add event listeners for individual notifications (only mark as read and hover)
      const notificationItems = panel.querySelectorAll('.notification-center-item');
      notificationItems.forEach(item => {
        item.addEventListener('click', async (e) => {
          e.stopPropagation();
          const notificationId = parseInt((item as HTMLElement).getAttribute('data-id') || '0');
          const isUnread = (item as HTMLElement).getAttribute('data-unread') === 'true';
          // Mark as read when clicking (only if unread)
          if (isUnread && notificationId) {
            await this._markNotificationAsRead(notificationId);
            // Reload the entire panel to reflect the updated read state from the server
            setTimeout(() => {
              this._loadNotifications(panel);
            }, 100);
          }
        });
        // Add hover effect
        item.addEventListener('mouseenter', () => {
          item.classList.add('notification-center-item-hover');
        });
        item.addEventListener('mouseleave', () => {
          item.classList.remove('notification-center-item-hover');
        });
      });

      // Add event listener for "Mark All as Read" button (only if it exists)
      const markAllReadBtn = panel.querySelector('#mark-all-read-btn');
      if (markAllReadBtn) {
        markAllReadBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          this._markAllNotificationsAsRead();
        });
      }

      // Career: add event listener for View All button
      const viewAllCareerBtn = panel.querySelector('#view-all-career-notifications-btn');
      if (viewAllCareerBtn) {
        viewAllCareerBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          window.location.href = viewAllUrl;
        });
      }

    } catch (err) {
      await LoggerService.logError(err, "Notification Extension");

      // console.error("Error loading notifications:", err);
      panel.innerHTML = `<div class="notification-center-error">Error loading notifications.</div>`;
      this._runOrQueueToast(() => this._toastService.showErrorToast('Failed to load notifications'));
    }
  }

  // ==========================================
  // Notification Collapse / Expand
  // ==========================================

  private setupNotificationCollapse(): void {

    const items = document.querySelectorAll(
      ".notification-center-item"
    );

    items.forEach((item: Element) => {

      const notificationItem = item as HTMLElement;

      const details = notificationItem.querySelector(
        ".notification-center-item-details"
      ) as HTMLElement | null;

      const title = notificationItem.querySelector(
        ".notification-center-item-title"
      ) as HTMLElement | null;

      const dateGroup = notificationItem.querySelector(
        ".notification-center-item-date-group"
      ) as HTMLElement | null;

      // Details are optional (some notifications only have a title)
      if (!title || !dateGroup) {
        return;
      }

      // ==========================================
      // Create arrow only once
      // ==========================================

      let button = dateGroup.querySelector(
        ".notification-collapse-btn"
      ) as HTMLButtonElement | null;

      if (!button) {

        button = document.createElement("button");

        button.type = "button";
        button.className = "notification-collapse-btn";

        // Hidden until measured
        button.style.display = "none";

        button.setAttribute(
          "aria-label",
          "Expand notification"
        );

        button.setAttribute(
          "aria-expanded",
          "false"
        );

        dateGroup.appendChild(button);

        // ==========================================
        // Arrow click
        // ==========================================

        button.addEventListener(
          "click",
          (event: MouseEvent) => {

            event.preventDefault();
            event.stopPropagation();

            const isExpanded =
              notificationItem.classList.contains(
                "is-expanded"
              );

            if (isExpanded) {

              // ======================================
              // COLLAPSE
              // ======================================

              notificationItem.classList.remove(
                "is-expanded"
              );

              button!.setAttribute(
                "aria-expanded",
                "false"
              );

              button!.setAttribute(
                "aria-label",
                "Expand notification"
              );

              // Check if arrow is still needed
              this.updateNotificationArrow(
                notificationItem,
                title,
                details,
                button!
              );

            } else {

              // ======================================
              // EXPAND
              // ======================================

              notificationItem.classList.add(
                "is-expanded"
              );

              button!.setAttribute(
                "aria-expanded",
                "true"
              );

              button!.setAttribute(
                "aria-label",
                "Collapse notification"
              );

              // Make sure arrow stays visible
              button!.style.display = "flex";
            }
          }
        );
      }

      // ==========================================
      // Check whether arrow is actually needed
      // ==========================================

      this.updateNotificationArrow(
        notificationItem,
        title,
        details,
        button
      );
    });
  }


  // ==========================================
  // Check if text is more than 2 lines
  // ==========================================

  private updateNotificationArrow(
    notificationItem: HTMLElement,
    title: HTMLElement,
    details: HTMLElement | null,
    button: HTMLButtonElement
  ): void {

    // If currently expanded, always show arrow
    if (
      notificationItem.classList.contains(
        "is-expanded"
      )
    ) {
      button.style.display = "flex";
      return;
    }

    // Panel hidden (nothing is laid out) -> can't measure yet.
    // It will be re-checked when the panel opens and re-renders.
    if (title.getBoundingClientRect().width === 0) {
      return;
    }

    // ==========================================
    // Measure real line count in the EXPANDED
    // (unclamped) state, then restore.
    // Only a class change -> no childList mutation,
    // so the MutationObserver is not re-triggered.
    // ==========================================

    notificationItem.classList.add("is-expanded");

    const titleLines = this.countTextLines(title);
    const detailLines = details ? this.countTextLines(details) : 0;

    notificationItem.classList.remove("is-expanded");

    // ==========================================
    // Show arrow if EITHER title OR description
    // is more than 2 lines
    // ==========================================

    button.style.display =
      titleLines > 2 || detailLines > 2 ? "flex" : "none";
  }


  // ==========================================
  // Count rendered text lines inside an element
  // (uses text node rects, so fonts, margins
  // and padding don't affect the result)
  // ==========================================

  private countTextLines(element: HTMLElement): number {

    const walker = document.createTreeWalker(
      element,
      NodeFilter.SHOW_TEXT
    );

    const range = document.createRange();
    const lineTops: number[] = [];

    let node = walker.nextNode();

    while (node) {

      if (node.textContent && node.textContent.trim()) {

        range.selectNodeContents(node);

        const rects = range.getClientRects();

        for (let i = 0; i < rects.length; i++) {

          const rect = rects[i];

          if (rect.width === 0 || rect.height === 0) {
            continue;
          }

          // Same line if the top is within half a line height
          const tolerance = rect.height / 2;

          const isNewLine = lineTops.every(
            (top: number) => Math.abs(top - rect.top) > tolerance
          );

          if (isNewLine) {
            lineTops.push(rect.top);
          }
        }
      }

      node = walker.nextNode();
    }

    range.detach();

    return lineTops.length;
  }


  // ==========================================
  // Observe dynamically loaded notifications
  // ==========================================

  private _collapseRafId: number = 0;

  private setupNotificationCollapseObserver(): void {

    // Initial setup
    this.setupNotificationCollapse();

    const observer = new MutationObserver(() => {

      // Debounce: SharePoint mutates the DOM a lot,
      // run at most once per frame (after layout)
      if (this._collapseRafId) {
        return;
      }

      this._collapseRafId = window.requestAnimationFrame(() => {
        this._collapseRafId = 0;
        this.setupNotificationCollapse();
      });

    });

    observer.observe(document.body, {
      childList: true,
      subtree: true
    });
  }
}