export class ToastService {
  private static _instance: ToastService;
  private _toastContainer: HTMLElement | null = null;
  _siteUrl: string = '';

  private _normalizePath(path: string): string {
    if (!path) return '';
    return path.replace(/\/\/+/g, '/');
  }

  private _isRtlPage(): boolean {
    const htmlDir = document?.documentElement?.getAttribute('dir');
    if (htmlDir && htmlDir.toLowerCase() === 'rtl') return true;
    const body = document?.body;
    if (body && (body.classList.contains('ar') || body.classList.contains('rtl'))) return true;
    const href = (typeof window !== 'undefined' ? window.location.href : '').toLowerCase();
    return href.includes('/arabic');
  }

  /**
   * Toasts are ONLY allowed on:
   *   …/English/SitePages/Home.aspx
   *   …/Arabic/SitePages/Home.aspx
   * Everything else is suppressed.
   */
  private _shouldAllowToasts(): boolean {
    const path = this._normalizePath(
      window.location.pathname.split('#')[0]
    ).toLowerCase();

    // Match /<anything>/english/sitepages/home.aspx
    //    or /<anything>/arabic/sitepages/home.aspx
    const homePattern = /\/(english|arabic)\/sitepages\/home\.aspx$/i;
    return homePattern.test(path);
  }

  private _cleanupToastContainerIfNeeded(): void {
    // If we're NOT on an allowed page, tear down any existing container
    if (this._shouldAllowToasts()) return;

    const existing = document.querySelector('.spfx-toast-container');
    if (existing && existing.parentNode) {
      existing.parentNode.removeChild(existing);
    }
    this._toastContainer = null;
  }

  private get baseSiteUrl(): string {
    const currentUrl = window.location.href;
    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );
      const baseSegments =
        langIndex !== -1 ? pathSegments.slice(0, langIndex) : pathSegments;
      return `${url.origin}/${baseSegments.join('/')}`;
    } catch (error) {
      // console.error('[ToastService] Error parsing baseSiteUrl:', error);
      return currentUrl
        .replace(/\/Arabic(\/|$)/i, '')
        .replace(/\/English(\/|$)/i, '');
    }
  }

  private static DEBUG_MODE = false;

  public static getInstance(siteUrl?: string): ToastService {
    if (!ToastService._instance) {
      ToastService._instance = new ToastService(siteUrl);
    } else if (siteUrl) {
      ToastService._instance._siteUrl = siteUrl;
    }
    return ToastService._instance;
  }

  private constructor(siteUrl?: string) {
    this._siteUrl = siteUrl || window.location.origin;
    this._createToastContainer();
  }

  private _createToastContainer(): void {
    this._cleanupToastContainerIfNeeded();

    // Only create the container when on an allowed page
    if (!this._shouldAllowToasts()) return;

    if (document.querySelector('.spfx-toast-container')) {
      this._toastContainer = document.querySelector('.spfx-toast-container');
      return;
    }

    const container = document.createElement('div');
    container.className = 'spfx-toast-container';

    if (this._isRtlPage()) {
      container.style.right = 'auto';
      container.style.left = '32px';
    } else {
      container.style.left = 'auto';
      container.style.right = '32px';
    }

    document.body.appendChild(container);
    this._toastContainer = container;
  }

  public showToast(
    message: string,
    type: 'info' | 'success' | 'warning' | 'error' = 'info',
    title: string = 'Title'
  ): void {
    this._cleanupToastContainerIfNeeded();

    // Silently bail out when not on an allowed page
    if (!this._shouldAllowToasts()) return;

    if (!this._toastContainer) {
      this._createToastContainer();
    }
    if (!this._toastContainer) return;

    const toast = document.createElement('div');
    toast.className = `spfx-toast-notification spfx-toast-${type}`;

    const iconPath = `${this.baseSiteUrl}/Assets/DubaiHealth/images/information-Icon-DH.svg`;
    const svgIcon = `<img src="${iconPath}" alt="notification" width="20" height="20" />`;

    toast.innerHTML = `
      <div class="spfx-toast-accent"></div>
      <div class="spfx-toast-content">
        <span class="spfx-toast-icon">${svgIcon}</span>
        <div class="spfx-toast-message">
          <div class="spfx-toast-title">${title}</div>
          <div class="spfx-toast-text">${message}</div>
        </div>
        <button class="spfx-toast-close" aria-label="Close">&times;</button>
      </div>
    `;

    this._toastContainer.appendChild(toast);

    requestAnimationFrame(() => {
      toast.classList.add('spfx-toast-in');
    });

    const closeButton = toast.querySelector('.spfx-toast-close') as HTMLElement;

    const dismissToast = () => {
      toast.classList.remove('spfx-toast-in');
      toast.classList.add('spfx-toast-out');
      setTimeout(() => {
        if (toast.parentNode) {
          toast.parentNode.removeChild(toast);
        }
      }, 300);
    };

    if (closeButton) {
      closeButton.addEventListener('click', (e) => {
        e.stopPropagation();
        dismissToast();
      });
    }

    toast.addEventListener('click', dismissToast);

    if (!ToastService.DEBUG_MODE) {
      setTimeout(() => {
        if (toast.parentNode) {
          dismissToast();
        }
      }, 6000);
    }
  }

  public showNotificationToast(notification: { NotificationText?: string; NotificationDetails?: string }): void {
    this.showToast(
      notification.NotificationDetails || '',
      'info',
      notification.NotificationText || 'Notification'
    );
  }

  public showSuccessToast(message: string): void { this.showToast(message, 'success'); }
  public showWarningToast(message: string): void  { this.showToast(message, 'warning'); }
  public showErrorToast(message: string):  void   { this.showToast(message, 'error'); }
}