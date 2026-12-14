import * as React from 'react';
import { INewJoinerProps, INewJoinerState, INewJoinerAPIItem } from './IDhNewJoinerProps';
import { SPHttpClient } from '@microsoft/sp-http';
import styles from './DhNewJoiner.module.scss';
import SearchComponent from './SearchComponent';

export const baseUrlStg = "https://apim-intranetsp-stag.dahc.ae/sharepoint";
export const baseUrlDev = "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint";
export const tokenDev = "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/oauth";
export const tokenStg = "https://apim-intranetsp-stag.dahc.ae/oauth";
export const tokenLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/oauth';
export const baseURLLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/sharepoint';

interface IEmployeePhotoFile {
  Name: string;
  ServerRelativeUrl: string;
  TimeLastModified: string;
}

interface INewJoinerApiResult {
  items?: INewJoinerAPIItem[];
  totalCount?: number | string;
  totalNumber?: number | string;
  totalnumber?: number | string;
}

interface ISystemMessage {
  Component: string;
  MessageType: string;
  ArabicMessage: string;
  Message: string;
  IsActive: boolean;
}

const Loader = ({ isArabic, Message }: { isArabic?: boolean, Message: String }): JSX.Element => (
  <div className={styles.loaderContainer}>
    <div className={styles.loader} />
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? Message !== "" ? Message : "جاري تحميل العناصر..." : Message !== "" ? Message : "Loading items..."}
    </div>
  </div>
);

export default class NewJoiner extends React.Component<INewJoinerProps, INewJoinerState> {
  private rootRef = React.createRef<HTMLElement>();
  private isArabic: boolean;
  private tokenUrl: string = "";
  private baseUrl: string = "";
  private client_id: string = "";
  private client_secret: string = "";
  private ocp: string = "";
  private token: string = "";
  private systemMessages: ISystemMessage[] = [];
  // private hasLoadedSystemMessages: boolean = false;

  private getConfiguredPageSize(): number {
    const pageSize = this.props.numberOfItems;
    return Number.isFinite(pageSize) && (pageSize as number) > 0 ? (pageSize as number) : 8;
  }

  constructor(props: INewJoinerProps) {
    super(props);
    const currentUrl = window.location.href.toLowerCase();
    this.isArabic = currentUrl.indexOf('/ar/') !== -1 ||
      currentUrl.indexOf('/arabic/') !== -1 ||
      document.body.classList.contains('ar');

    this.state = {
      items: [],
      loading: true,
      isArabic: this.isArabic,
      currentPage: 1,
      itemsPerPage: this.getConfiguredPageSize(),
      totalCount: 0,
      searchQuery: '',
      employeeImageUrls: {},
      systemMessagesLoaded: false
    };
  }

  public async componentDidMount(): Promise<void> {
    this.checkEnvironment();

    try {
      await this.loadSystemMessages();
      const token = await this.getToken();
      this.token = token;
      if (this.props.enablepagination) {
        await this.fetchTotalCountAndFirstPage(token);
      } else {
        const pageSize: number = this.getConfiguredPageSize();
        await this.fetchNewJoiners(token, pageSize);
      }
    } catch (err) {
      console.error("Error in initialization:", err);
      this.setState({ loading: false, items: [] });
    }
  }

  private async loadSystemMessages(): Promise<void> {
    // if (this.hasLoadedSystemMessages) {
    //   return;
    // }

    const response = await this.props.spHttpClient.get(
      `${this.props.context.pageContext.site.absoluteUrl.toLocaleLowerCase().replace("/arabic", "/english")}/english/_api/web/lists/getbytitle('System Messages')/items`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json'
        }
      }
    );

    if (!response.ok) {
      throw new Error(`Failed to fetch System Messages (${response.status})`);
    }

    const data: { value?: ISystemMessage[] } = await response.json();
    this.systemMessages = data.value || [];
    this.setState({ systemMessagesLoaded: true });
  }

  public getSystemMessages(): unknown[] {
    return this.systemMessages;
  }

  public componentDidUpdate(prevProps: INewJoinerProps): void {
    const pageSizeChanged = prevProps.pageSize !== this.props.pageSize;
    const paginationChanged = prevProps.enablepagination !== this.props.enablepagination;

    if (!pageSizeChanged && !paginationChanged) {
      return;
    }

    if (!this.token) {
      return;
    }

    this.setState({ currentPage: 1, loading: true }, () => {
      if (this.props.enablepagination) {
        this.fetchTotalCountAndFirstPage(this.token)
          .catch(err => {
            console.error("Error reloading paginated data:", err);
            this.setState({ loading: false });
          });
      } else {
        const pageSize: number = this.getConfiguredPageSize();
        this.fetchNewJoiners(this.token, pageSize)
          .catch(err => {
            console.error("Error reloading non-paginated data:", err);
            this.setState({ loading: false });
          });
      }
    });
  }

  private checkEnvironment(): void {
    const url = window.location.href.toLowerCase();
    const isDev = url.indexOf('dev-') !== -1;
    const isUAT = url.indexOf("uat-") !== -1;
    this.baseUrl = isDev ? baseUrlDev : isUAT ? baseUrlStg : baseURLLive;
    this.tokenUrl = isDev ? tokenDev : isUAT ? tokenStg : tokenLive;
    this.ocp = isDev ? '63a246b5c8b9414e8f24061386423831' : isUAT ? '2d1bd39f7be84baeb653d59f18d77c93' : '0deea9464ef5478a88e2464eafd54939';
    this.client_id = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' : isUAT ? 'ad23a147-5efb-4ecd-9c04-b4b7144719d3' : '1488b525-e132-410e-883a-0d02cb63fa09';
    this.client_secret = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' : isUAT ? 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y' : 's5eXPF82/ddtEqh8WYliS0Ek5+dhSSuMUrIe4H1LCNI=';
  }

  private async getToken(): Promise<string> {
    const url = `${this.tokenUrl}/connect/token`;
    const body = new URLSearchParams();
    body.append('grant_type', 'client_credentials');
    body.append('client_id', this.client_id);
    body.append('client_secret', this.client_secret);
    body.append('scope', 'sharepoint_api sharepoint:read sharepoint:write');

    const res = await fetch(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'Ocp-Apim-Subscription-Key': this.ocp
      },
      body: body.toString()
    });

    if (!res.ok) {
      const errTxt = await res.text();
      throw new Error(errTxt);
    }

    const data = await res.json();
    const token = data.access_token;
    if (!token) {
      throw new Error('Token missing from response');
    }

    return `Bearer ${token}`;
  }

  private async fetchNewJoiners(token: string, pageSize: number): Promise<void> {
    // Pagination disabled: fetch only 3 items
    const apiUrl = `${this.baseUrl}/api/v1/grp/employee/newjoiners/1/${pageSize}`;

    const res = await fetch(apiUrl, {
      headers: {
        Authorization: token,
        "Ocp-Apim-Subscription-Key": this.ocp
      }
    });

    if (!res.ok) throw new Error("Failed to fetch new joiners");

    const data = await res.json();
    let items: INewJoinerAPIItem[] = [];
    if (data.result && data.result.items && Array.isArray(data.result.items)) {
      items = data.result.items;
    } else if (data.result && Array.isArray(data.result)) {
      items = data.result;
    } else if (Array.isArray(data)) {
      items = data;
    }

    const employeeImageUrls = await this.loadEmployeeImageUrls(items);
    this.setState({ items, employeeImageUrls, loading: false });
  }

  private getItemsFromApiResponse(data: unknown): INewJoinerAPIItem[] {
    const apiData = data as { result?: INewJoinerApiResult | INewJoinerAPIItem[] };
    const result = apiData.result;

    if (result && !Array.isArray(result) && Array.isArray(result.items)) {
      return result.items;
    }

    if (Array.isArray(result)) {
      return result;
    }

    if (Array.isArray(data)) {
      return data as INewJoinerAPIItem[];
    }

    return [];
  }

  private getTotalCountFromApiResponse(data: unknown, fallbackItems: INewJoinerAPIItem[]): number {
    const apiData = data as {
      totalCount?: number | string;
      totalNumber?: number | string;
      totalnumber?: number | string;
      result?: INewJoinerApiResult | INewJoinerAPIItem[];
    };
    const result = apiData.result;
    const totalCount = Array.isArray(result)
      ? undefined
      : result?.totalCount ?? result?.totalNumber ?? result?.totalnumber;
    const rootTotalCount = apiData.totalCount ?? apiData.totalNumber ?? apiData.totalnumber;
    const resolvedTotalCount = totalCount ?? rootTotalCount;
    const numericTotalCount = typeof resolvedTotalCount === 'string'
      ? parseInt(resolvedTotalCount, 10)
      : resolvedTotalCount;

    return Number.isFinite(numericTotalCount) && (numericTotalCount as number) >= 0
      ? (numericTotalCount as number)
      : fallbackItems.length;
  }

  private async fetchNewJoinersPage(token: string, page: number, pageSize: number): Promise<{ items: INewJoinerAPIItem[]; totalCount: number }> {
    const apiUrl = `${this.baseUrl}/api/v1/grp/employee/newjoiners/${page}/${pageSize}`;

    const res = await fetch(apiUrl, {
      headers: {
        Authorization: token,
        "Ocp-Apim-Subscription-Key": this.ocp
      }
    });

    if (!res.ok) throw new Error(`Failed to fetch page ${page}`);

    const data = await res.json();
    const items = this.getItemsFromApiResponse(data);
    const totalCount = this.getTotalCountFromApiResponse(data, items);

    return { items, totalCount };
  }

  // Pagination enabled: first get the total from /1/3000, then fetch the visible page with the configured page size.
  private async fetchTotalCountAndFirstPage(token: string): Promise<void> {
    const pageSize: number = this.getConfiguredPageSize();
    const totalResponse = await this.fetchNewJoinersPage(token, 1, 3000);

    this.setState({ itemsPerPage: pageSize, currentPage: 1, totalCount: totalResponse.totalCount });
    await this.fetchPagedNewJoiners(token, 1, pageSize, totalResponse.totalCount);
  }

  // Fetch a specific page from the API
  private async fetchPagedNewJoiners(token: string, page: number, pageSize: number, knownTotalCount?: number): Promise<void> {
    const pageResponse = await this.fetchNewJoinersPage(token, page, pageSize);
    const totalCount = knownTotalCount ?? pageResponse.totalCount;
    const items = pageResponse.items;
    const employeeImageUrls = await this.loadEmployeeImageUrls(items);
    this.setState({ items, employeeImageUrls, totalCount, itemsPerPage: pageSize, loading: false });
  }

  private getDefaultThumbUrl(gender: string): string {
    if (gender.toLowerCase() === "female") {
      return `${this.baseSiteUrl}/Assets/DubaiHealth/images/female_avatar.png`;
    }
    else {
      return `${this.baseSiteUrl}/Assets/DubaiHealth/images/male_avata1r.png`;
    }
    //return `${this.baseSiteUrl}/Assets/DubaiHealth/images/default-user-thumb.png`;
  }

  private getEmployeePhotosFolderRelativeUrl(): string {
    try {
      const baseUrl = new URL(this.baseSiteUrl);
      return `${baseUrl.pathname.replace(/\/$/, '')}/English/EmployeePhotos`;
    } catch (error) {
      console.error('[getEmployeePhotosFolderRelativeUrl] Error parsing base site URL:', error);
      return '/English/EmployeePhotos';
    }
  }

  private getEmployeePhotosWebUrl(): string {
    return `${this.baseSiteUrl}/English`;
  }

  private async loadEmployeeImageUrls(items: INewJoinerAPIItem[]): Promise<Record<string, string>> {
    const employeeNumbers = Array.from(
      new Set(
        items
          .map(item => (item.employeeNumber || '').trim())
          .filter(Boolean)
      )
    );

    if (!employeeNumbers.length) {
      return {};
    }

    const employeeImageEntries = await Promise.all(
      employeeNumbers.map(async employeeNumber => [employeeNumber, await this.findLatestEmployeeImageUrl(employeeNumber, items.find(emp => emp.employeeNumber === employeeNumber))] as const)
    );

    return employeeImageEntries.reduce<Record<string, string>>((acc, [employeeNumber, imageUrl]) => {
      acc[employeeNumber] = imageUrl;
      return acc;
    }, {});
  }

  private async findLatestEmployeeImageUrl(employeeNumber: string, selectedItem: INewJoinerAPIItem | undefined): Promise<string> {
    
    const trimmedEmployeeNumber = (employeeNumber || '').trim();

    if (!trimmedEmployeeNumber) {
      return this.getDefaultThumbUrl(selectedItem?.gender ?? "Male");
    }

    const folderRelativeUrl = this.getEmployeePhotosFolderRelativeUrl();
    const escapedEmployeeNumber = trimmedEmployeeNumber.replace(/'/g, "''");
    const requestUrl =
      `${this.getEmployeePhotosWebUrl()}/_api/web/GetFolderByServerRelativePath(decodedurl='${encodeURIComponent(folderRelativeUrl)}')/Files` +
      `?$select=Name,ServerRelativeUrl,TimeLastModified` +
      `&$filter=startswith(Name,'${escapedEmployeeNumber}.')` +
      `&$orderby=TimeLastModified desc`;

    try {
      const response = await this.props.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json'
        }
      });

      if (!response.ok) {
        //var selectedItem = this.state.items.find(emp => emp.employeeNumber === employeeNumber);
        return this.getDefaultThumbUrl(selectedItem?.gender ?? "Male");
      }

      const data: { value?: IEmployeePhotoFile[]; d?: { results?: IEmployeePhotoFile[] } } = await response.json();
      const files = ((data.value || data.d?.results) || []).filter(file => {
        const fileNameWithoutExtension = file.Name.replace(/\.[^.]+$/, '');
        return fileNameWithoutExtension.toLowerCase() === trimmedEmployeeNumber.toLowerCase();
      });

      if (!files.length) {
        //var selectedItem = this.state.items.find(emp => emp.employeeNumber === employeeNumber);
        return this.getDefaultThumbUrl(selectedItem?.gender ?? "Male");
      }

      const latestFile = files.sort((a, b) =>
        new Date(b.TimeLastModified).getTime() - new Date(a.TimeLastModified).getTime()
      )[0];

      return `${window.location.origin}${latestFile.ServerRelativeUrl}`;
    } catch (error) {
      console.error(`[findLatestEmployeeImageUrl] Failed to resolve image for employee ${trimmedEmployeeNumber}:`, error);
      return this.getDefaultThumbUrl("Male");
    }
  }

  private getEmployeeImageUrl(employeeNumber: string | undefined, employeeGender: string): string {
    const normalizedEmployeeNumber = (employeeNumber || '').trim();

    if (!normalizedEmployeeNumber) return this.getDefaultThumbUrl(employeeGender);
    return this.state.employeeImageUrls[normalizedEmployeeNumber] || this.getDefaultThumbUrl(employeeGender);
  }

  // private handleImageError = (event: React.SyntheticEvent<HTMLImageElement>, gender: string): void => {
  //   const image = event.currentTarget;
  //   const fallbackUrl = this.getDefaultThumbUrl();

  //   if (image.src !== fallbackUrl) {
  //     image.src = fallbackUrl;
  //   }
  // };

  // private formatDate(dateStr: string | undefined): string {
  //   if (!dateStr) return this.isArabic ? 'غير مدرج' : 'Not Listed';
  //   const date = new Date(dateStr);
  //   if (this.isArabic) {
  //     const monthsShort = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];
  //     const nf = new Intl.NumberFormat("ar-EG-u-nu-arab");
  //     const day = nf.format(date.getDate());
  //     const year = nf.format(date.getFullYear());
  //     return `${day} ${monthsShort[date.getMonth()]} ${year}`;
  //   }
  //   const day = date.getDate();
  //   const month = date.toLocaleDateString("en-US", { month: "short" });
  //   const year = date.getFullYear();
  //   return `${day} ${month} ${year}`;
  // }

  private getFieldValue(value: string | undefined): string {
    if (value && value.trim()) return value;
    return this.isArabic ? 'غير مدرج' : 'Not Listed';
  }

  private getDateTime(dateStr: string | undefined): number {
    if (!dateStr) return 0;
    const dateTime = new Date(dateStr).getTime();
    return Number.isNaN(dateTime) ? 0 : dateTime;
  }

  // SharePoint modern pages scroll inside contentScrollRegion (not window).
  //
  // Why the height lock: when the next page has fewer items (e.g. the last page) the
  // document gets shorter during re-render, which clamps the scroll position. So before
  // the page changes we pin the listing's current height (min-height), animate to the
  // top, and release the pin as soon as we're there (scrollPageToTop always ends at 0,
  // so releasing can never leave the user in the middle of the page).
  private scrollLockToken = 0;

  private lockListingHeight = (): void => {
    const root = this.rootRef.current;
    if (root) root.style.minHeight = `${root.offsetHeight}px`;
  };

  private releaseListingHeight = (): void => {
    const root = this.rootRef.current;
    if (root) root.style.minHeight = '';
  };

  private getScrollRegion = (): HTMLElement | null =>
    document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;

  // Sets a scroll position instantly, even if the page has CSS `scroll-behavior: smooth`
  // (which would otherwise turn every per-frame write into its own animation).
  private setScrollTopInstant = (el: HTMLElement | null, top: number): void => {
    if (el) {
      el.scrollTo({ top, behavior: 'instant' as ScrollBehavior });
    } else {
      window.scrollTo({ top, left: 0, behavior: 'instant' as ScrollBehavior });
    }
  };

  // Smooth scroll to top, driven by our own requestAnimationFrame loop instead of the
  // browser's `behavior: 'smooth'`. The browser's animation is a one-shot that gets
  // cancelled whenever something shifts the layout or the scroll position mid-flight
  // (header "Showing x-y of z" HTML being replaced, search box re-mount, custom script
  // changes, images, mobile address bar resize...). That is why it only sometimes worked.
  // This loop re-reads the real scroll position every frame, so whatever happens in
  // between, it keeps easing toward 0 and always finishes at the top.
  private scrollPageToTop = (): void => {
    const token = ++this.scrollLockToken;
    const region = this.getScrollRegion();
    const startedAt = Date.now();
    const MAX_MS = 1500;           // safety: never run longer than this
    let lastTs = startedAt;
    let userAborted = false;

    const onUserInput = () => { userAborted = true; };
    window.addEventListener('touchstart', onUserInput, { passive: true });
    window.addEventListener('wheel', onUserInput, { passive: true });

    const finish = (snapToTop: boolean) => {
      window.removeEventListener('touchstart', onUserInput);
      window.removeEventListener('wheel', onUserInput);
      if (snapToTop) {
        this.setScrollTopInstant(region, 0);
        this.setScrollTopInstant(null, 0);
      }
      if (token === this.scrollLockToken) this.releaseListingHeight();
    };

    const step = () => {
      // A newer click took over: just clean up our listeners, it owns the height pin.
      if (token !== this.scrollLockToken) { finish(false); return; }
      // The user grabbed the screen: stop immediately, don't fight them.
      if (userAborted) { finish(false); return; }

      const now = Date.now();
      const dt = Math.min(64, now - lastTs);
      lastTs = now;

      const regionTop = region ? region.scrollTop : 0;
      const windowTop = window.pageYOffset || document.documentElement.scrollTop || 0;

      if (regionTop <= 1 && windowTop <= 1) { finish(true); return; }
      if (now - startedAt > MAX_MS) { finish(true); return; }

      // Exponential ease-out (time-based, so it feels the same at 30/60/120 fps).
      const k = 1 - Math.exp(-dt / 90);
      const ease = (pos: number) => Math.max(0, pos - Math.max(pos * k, Math.min(pos, 2)));

      if (region && regionTop > 1) this.setScrollTopInstant(region, ease(regionTop));
      if (windowTop > 1) this.setScrollTopInstant(null, ease(windowTop));

      window.requestAnimationFrame(step);
    };

    window.requestAnimationFrame(step);
  };

  // Mobile pager: viewport <= 767px (Bootstrap "md" breakpoint).
  private isMobilePager = (): boolean => {
    const w = typeof window !== 'undefined' ? window.innerWidth : 1024;
    return w <= 767;
  };

  // Style for the Previous / Next label div.
  // Desktop: arrow + text. Mobile: text is removed and the arrow sits in a 45px circle.
  private getPagerBtnStyle = (): React.CSSProperties => {
    if (this.isMobilePager()) {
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

  private handlePageChange(page: number): void {
    const scrollToTop = this.isMobilePager();
    if (scrollToTop) this.lockListingHeight();
    const configuredPageSize = this.getConfiguredPageSize();
    this.setState({ currentPage: page, loading: true }, () => {
      if (scrollToTop) this.scrollPageToTop();
    });
    this.fetchPagedNewJoiners(this.token, page, configuredPageSize, this.state.totalCount)
      .catch(err => {
        console.error("Error fetching page:", err);
        this.setState({ loading: false });
      });
  }

  // Previous / Next buttons: change page (handlePageChange scrolls to the top on mobile only).
  private handlePagerStep = (page: number): void => {
    this.handlePageChange(page);
  };

  private handleSearchChange = (value: string): void => {
    this.setState({ searchQuery: value, currentPage: 1 });
  };

  private handleSearchSubmit = (e: React.FormEvent): void => {
    e.preventDefault();
  };
  private get baseSiteUrl(): string {
    const pageContext = this.props.context.pageContext as unknown as {
      site?: { absoluteUrl?: string };
      web?: { absoluteUrl?: string };
    };
    const currentUrl =
      pageContext.site?.absoluteUrl ||
      pageContext.web?.absoluteUrl ||
      window.location.origin;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);

      // Find index of first occurrence of "english" or "arabic"
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      // If found, take only path segments before that index; otherwise take all
      const baseSegments = (langIndex !== -1)
        ? pathSegments.slice(0, langIndex)
        : pathSegments;

      // Build the pathname from baseSegments
      const basePath = baseSegments.length > 0
        ? `/${baseSegments.join('/')}`
        : '';
      // Return origin + basePath
      return `${url.origin}${basePath}`;
    } catch (error) {
      console.error('[baseSiteUrl] Error parsing URL:', error);

      // Fallback: manually strip /English or /Arabic and everything after
      // We use regex to strip case-insensitive
      return currentUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
    }
  }

  private getVisiblePages = (totalPages: number, currentPage: number): Array<number | 'ellipsis'> => {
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
    pages.add(currentPage - 1);
    pages.add(currentPage);
    pages.add(currentPage + 1);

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
  };

  public render(): React.ReactElement<INewJoinerProps> {
    const isArabic = this.isArabic;
    //totalCount, 
    const { items, loading, currentPage, itemsPerPage, searchQuery, systemMessagesLoaded } = this.state;
    const { enablepagination = false, numberOfItems = 5 } = this.props;

    // When pagination enabled, items are already the current page from the API.
    // Filter by search query within the current page only.
    let filteredItems = items;
    if (enablepagination && searchQuery.trim()) {
      const query = searchQuery.toLowerCase();
      filteredItems = items.filter(item =>
        (item.fullNameEng || '').toLowerCase().includes(query) ||
        (item.fullNameArabic || '').toLowerCase().includes(query) ||
        (item.emailAddress || '').toLowerCase().includes(query) ||
        (item.department || '').toLowerCase().includes(query) ||
        (item.positionName || '').toLowerCase().includes(query)
      );
    }

    if (this.props.context.pageContext.web.absoluteUrl.toLowerCase().indexOf("/it") >= 0) {
      const ITDepartments: string[] = [
        "HQ - DAI - Applications Delivery Dept",
        "HQ - DAI - Planning & Governance Dept",
        "HQ - DAI - CDO Office",
        "HQ - DAI - Business Relationship Management Dept",
        "HQ - Information Technology Dept.",
        "HQ - DAI - IT Operations Dept",
        "HQ - DAI - Information Security Dept",
        "HQ - DAI - AI Center of Excellence Office",
        "HQ - DAHC Technology - CDO Office",
        "DH - Technical Support Office",
        "HQ - DAI - Data & Insights Dept"
      ];


      filteredItems = filteredItems.filter(item => ITDepartments.indexOf(item.department) >= 0);

    }

    let systemMessagesMyCoursesItems = this.systemMessages.filter(item => item.Component === "NewJoiner" && item.IsActive === true);
    let loadSystemMessage = this.isArabic ? systemMessagesMyCoursesItems.find(i => i.MessageType === "Load")?.ArabicMessage ?? "" : systemMessagesMyCoursesItems.find(i => i.MessageType === "Load")?.Message ?? "";
    let notFoundSystemMessage = this.isArabic ? systemMessagesMyCoursesItems.find(i => i.MessageType === "NoItemsFound")?.ArabicMessage ?? "" : systemMessagesMyCoursesItems.find(i => i.MessageType === "NoItemsFound")?.Message ?? "";

    let sortedItems = enablepagination
      ? filteredItems
      : [...filteredItems].sort((a, b) => this.getDateTime(b.dateOfLastHire) - this.getDateTime(a.dateOfLastHire));

    // Server-side pagination: totalPages derived from API totalCount + pageSize
    const totalPages = enablepagination ? Math.ceil(filteredItems.length / itemsPerPage) : 1;
    const itemsToRender = enablepagination ? filteredItems : sortedItems.slice(0, numberOfItems);
    return (

      <section ref={this.rootRef} className="dahcNewJoiners" style={{ textAlign: this.isArabic ? 'right' : 'left' }}>
        {this.props.customCss && <style dangerouslySetInnerHTML={{ __html: this.props.customCss }} />}
        <div className="">
          <div className={`custom_webpart_header news-header w-100 ${!enablepagination ? 'mb-4' : ''}`}>
            <div className="news-header w-100 d-flex flex-column">
              <div className="section-title justify-content-between mt-0">
                <div className="celebration-header">
                  <h1 className="hide-ar mb-0">New Joiners</h1>
                  <h1 className="hide-en mb-0">الموظفون الجدد</h1>

                </div>
              </div>
            </div>

            {enablepagination && (
              <div className="new-joiner-search mb-4">
                <SearchComponent
                  searchValue={searchQuery}
                  onSearchChange={this.handleSearchChange}
                  onSearchSubmit={this.handleSearchSubmit}
                  isArabic={this.isArabic}
                  variant="compact"
                />
              </div>
            )}
            {!enablepagination && (
              <div className="Links">
                <a style={{ width: "fit-content" }} href={this.isArabic ? `${this.props.context.pageContext.web.absoluteUrl}/SitePages/AllNewJoiners.aspx` : `${this.props.context.pageContext.web.absoluteUrl}/SitePages/AllNewJoiners.aspx`} className="view-all-btn d-flex align-items-center hide-ar">
                  View All
                </a>
                <a style={{ width: "fit-content" }} href={this.isArabic ? `${this.props.context.pageContext.web.absoluteUrl}/SitePages/AllNewJoiners.aspx` : `${this.props.context.pageContext.web.absoluteUrl}/SitePages/AllNewJoiners.aspx`} className="view-all-btn d-flex align-items-center hide-en">
                  عرض الكل
                </a>
              </div>
            )}

          </div>
        </div>



        {loading && systemMessagesLoaded && (
          <div className="new-joiner-loading text-center py-5">
            <Loader isArabic={this.isArabic} Message={loadSystemMessage} />
          </div>
        )}

        {!loading && (
          <div data-aos="fade-up">
            <div className="custom-row-items-Team-Celebrations mt-3">
              <div className="celebratements-content">
                {itemsToRender.length > 0 ? (
                  enablepagination ? (
                    <div className={enablepagination ? "new-joiner-listing" : ""}>
                      {itemsToRender.map((item, index) => (
                        <div className="celebrate-card d-flex flex-column celebrationCard_c67fe67c">

                          <div className="celebration-image">
                            <img
                              src={this.getEmployeeImageUrl(this.getFieldValue(item.employeeNumber), this.getFieldValue(item.gender))}
                              alt=""
                              className="celebrate-img"
                            // onError={this.handleImageError}
                            />
                          </div>
                          <p className="user-celeb-name hide-ar" title={item.fullNameEng}> {this.getFieldValue(item.fullNameEng)}</p>
                          <p className="user-celeb-name hide-en" title={item.fullNameArabic}>   {this.getFieldValue(item.fullNameArabic)}</p>

                          <div className="position" title={this.getFieldValue(item.positionName)}> {this.getFieldValue(item.positionName)}</div>
                          <div className="department" title={this.getFieldValue(item.department)}> {this.getFieldValue(item.department)}</div>

                        </div>
                      ))}
                    </div>
                  ) : (
                    <div className="custom-row-items-Team-Celebrations mt-3">
                      <div className="celebratements-content" style={{ textAlign: this.isArabic ? 'right' : 'left' }}>

                        {itemsToRender.map((item, index) => (
                          <div className="celebrate-card d-flex flex-column celebrationCard_c67fe67c">
                            <div className="celebration-image">
                              <img
                                src={this.getEmployeeImageUrl(this.getFieldValue(item.employeeNumber), this.getFieldValue(item.gender))}
                                alt=""
                                className="celebrate-img"
                              // onError={this.handleImageError}
                              />
                            </div>
                            <p className="user-celeb-name hide-ar" title={item.fullNameEng}> {this.getFieldValue(item.fullNameEng)}</p>
                            <p className="user-celeb-name hide-en" title={item.fullNameArabic}>   {this.getFieldValue(item.fullNameArabic)}</p>

                            <div className="position" title={this.getFieldValue(item.positionName)}> {this.getFieldValue(item.positionName)}</div>
                            <div className="department" title={this.getFieldValue(item.department)}> {this.getFieldValue(item.department)}</div>
                          </div>
                        ))}

                      </div>
                    </div>
                  )
                ) : (
                  <div className="no-joiners-found mt-4">
                    <div className="no-item-container">
                      <img src="https://dubaihealthae.sharepoint.com/sites/UAT-DubaiHealth/Assets/DubaiHealth/images/Information.svg" alt="" className="not-item-icon" />
                      <div className="agenda-title hide-ar" style={{ fontSize: '2rem', fontWeight: '700' }}>{notFoundSystemMessage !== "" ? notFoundSystemMessage : "No New Joiners Found"}</div>
                      <div className="agenda-title hide-en" style={{ fontSize: '2rem', fontWeight: '700' }}>{notFoundSystemMessage !== "" ? notFoundSystemMessage : "لم يتم العثور على أي موظفين جدد"}</div>
                      {/* <div className="no-item-txt hide-ar">
                        {notFoundSystemMessage !== "" ? <><span>{notFoundSystemMessage}</span></> : <><span>Try exploring other categories above,or</span><span>Check back soon, we&apos;re always adding new experiences.</span></>}
                        {/* <span>Try exploring other categories above,or</span>
                        <span>Check back soon, we&apos;re always adding new experiences.</span> 
                      </div>
                      <div className="no-item-txt hide-en">
                        {notFoundSystemMessage !== "" ? <><span>{notFoundSystemMessage}</span></> : <><span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
                          <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span></>}
                      </div> */}
                    </div>
                  </div>
                )}
              </div>
            </div>

            {enablepagination && totalPages > 1 && (
              <div className="pagination-controls d-flex justify-content-between" style={{ borderTop: '1px solid #CCD6E0', marginTop: '3rem', paddingTop: '2rem' }}>
                <button
                  className="btn mx-1"
                  aria-label={isArabic ? 'السابق' : 'Previous'}
                  disabled={currentPage === 1}
                  onClick={() => this.handlePagerStep(currentPage - 1)}
                >
                  <div className="hide-en d-flex align-items-center" style={this.getPagerBtnStyle()}>
                    <svg style={this.isMobilePager() ? undefined : { marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                    </svg>
                    {!this.isMobilePager() && 'السابق'}
                  </div>
                  <div className="hide-ar d-flex align-items-center" style={this.getPagerBtnStyle()}>
                    <svg style={this.isMobilePager() ? undefined : { marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                    </svg>
                    {!this.isMobilePager() && 'Previous'}
                  </div>
                </button>

                {this.isMobilePager() ? (
                  <div
                    className="d-flex align-items-center justify-content-center"
                    style={{ color: '#002F70', fontWeight: 700, fontSize: '16px', whiteSpace: 'nowrap', flex: '1 1 auto' }}
                  >
                    {isArabic ? `صفحة ${currentPage} من ${totalPages}` : `Page ${currentPage} of ${totalPages}`}
                  </div>
                ) : (
                  <div className="d-flex align-items-center">
                    {this.getVisiblePages(totalPages, currentPage).map((page, index) => (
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
                          onClick={() => this.handlePageChange(page)}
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

                <button
                  className="btn mx-1"
                  aria-label={isArabic ? 'التالي' : 'Next'}
                  disabled={currentPage === totalPages}
                  onClick={() => this.handlePagerStep(currentPage + 1)}
                >
                  <div className="hide-ar d-flex align-items-center" style={this.getPagerBtnStyle()}>
                    {!this.isMobilePager() && 'Next'}
                    <svg style={this.isMobilePager() ? undefined : { marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                    </svg>
                  </div>
                  <div className="hide-en d-flex align-items-center" style={this.getPagerBtnStyle()}>
                    {!this.isMobilePager() && 'التالي'}
                    <svg style={this.isMobilePager() ? undefined : { marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                      <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                    </svg>
                  </div>
                </button>
              </div>
            )}
          </div>
        )}
      </section>
    );
    // return (

    //   <div className="new-joiner-section" style={{ textAlign: this.isArabic ? 'right' : 'left' }}>
    //     {this.props.customCss && <style dangerouslySetInnerHTML={{ __html: this.props.customCss }} />}
    //     <div className="">
    //       <div className={`custom_webpart_header news-header w-100 ${!enablepagination ? 'mb-4' : ''}`}>
    //         <div className="section-title mt-0">
    //           <div className="main-title">
    //             <h1 className="hide-ar">New Joiner</h1>
    //             <h1 className="hide-en">المنضمين الجدد</h1>
    //             <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
    //               <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
    //             </svg>
    //           </div>
    //           <div className="events-header joiner-header d-flex w-100 align-items-start flex-column">
    //             <p className="hide-ar mb-0">Meet Our New Faces</p>
    //             <p className="hide-en mb-0">تعرف على الوجوه الجديدة</p>
    //           </div>
    //         </div>
    //         {enablepagination && (
    //           <div className="new-joiner-search mb-4">
    //             <SearchComponent
    //               searchValue={searchQuery}
    //               onSearchChange={this.handleSearchChange}
    //               onSearchSubmit={this.handleSearchSubmit}
    //               isArabic={this.isArabic}
    //               variant="compact"
    //             />
    //           </div>
    //         )}
    //         {!enablepagination && (
    //           <div className="view-all-section">
    //             <a href={this.isArabic ? `../SitePages/AllNewJoiners.aspx` : `../SitePages/NewJoiners.aspx`} className="view-all-btn d-flex align-items-center hide-ar">
    //               View All
    //             </a>
    //             <a href={this.isArabic ? `../SitePages/AllNewJoiners.aspx` : `../SitePages/NewJoiners.aspx`} className="view-all-btn d-flex align-items-center hide-en">
    //               عرض الكل
    //             </a>
    //           </div>
    //         )}

    //       </div>
    //     </div>



    //     {loading && (
    //       <div className="new-joiner-loading text-center py-5">
    //         <Loader isArabic={this.isArabic} />
    //       </div>
    //     )}

    //     {!loading && (
    //       <div data-aos="fade-up">
    //         <div className="w-100">
    //           <div className="w-100">
    //             {itemsToRender.length > 0 ? (
    //               enablepagination ? (
    //                 <div className="row">
    //                   {itemsToRender.map((item, index) => (
    //                     <div className="new-joiner-item col-lg-3 col-md-6 col-12" style={{ height: 'fit-content' }} key={index}>
    //                       <div className="joiners-listing new-joiners-card w-100">
    //                         <div className="new-joiners-card-header w-100">
    //                           <img
    //                             src={this.getEmployeeImageUrl(item.employeeNumber)}
    //                             alt=""
    //                             style={{ maxHeight: '180px' }}
    //                             onError={this.handleImageError}
    //                           />
    //                         </div>
    //                         <div className="upcoming-event-body px-5 py-4">
    //                           <div className="new-joiners-card-title hide-ar">
    //                             {this.getFieldValue(item.fullNameEng)}
    //                           </div>
    //                           <div className="new-joiners-card-title hide-en">
    //                             {this.getFieldValue(item.fullNameArabic)}
    //                           </div>
    //                           <div className="mt-4">
    //                             <div className="d-flex justify-content-between">
    //                               <div className="d-flex align-items-center">
    //                                 <div className="new-joiners-card-time">
    //                                   {this.formatDate(item.dateOfLastHire)}
    //                                 </div>
    //                               </div>
    //                               <div className="new-join hide-ar">
    //                                 New Joiner
    //                               </div>
    //                               <div className="new-join hide-en">
    //                                 المنضم الجديد
    //                               </div>
    //                             </div>
    //                           </div>
    //                         </div>
    //                       </div>
    //                     </div>
    //                   ))}
    //                 </div>
    //               ) : (
    //                 <div className="container-row-custom pt-1">
    //                   <div className="custom-row-items-New Joiner">
    //                     <div className="new-joiner-container" style={{ textAlign: this.isArabic ? 'right' : 'left' }}>
    //                       <div className="new-joiner-wrapper">
    //                         {itemsToRender.map((item, index) => (
    //                           <div className="new-joiner-card" key={index}>
    //                             <img
    //                               src={this.getEmployeeImageUrl(item.employeeNumber)}
    //                               alt={this.getFieldValue(this.isArabic ? item.fullNameArabic : item.fullNameEng)}
    //                               onError={this.handleImageError}
    //                             />
    //                             <div className="name-strip">
    //                               <h3 className="hide-ar">{this.getFieldValue(item.fullNameEng)}</h3>
    //                               <h3 className="hide-en">{this.getFieldValue(item.fullNameArabic)}</h3>
    //                             </div>
    //                             <div className="overlay">
    //                               <h3 className="hide-ar">{this.getFieldValue(item.fullNameEng)}</h3>
    //                               <h3 className="hide-en">{this.getFieldValue(item.fullNameArabic)}</h3>
    //                               <p className="email">
    //                                 <svg width="11" height="9" viewBox="0 0 11 9" fill="none" xmlns="http://www.w3.org/2000/svg">
    //                                   <path d="M9.5 0.5H1.5C0.947715 0.5 0.5 0.947715 0.5 1.5V7.5C0.5 8.05228 0.947715 8.5 1.5 8.5H9.5C10.0523 8.5 10.5 8.05228 10.5 7.5V1.5C10.5 0.947715 10.0523 0.5 9.5 0.5Z" stroke="#77DEFC" />
    //                                   <path d="M10.5 2L6.015 4.85C5.86064 4.94671 5.68216 4.99801 5.5 4.99801C5.31784 4.99801 5.13936 4.94671 4.985 4.85L0.5 2" stroke="#77DEFC" />
    //                                 </svg>
    //                                 {this.getFieldValue(item.emailAddress)}
    //                               </p>
    //                               <div className="date-role">
    //                                 <p className="date-role">
    //                                   <svg width="11" height="11" viewBox="0 0 11 11" fill="none" xmlns="http://www.w3.org/2000/svg">
    //                                     <path d="M3.5 0.5V2.5M7.5 0.5V2.5M9 1.5H2C1.44772 1.5 1 1.94772 1 2.5V9.5C1 10.0523 1.44772 10.5 2 10.5H9C9.55229 10.5 10 10.0523 10 9.5V2.5C10 1.94772 9.55229 1.5 9 1.5ZM1 4.5H10" stroke="#77DEFC" />
    //                                   </svg>
    //                                   {this.formatDate(item.dateOfLastHire)}
    //                                 </p>
    //                                 <p className="date-role hide-ar">
    //                                   <svg width="11" height="11" viewBox="0 0 11 11" fill="none" xmlns="http://www.w3.org/2000/svg">
    //                                     <path d="M10 8V10H8V8H10ZM3 8V10H1V8H3ZM6.5 1V3H4.5V1H6.5ZM2 7.5V6C2 5.86739 2.05268 5.74021 2.14645 5.64645C2.24021 5.55268 2.36739 5.5 2.5 5.5H8.5C8.63261 5.5 8.75979 5.55268 8.85355 5.64645C8.94732 5.74021 9 5.86739 9 6V7.5M5.5 5.5V3.5" stroke="#77DEFC" />
    //                                   </svg>
    //                                   {this.getFieldValue(item.department)}
    //                                 </p>
    //                                 <p className="date-role hide-en">
    //                                   <svg width="11" height="11" viewBox="0 0 11 11" fill="none" xmlns="http://www.w3.org/2000/svg">
    //                                     <path d="M10 8V10H8V8H10ZM3 8V10H1V8H3ZM6.5 1V3H4.5V1H6.5ZM2 7.5V6C2 5.86739 2.05268 5.74021 2.14645 5.64645C2.24021 5.55268 2.36739 5.5 2.5 5.5H8.5C8.63261 5.5 8.75979 5.55268 8.85355 5.64645C8.94732 5.74021 9 5.86739 9 6V7.5M5.5 5.5V3.5" stroke="#77DEFC" />
    //                                   </svg>
    //                                   {this.getFieldValue(item.department)}
    //                                 </p>
    //                                 <p className="date-role hide-ar">
    //                                   <svg width="11" height="10" viewBox="0 0 11 10" fill="none" xmlns="http://www.w3.org/2000/svg">
    //                                     <path d="M5.5 5.5H5.505M7.5 2.5V1.5C7.5 1.23478 7.39464 0.98043 7.20711 0.792893C7.01957 0.605357 6.76522 0.5 6.5 0.5H4.5C4.23478 0.5 3.98043 0.605357 3.79289 0.792893C3.60536 0.98043 3.5 1.23478 3.5 1.5V2.5M10.5 6C9.0164 6.97949 7.27777 7.50165 5.5 7.50165C3.72223 7.50165 1.9836 6.97949 0.5 6M9.5 2.5H1.5C0.947715 2.5 0.5 2.94772 0.5 3.5V8.5C0.5 9.05228 0.947715 9.5 1.5 9.5H9.5C10.0523 9.5 10.5 9.05228 10.5 8.5V3.5C10.5 2.94772 10.0523 2.5 9.5 2.5Z" stroke="#77DEFC" />
    //                                   </svg>
    //                                   {this.getFieldValue(item.positionName)}
    //                                 </p>
    //                                 <p className="date-role hide-en">
    //                                   <svg width="11" height="10" viewBox="0 0 11 10" fill="none" xmlns="http://www.w3.org/2000/svg">
    //                                     <path d="M5.5 5.5H5.505M7.5 2.5V1.5C7.5 1.23478 7.39464 0.98043 7.20711 0.792893C7.01957 0.605357 6.76522 0.5 6.5 0.5H4.5C4.23478 0.5 3.98043 0.605357 3.79289 0.792893C3.60536 0.98043 3.5 1.23478 3.5 1.5V2.5M10.5 6C9.0164 6.97949 7.27777 7.50165 5.5 7.50165C3.72223 7.50165 1.9836 6.97949 0.5 6M9.5 2.5H1.5C0.947715 2.5 0.5 2.94772 0.5 3.5V8.5C0.5 9.05228 0.947715 9.5 1.5 9.5H9.5C10.0523 9.5 10.5 9.05228 10.5 8.5V3.5C10.5 2.94772 10.0523 2.5 9.5 2.5Z" stroke="#77DEFC" />
    //                                   </svg>
    //                                   {this.getFieldValue(item.positionName)}
    //                                 </p>
    //                               </div>
    //                             </div>
    //                           </div>

    //                         ))}
    //                       </div>
    //                     </div>
    //                   </div>
    //                 </div>
    //               )
    //             ) : (
    //               <div className="no-joiners-found mt-4">
    //                 <div className="no-item-container">
    //                   <img src={this.baseSiteUrl+`/Assets/DubaiHealth/images/Information.svg`} alt="" className="not-item-icon" />
    //                   <div className="agenda-title hide-ar" style={{ fontSize: '2rem', fontWeight: '700' }}>No New Joiners Found</div>
    //                   <div className="agenda-title hide-en" style={{ fontSize: '2rem', fontWeight: '700' }}>لم يتم العثور على أي منضمين جدد</div>
    //                   <div className="no-item-txt hide-ar">
    //                     <span>Try exploring other categories above,or</span>
    //                     <span>Check back soon, we&apos;re always adding new experiences.</span>
    //                   </div>
    //                   <div className="no-item-txt hide-en">
    //                     <span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
    //                     <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
    //                   </div>
    //                 </div>
    //               </div>
    //             )}
    //           </div>
    //         </div>

    //         {enablepagination && totalPages > 1 && (
    //           <div className="pagination-controls d-flex justify-content-between" style={{ borderTop: '1px solid #CCD6E0', marginTop: '3rem', paddingTop: '2rem' }}>
    //             <button
    //               className="btn mx-1"
    //               disabled={currentPage === 1}
    //               onClick={() => this.handlePageChange(currentPage - 1)}
    //             >
    //               <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
    //                 <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
    //                   <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
    //                 </svg>
    //                 السابق
    //               </div>
    //               <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
    //                 <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
    //                   <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
    //                 </svg>
    //                 Previous
    //               </div>
    //             </button>

    //             <div className="d-flex align-items-center">
    //               {Array.from({ length: totalPages }, (_, i: number) => i + 1).map((page: number) => (
    //                 <button
    //                   key={page}
    //                   className={`btn mx-1 ${currentPage === page ? 'default-active' : 'btn-outline-primary'}`}
    //                   onClick={() => this.handlePageChange(page)}
    //                   style={{
    //                     borderColor: '#002F70',
    //                     color: currentPage === page ? '#fff' : '#002F70',
    //                     background: currentPage === page ? '#002F70' : 'transparent',
    //                     minWidth: '40px'
    //                   }}
    //                 >
    //                   {page}
    //                 </button>
    //               ))}
    //             </div>

    //             <button
    //               className="btn mx-1"
    //               disabled={currentPage === totalPages}
    //               onClick={() => this.handlePageChange(currentPage + 1)}
    //             >
    //               <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
    //                 Next
    //                 <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
    //                   <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
    //                 </svg>
    //               </div>
    //               <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
    //                 التالي
    //                 <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
    //                   <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
    //                 </svg>
    //               </div>
    //             </button>
    //           </div>
    //         )}
    //       </div>
    //     )}
    //   </div>
    // );
  }
}
