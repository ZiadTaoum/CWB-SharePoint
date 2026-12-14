import * as React from 'react';
import { ILatestNewsProps, ILatestNewsState, INewsItem } from './ILatestNewsProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import SocialComponent from './SocialComponent';
import { SPFI, spfi, SPFx } from '@pnp/sp';
import { ERROR_MAP } from './errors';


interface INewsTab {
  Id: number;
  EnglishTitle: string;
  ArabicTitle?: string;
  Order0?: number;
  Show?: boolean;
}



const ALL_TAB_ID = -1;


const DISABLE_AUTOPLAY = false;

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

export default class LatestNews extends React.Component<ILatestNewsProps, ILatestNewsState> {
  constructor(props: ILatestNewsProps) {
    super(props);
    this.state = {
      items: [],
      tabs: [],
      selectedTab: null,
      selectedItem: null,
      showComments: false,
      activeSlideIndex: 0,
      sortOrder: 'desc',
      filterKeyword: '',
      showFilterBox: false,
      isLoading: true
    };

    // this.disableServiceWorkerPreload();

  }
  private get baseSiteUrl(): string {
    const currentUrl = this.props.siteUrl;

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
      console.error('[LatestNews] Error parsing baseSiteUrl:', error);
      // fallback: strip manually
      return currentUrl
        .replace(/\/Arabic(\/|$)/i, '')
        .replace(/\/English(\/|$)/i, '');
    }
  }

  //   private disableServiceWorkerPreload(): void {
  //   if (typeof window !== 'undefined' && 'serviceWorker' in navigator) {
  //     navigator.serviceWorker.ready
  //       .then(registration => {
  //         if (registration.navigationPreload) {
  //           return registration.navigationPreload.disable();
  //         }
  //       })
  //       .catch(err => console.warn('Could not disable navigation preload:', err));
  //   }
  // }

  private autoSlideInterval: any = null;
  private isTransitioning: boolean = false;

  private handleSortToggle = (): void => {
    this.setState(
      prevState => ({ sortOrder: prevState.sortOrder === 'desc' ? 'asc' : 'desc' }),
      () => {
        if (this.state.selectedTab !== null) {
          this.fetchNewsItems(this.state.selectedTab);
        }
      }
    );
  };

  private handleFilterChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ filterKeyword: e.target.value });
  };

  private initCustomCarousel() {
    if (this.isPaused) return;                     // NEW
    if (DISABLE_AUTOPLAY) return;                  // TEMP: disable auto sliding

    if (this.autoSlideInterval !== null) {
      clearInterval(this.autoSlideInterval);
    }

    this.autoSlideInterval = window.setInterval(() => {
      if (!this.isTransitioning && !this.isPaused) {   // NEW
        const filteredItems = this.getFilteredItems();
        if (filteredItems.length > 1) {
          const nextIndex = (this.state.activeSlideIndex + 1) % filteredItems.length;
          this.goToSlide(nextIndex);
        }
      }
    }, 5500);
  }


  componentDidMount(): void {
    this.setState({ isLoading: true });
    this.fetchNewsTabsItems();
  }

  componentDidUpdate(prevProps: ILatestNewsProps, prevState: ILatestNewsState) {
    const itemsChanged =
      prevState.items.length !== this.state.items.length ||
      prevState.items[0]?.ID !== this.state.items[0]?.ID;

    if (itemsChanged && this.state.items.length > 0) {
      this.setState({ activeSlideIndex: 0 }, () => {
        setTimeout(() => {
          if (!this.isPaused) {                    // NEW
            this.initCustomCarousel();
          }
        }, 100);
      });
    }
  }


  componentWillUnmount(): void {
    if (this.autoSlideInterval !== null) {
      clearInterval(this.autoSlideInterval);
    }
  }

  /**
   * Get the English site URL based on current site depth
   * - If on /English or /Arabic → read from /English
   * - If on /English/{subsite} or /Arabic/{subsite} → read from /English/{subsite}
   */
  private get parentEnglishUrl(): string {
    const currentUrl = this.props.siteUrl;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex === -1) {
        // No language segment found, fallback to root + /English
        return `${url.origin}/${pathSegments.slice(0, 2).join('/')}/English`;
      }

      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';

      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[LatestNews] Error parsing URL:', error);
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }

  /**
   * Get the Arabic site URL based on current site depth
   */
  private get parentArabicUrl(): string {
    const currentUrl = this.props.siteUrl;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex === -1) {
        return `${url.origin}/${pathSegments.slice(0, 2).join('/')}/Arabic`;
      }

      const arabicSegments = [...pathSegments];
      arabicSegments[langIndex] = 'Arabic';

      return `${url.origin}/${arabicSegments.join('/')}`;
    } catch (error) {
      console.error('[LatestNews] Error parsing URL:', error);
      return currentUrl.replace(/\/English(\/|$)/i, '/Arabic$1').replace(/\/english(\/|$)/i, '/Arabic$1');
    }
  }

  private getFilteredItems(): INewsItem[] {
    let filtered = this.state.items.filter(item =>
      item.Title.toLowerCase().includes(this.state.filterKeyword.toLowerCase()) ||
      item.Arabic_Title?.toLowerCase().includes(this.state.filterKeyword.toLowerCase())
    );

    if (this.props.numberOfItems && this.props.numberOfItems > 0) {
      filtered = filtered.slice(0, this.props.numberOfItems);
    }

    return filtered;
  }

  goToSlide = (index: number) => {
    if (this.isTransitioning) {
      // console.log('Transition in progress, ignoring click');
      return;
    }

    const filteredItems = this.getFilteredItems();
    if (index < 0 || index >= filteredItems.length) {
      // console.log('Invalid slide index:', index);
      return;
    }

    // console.log(`Going to slide ${index}`);

    this.isTransitioning = true;
    this.setState({ activeSlideIndex: index });

    // Reset transition flag after animation completes
    setTimeout(() => {
      this.isTransitioning = false;
    }, 500);
  };

  private fetchNewsTabsItems(): void {
    // Try to fetch with Order0 and Show fields first
    const apiUrlWithFields = `${this.parentEnglishUrl}/_api/web/lists/getbytitle('News Categories')/items?` +
      `$select=Id,Title,ArabicTitle,Order0,Show&` +
      `$filter=(Show eq true) or (Show eq 1) or (Show eq 'true') or (Show eq '1')&` +
      `$orderby=Order0 asc,Id asc`;

    // Fallback URL without Order0/Show fields (original behavior)
    const apiUrlFallback = `${this.parentEnglishUrl}/_api/web/lists/getbytitle('News Categories')/items?$select=Id,Title,ArabicTitle`;

    this.props.spHttpClient
      .get(apiUrlWithFields, SPHttpClient.configurations.v1)
      .then(async (response: SPHttpClientResponse) => {
        // ✅ Check for missing list (or any non-200)
        if (!response.ok) {
          const error: any = new Error(`HTTP ${response.status}`);
          error.status = response.status;
          error.statusText = response.statusText;
          error.url = response.url;
          throw error;
        }

        const data = await response.json();
        const items = data.value || [];

        // Check if Order0 and Show fields exist in the response
        const hasOrder0Field = items.length > 0 && ('Order0' in items[0] || 'Order' in items[0]);
        const hasShowField = items.length > 0 && ('Show' in items[0]);

        // Map items
        const mapped = items.map((item: any) => {
          const rawShow = item?.Show;
          // If Show field doesn't exist, treat as true (show all)
          const showFlag = hasShowField
            ? (rawShow === true || rawShow === 'true' || rawShow === 1 || rawShow === '1' || rawShow === 'True' || rawShow === 'TRUE')
            : true;

          return {
            Id: item.Id,
            EnglishTitle: item.Title,
            ArabicTitle: item.ArabicTitle,
            Order0: hasOrder0Field ? (item.Order0 || item.Order || 999999) : undefined,
            Show: showFlag
          } as INewsTab;
        });

        // Filter by Show flag only if Show field exists
        const realTabs: INewsTab[] = hasShowField
          ? mapped.filter((tab: INewsTab) => tab.Show === true)
          : mapped;

        // Sort by Order0 only if Order0 field exists, otherwise keep original order
        if (hasOrder0Field) {
          realTabs.sort((a, b) => {
            const orderA = a.Order0 || 999999;
            const orderB = b.Order0 || 999999;

            if (orderA !== orderB) {
              return orderA - orderB;
            }

            // If Order0 is the same, sort alphabetically by EnglishTitle
            return a.EnglishTitle.localeCompare(b.EnglishTitle);
          });
        }

        const allTab: INewsTab = { Id: ALL_TAB_ID, EnglishTitle: 'All', ArabicTitle: 'الكل' };
        const tabsWithAll = [allTab, ...realTabs];

        this.setState({ tabs: tabsWithAll }, () => {
          this.setSelectedTab(ALL_TAB_ID); // default to All
        });
      })
      .catch((error) => {
        // If error is due to missing fields (400/500), try fallback without Order0/Show
        if (error.status === 400 || error.status === 500) {
          console.warn('Order0/Show fields not found, using fallback without these fields');
          return this.props.spHttpClient
            .get(apiUrlFallback, SPHttpClient.configurations.v1)
            .then(async (response: SPHttpClientResponse) => {
              if (!response.ok) {
                throw new Error(`HTTP ${response.status}`);
              }
              const data = await response.json();
              const realTabs: INewsTab[] = (data.value || []).map((item: any) => ({
                Id: item.Id,
                EnglishTitle: item.Title,
                ArabicTitle: item.ArabicTitle,
              }));
              const allTab: INewsTab = { Id: ALL_TAB_ID, EnglishTitle: 'All', ArabicTitle: 'الكل' };
              const tabsWithAll = [allTab, ...realTabs];
              this.setState({ tabs: tabsWithAll }, () => {
                this.setSelectedTab(ALL_TAB_ID);
              });
            })
            .catch((fallbackError) => {
              this.submitError(fallbackError);
              console.error('❌ Error fetching news tabs (fallback):', fallbackError);
            });
        } else {
          this.submitError(error);
          console.error('❌ Error fetching news tabs:', error);
        }
      });
  }
  public onTabChange = (tabId: number) => {
    this.setState({
      selectedTab: tabId,
      activeSlideIndex: 0
    });
  };


  private setSelectedTab(id: number): void {
    this.setState({ selectedTab: id, isLoading: true });
    this.onTabChange(id);
    this.fetchNewsItems(id);
  }
  private getParentEnglishUrl(currentUrl: string): string {
    try {
      const url = new URL(currentUrl);
      let path = url.pathname.toLowerCase();

      // 🧠 Normalize path
      path = path.replace(/\/+/g, "/");

      // ✅ Replace Arabic or language variations with English
      // Matches: /arabic/, /ar/, /ar-sa/, etc.
      path = path
        .replace(/\/arabic\//g, "/english/")
        .replace(/\/ar-sa\//g, "/english/")
        .replace(/\/ar\//g, "/english/")
        .replace(/\/en-us\//g, "/english/")
        .replace(/\/en\//g, "/english/");

      // ✅ If path doesn't already contain /english/, we try to find it
      if (!path.includes("/english/")) {
        const parts = path.split("/");
        const englishIndex = parts.findIndex(
          p => p === "english" || p === "arabic" || p === "ar" || p === "en"
        );

        if (englishIndex !== -1) {
          parts[englishIndex] = "english";
          path = parts.join("/");
        }
      }

      // ✅ Trim after the workspace template (to avoid SitePages/Home.aspx)
      // Example: /sites/dev-dubaihealth/english/generalworkspacetemplate
      const match = path.match(/^(.*\/english\/[^\/]+)/);
      if (match && match[1]) path = match[1];

      // ✅ Construct full absolute URL
      return `${url.origin}${path}`;
    } catch (e) {
      console.warn("getParentEnglishUrl failed:", e);
      return currentUrl;
    }
  }


  private async submitError(err: any) {
    const { context } = this.props;
    var siteRoot = this.getParentEnglishUrl(window.location.href);
    debugger
    const targetSP: SPFI = spfi(siteRoot).using(SPFx(context));

    try {
      const errorCode = err.status || err.code || "999";
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      console.error(`[${errorCode}] ${errorInfo.en}`, err);
      // Log to SharePoint list WebPartLogs
      let res = await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "latest-News",
        Message: errorInfo.en,
        ArabicMessage: errorInfo.ar,
        StackTrace: err.stack || "No stack trace",
        PageUrl: {
          Url: window.location.href,
          Description: document.title
        },
        Timestamp: new Date(),
        Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
        SubmittedBy: "Unknown User",
        UserEmail: "N/A"
      });
      console.log(res)
    } catch (logErr) {
      console.warn("Failed to log error to WebPartLogs:", logErr);
    }
  }
  private isPaused: boolean = false;               // NEW

  private pauseCarousel = (): void => {            // NEW
    if (this.autoSlideInterval !== null) {
      clearInterval(this.autoSlideInterval);
      this.autoSlideInterval = null;
    }
    this.isPaused = true;
  };

  private resumeCarousel = (): void => {           // NEW
    this.isPaused = false;
    if (!DISABLE_AUTOPLAY) {
      this.initCustomCarousel();
    }
  };

  private normalizeValue(val: any): any {
    if (val == null) return null;

    if (typeof val === 'string') {
      const trimmed = val.trim();
      const lower = trimmed.toLowerCase();

      if (lower === 'true') return true;
      if (lower === 'false') return false;
      if (lower === 'yes') return true;
      if (lower === 'no') return false;

      const n = Number(trimmed);
      if (!isNaN(n) && trimmed !== '') return n;

      return trimmed;
    }

    return val;
  }

  private parseFilterLine(line: string): { field: string; op: string; value: string } {
    const normalized = line.trim();

    const patterns: Array<{ op: string; splitter: RegExp }> = [
      { op: 'not contains', splitter: /\s+not\s+contains\s+/i },
      { op: 'contains', splitter: /\s+contains\s+/i },
      { op: 'between', splitter: /\s+between\s+/i },
    ];

    for (const p of patterns) {
      if (p.splitter.test(normalized)) {
        const [field, value] = normalized.split(p.splitter);
        return { field: (field || '').trim(), op: p.op, value: (value || '').trim() };
      }
    }

    const ops = ['!=', '>=', '<=', '>', '<', '='];
    for (const op of ops) {
      const idx = normalized.indexOf(op);
      if (idx > -1) {
        const field = normalized.slice(0, idx).trim();
        const value = normalized.slice(idx + op.length).trim();
        return { field, op, value };
      }
    }

    return { field: normalized, op: '=', value: '' };
  }

  private compareValues(itemVal: any, filterVal: any, op: string): boolean {
    const left = this.normalizeValue(itemVal);

    if (op === 'between') {
      if (!Array.isArray(filterVal) || filterVal.length !== 2) return true;
      return left >= filterVal[0] && left <= filterVal[1];
    }

    const right = this.normalizeValue(filterVal);

    switch (op) {
      case '=':
        return left == right;
      case '!=':
        return left != right;
      case 'contains':
        return String(left ?? '').toLowerCase().includes(String(right ?? '').toLowerCase());
      case 'not contains':
        return !String(left ?? '').toLowerCase().includes(String(right ?? '').toLowerCase());
      case '>':
        return left > right;
      case '<':
        return left < right;
      case '>=':
        return left >= right;
      case '<=':
        return left <= right;
      default:
        return true;
    }
  }

  private applyFilterConditions(items: any[]): any[] {
    if (!this.props.filterConditions || !this.props.filterConditions.trim()) return items;

    const lines = this.props.filterConditions
      .split('\n')
      .map(l => l.trim())
      .filter(Boolean);

    if (lines.length === 0) return items;

    return items.filter(item => {
      const results = lines.map(line => {
        const parsed = this.parseFilterLine(line);
        const rawItemVal = (item as any)?.[parsed.field];

        if (parsed.op === 'between') {
          const parts = parsed.value.split(',').map(v => this.normalizeValue(v.trim()));
          return this.compareValues(rawItemVal, parts, 'between');
        }

        return this.compareValues(rawItemVal, parsed.value, parsed.op);
      });

      return results.every(Boolean);
    });
  }

  private async fetchNewsItems(tabId: number): Promise<void> {
    const hasSelectedView = this.props.selectedView &&
      typeof this.props.selectedView === 'string' &&
      this.props.selectedView.trim().length > 0;

    if (hasSelectedView) {
      await this.fetchItemsUsingView(tabId);
      return;
    }

    await this.fetchItemsDefault(tabId);
  }

  /** ✅ Fetch items using selected View (CAML) */
  private async fetchItemsUsingView(tabId: number): Promise<void> {
    try {
      const viewUrl =
        `${this.parentEnglishUrl}/_api/web/lists/getbytitle('${this.props.listName}')/views/getbytitle('${this.props.selectedView}')?$select=ViewQuery`;

      const viewResponse = await this.props.spHttpClient.get(viewUrl, SPHttpClient.configurations.v1);
      const viewData = await viewResponse.json();

      const caml = `<View><Query>${viewData.ViewQuery}</Query></View>`;

      const postUrl =
        `${this.parentEnglishUrl}/_api/web/lists/getbytitle('${this.props.listName}')/RenderListDataAsStream`;

      const renderResponse = await this.props.spHttpClient.post(
        postUrl,
        SPHttpClient.configurations.v1,
        {
          headers: { 'Content-Type': 'application/json;odata=verbose' },
          body: JSON.stringify({
            parameters: { ViewXml: caml }
          })
        }
      );

      const renderJson = await renderResponse.json();
      const rows = renderJson.Row || [];

      const mapped = rows.map((item: any) => ({
        ID: item.ID,
        Title: item.Title,
        Arabic_Title: item.Arabic_Title,
        Description: item.Description,
        Arabic_Description: item.Arabic_Description,
        Date: item.date,
        ImagePath: item.Image?.Url,
        Photos: item.Photos,
        ShowOnEnglishHome: item.ShowOnEnglishHome,
        ShowOnArabicHome: item.ShowOnArabicHome,

        // أهم سطر:
        Category: item.Category // لازم من الـ RenderListDataAsStream
      }));

      const withConditions = this.applyFilterConditions(mapped);
      const filtered = this.filterByCategory(withConditions, tabId);

      this.setState({ items: filtered, activeSlideIndex: 0, isLoading: false });

    } catch (err) {
      console.error("❌ Error fetching view items:", err);
      await this.submitError(err);
      this.setState({ items: [], isLoading: false });
    }
  }

  private async fetchItemsDefault(tabId: number): Promise<void> {
    try {
      const isAllTab = tabId === -1;
      let fullUrl =
        `${this.parentEnglishUrl}/_api/web/lists/getbytitle('${this.props.listName}')/items?$select=ID,Title,Arabic_Title,Description,Arabic_Description,date,Photos,ShowOnEnglishHome,ShowOnArabicHome,Category/Id,Category/Title&$expand=Category`;

      fullUrl += isAllTab ? `&$orderby=date desc` : `&$filter=CategoryId eq ${tabId}&$orderby=date desc`;

      const response = await this.props.spHttpClient.get(fullUrl, SPHttpClient.configurations.v1);

      if (!response.ok) {
        const error: any = new Error(`HTTP ${response.status}`);
        error.status = response.status;
        error.statusText = response.statusText;
        error.url = response.url;
        throw error;
      }

      const data = await response.json();

      const mapped = (data.value || []).map((item: any) => ({
        ID: item.ID,
        Title: item.Title,
        Arabic_Title: item.Arabic_Title,
        Description: item.Description,
        Arabic_Description: item.Arabic_Description,
        Date: item.date,
        ImagePath: undefined,
        Photos: item.Photos,
        ShowOnEnglishHome: item.ShowOnEnglishHome,
        ShowOnArabicHome: item.ShowOnArabicHome,
        Category: item.Category
      }));

      const withConditions = this.applyFilterConditions(mapped);
      this.setState({ items: withConditions, activeSlideIndex: 0, isLoading: false });
    } catch (err) {
      console.error("❌ Error fetching default items:", err);
      await this.submitError(err);
      this.setState({ items: [], isLoading: false });
    }
  }

  private decodeHtml(html: string): string {
    const txt = document.createElement("textarea");
    txt.innerHTML = html;
    return txt.value;
  }

  private buildPhotoUrl(item: any): string | null {
    if (!item.Photos) return null;

    try {
      const obj = JSON.parse(item.Photos);
      if (!obj.fileName) return null;

      const englishUrl = this.parentEnglishUrl;
      return `${englishUrl}/Lists/News/Attachments/${item.ID}/${obj.fileName}`;
    } catch {
      return null;
    }
  }

  private getImage(item: any): string {
    if (item.Photos && item.Photos.fileName) {
      return `${this.parentEnglishUrl}/Lists/News/Attachments/${item.ID}/${item.Photos.fileName}`;
    }

    if (item.Image && typeof item.Image === "string") {
      return item.Image;
    }

    return `${this.baseSiteUrl}/Assets/DubaiHealth/images/default.png`;
  }

  private resolveImage(item: any): string {
    if (this.props.selectedView && this.props.selectedView.trim() !== '') {
      return this.getImage(item);
    }

    return this.buildPhotoUrl(item) || item.ImagePath || `${this.baseSiteUrl}/Assets/DubaiHealth/images/default.png`;
  }

  private stripHtmlTags(html: string): string {
    if (!html || typeof html !== "string") return html;

    // Check if the string contains HTML tags or entities
    const hasHtmlContent = /<[^>]*>/g.test(html) || /&[#\w]+;/g.test(html);
    if (!hasHtmlContent) return html;

    // Create a temporary div element to parse HTML and decode entities
    const tempDiv = document.createElement("div");
    tempDiv.innerHTML = html;

    // Get plain text content (this automatically decodes HTML entities like &nbsp;, &amp;, etc.)
    return tempDiv.textContent || tempDiv.innerText || "";
  }

  private formatDate(dateStr: string): string {
    if (!dateStr) return '';

    // Parse the date in Dubai timezone (GMT+4) to match SharePoint display
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return '';

    // Convert to Dubai timezone (Asia/Dubai - GMT+4)
    const dubaiDate = new Date(date.toLocaleString('en-US', { timeZone: 'Asia/Dubai' }));

    const day = dubaiDate.getDate();
    const monthIndex = dubaiDate.getMonth();
    const year = dubaiDate.getFullYear();

    const isArabic = window.location.href.toLowerCase().includes('/arabic') ||
      window.location.href.toLowerCase().includes('/ar');

    const monthsEnglish = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const monthsArabic = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];

    if (isArabic) {
      const arabicNumerals = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
      const dayAr = String(day).split('').map(d => arabicNumerals[parseInt(d)]).join('');
      const yearAr = String(year).split('').map(d => arabicNumerals[parseInt(d)]).join('');
      return `${dayAr} ${monthsArabic[monthIndex]} ${yearAr}`;
    } else {
      return `${day} ${monthsEnglish[monthIndex]} ${year}`;
    }
  }
  private filterByCategory(items: any[], categoryId: number): any[] {
    if (!categoryId || categoryId === -1) return items;

    return items.filter(item =>
      item.Category &&
      Array.isArray(item.Category) &&
      item.Category.length > 0 &&
      Number(item.Category[0].lookupId) === Number(categoryId)
    );
  }


  public render(): React.ReactElement<ILatestNewsProps> {
    const { tabs, selectedTab } = this.state;
    const filteredItems = this.getFilteredItems();

    // const assetsUrl = `${this.baseSiteUrl}`;

    const englishWebUrl = this.parentEnglishUrl;
    const arabicWebUrl = this.parentArabicUrl;

    // Determine View All URLs
    const isArabic = window.location.href.toLowerCase().includes('/arabic') ||
      window.location.href.toLowerCase().includes('/ar');
    const viewAllUrl = isArabic && this.props.viewAllButtonUrlArabic
      ? this.props.viewAllButtonUrlArabic
      : this.props.viewAllButtonUrl;

    const targetList = this.props.listName || 'News';
    return (
      <div className={`news-section custom-row-items-${targetList.replace(/\s+/g, '')}`} >
        <div className="news-header">
          <div className="section-title w-100" style={{ marginTop: '0px' }}>
            <div className="main-title">
              <h1 className='hide-ar'>News</h1>
              <h1 className='hide-en'>الاخبار</h1>
              <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
              </svg>
            </div>
            <div className="events-header d-flex justify-content-between w-100 align-items-start flex-column">
              <p className="hide-ar mb-0">Innovating Care, Empowering Lives</p>
              <p className="hide-en mb-0">نبدع في الرعاية، ونمكّن الحياة</p>
            </div>
          </div>

          {this.props.viewAllButtonEnabled && (
            <div className="view-all-section">
              <a href={this.props.viewAllButtonUrl} className="view-all-btn d-flex align-items-center hide-ar">
                {this.props.viewAllButtonText}
              </a>
              <a href={viewAllUrl || this.props.viewAllButtonUrl} className="view-all-btn d-flex align-items-center hide-en">
                عرض الكل
              </a>
            </div>
          )}
        </div>

        <div className="d-flex justify-content-between align-items-start" style={{ alignItems: 'baseline', marginBottom: '2rem' }}>
          <div className="news-tabs d-flex flex-wrap">
            {tabs.map((tab) => (
              <button
                key={tab.Id}
                className={`news-tab ${selectedTab === tab.Id ? 'active' : ''}`}
                onClick={() => this.setSelectedTab(tab.Id)}
              >
                <span className="hide-ar">{tab.EnglishTitle}</span>
                <span className="hide-en">{tab.ArabicTitle}</span>
              </button>
            ))}
          </div>

          <div className="d-flex flex-column news-fitler position-relative">
            <div
              className={`align-items-center d-flex flex-column gap-4 news-filter-box news-sort-filter p-3 ${this.state.showFilterBox ? '' : 'd-none'}`}
            >
              <button
                onClick={this.handleSortToggle}
                className="btn btn-sm btn-outline-primary w-100 sort-button"
              >
                <span className="hide-ar">
                  {this.state.sortOrder === 'desc' ? 'Sort by Oldest' : 'Sort by Newest'}
                </span>
                <span className="hide-en">
                  {this.state.sortOrder === 'desc' ? 'ترتيب من الأقدم' : 'ترتيب من الأحدث'}
                </span>
              </button>
              <input
                type="text"
                className="form-control form-control-sm sort-input"
                placeholder="Search by title"
                value={this.state.filterKeyword}
                onChange={this.handleFilterChange}
              />
            </div>
          </div>
        </div>

        {/* Custom Carousel */}
        {this.state.isLoading ? (
          <Loader isArabic={window.location.href.toLowerCase().includes('/arabic') || window.location.href.toLowerCase().includes('/ar/')} />
        ) : filteredItems.length === 0 ? (
          <div
            dangerouslySetInnerHTML={{
              __html:
                this.props.noItemsHtml && this.props.noItemsHtml.trim().length > 0
                  ? this.decodeHtml(this.props.noItemsHtml)
                  : `<div style="text-align:center; padding:2rem; color:#666;" class="hide-en">لا توجد عناصر</div>
           <div style="text-align:center; padding:2rem; color:#666;" class="hide-ar">No Items Found</div>`
            }}
          />

        ) : (
          <div className="custom-carousel-container mt-4">
            {/* Carousel Wrapper */}
            <div
              className="custom-carousel-wrapper"
              style={{
                position: 'relative',
                width: '100%',
                height: 'auto',
                borderRadius: '16px',
                boxShadow: '0px 4px 12px 0px #99ADC226'
              }}
            >
              {/* Carousel Items with Fade Effect */}
              {filteredItems.map((item, index) => (
                <div
                  key={item.ID}
                  className="custom-carousel-slide"
                  style={{
                    position: index === 0 ? 'relative' : 'absolute',
                    top: index === 0 ? 'auto' : '0',
                    left: index === 0 ? 'auto' : '0',
                    width: '100%',
                    opacity: this.state.activeSlideIndex === index ? 1 : 0,
                    transition: 'opacity 0.8s ease-in-out',
                    zIndex: this.state.activeSlideIndex === index ? 1 : 0
                  }}
                >
                  <div className="news-card">
                    <div className="news-card-image">
                      <a
                        href={`${isArabic
                          ? `${arabicWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}`
                          : `${englishWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}`
                          }`}
                        data-interception="off"
                        className="news-link"
                      >
                        <img
                          src={this.resolveImage(item)}
                          alt={item.Title}
                          className="d-block w-100"
                          style={{ borderRadius: '12px' }}
                        />
                      </a>



                    </div>
                    <div
                      className="mx-4 d-flex flex-column new-info"
                      style={{
                        padding: '1rem',
                        marginBottom: '0',
                        marginTop: '1rem',

                      }}
                    >
                      <a
                        href={`${isArabic
                          ? `${arabicWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}`
                          : `${englishWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}`
                          }`}
                        data-interception="off"
                        className="news-link"
                      >
                        <h2 className="news-card-title hide-ar">{item.Title}</h2>
                        <h2 className="news-card-title hide-en">{item.Arabic_Title}</h2>

                        <div className="news-card-description hide-ar">{this.stripHtmlTags(item.Description)}</div>
                        <div className="ar-news-card-description hide-en">{this.stripHtmlTags(item.Arabic_Description)}</div>
                      </a>

                      <div className="d-flex justify-content-between align-items-center" style={{ margin: '0.5rem 0' }}>
                        {/* Date on the left */}
                        <div className="news-card-date">{this.formatDate(item.Date)}</div>

                        {/* Likes + Comments on the same line */}
                        <div className="d-flex align-items-center gap-2">
                          <SocialComponent
                            context={this.props.context}
                            listName={'News'}
                            itemId={item.ID}
                            enableLikes={true}
                            enableComments={true}
                            newsWebUrl={englishWebUrl}
                            onCommentsOpen={this.pauseCarousel}
                            onCommentsClose={this.resumeCarousel}
                          />
                        </div>
                      </div>

                      <div className=" dots-news-home-caroussel ">



                        {/* Navigation Dots - Inside the card */}
                        {filteredItems.length > 1 && (
                          <div className="custom-carousel-dots" style={{
                            marginTop: '4.5rem',
                            display: 'flex',
                            justifyContent: 'center',
                            alignItems: 'center',
                            gap: '6px'
                          }}>
                            {filteredItems.map((_, dotIndex) => (
                              <button
                                key={dotIndex}
                                type="button"
                                onClick={() => this.goToSlide(dotIndex)}
                                style={{
                                  width: this.state.activeSlideIndex === dotIndex ? '12px' : '8px',
                                  height: this.state.activeSlideIndex === dotIndex ? '12px' : '8px',
                                  borderRadius: '50%',
                                  border: 'none',
                                  backgroundColor: this.state.activeSlideIndex === dotIndex ? '#002F70' : '#D1D5DB',
                                  cursor: 'pointer',
                                  transition: 'all 0.3s ease',
                                  padding: '0',
                                  outline: 'none'
                                }}
                                onMouseEnter={(e) => {
                                  if (this.state.activeSlideIndex !== dotIndex) {
                                    (e.target as HTMLButtonElement).style.backgroundColor = '#9CA3AF';
                                  }
                                }}
                                onMouseLeave={(e) => {
                                  if (this.state.activeSlideIndex !== dotIndex) {
                                    (e.target as HTMLButtonElement).style.backgroundColor = '#D1D5DB';
                                  }
                                }}
                                aria-label={`Go to slide ${dotIndex + 1}`}
                              />
                            ))}
                          </div>
                        )}

                        {/* <a href={`${englishWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}&English_Title=${encodeURIComponent(item.Title)}&Parent_Page=AllNews&Parent_Label=News`} data-interception="off" className="news-learn-more hide-ar">
                          Learn More <i className="fa fa-chevron-right" style={{ color: '#002F70' }}></i>
                        </a>
                        <a href={`${arabicWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}&English_Title=${encodeURIComponent(item.Arabic_Title)}&Parent_Page=AllNews&Parent_Label=${encodeURIComponent('الأخبار')}`} data-interception="off" className="news-learn-more hide-en">
                          عرض المزيد <i className="fa fa-chevron-right" style={{ color: '#002F70', transform: 'rotateY(180deg)' }}></i>
                        </a> */}
                      </div>
                    </div>
                  </div>
                </div>
              ))}
            </div>

          </div>
        )
        }
      </div >
    );
  }
}