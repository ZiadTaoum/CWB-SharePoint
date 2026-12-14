import * as React from 'react';
import type { IDhLatestSurveyListingProps } from './IDhLatestSurveyListingProps';
import { SPHttpClient } from '@microsoft/sp-http';
import { ERROR_MAP } from './errors';
import { SPFI, spfi, SPFx } from '@pnp/sp';
import "@pnp/sp/presets/all";
import SearchComponent from './SearchComponent';

type SurveyItem = {
  Id: number;
  Title: string;
  ArabicTitle?: string;
  Points?: { Id: number; Value: number; Title: string } | number;
  Arabic_Points?: { Id: number; Value: number; Title: string } | number;
  Link?: string | { Url?: string; Description?: string };
  Order?: number;
  Show?: boolean;
  IsExternal?: boolean;
};

type State = {
  loading: boolean;
  error?: string;
  items: SurveyItem[];
  isArabic: boolean;
  currentPage: number;
  pageSize: number;
  searchValue: string;
};

const translations = {
  en: {
    sectionTitle: "Latest Survey",
    yourVoiceMatters: "Your Voice Matters",
    viewAll: "View All",
    shareThoughts: "Share your thoughts in a quick survey and earn points !",
    points: "points",
    startSurvey: "Start Survey",
    loading: "Loading…",
    noSurveys: `
No surveys found.
    `
  },
  ar: {
    sectionTitle: "أحدث استطلاع",
    yourVoiceMatters: "رأيك يهمنا",
    viewAll: "عرض الكل",
    shareThoughts: "شارك بآرائك في استطلاع سريع واكسب",
    points: "نقطة",
    startSurvey: "ابدأ الاستطلاع",
    loading: "جاري التحميل…",
    noSurveys: "لم يتم العثور على استطلاعات."
  }
};

function toArabicDigits(num: number | string): string {
  return String(num).replace(/\d/g, d => '٠١٢٣٤٥٦٧٨٩'[parseInt(d)]);
}

/**
 * Converts all numbers in a text string to Arabic digits when isArabic is true.
 * This function preserves the text structure while converting numeric characters.
 * @param text - The text string that may contain numbers
 * @param isArabic - Whether to convert numbers to Arabic digits
 * @returns The text with numbers converted to Arabic digits if isArabic is true, otherwise original text
 */
function convertNumbersInTextToArabic(text: string | undefined | null, isArabic: boolean): string {
  if (!text) return '';
  if (!isArabic) return text;
  return text.replace(/\d/g, d => '٠١٢٣٤٥٦٧٨٩'[parseInt(d)]);
}

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

export default class DahcLatestSurveysListing extends React.Component<IDhLatestSurveyListingProps> {
  public state: State = {
    loading: true,
    items: [],
    isArabic: false,
    currentPage: 1,
    pageSize: 12,
    searchValue: ''
  };
  private searchTimeout: any = null;

  private applyClientSideShowFilter<T extends Record<string, any>>(items: T[]): T[] {
    const enableShowFilter = this.props.enableShowFilter !== false;
    if (!enableShowFilter) return items;
    // return items.filter((it: any) => this.normalizeBoolean((it as any)?.Show) === true);
    return items;
  }

  private detectLanguage() {
    const pageUrl =
      this.props.context.pageContext.site.absoluteUrl +
      this.props.context.pageContext.site.serverRequestPath;

    const isArabic =
      pageUrl.toLowerCase().includes("/arabic") ||
      pageUrl.toLowerCase().includes("/ar/");

    if (this.state.isArabic !== isArabic) {
      this.setState({ isArabic });
    }
  }
  public componentDidMount(): void {
    this.detectLanguage();
    this.loadLatest();
  }
  private getParentEnglishUrl(currentUrl: string): string {
    try {
      const url = new URL(currentUrl);
      let path = url.pathname.replace(/\/+/g, "/"); // normalize slashes

      // Replace Arabic/English segment with /English (force capital E)
      path = path.replace(/\/(arabic|ar-sa|ar|en-us|en)(\/|$)/i, "/English$2");

      // Remove anything after parent folder BEFORE SitePages/Lists/etc.
      const cutoffMatch = path.match(/^(.*?)(?=\/(SitePages|Lists|_layouts|_catalogs)\b)/i);
      if (cutoffMatch && cutoffMatch[1]) {
        path = cutoffMatch[1];
      }

      // Remove trailing slash
      path = path.replace(/\/$/, "");

      return `${url.origin}${path}`;
    } catch (e) {
      console.warn("getParentEnglishUrl failed:", e);
      return currentUrl;
    }
  }


  private async submitError(err: any) {
    const { context } = this.props;
    const siteRoot = this.getParentEnglishUrl(window.location.href);
    

    const targetSP: SPFI = spfi(siteRoot).using(SPFx(context));

    try {
      const errorCode = err.status || err.code || "999";
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      console.error(`[${errorCode}] ${errorInfo.en}`, err);

      await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "Latest-Survey-Listing",
        Message: errorInfo.en,
        ArabicMessage: errorInfo.ar,
        StackTrace: err.stack || "No stack trace",
        PageUrl: {
          Url: window.location.href,
          Description: document.title
        },
        Timestamp: new Date().toISOString(),
        Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
        SubmittedBy: "Unknown User",
        UserEmail: "N/A"
      });


      
    } catch (logErr) {
      console.warn("⚠️ Failed to log error to WebPartLogs:", logErr);
    }
  }
  private normalizeBoolean(value: any): boolean {
    if (value === undefined || value === null) {
      return false;
    }

    if (typeof value === 'boolean') {
      return value;
    }

    if (typeof value === 'number') {
      return value === 1;
    }

    const normalized = String(value).toLowerCase();
    return normalized === 'true'
      || normalized === '1'
      || normalized === 'yes'
      || normalized === 'y'
      || normalized === 'on';
  }

  private async loadLatest(): Promise<void> {
    const selectedView = this.props.selectedView?.trim();
    console.log('[LatestSurveysListing] loadLatest called', {
      hasSelectedView: !!selectedView,
      selectedView,
      listName: this.props.listName
    });

    if (selectedView && selectedView.length > 0) {
      
      await this.fetchItemsUsingView();
    } else {
      
      await this.fetchItemsDefault();
    }
  }

  private async fetchItemsUsingView(): Promise<void> {
    
    const {
      spHttpClient,
      listName = 'Latest Survey',
      selectedView,
      context
    } = this.props;

    const tenantUrl = context.pageContext.site.absoluteUrl;
    const englishSiteUrl = `${tenantUrl}/English`;

    try {
      console.log('[LatestSurveysListing] fetchItemsUsingView metadata', {
        selectedView,
        listName,
        tenantUrl,
        englishSiteUrl
      });

      const encodedList = encodeURIComponent(listName);
      const encodedView = encodeURIComponent(selectedView!.trim());

      console.clear();
      const viewUrl =
        `${englishSiteUrl}/_api/web/lists/getbytitle('${encodedList}')/views/getbytitle('${encodedView}')?$select=ViewQuery`;

      
      const viewResponse = await spHttpClient.get(viewUrl, SPHttpClient.configurations.v1);
      
      if (!viewResponse.ok) {
        const errorBody = await viewResponse.text();
        console.error('[LatestSurveysListing] View query failed', {
          status: viewResponse.status,
          statusText: viewResponse.statusText,
          body: errorBody
        });
        throw new Error(`Failed to load view: ${viewResponse.statusText}`);
      }

      const viewData = await viewResponse.json();
      
      const caml = `<View><Query>${viewData.ViewQuery}</Query></View>`;

      const postUrl =
        `${englishSiteUrl}/_api/web/lists/getbytitle('${encodedList}')/RenderListDataAsStream`;

      
      const renderResponse = await spHttpClient.post(
        postUrl,
        SPHttpClient.configurations.v1,
        {
          headers: { 'Content-Type': 'application/json;odata=verbose' },
          body: JSON.stringify({
            parameters: { ViewXml: caml }
          })
        }
      );

      if (!renderResponse.ok) {
        const errorBody = await renderResponse.text();
        console.error('[LatestSurveysListing] RenderListDataAsStream failed', {
          status: renderResponse.status,
          statusText: renderResponse.statusText,
          body: errorBody
        });
        throw new Error(`Failed to render view items: ${renderResponse.statusText}`);
      }

      const renderJson = await renderResponse.json();
      
      const rows = renderJson.Row || [];
      
      if (!rows.length) {
        console.warn('[LatestSurveysListing] View returned no rows, falling back to REST fetch');
        await this.fetchItemsDefault();
        return;
      }

      

      // When using a view, the view itself handles filtering, so we don't filter by Show here
      // This matches the behavior of the working LatestSurveys component
      let items: SurveyItem[] = rows.map((it: any) => {
        const isExternalFlag = this.normalizeBoolean(it?.IsExternal ?? it?.IsExternal0 ?? it?.IsExternal_x0020_Value);
        const showFlag = this.normalizeBoolean(it?.Show ?? it?.Show0 ?? it?.Show_x0020_Value);

        const mappedItem = {
          Id: it.ID || it.Id,
          Title: it.Title,
          ArabicTitle: it.ArabicTitle,
          Points: isExternalFlag ? 0 : this.resolvePointsFromViewRow(it),
          Arabic_Points: isExternalFlag ? undefined : this.resolveArabicPointsFromViewRow(it),
          Link: it.Link,
          Order: it.Order0 ?? it.Order ?? 999999,
          Show: showFlag,
          IsExternal: isExternalFlag
        };

        console.log('[LatestSurveysListing] Mapped item:', {
          Id: mappedItem.Id,
          Title: mappedItem.Title
        });

        return mappedItem;
      });

      items = this.applyClientSideShowFilter(items);

      

      this.setState({ loading: false, items });
    } catch (e: any) {
      this.submitError(e);
      this.setState({
        loading: false,
        error: `Failed to load surveys from view: ${e?.message || String(e)}`
      });
    }
  }

  private resolvePointsFromViewRow(row: any): any {
    // Numeric value stored in "Points_x003a__x0020_Value"
    if (Array.isArray(row?.Points_x003a__x0020_Value) && row.Points_x003a__x0020_Value.length > 0) {
      const rawLookup = row.Points_x003a__x0020_Value[0]?.lookupValue;
      const numeric = Number(String(rawLookup || '').trim());
      if (!isNaN(numeric)) {
        return {
          Value: numeric,
          Title: rawLookup?.trim() ?? numeric.toString()
        };
      }
    }

    if (Array.isArray(row?.Points) && row.Points.length > 0) {
      const raw = row.Points[0];
      const lookupValue = typeof raw === 'string' ? raw : raw?.lookupValue;
      const numeric = Number(String(lookupValue || '').trim());
      if (!isNaN(numeric)) {
        return {
          Value: numeric,
          Title: lookupValue?.trim() ?? numeric.toString()
        };
      }
      return lookupValue ?? row.Points;
    }

    if (row?.Points && typeof row.Points === 'object' && row.Points.Value !== undefined) {
      return row.Points;
    }

    if (typeof row?.Points === 'number') {
      return row.Points;
    }

    return 0;
  }

  private resolveArabicPointsFromViewRow(row: any): any {
    if (row?.Arabic_Points) {
      const numeric = Number(String(row.Arabic_Points).trim());
      if (!isNaN(numeric)) {
        return numeric;
      }
      return row.Arabic_Points;
    }
    return undefined;
  }



  private async fetchItemsDefault(): Promise<void> {
    const { spHttpClient, listName = 'Latest Survey', context } = this.props;

    const tenantUrl = context.pageContext.site.absoluteUrl;
    const englishSiteUrl = `${tenantUrl}/English`;

    // const enableShowFilter = this.props.enableShowFilter !== false;
    const now = new Date();

    // Convert to ISO string without milliseconds
    const iso = new Date(Date.UTC(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
      0, 0, 0
    )).toISOString();

    const combinedFilter = `ExpiryDate gt datetime'${iso}' and Process_x0020_Status eq 'Approved'`;

    let url =
      `${englishSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items` +
      `?$select=Id,Title,ArabicTitle,Points/Value,Points/Title,Link,Order0,Show,IsExternal` +
      `&$expand=Points` +
      `&$orderby=Order0 asc,Created desc`;

    if (combinedFilter) {
      url += `&$filter=${encodeURIComponent(combinedFilter)}`;
    }

    try {
      const res = await spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);

      const json = await res.json();
      const values: any[] = json?.value || [];

      const items: SurveyItem[] = values.map((it: any) => {
        const showFlag = this.normalizeBoolean(it?.Show);
        const isExternalFlag = this.normalizeBoolean(it?.IsExternal);

        return {
          Id: it.Id,
          Title: it.Title,
          ArabicTitle: it.ArabicTitle,
          Points: isExternalFlag ? 0 : it.Points,
          Arabic_Points: isExternalFlag ? undefined : it.Arabic_Points,
          Link: it.Link,
          Order: it.Order0 ?? it.Order ?? 999999,
          Show: showFlag,
          IsExternal: isExternalFlag
        };
      }).filter((item: SurveyItem) => item.Show);

      this.setState({ loading: false, items });
    } catch (e: any) {
      this.submitError(e);
      this.setState({ loading: false, error: e?.message || String(e) });
    }
  }

  private getItemLink(item?: SurveyItem): string {
    if (!item) return '#';
    const l = item.Link as any;
    if (l && typeof l === 'object' && l.Url) return l.Url;
    if (typeof item.Link === 'string') return item.Link as string;
    return '#';
  }

  private isExternalLink(url: string): boolean {
    if (!url) return false;
    if (url.indexOf('://') > 0 || url.indexOf('//') === 0) {
      const currentDomain = window.location.hostname;
      return url.indexOf(currentDomain) === -1 && !url.startsWith('/');
    }
    return false;
  }

  private getPointsValue(pointsField: any): number {
    
    if (!pointsField) return 0;
    if (typeof pointsField === 'object' && pointsField !== null) {
      if (pointsField.Value !== undefined) return Number(pointsField.Value) || 0;
      if (pointsField.Title !== undefined) {
        const num = Number(pointsField.Title);
        if (!isNaN(num)) return num;
      }
    }
    if (typeof pointsField === 'number') return pointsField;
    return Number(pointsField) || 0;
  }

  private getPagedItems(): SurveyItem[] {
    const { currentPage, pageSize } = this.state;
    const filteredItems = this.getFilteredItems();
    const start = (currentPage - 1) * pageSize;
    return filteredItems.slice(start, start + pageSize);
  }

  private goToPage(page: number): void {
    // if (page < 1 || page > maxPages) return;
    
    this.setState({ currentPage: page });
  }

  private handleSearchSubmit = (e: React.FormEvent) => {
    e.preventDefault();
  };

  private handleSearchChange = (value: string) => {
    // Clear existing timeout
    if (this.searchTimeout) {
      clearTimeout(this.searchTimeout);
    }

    // Update search value immediately for UI responsiveness
    this.setState({ searchValue: value });

    // Debounce the filtering to prevent excessive re-renders
    this.searchTimeout = setTimeout(() => {
      this.setState({ currentPage: 1 });
    }, 300); // 300ms delay
  };

  private get baseSiteUrl(): string {
    const currentUrl = this.props.context.pageContext.site.absoluteUrl;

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


  public todayUtc(): string {
    const now = new Date();

    // Convert to ISO string without milliseconds
    const iso = new Date(Date.UTC(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
      0, 0, 0
    )).toISOString();

    return iso; // Example: "2026-03-25T00:00:00.000Z"
  }

  private getFilteredItems(): SurveyItem[] {
    const { items, searchValue, isArabic } = this.state;

    if (!searchValue) {
      return items;
    }

    const search = searchValue.toLowerCase();
    if (!search.replace(/\s/g, '')) return items;

    return items.filter((item) => {
      return Object.keys(item)
        .filter((key) => !key.toLowerCase().endsWith("id")) // skip Id fields
        .some((key) => {
          const val = item[key as keyof SurveyItem];
          if (!val) return false;

          // Handle Date fields
          if (
            val instanceof Date ||
            (typeof val === "string" && /\d{4}-\d{2}-\d{2}T/.test(val))
          ) {
            const dt = new Date(val as string);
            if (!isNaN(dt.getTime())) {
              const day = dt.getDate().toString().padStart(2, "0");
              const month = (dt.getMonth() + 1).toString().padStart(2, "0");
              const year = dt.getFullYear().toString();

              let pure = `${day}-${month}-${year}`;

              if (isArabic) {
                const ar = ["٠", "١", "٢", "٣", "٤", "٥", "٦", "٧", "٨", "٩"];
                pure = pure.replace(/[0-9]/g, d => ar[parseInt(d)]);
              }

              return pure.toLowerCase().includes(search);
            }
          }

          // String or number fields
          if (typeof val === "string" || typeof val === "number") {
            return val.toString().toLowerCase().includes(search);
          }

          // Lookup or object fields (like Points, Link)
          if (typeof val === "object" && val !== null) {
            const obj = val as any;
            if (obj.Title && obj.Title.toString().toLowerCase().includes(search)) return true;
            if (obj.Name && obj.Name.toString().toLowerCase().includes(search)) return true;
            if (obj.Url && obj.Url.toString().toLowerCase().includes(search)) return true;
            if (obj.Value !== undefined && obj.Value.toString().toLowerCase().includes(search)) return true;
          }

          return false;
        });
    });
  }

  public componentWillUnmount(): void {
    if (this.searchTimeout) {
      clearTimeout(this.searchTimeout);
    }
  }

  public render(): React.ReactElement {
    const { loading, error, isArabic, currentPage, pageSize, searchValue } = this.state;

    const text = isArabic ? translations.ar : translations.en;
    const rtlArrowStyle = isArabic ? { transform: 'scaleX(-1)' } : {};

    const filteredItems = this.getFilteredItems();
    const totalPages = Math.ceil(filteredItems.length / pageSize);
    const assetsUrl = `${this.baseSiteUrl}`;

    
    

    return (
      <div className="latest-survey-container">
        <div className="custom_webpart_header">
          <div className="news-header w-100">
            <div className="section-title w-100" style={{ marginTop: '0px' }}>
                
    
            </div>
          </div>
          <SearchComponent
            searchValue={searchValue}
            onSearchChange={this.handleSearchChange}
            onSearchSubmit={this.handleSearchSubmit}
            isArabic={isArabic}
            searchIconUrl={`${assetsUrl}/Assets/DubaiHealth/images/search.svg`}
            variant="default"
          />
        </div>

        <div className="custom-container-listing">
          <div className="survey-listing row">
            {loading && <Loader isArabic={isArabic} />}
            {error && !loading && <div className="survey-card"><span>Error: {error}</span></div>}

            {!loading && !error && this.getPagedItems().map((item: SurveyItem) => {
              const linkUrl = this.getItemLink(item);
              const isExternal = item.IsExternal || this.isExternalLink(linkUrl);
              const rawTitle = isArabic && item.ArabicTitle ? item.ArabicTitle : item.Title;
              const displayTitle = convertNumbersInTextToArabic(rawTitle, isArabic);

              let displayPoints: string | number | null = null;
              if (!isExternal) {
                
                if (isArabic) {
                  displayPoints = toArabicDigits(this.getPointsValue(item.Points));
                } else {
                  displayPoints = this.getPointsValue(item.Points);
                }
              }

              return (
                <div key={item.Id} className="survey-listing-item col-lg-4 col-md-6 col-12">
                  <a href={linkUrl}
                    target={isExternal ? '_blank' : undefined}
                    rel={isExternal ? 'noopener noreferrer' : undefined}
                    data-interception="off"
                    className="survey-card-link w-100">
                    <div className="survey-card" style={{ gap: '3rem' }} role="article" aria-label={displayTitle}>
                      <div className="card-top">
                        <div className="card-title">{displayTitle}</div>
                      </div>
                      <div className="card-bottom" style={isExternal ? { justifyContent: 'flex-end' } : undefined}>
                        {!isExternal && (
                          <div className="bottom-left">
                            <svg width="18" height="19" viewBox="0 0 18 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                              <g clip-path="url(#clip0_1066_9705)">
                                <path fill-rule="evenodd" clip-rule="evenodd" d="M9.54271 0.855145L11.8528 5.75975C11.9377 5.94502 12.1094 6.07574 12.3106 6.10827L17.4762 6.89476C17.7097 6.94004 17.8994 7.11009 17.9699 7.33729C18.0403 7.56449 17.9801 7.81203 17.8132 7.98148L14.0753 11.7992C13.931 11.9488 13.8661 12.158 13.9005 12.3631L14.7829 17.7538C14.831 17.9855 14.7418 18.2243 14.5534 18.3677C14.3651 18.511 14.1112 18.5335 13.9006 18.4254L9.28041 15.8803C9.1044 15.7827 8.89053 15.7827 8.71453 15.8803L4.0943 18.4254C3.88374 18.5335 3.62982 18.511 3.44149 18.3677C3.25317 18.2243 3.16394 17.9855 3.21207 17.7538L4.09446 12.3631C4.12879 12.158 4.06392 11.9488 3.91959 11.7992L0.181749 7.98148C0.0148244 7.81202 -0.045379 7.56449 0.0250728 7.3373C0.0955247 7.1101 0.285214 6.94006 0.518731 6.89478L5.6843 6.10827C5.88548 6.07574 6.0572 5.94502 6.14211 5.75976L8.45222 0.855145C8.54763 0.63926 8.76144 0.5 8.99747 0.5C9.2335 0.5 9.4473 0.63926 9.54271 0.855145Z" fill="#F6AB27" />
                                <path fill-rule="evenodd" clip-rule="evenodd" d="M11.2918 4.56861C9.80188 5.36528 8.42605 6.35905 7.20147 7.5231C5.89631 8.77256 4.78913 10.2136 3.91803 11.7965L0.181502 7.98241C0.0145847 7.81285 -0.0454568 7.56518 0.0252817 7.338C0.0960202 7.11083 0.286055 6.94103 0.519728 6.8962L5.68391 6.10792C5.88482 6.07456 6.05652 5.94462 6.14322 5.76034L8.45216 0.853787C8.54862 0.638533 8.7625 0.5 8.99837 0.5C9.23425 0.5 9.44813 0.638533 9.54458 0.853787L11.2918 4.56861Z" fill="#F4CD1E" />
                              </g>
                              <defs>
                                <clipPath id="clip0_1066_9705">
                                  <rect width="18" height="18" fill="white" transform="translate(0 0.5)" />
                                </clipPath>
                              </defs>
                            </svg>

                            <div className="points-block">
                              <strong className="points-value">{displayPoints}</strong>
                              <span className="points-label">{text.points}</span>
                            </div>
                          </div>
                        )}
                        <div className="bottom-right" aria-hidden="true">
                          <span className="cta-text">{text.startSurvey}</span>
                          <svg width="10" height="12" viewBox="0 0 8 12" fill="none"
                            xmlns="http://www.w3.org/2000/svg" className="cta-chevron"
                            style={rtlArrowStyle}>
                            <path d="M1 1L6 6L1 11" stroke="#002F70" strokeWidth="1.5"
                              strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </div>
                      </div>
                    </div>
                  </a>
                </div>
              );
            })}

            {!loading && !error && filteredItems.length === 0 && (
              <div className="no-surveys-found">
                <div className="no-item-container">
                  <img src="../../Assets/DubaiHealth/images/Information.svg" className="not-item-icon" />

                  <div className="agenda-title hide-ar" style={{ fontSize: '2rem', fontWeight: 700 }}>No Surveys Found</div>
                  <div className="agenda-title hide-en" style={{ fontSize: '2rem', fontWeight: 700 }}>لم يتم العثور على أي منضمين جدد</div>
                  <div className="no-item-txt hide-ar">
                    <span>Try exploring other categories above,or</span>
                    <span>Check back soon, we’re always adding new experiences.</span>
                  </div>
                  <div className="no-item-txt hide-en">
                    <span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
                    <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
                  </div>
                </div>
              </div>
            )}
          </div>

          {/* ✅ Pagination */}
          {/* 
           <nav className="pagination-container mt-3" aria-label="Survey navigation">
              <ul className="pagination justify-content-center">
                <li className={`page-item ${currentPage === 1 ? 'disabled' : ''}`}>
                  <button className="page-link" onClick={() => this.goToPage(currentPage - 1)} disabled={currentPage === 1}>
                    Prev
                  </button>
                </li> 
                
                
                
                {Array.from({ length: totalPages }, (_, i) => (
                  <li key={i} className={`page-item ${currentPage === i + 1 ? 'active' : ''}`}>
                    <button className="page-link" onClick={() => this.goToPage(i + 1)}>
                      {i + 1}
                    </button>
                  </li>
                ))}
                <li className={`page-item ${currentPage === totalPages ? 'disabled' : ''}`}>
                  <button className="page-link" onClick={() => this.goToPage(currentPage + 1)} disabled={currentPage === totalPages}>
                    Next
                  </button>
                </li>
              </ul>
            </nav>
            
            */}
          {!loading && !error && totalPages > 1 && (
            <div className="pagination-controls dl-pagination d-flex justify-content-between" style={{ borderTop: "1px solid #CCD6E0", marginTop: "3rem", paddingTop: "2rem" }}>
              <button className="btn mx-1 dl-pagination__nav-btn dl-pagination__prev-btn" disabled={currentPage === 1} onClick={() => this.goToPage(currentPage - 1)}>
                <div className="hide-en d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--ar" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                  </svg>
                  <span className="dl-pagination__nav-text">السابق</span>
                </div>
                <div className="hide-ar d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--en" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                  </svg>
                  <span className="dl-pagination__nav-text">Previous</span>
                </div>
              </button>

              <div className="d-flex align-items-center dl-pagination__pages">
                {(() => {
                  const windowSize = this.getPaginationWindowSize();
                  const w = this.getPaginationWindow(currentPage, totalPages, windowSize);
                  return (
                    <>
                      {w.hasPrevEllipsis && (
                        <button
                          key="dl-pagination-ellipsis-prev"
                          className="btn pagination-btn mx-1 dl-pagination__page-btn btn-outline-primary"
                          onClick={() => this.goToPage(w.prevWindowPage)}
                          aria-label="Previous pages"
                        >
                          ...
                        </button>
                      )}

                      {w.pages.map((pageNumber) => {
                        const displayNumber = isArabic ? pageNumber.toLocaleString('ar-EG') : pageNumber;
                        return (
                          <button
                            key={pageNumber}
                            className={`btn pagination-btn mx-1 dl-pagination__page-btn ${currentPage === pageNumber ? "default-active" : "btn-outline-primary"}`}
                            onClick={() => this.goToPage(pageNumber)}
                          >
                            {displayNumber}
                          </button>
                        );
                      })}

                      {w.hasNextEllipsis && (
                        <button
                          key="dl-pagination-ellipsis-next"
                          className="btn pagination-btn mx-1 dl-pagination__page-btn btn-outline-primary"
                          onClick={() => this.goToPage(w.nextWindowPage)}
                          aria-label="Next pages"
                        >
                          ...
                        </button>
                      )}
                    </>
                  );
                })()}

              </div>

              <button className="btn mx-1 dl-pagination__nav-btn dl-pagination__next-btn" disabled={currentPage === totalPages} onClick={() => this.goToPage(currentPage + 1)}>
                <div className="hide-ar d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--en" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <span className="dl-pagination__nav-text">Next</span>
                  <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                  </svg>
                </div>
                <div className="hide-en d-flex align-items-center dl-pagination__nav-label dl-pagination__nav-label--ar" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                  <span className="dl-pagination__nav-text">التالي</span>
                  <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                    <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                  </svg>
                </div>
              </button>

            </div>
          )}
        </div>
      </div>
    );

  }

  private getPaginationWindowSize(): number {
    const width = window.innerWidth;
    return width <= 768 ? 3 : 10;
  }

  private getPaginationWindow(currentPage: number, totalPages: number, windowSize: number): {
    pages: number[];
    hasPrevEllipsis: boolean;
    hasNextEllipsis: boolean;
    prevWindowPage: number;
    nextWindowPage: number;
  } {
    const safeTotal = Math.max(1, Math.floor(totalPages));
    const safeWindow = Math.max(1, Math.floor(windowSize));
    const safeCurrent = Math.min(Math.max(1, Math.floor(currentPage)), safeTotal);

    const windowIndex = Math.floor((safeCurrent - 1) / safeWindow);
    const start = (windowIndex * safeWindow) + 1;
    const end = Math.min(safeTotal, start + safeWindow - 1);

    const pages: number[] = [];
    for (let p = start; p <= end; p++) pages.push(p);

    const hasPrevEllipsis = start > 1;
    const hasNextEllipsis = end < safeTotal;
    const prevWindowPage = Math.max(1, start - safeWindow);
    const nextWindowPage = Math.min(safeTotal, end + 1);

    return {
      pages,
      hasPrevEllipsis,
      hasNextEllipsis,
      prevWindowPage,
      nextWindowPage
    };
  }
}



