// src/webparts/latestSurveys/components/LatestSurveys.tsx
import * as React from 'react';
import { SPHttpClient } from '@microsoft/sp-http';
import type { ILatestSurveysProps } from './ILatestSurveysProps';
import { SPFI, spfi, SPFx } from '@pnp/sp';
import { ERROR_MAP } from './errors';
import "@pnp/sp/presets/all";
type SurveyItem = {
  Id: number;
  Title: string;
  Arabic_Title?: string;
  Points?: { Id: number; Value: number; Title: string } | number; // Updated to handle lookup field
  Link?: string | { Url?: string; Description?: string };
  Order?: number;
  IsExternal?: boolean;
  Show?: boolean;
};

type State = {
  loading: boolean;
  error?: string;
  items?: SurveyItem[];
  isArabic: boolean;
};

// Arabic translations for static text
const translations = {
  en: {
    sectionTitle: "Latest Survey",
    yourVoiceMatters: "Your Voice Matters",
    viewAll: "View All",
    shareThoughts: "Share your thoughts in a quick survey and earn points !",
    points: "points",
    startSurvey: "Start Survey",
    loading: "Loading…",
    noSurveys: "No surveys found."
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
  // Keep numbers in English digits on Arabic pages
  return String(num);
}

/**
 * Returns the text unchanged — numbers stay in English digits on Arabic pages.
 */
function convertNumbersInTextToArabic(text: string | undefined | null, _isArabic: boolean): string {
  if (!text) return '';
  return text;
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

export default class LatestSurveys extends React.Component<ILatestSurveysProps, State> {
  public state: State = {
    loading: true,
    items: [],
    isArabic: document.documentElement.lang === 'ar' || document.dir === 'rtl'
  };
  public componentDidMount(): void {
    this.loadLatest();
  }

  private applyClientSideShowFilter<T extends Record<string, any>>(items: T[]): T[] {
    const enableShowFilter = this.props.enableShowFilter !== false;
    if (!enableShowFilter) return items;
    return items.filter((it: any) => this.normalizeBoolean((it as any)?.Show) === true);
  }

private getBaseSiteUrl(): string {
  try {
    const siteUrl = this.props.context.pageContext.site.absoluteUrl;
    const url = new URL(siteUrl);
    const pathSegments = url.pathname.split('/').filter((seg: string) => seg.length > 0);
    const langIndex = pathSegments.findIndex((seg: string) =>
      seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
    );
    const baseSegments = (langIndex !== -1)
      ? pathSegments.slice(0, langIndex)
      : pathSegments;
    const basePath = baseSegments.length > 0
      ? `/${baseSegments.join('/')}`
      : '';
    return `${url.origin}${basePath}`;
  } catch (error) {
    console.error('[LatestSurveys] Error parsing base URL:', error);
    return this.props.context.pageContext.site.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
  }
}

  private decodeHtml(html: string): string {
    const textarea = document.createElement('textarea');
    textarea.innerHTML = html;
    return textarea.value;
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
    console.log("🧭 siteRoot used for SPFI:", siteRoot);

    const targetSP: SPFI = spfi(siteRoot).using(SPFx(context));

    try {
      const errorCode = err.status || err.code || "999";
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      console.error(`[${errorCode}] ${errorInfo.en}`, err);

      await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "Latest-Survey",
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


      console.log("✅ Error logged successfully");
    } catch (logErr) {
      console.warn("⚠️ Failed to log error to WebPartLogs:", logErr);
    }
  }
  private async loadLatest(): Promise<void> {
    const selectedView = this.props.selectedView?.trim();
    console.log('[LatestSurveys] loadLatest invoked', {
      hasSelectedView: !!selectedView,
      selectedView,
      listName: this.props.listName,
    });

    if (selectedView && selectedView.length > 0) {
      console.log('[LatestSurveys] Using selected view path');
      await this.fetchItemsUsingView(selectedView);
      return;
    }

    console.log('[LatestSurveys] Falling back to default REST fetch');
    await this.fetchItemsDefault();
  }

  /** Fetch items using selected View (CAML) */
  private async fetchItemsUsingView(selectedView: string): Promise<void> {
    const {
      spHttpClient,
      context,
      listName = 'Latest Survey',
    } = this.props;

    // Always use the English site path
    const tenantUrl = context.pageContext.site.absoluteUrl;
    const englishSiteUrl = `${tenantUrl}/English`;

    try {
      console.log('[LatestSurveys] fetchItemsUsingView → metadata', {
        listName,
        selectedView,
        tenantUrl,
        englishSiteUrl
      });

      const now = new Date();

    // Convert to ISO string without milliseconds
    const iso = new Date(Date.UTC(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
      0, 0, 0
    )).toISOString();

      // Get the view query
      const viewUrl =
        `${englishSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/views/getbytitle('${encodeURIComponent(selectedView!)}')?$select=ViewQuery&$top=${this.props.numberOfItems || 4}&$filter=ExpiryDate gt datetime'${iso}'`;

      //console.log('[LatestSurveys] Fetching view query from URL:', viewUrl);
      console.log('[LatestSurveys] Fetching view query', { viewUrl });
      const viewResponse = await spHttpClient.get(viewUrl, SPHttpClient.configurations.v1);
      console.log('[LatestSurveys] View query response:', viewResponse);
      if (!viewResponse.ok) {
        const errorText = await viewResponse.text();
        console.error('[LatestSurveys] View endpoint error', {
          status: viewResponse.status,
          statusText: viewResponse.statusText,
          body: errorText
        });
        throw new Error(`Failed to get view: ${viewResponse.statusText}`);
      }

      const viewData = await viewResponse.json();
      console.log('[LatestSurveys] View query retrieved', viewData);
      const caml = `<View><Query>${viewData.ViewQuery}</Query></View>`;

      // Use RenderListDataAsStream to get items based on view
      const postUrl =
        `${englishSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/RenderListDataAsStream`;

      console.log('[LatestSurveys] Sending RenderListDataAsStream request', { postUrl });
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
        const errorText = await renderResponse.text();
        console.error('[LatestSurveys] RenderListDataAsStream error', {
          status: renderResponse.status,
          statusText: renderResponse.statusText,
          body: errorText
        });
        throw new Error(`Failed to render list data: ${renderResponse.statusText}`);
      }

      const renderJson = await renderResponse.json();
      console.log('[LatestSurveys] RenderListDataAsStream payload', renderJson);
      const rows = renderJson.Row || [];

      // Map items from RenderListDataAsStream response
      let items: SurveyItem[] = rows.map((it: any) => {
        const isExternalFlag = this.normalizeBoolean(it?.IsExternal ?? it?.IsExternal0);
        const showFlag = this.normalizeBoolean(it?.Show ?? it?.Show0 ?? it?.Show_x0020_Value);

        console.log("is external?", isExternalFlag, "show?", showFlag, "for item", it);
        return {
          Id: it.ID || it.Id,
          Title: it.Title,
          Arabic_Title: it.Arabic_Title,
          Points: isExternalFlag ? 0 : this.resolvePointsFromViewRow(it),
          Link: it.Link,
          Order: it.Order0 ?? it.Order ?? 999999,
          IsExternal: isExternalFlag,
          Show: showFlag
        };
      });

      items = this.applyClientSideShowFilter(items);

      // Limit the number of items
      items = items.slice(0, this.props.numberOfItems || 4);

      this.setState({ loading: false, items });
    } catch (e: any) {
      this.submitError(e);
      console.error('❌ Error fetching view items:', e);
      this.setState({
        loading: false,
        error: `Failed to load surveys from view: ${e?.message || String(e)}`
      });
    }
  }
  /*
   * RenderListDataAsStream returns lookup fields differently than REST.
   * This helper normalizes the Points value into the same shape expected by getPointsValue.
   */
  private resolvePointsFromViewRow(row: any): any {
    // Case 1: Explicit lookup array containing numeric value (Points_x003a__x0020_Value)
    console.log('Resolving Points for row:', row);
    if (Array.isArray(row?.Points_x003a_Value) && row.Points_x003a_Value.length > 0) {
      const rawLookup = row.Points_x003a_Value[0]?.lookupValue;
      const numeric = Number(String(rawLookup || '').trim());
      if (!isNaN(numeric)) {
        return {
          Value: numeric,
          Title: rawLookup?.trim() ?? numeric.toString()
        };
      }
    }

    // Case 2: Original Points lookup array (text)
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

    // Case 3: Already a number/object
    if (row?.Points && typeof row.Points === 'object' && row.Points.Value !== undefined) {
      return row.Points;
    }

    if (typeof row?.Points === 'number') {
      return row.Points;
    }

    return 0;
  }

  /** Fetch items using default REST API */
  private async fetchItemsDefault(): Promise<void> {
    const {
      spHttpClient,
      context,
      listName = 'Latest Survey'
    } = this.props;

    const enableShowFilter = this.props.enableShowFilter !== false;

    // Always use the English site path
    const tenantUrl = context.pageContext.site.absoluteUrl;
    const englishSiteUrl = `${tenantUrl}/English`;

    console.log('=== LatestSurveys Debug Info ===');
    console.log('Tenant URL:', tenantUrl);
    console.log('English Site URL:', englishSiteUrl);
    console.log('List Name:', listName);
    console.log('Current Page URL:', context.pageContext.web.absoluteUrl);
const now = new Date();

    // Convert to ISO string without milliseconds
    const iso = new Date(Date.UTC(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
      0, 0, 0
    )).toISOString();
    const combinedFilter = enableShowFilter ? `Show eq 1 and ExpiryDate gt datetime'${iso}'` : `ExpiryDate gt datetime'${iso}'`;

    let url =
      `${englishSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items` +
      `?$select=Id,Title,Arabic_Title,Points/Value,Points/Title,Link,Order0,IsExternal,Show` +
      `&$expand=Points`;

    if (combinedFilter) {
      url += `&$filter=${encodeURIComponent(combinedFilter)}`;
    }

    url += `&$orderby=Order0 asc,Created desc&$top=${this.props.numberOfItems || 4}`;

    console.log('API URL:', url);
    console.log('Filter:', combinedFilter);

    try {
      console.log('Making API request...');
      const res = await spHttpClient.get(url, SPHttpClient.configurations.v1);

      console.log('Response status:', res.status);
      console.log('Response ok:', res.ok);

      if (!res.ok) {
        const errorText = await res.text();
        console.error('API Error Response:', errorText);
        throw new Error(`HTTP ${res.status}: ${errorText}`);
      }

      const json = await res.json();
      console.log('Raw API Response:', json);

      const values: any[] = json?.value || [];
      console.log('Survey items count:', values.length);
      console.log('Survey items:', values);

      // map items
      let items: SurveyItem[] = values.map(it => {
        console.log('Processing item:', it);
        console.log('Item Points field:', it?.Points);

        const isExternalFlag = this.normalizeBoolean(it?.IsExternal);
        const showFlag = this.normalizeBoolean(it?.Show);

        const processedItem = {
          Id: it.Id,
          Title: it.Title,
          Arabic_Title: it.Arabic_Title,
          // If external, ignore points completely so they don't count downstream
          Points: isExternalFlag ? 0 : it.Points,
          Link: it.Link,
          Order: it.Order0 ?? it.Order ?? 999999,
          IsExternal: isExternalFlag,
          Show: showFlag
        };

        console.log('Processed item:', processedItem);
        return processedItem;
      });

      items = this.applyClientSideShowFilter(items);

      console.log('Final items:', items);
      console.log('Items count:', items.length);

      this.setState({ loading: false, items });
    } catch (e: any) {
      this.submitError(e);
      console.error('Fetch error details:', e);
      console.error('Error message:', e?.message);
      console.error('Error stack:', e?.stack);
      this.setState({
        loading: false,
        error: `Failed to load surveys: ${e?.message || String(e)}`
      });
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

    // Check if it's an absolute URL
    if (url.indexOf('://') > 0 || url.indexOf('//') === 0) {
      // Check if it's not pointing to SharePoint
      const currentDomain = window.location.hostname;
      return url.indexOf(currentDomain) === -1 && !url.startsWith('/');
    }

    return false;
  }

  public render(): React.ReactElement {
    const { viewAllUrl = '#' } = this.props;
    const { loading, error, items = [], isArabic } = this.state;

    // Get translations based on language
    const text = isArabic ? translations.ar : translations.en;

    // Flip style for RTL mode
    const rtlArrowStyle = isArabic ? { transform: 'scaleX(-1)' } : {};

    // RTL alignment style for h2
    const rtlHeadingStyle = isArabic ? { textAlign: 'right' as const } : {};

    // Get base site URL for assets
    const baseSiteUrl = this.getBaseSiteUrl();

    // Points: lookup field
    const getPointsValue = (pointsField: any): number => {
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
    };

    const targetList = this.props.listName || 'Latest Survey';
    return (
      <div className={`latest-survey-container custom-row-items-${targetList.replace(/\s+/g, '')}`}>
        <div className="news-header">
          <div className="section-title w-100" style={{ marginTop: '0px' }}>
            <div className="main-title">
              <h1 className="hide-ar">{translations.en.sectionTitle}</h1>
              <h1 className="hide-en">{translations.ar.sectionTitle}</h1>
              <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
              </svg>
            </div>
            <div className="events-header d-flex justify-content-between w-100 align-items-start flex-column">
              <p className="hide-ar mb-0">{translations.en.yourVoiceMatters}</p>
              <p className="hide-en mb-0">{translations.ar.yourVoiceMatters}</p>
            </div>
          </div>

          <div className="view-all-section">
            <a
              href={viewAllUrl || (isArabic
                ? "../../Arabic/SitePages/AllSurveys.aspx"
                : "../../English/SitePages/AllSurveys.aspx"
              )}
              className="view-all-btn d-flex align-items-center hide-ar"
            >
              {translations.en.viewAll}
              <img
                src="../../Assets/DubaiHealth/images/white-arrow.svg"
                alt=""
                style={rtlArrowStyle}
              />
            </a>
            <a
              href={viewAllUrl || (isArabic
                ? "../../Arabic/SitePages/AllSurveys.aspx"
                : "../../English/SitePages/AllSurveys.aspx"
              )}
              className="view-all-btn d-flex align-items-center hide-en"
            >
              {translations.ar.viewAll}
              <img
                src="../../Assets/DubaiHealth/images/white-arrow.svg"
                alt=""
                style={rtlArrowStyle}
              />
            </a>
          </div>
        </div>

        <div className="latest-survey">
          <h2
            className={`survey-heading ${isArabic ? 'rtl-heading' : ''}`}
            style={rtlHeadingStyle}
          >
            {text.shareThoughts}
            {/* Points display removed as per new requirement */}
          </h2>

          <div className="survey-list">
            {loading && <Loader isArabic={isArabic} />}
            {error && !loading && <div className="survey-card"><span>Error: {error}</span></div>}

            {!loading && !error && items.length === 0 && this.props.noItemsHtml && (
              <div
                className="no-items-found w-100 h-100"
                style={{ gridColumn: '1 / -1', minHeight: '250px' }}
                dangerouslySetInnerHTML={{ __html: this.decodeHtml(this.props.noItemsHtml) }}
              />
            )}

            {!loading && !error && items.length > 0 && items.map(item => {
              const linkUrl = this.getItemLink(item);
              const isExternal = item.IsExternal || this.isExternalLink(linkUrl);

              const rawTitle = isArabic && item.Arabic_Title ? item.Arabic_Title : item.Title;
              const displayTitle = convertNumbersInTextToArabic(rawTitle, isArabic);
              // Only calculate points for non-external items (ignore completely for external)
              let displayPoints: string | number | null = null;
              if (!isExternal) {
                if (isArabic) {
                  displayPoints = toArabicDigits(getPointsValue(item.Points));
                } else {
                  displayPoints = getPointsValue(item.Points);
                }
              }

              return (
                <a
                  key={item.Id}
                  href={linkUrl}
                  target={isExternal ? '_blank' : undefined}
                  rel={isExternal ? 'noopener noreferrer' : undefined}
                  data-interception="off"
                  className="survey-card-link"
                >
                  <div className="survey-card" role="article" aria-label={displayTitle}>
                    {/* Top: title */}
                    <div className="card-top">
                      <div className="card-title">{displayTitle}</div>
                    </div>

                    {/* Bottom: split in two (left = points with star, right = CTA) */}
                    <div className="card-bottom" style={isExternal ? { justifyContent: 'flex-end' } : undefined}>
                      {!isExternal && (
                        <div className="bottom-left">
                          <svg className="star-icon" width="16" height="16" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg" focusable="false" aria-hidden="true">
                            <path d="M10.0453 0.855145L12.3554 5.75975C12.4403 5.94502 12.612 6.07574 12.8132 6.10827L17.9788 6.89476C18.2123 6.94004 18.402 7.11009 18.4724 7.33729C18.5429 7.56449 18.4827 7.81203 18.3157 7.98148L14.5779 11.7992C14.4336 11.9488 14.3687 12.158 14.403 12.3631L15.2854 17.7538C15.3336 17.9855 15.2443 18.2243 15.056 18.3677C14.8677 18.511 14.6138 18.5335 14.4032 18.4254L9.78297 15.8803C9.60696 15.7827 9.3931 15.7827 9.21709 15.8803L4.59686 18.4254C4.3863 18.5335 4.13238 18.511 3.94406 18.3677C3.75574 18.2243 3.6665 17.9855 3.71464 17.7538L4.59702 12.3631C4.63135 12.158 4.56648 11.9488 4.42215 11.7992L0.684313 7.98148C0.517388 7.81202 0.457184 7.56449 0.527636 7.3373C0.598088 7.1101 0.787778 6.94006 1.02129 6.89478L6.18686 6.10827C6.38805 6.07574 6.55976 5.94502 6.64467 5.75976L8.95478 0.855145C9.0502 0.63926 9.264 0.5 9.50003 0.5C9.73606 0.5 9.94986 0.63926 10.0453 0.855145Z" fill="#F6AB27" />
                          </svg>
                          <div className="points-block">
                            <strong className="points-value">{displayPoints}</strong>
                            <span className="points-label">{text.points}</span>
                          </div>
                        </div>
                      )}

                      <div className="bottom-right" aria-hidden="true">
                        <span className="cta-text">{text.startSurvey}</span>
                        <svg
                          width="10"
                          height="12"
                          viewBox="0 0 8 12"
                          fill="none"
                          xmlns="http://www.w3.org/2000/svg"
                          className="cta-chevron"
                          style={rtlArrowStyle}
                          focusable="false"
                          aria-hidden="true"
                        >
                          <path d="M1 1L6 6L1 11" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                        </svg>
                      </div>
                    </div>
                  </div>
                </a>
              );
            })}
          </div>
        </div>
      </div>
    );
  }
}
