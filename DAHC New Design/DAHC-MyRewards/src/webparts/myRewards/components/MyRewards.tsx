import * as React from 'react';
import type { IMyRewardsProps } from './IMyRewardsProps';
import { escape } from '@microsoft/sp-lodash-subset';

// Detect if we're on the Arabic site by looking for '/arabic' in the path.
const isArabicSite = (): boolean => {
  try {
    if (typeof window === 'undefined' || !window.location) return false;
    return window.location.pathname.toLowerCase().includes('/arabic');
  } catch (e) {
    return false;
  }
};

// No runtime translations: on Arabic we want the exact same rendering as English

// Small in-file translator for a few UI strings. Kept minimal and deterministic.
const translateText = (text: string): string => {
  if (!text) return text;
  const map: Record<string, string> = {
    'Your Rewards': 'مكافآتك',
    'Earn points by participating in surveys, sharing feedback, and engaging with Dubai Health services.': 'اكسب نقاطًا بالمشاركة في الاستطلاعات ومشاركة ملاحظاتك والتفاعل مع خدمات دبي الصحية.',
    'Redeem your points for exclusive benefits and track your progress toward higher membership tiers.': 'استبدل نقاطك بمزايا حصرية وتتبع تقدمك نحو مستويات العضوية الأعلى.',
    'Activity Log': 'سجل النشاط',
    'Activity Source': 'مصدر النشاط',
    'Activity Name': 'اسم النشاط',
    'Activity Date': 'تاريخ النشاط',
    'Rewards Earned': 'النقاط المكتسبة',
    'You have no recorded reward actions yet.': 'لا توجد أنشطة مسجلة للمكافآت حتى الآن.',
    'Shared Suggestion': 'اقتراح مشترك',
    'Survey': 'استبيان',
    'Share Your Thoughts': 'شارك أفكارك',
    'N/A': 'غير متوفر'
  };
  return map[text] || map[Object.keys(map).find(k => k.toLowerCase() === text.toLowerCase()) || ''] || text;
};

// Keep numbers in English (ASCII) digits on Arabic pages.
// Months are localized separately (see formatDate), but numeric values
// (days, years, points, etc.) must remain English digits — so this is a no-op.
const localizeDigits = (s: string): string => {
  return s == null ? s : String(s);
}

/** Header icon: "Your Rewards" (blue trophy) */
const RewardsCrownIcon: React.FC<{ className?: string }> = ({ className }) => (
  <svg className={className} width="32" height="32" viewBox="0 0 32 32" fill="none"
       xmlns="http://www.w3.org/2000/svg" aria-hidden="true" focusable="false">
    <path d="M13.3333 19.5466V21.7146C13.3283 22.1715 13.206 22.6193 12.9781 23.0153C12.7502 23.4113 12.4245 23.7421 12.032 23.976C11.1989 24.593 10.5211 25.3959 10.0526 26.3209C9.58418 27.2458 9.33788 28.2672 9.33334 29.304"
          stroke="#2E90FA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
    <path d="M18.6667 19.5466V21.7146C18.6717 22.1715 18.794 22.6193 19.0219 23.0153C19.2498 23.4113 19.5755 23.7421 19.968 23.976C20.8011 24.593 21.4789 25.3959 21.9473 26.3209C22.4158 27.2458 22.6621 28.2672 22.6667 29.304"
          stroke="#2E90FA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
    <path d="M24 12H26C26.8841 12 27.7319 11.6489 28.357 11.0237C28.9821 10.3986 29.3333 9.55076 29.3333 8.66671C29.3333 7.78265 28.9821 6.93481 28.357 6.30968C27.7319 5.68456 26.8841 5.33337 26 5.33337H24"
          stroke="#2E90FA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
    <path d="M5.33334 29.3334H26.6667"
          stroke="#2E90FA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
    <path d="M8 12C8 14.1217 8.84285 16.1565 10.3431 17.6568C11.8434 19.1571 13.8783 20 16 20C18.1217 20 20.1566 19.1571 21.6569 17.6568C23.1571 16.1565 24 14.1217 24 12V3.99996C24 3.64634 23.8595 3.3072 23.6095 3.05715C23.3594 2.8071 23.0203 2.66663 22.6667 2.66663H9.33333C8.97971 2.66663 8.64057 2.8071 8.39052 3.05715C8.14048 3.3072 8 3.64634 8 3.99996V12Z"
          stroke="#2E90FA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
    <path d="M8 12H6C5.11594 12 4.2681 11.6489 3.64297 11.0237C3.01785 10.3986 2.66666 9.55076 2.66666 8.66671C2.66666 7.78265 3.01785 6.93481 3.64297 6.30968C4.2681 5.68456 5.11594 5.33337 6 5.33337H8"
          stroke="#2E90FA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
  </svg>
);

/** Points star icon (gold) for “Rewards Earned” */
const RewardsStarIcon: React.FC<{ className?: string }> = ({ className }) => (
  <svg className={className} width="19" height="19" viewBox="0 0 19 19" fill="none"
       xmlns="http://www.w3.org/2000/svg" aria-hidden="true" focusable="false">
    <g clipPath="url(#rw_star_clip)">
      <path fillRule="evenodd" clipRule="evenodd"
            d="M10.0756 0.374875L12.514 5.55196C12.6037 5.74752 12.7849 5.8855 12.9973 5.91984L18.4498 6.75003C18.6963 6.79783 18.8966 6.97732 18.9709 7.21714C19.0453 7.45696 18.9817 7.71825 18.8055 7.89712L14.86 11.9269C14.7077 12.0849 14.6392 12.3057 14.6754 12.5222L15.6068 18.2123C15.6577 18.4569 15.5635 18.709 15.3647 18.8603C15.1659 19.0116 14.8979 19.0354 14.6756 18.9213L9.79871 16.2347C9.61292 16.1317 9.38717 16.1317 9.20139 16.2347L4.32448 18.9213C4.10222 19.0354 3.83419 19.0116 3.63541 18.8603C3.43663 18.709 3.34243 18.4569 3.39324 18.2123L4.32465 12.5222C4.36089 12.3057 4.29241 12.0849 4.14006 11.9269L0.194566 7.89712C0.0183675 7.71825 -0.0451806 7.45697 0.0291852 7.21715C0.103551 6.97733 0.303779 6.79785 0.550269 6.75004L6.00281 5.91985C6.21518 5.88551 6.39643 5.74753 6.48606 5.55258L8.92347 0.373442C9.02528 0.14623 9.25104 0 9.50002 0C9.749 0 9.97476 0.14623 10.0766 0.373442L11.9209 4.29465Z"
            fill="#F6AB27"/>
      <path fillRule="evenodd" clipRule="evenodd"
            d="M11.9209 4.29465C10.3482 5.13558 8.89591 6.18455 7.6033 7.41327C6.22563 8.73215 5.05693 10.2532 4.13744 11.9241L0.193329 7.8981C0.0171378 7.71912 -0.0462392 7.45769 0.0284292 7.21789C0.103098 6.97809 0.30369 6.79886 0.550345 6.75155L6.00143 5.91948C6.2135 5.88425 6.39473 5.7471 6.48625 5.55258L8.92347 0.373442C9.02528 0.14623 9.25104 0 9.50002 0C9.749 0 9.97476 0.14623 10.0766 0.373442L11.9209 4.29465Z"
            fill="#F4CD1E"/>
    </g>
    <defs>
      <clipPath id="rw_star_clip">
        <rect width="19" height="19" fill="white"/>
      </clipPath>
    </defs>
  </svg>
);

// Safely read Lookup OR Hyperlink display text
const getLookupText = (v: any): string => {
  if (!v) return '';
  if (typeof v === 'string') return v;
  return v.Title || v.Description || v.LookupValue || '';
};

// Format a date as DD MMM YYYY (e.g., "01 Aug 2025") for consistent UI display
const formatDate = (v: any, useArabic: boolean = false): string => {
  if (!v) return 'N/A';
  const d = new Date(v);
  if (Number.isNaN(d.getTime())) return String(v);
  
  // Convert to Dubai timezone (Asia/Dubai - GMT+4) to match SharePoint display
  const dubaiDate = new Date(d.toLocaleString('en-US', { timeZone: 'Asia/Dubai' }));
  
  const dd = String(dubaiDate.getDate()).padStart(2, '0');
  const monthIndex = dubaiDate.getMonth();
  const monthAbbr = useArabic
    ? ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'][monthIndex]
    : ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][monthIndex];
  const yyyy = dubaiDate.getFullYear();
  return `${dd} ${monthAbbr} ${yyyy}`;
};

// no digit localization — render numbers exactly as they come to keep rendering identical

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

interface IState {
  englishItems: any[];
  loading: boolean;
}

export default class MyRewards extends React.Component<IMyRewardsProps, IState> {
  constructor(props: IMyRewardsProps) {
    super(props);
    this.state = { englishItems: [], loading: true };
  }

  public async componentDidMount(): Promise<void> {
    // If on Arabic site, attempt to fetch English items unless they were provided as a prop.
    if (isArabicSite()) {
      await this.fetchEnglishItemsIfNeeded();
    }
    this.setState({ loading: false });
  }

  // Try to fetch Latest Survey items from the English site. We attempt to build the tenant
  // URL from pageContext if available (preferred), otherwise we fall back to window.location.
  private async fetchEnglishItemsIfNeeded(): Promise<void> {
    try {
      const propsAny = this.props as any;
      // If caller already supplied englishItems prop, skip fetching.
      if (Array.isArray(propsAny.englishItems) && propsAny.englishItems.length > 0) return;

      // Require a valid pageContext.site.absoluteUrl (avoid using window.location in local workbench)
      const siteAbsolute = propsAny.pageContext && propsAny.pageContext.site && propsAny.pageContext.site.absoluteUrl
        ? String(propsAny.pageContext.site.absoluteUrl)
        : '';

      if (!siteAbsolute || siteAbsolute.indexOf('sharepoint.com') === -1) {
        // We're likely running in the local workbench or pageContext wasn't passed — skip fetch to avoid localhost 404s.
        console.warn('Skipping english fetch: no valid pageContext.site.absoluteUrl (running locally or missing pageContext).');
        return;
      }

  const tenantUrlBase = siteAbsolute;
  const parentSiteUrl = `${tenantUrlBase}/English`;

      // NOTE: Using the list title 'Latest Survey' because that is where `Arabic_Title` is present in your data.
      const endpoint = `${parentSiteUrl}/_api/web/lists/getbytitle('Latest Survey')/items?$select=Title,Arabic_Title,ID,Activity_Date,Points,UserEmail,ThoughtsLookup/Title,ThoughtsLookup/IdeaDescription,SurveyLookup/Title&$expand=ThoughtsLookup,SurveyLookup&$top=5000`;

      console.debug('Fetching English items from endpoint:', endpoint);
      const res = await fetch(endpoint, {
        method: 'GET',
        credentials: 'same-origin',
        headers: {
          'Accept': 'application/json;odata=nometadata'
        }
      });

      if (!res.ok) {
        console.error('Failed to fetch English items from', endpoint, res.status, res.statusText);
        return;
      }

      console.debug('English items fetch status:', res.status);

      const json = await res.json();
      // OData v4 minimal metadata returns an array at .value
      const items = Array.isArray(json.value) ? json.value : (json.d && Array.isArray(json.d.results) ? json.d.results : []);
      if (Array.isArray(items) && items.length > 0) {
        this.setState({ englishItems: items });
      }
    } catch (e) {
      console.error('Error fetching english items for MyRewards', e);
    }
  }

  public render(): React.ReactElement<IMyRewardsProps> {
    const { loading } = this.state;
    const onArabic = isArabicSite();
    
    if (loading) {
      return <Loader isArabic={onArabic} />;
    }

    // NOTE: Assumption: a caller may optionally pass `englishItems` (array) when the
    // web part is deployed on an Arabic site and wants to include records read
    // from the English site. If present and we detect '/arabic' in the path,
    // we'll merge them here and perform light translation.
    const { items = [], userEmail, englishItems = [] } = this.props as any;
    const currentEmail = (userEmail || '').toLowerCase();

  // Combine lists when on Arabic site: prefer Arabic items first, then English ones.
  const fetchedEnglish = this.state && Array.isArray(this.state.englishItems) ? this.state.englishItems : [];
  const englishSource = (Array.isArray(englishItems) && englishItems.length > 0) ? englishItems : fetchedEnglish;
  // Defensive client-side filter: apply the user-email/title filter only to the primary
  // items array (assumed to be the local/or Arabic list). When on Arabic we want to
  // preserve English-source items and not exclude them due to missing/mismatched
  // UserEmail fields — append them unfiltered.
  const rowMatchesCurrentUser = (it: any) => {
    const rowEmail = (it.UserEmail || it.userEmail || '')?.toString().toLowerCase();
    const titleVal = (it.Title || '').toString().toLowerCase();

    if (!currentEmail) return true; // no filter when currentEmail is empty (admin/testing)
    if (rowEmail && rowEmail === currentEmail) return true;
    if (!rowEmail && titleVal && titleVal === currentEmail) return true; // fallback to Title
    return false;
  };

  const primaryFiltered = (items || []).filter(rowMatchesCurrentUser);

  // englishSource contains either passed-in englishItems or fetchedEnglish; include as-is
  const englishIncluded = (onArabic && Array.isArray(englishSource) && englishSource.length > 0)
    ? englishSource
    : [];

  // Merge and dedupe (prefer primary items when IDs collide)
  const seen = new Set<string|number>();
  const merged: any[] = [];

  const pushIfNew = (it: any) => {
    const id = it.Id || it.id || `${it.Title || ''}::${it.Activity_Date || ''}`;
    if (!seen.has(id)) {
      seen.add(id);
      merged.push(it);
    }
  };

  primaryFiltered.forEach(pushIfNew);
  englishIncluded.forEach(pushIfNew);

  const userItems = merged;

    const rootClass = `${onArabic ? 'ar-' : ''}myRewards ${onArabic ? 'ar-' : ''}rewardsPage`;
    return (
      <section className={rootClass}>
        <div className="rewardsHeader">
          <div className="rewardsTitleWrap">
            <RewardsCrownIcon className="rewardsHeroImage" />
            <h1 className="rewardsTitle">{onArabic ? translateText('Your Rewards') : 'Your Rewards'}</h1>
          </div>
          <p className="rewardsIntro">
            {onArabic ? translateText('Earn points by participating in surveys, sharing feedback, and engaging with Dubai Health services.') : 'Earn points by participating in surveys, sharing feedback, and engaging with Dubai Health services.'}

            {onArabic ? translateText('Redeem your points for exclusive benefits and track your progress toward higher membership tiers.') : 'Redeem your points for exclusive benefits and track your progress toward higher membership tiers.'}
          </p>
        </div>

        {/* {(hasAnyIssue || diagnostics) && (
          <div
            style={{
              marginTop: '12px',
              marginBottom: '8px',
              border: `1px solid ${hasAnyIssue ? '#d14343' : '#9db8d6'}`,
              borderRadius: '8px',
              background: hasAnyIssue ? '#fff5f5' : '#f5f9ff',
              padding: '10px 12px',
              fontSize: '12px',
              lineHeight: 1.5
            }}
          >
            <div style={{ fontWeight: 700, marginBottom: '6px' }}>
              {onArabic ? 'فحص قراءة القوائم' : 'List Read Checks'}
            </div>

            {diagnostics && (
              <>
                <div>
                  {onArabic ? 'قائمة Star Points: ' : 'Star Points list: '}
                  {statusText(!!diagnostics.listChecks.starPoints, onArabic)}
                </div>
                <div>
                  {onArabic ? 'قائمة Share Your Thoughts: ' : 'Share Your Thoughts list: '}
                  {statusText(!!diagnostics.listChecks.thoughts, onArabic)}
                </div>
                <div>
                  {onArabic ? 'قائمة Latest Survey: ' : 'Latest Survey list: '}
                  {statusText(!!diagnostics.listChecks.surveys, onArabic)}
                </div>
                <div>
                  {onArabic ? 'عدد الصفوف من Star Points: ' : 'Rows from Star Points: '}
                  {escape(String(diagnostics.counts.starPointsRows))}
                </div>
                <div>
                  {onArabic ? 'صفوف بعد المعالجة: ' : 'Rows after hydration: '}
                  {escape(String(diagnostics.counts.finalRows))}
                </div>
                <div>
                  {onArabic ? 'Thoughts غير موجودة: ' : 'Missing Thoughts lookups: '}
                  {escape(String(diagnostics.counts.thoughtsMissing))}
                </div>
                <div>
                  {onArabic ? 'Surveys غير موجودة: ' : 'Missing Survey lookups: '}
                  {escape(String(diagnostics.counts.surveysMissing))}
                </div>
              </>
            )}

            {!!loadError && (
              <div style={{ color: '#b42318', marginTop: '6px' }}>
                {onArabic ? 'خطأ تحميل: ' : 'Load error: '}
                {escape(String(loadError.message || loadError))}
              </div>
            )}

            {hasWarnings && (
              <div style={{ marginTop: '6px' }}>
                {(diagnostics.warnings || []).map((warning: string, index: number) => (
                  <div key={index} style={{ color: '#b54708' }}>
                    {escape(warning)}
                  </div>
                ))}
              </div>
            )}
          </div>
        )} */}

        <div className="rewardsContent">


          <section className="rewardsTableWrap">
            <h2 className="rewardsSectionTitle">{onArabic ? translateText('Activity Log') : 'Activity Log'}</h2>

            {/* Intentionally do not render loadError details in the UI to avoid visual debug logs. */}

            {(!userItems || userItems.length === 0) ? (
              <div className="rewardsEmpty">{onArabic ? translateText('You have no recorded reward actions yet.') : 'You have no recorded reward actions yet.'}</div>
            ) : (
              <table className="rewardsCard" role="table">
                <thead>
                  <tr className="rewardsRow rewardsRow-head">
                    <th className={`${onArabic ? 'ar-' : ''}rw-col-source`} scope="col">{onArabic ? translateText('Activity Source') : 'Activity Source'}</th>
                    <th className={`${onArabic ? 'ar-' : ''}rw-col-activity`} scope="col">{onArabic ? translateText('Activity Name') : 'Activity Name'}</th>
                    <th className="rw-col-date" scope="col">{onArabic ? translateText('Activity Date') : 'Activity Date'}</th>
                    <th className="rw-col-points" scope="col">{onArabic ? translateText('Rewards Earned') : 'Rewards Earned'}</th>
                  </tr>
                </thead>
                <tbody>
                {userItems.map((it: any, index: number) => {
                  try {
                    const surveyName  = getLookupText(it.SurveyLookup);
                    const thoughts = it.ThoughtsLookup || {};
                    const ideaDescription = thoughts.IdeaDescription || thoughts.Title || '';

                    // Activity Source: static per type
                    const isSurvey = !!surveyName;
                    const activitySource = isSurvey ? (onArabic ? translateText('Survey') : 'Survey')
                                                    : (onArabic ? translateText('Share Your Thoughts') : 'Share Your Thoughts');

                    // Activity Name: on Arabic site, prefer Arabic_Title for surveys if available
                    let activityName: string;
                    if (isSurvey) {
                      const arTitle = (it.SurveyLookup && (it.SurveyLookup as any).Arabic_Title)
                        ? String((it.SurveyLookup as any).Arabic_Title)
                        : '';
                      activityName = onArabic && arTitle ? arTitle : surveyName;
                    } else {
                      activityName = (ideaDescription || 'Shared Suggestion');
                    }
                    const displayActivityName = onArabic ? translateText(activityName) : activityName;

                    const rawActivityDate = it.Activity_Date ? formatDate(it.Activity_Date, onArabic) : 'N/A';
                    const activityDate = onArabic ? localizeDigits(rawActivityDate) : rawActivityDate;
                    const rawPoints = Number.isFinite(+it.Points) ? +it.Points : 0;
                    const points = String(rawPoints);

                    return (
                      <tr key={it.Id || it.id || `${it.Title || ''}-${it.Activity_Date || ''}-${index}`} className="rw-row">
                        <td className={`${onArabic ? 'ar-' : ''}rw-col-source`}>
                          <div className="rw-activity-source">{escape(activitySource)}</div>
                        </td>
                        <td className={`${onArabic ? 'ar-' : ''}rw-col-activity`}>
                          <div className="rw-activity-name">{escape(displayActivityName)}</div>
                        </td>
                        <td className="rw-col-date">{escape(activityDate)}</td>
                        <td className="rw-col-points">
                          <div className="reward">
                            +{escape(onArabic ? localizeDigits(points) : points)} <RewardsStarIcon className="rw-star" />
                          </div>
                        </td>
                      </tr>
                    );
                  } catch (rowErr) {
                    // Keep list rendering even if a single row fails
                    console.error('Error rendering rewards row', rowErr, it);
                    return null;
                  }
                })}
                </tbody>
              </table>
            )}
          </section>
        </div>
      </section>
    );
  }
}
