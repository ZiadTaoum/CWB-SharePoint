import * as React from 'react';
import type { INewsItem, INewsListingProps, INewsListingState } from './INewsListingProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { SPComponentLoader } from '@microsoft/sp-loader';
import SocialComponent from './SocialComponent';

interface INewsTab {
  Id: number;
  EnglishTitle: string;
  ArabicTitle?: string;
}

const ALL_TAB_ID = -1; // Synthetic "All" tab

export default class NewsListing extends React.Component<INewsListingProps, INewsListingState> {
  constructor(props: INewsListingProps) {
    super(props);
    this.state = {
      items: [],
      tabs: [],
      selectedTab: null,
      selectedItem: null,
      showComments: false,
      activeSlideIndex: 0,

      // Keep the required fields from the interface even if not used now
      sortOrder: 'desc',
      filterKeyword: '',
      showFilterBox: false,

      currentPage: 1,
      itemsPerPage: 4,
    };
  }

  // Add local state for new properties
  private searchQuery: string = '';
  private loading: boolean = false;

  private handlePageChange = (pageNumber: number): void => {
    this.setState({ currentPage: pageNumber });
  };

  private handleSearchChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const query = e.target.value;
    this.searchQuery = query;
    this.forceUpdate(); // Update UI

    // If search is cleared, reload all items
    if (query.trim() === '') {
      this.fetchNewsItems(this.state.selectedTab!);
    }
  };

  private handleSearchSubmit = (e: React.FormEvent): void => {
    e.preventDefault();
    this.searchNewsItems();
  };

  componentDidMount(): void {
    SPComponentLoader.loadScript("https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js");
    this.fetchNewsTabsItems();
  }

  private fetchNewsTabsItems(): void {
    const tenantUrl = this.props.this.context.pageContext.site.absoluteUrl;
    const parentSiteUrl = `${tenantUrl}/English`;

    this.props.spHttpClient.get(
      `${parentSiteUrl}/_api/web/lists/getbytitle('NewsTabs')/items?$select=Id,Title,ArabicTitle`,
      SPHttpClient.configurations.v1
    )
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => {
        const fetchedTabs: INewsTab[] = (data.value || []).map((item: any) => ({
          Id: item.Id,
          EnglishTitle: item.Title,
          ArabicTitle: item.ArabicTitle
        }));

        const syntheticAll: INewsTab = {
          Id: ALL_TAB_ID,
          EnglishTitle: 'All',
          ArabicTitle: 'الكل'
        };

        const tabs: INewsTab[] = [syntheticAll, ...fetchedTabs];
        this.setState({ tabs }, () => this.setSelectedTab(ALL_TAB_ID));
      })
      .catch((error) => {
        console.error('Error fetching news tabs:', error);
        const fallbackTabs: INewsTab[] = [{ Id: ALL_TAB_ID, EnglishTitle: 'All', ArabicTitle: 'الكل' }];
        this.setState({ tabs: fallbackTabs }, () => this.setSelectedTab(ALL_TAB_ID));
      });
  }

  private setSelectedTab(id: number): void {
    this.setState({ selectedTab: id, currentPage: 1 });
    this.searchQuery = '';
    this.fetchNewsItems(id);
  }

  // Enhanced search function that includes date searching
  // Helper functions for Arabic date support
  private convertArabicNumeralsToEnglish(text: string): string {
    const arabicToEnglish: { [key: string]: string } = {
      '٠': '0', '١': '1', '٢': '2', '٣': '3', '٤': '4',
      '٥': '5', '٦': '6', '٧': '7', '٨': '8', '٩': '9'
    };
    
    return text.replace(/[٠-٩]/g, (match) => arabicToEnglish[match] || match);
  }

  private convertArabicMonthToEnglish(monthName: string): string {
    const arabicToEnglish: { [key: string]: string } = {
      // Full month names (standard)
      'يناير': 'January', 'فبراير': 'February', 'مارس': 'March',
      'أبريل': 'April', 'مايو': 'May', 'يونيو': 'June',
      'يوليو': 'July', 'أغسطس': 'August', 'سبتمبر': 'September',
      'أكتوبر': 'October', 'نوفمبر': 'November', 'ديسمبر': 'December',
      
      // Common variations and alternative spellings
      'ابريل': 'April', 'اغسطس': 'August', 'اكتوبر': 'October',
      'يوليه': 'July', 'نوڤمبر': 'November',
      
      // Traditional Arabic month names
      'كانون الثاني': 'January', 'شباط': 'February',
      'آذار': 'March', 'نيسان': 'April', 'أيار': 'May', 'حزيران': 'June',
      'تموز': 'July', 'آب': 'August', 'أيلول': 'September',
      'تشرين الأول': 'October', 'تشرين الثاني': 'November', 'كانون الأول': 'December'
    };
    
    return arabicToEnglish[monthName] || monthName;
  }

  private normalizeSearchQuery(query: string): string {
    // Convert Arabic numerals to English
    let normalized = this.convertArabicNumeralsToEnglish(query);
    
    // Convert Arabic months to English
    const words = normalized.split(/\s+/);
    const convertedWords = words.map(word => this.convertArabicMonthToEnglish(word));
    
    return convertedWords.join(' ');
  }
  // Helper: build same-day ISO range for a Date
  // helper: build a same-day UTC range for SharePoint DateTime filters
  // private _dayRange(d: Date) {
  //   const start = new Date(d.getFullYear(), d.getMonth(), d.getDate(), 0, 0, 0);
  //   const end = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1, 0, 0, 0);
  //   return { startIso: start.toISOString(), endIso: end.toISOString() };
  // }

  private searchNewsItems(): void {
  const raw = this.searchQuery?.trim() || '';
  if (!raw) { this.fetchNewsItems(this.state.selectedTab!); return; }

  this.loading = true;
  this.forceUpdate();

  // Normalize the search query to handle Arabic numerals and months
  const normalizedQuery = this.normalizeSearchQuery(raw);
  console.log(`Original query: "${raw}", Normalized: "${normalizedQuery}"`);

  const isAllTab = this.state.selectedTab === ALL_TAB_ID;
  const tenantUrl = this.props.this.context.pageContext.site.absoluteUrl;
  const parentSiteUrl = `${tenantUrl}/English`;

  let fullUrl =
    `${parentSiteUrl}/_api/web/lists/getbytitle('News')/items` +
    `?$top=2000` +
    `&$select=ID,Title,English_Title,Arabic_Title,English_Description,likes,Comments,Arabic_Description,date,Image,Category/Id,Category/Title` +
    `&$expand=Category`;

  // Use normalized query for date detection
  const yearOnly = /^\d{4}$/.test(normalizedQuery); // 2025
  const fullDate = /^(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{4})|(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4})$/.test(normalizedQuery); // 30/07/2025 or 30 Jul 2025
  const monthName = /^[A-Za-z]{3,9}(\s+\d{4})?$/.test(normalizedQuery); // jul, july, jul 2025
  const dayMonth = /^\d{1,2}\s+[A-Za-z]{3,9}$/.test(normalizedQuery); // 20 aug (without year)
  
  const isDateSearch = yearOnly || fullDate || monthName || dayMonth;

  if (isDateSearch) {
    // Build date filter for server-side filtering
    let dateFilter = '';
    
    if (yearOnly) {
      // Search by year: 2025
      const year = parseInt(normalizedQuery);
      const yearStart = new Date(year, 0, 1).toISOString();
      const yearEnd = new Date(year + 1, 0, 1).toISOString();
      dateFilter = `(date ge datetime'${yearStart}' and date lt datetime'${yearEnd}')`;
    }
    else if (fullDate) {
      // Search by full date: 30/07/2025 or 30 Jul 2025
      try {
        let dateToParseStr = normalizedQuery;
        
        // Handle DD/MM/YYYY format specifically
        if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(normalizedQuery)) {
          // Convert DD/MM/YYYY to MM/DD/YYYY for proper parsing
          const parts = normalizedQuery.split('/');
          dateToParseStr = `${parts[1]}/${parts[0]}/${parts[2]}`;
        }
        // Handle "DD MMM YYYY" format (e.g., "30 Jul 2025") - JavaScript can parse this directly
        
        const parsed = new Date(dateToParseStr);
        if (!isNaN(parsed.getTime())) {
          // Create exact day range for the specific date
          const dayStart = new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate(), 0, 0, 0, 0);
          const dayEnd = new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate() + 1, 0, 0, 0, 0);
          dateFilter = `(date ge datetime'${dayStart.toISOString()}' and date lt datetime'${dayEnd.toISOString()}')`;
          console.log(`Full date search for ${raw}: ${dayStart.toISOString()} to ${dayEnd.toISOString()}`);
        }
      } catch (e) {
        console.error('Date parsing error:', e);
      }
    }
    else if (monthName || dayMonth) {
      // Search by month: jul, july, jul 2025, 20 aug
      try {
        let dateToParseStr = normalizedQuery;
        
        if (dayMonth) {
          // For "20 aug" format - search for that specific day across all years
          // We'll use client-side filtering after getting all data
          const currentYear = new Date().getFullYear();
          dateToParseStr = `${normalizedQuery} ${currentYear}`;
          const parsed = new Date(dateToParseStr);
          
          if (!isNaN(parsed.getTime())) {
            // Don't apply server-side date filter for day/month searches
            // We'll filter client-side to match day/month across all years
            dateFilter = ''; // No server-side filter
            console.log(`Day/Month search for ${raw}: Will search client-side for day ${parsed.getDate()} in month ${parsed.getMonth() + 1} across all years`);
          }
        } else {
          // For month-only searches (jul, july, jul 2025)
          // Add current year if not specified
          if (!/\d{4}/.test(normalizedQuery)) {
            const currentYear = new Date().getFullYear();
            dateToParseStr = `${normalizedQuery} ${currentYear}`;
          }
          
          const parsed = new Date(dateToParseStr);
          if (!isNaN(parsed.getTime())) {
            const monthStart = new Date(parsed.getFullYear(), parsed.getMonth(), 1).toISOString();
            const monthEnd = new Date(parsed.getFullYear(), parsed.getMonth() + 1, 1).toISOString();
            dateFilter = `(date ge datetime'${monthStart}' and date lt datetime'${monthEnd}')`;
            console.log(`Month search for ${raw}: ${monthStart} to ${monthEnd}`);
          }
        }
      } catch (e) {
        console.error('Date parsing error:', e);
      }
    }

    // Apply date filter
    if (dateFilter) {
      if (!isAllTab) {
        fullUrl += `&$filter=(CategoryId eq ${this.state.selectedTab}) and ${dateFilter}`;
      } else {
        fullUrl += `&$filter=${dateFilter}`;
      }
    } else {
      // If date parsing failed, treat as text search
      if (!isAllTab) {
        fullUrl += `&$filter=CategoryId eq ${this.state.selectedTab}`;
      }
    }
  } else {
    // Text search - fetch all and filter client-side for descriptions
    if (!isAllTab) {
      fullUrl += `&$filter=CategoryId eq ${this.state.selectedTab}`;
    }
  }

  fullUrl += `&$orderby=date desc,ID desc`;

  console.log('Search URL:', fullUrl); // Debug log

  this.props.spHttpClient.get(fullUrl, SPHttpClient.configurations.v1)
    .then((response: SPHttpClientResponse) => response.json())
    .then((data: any) => {
      const newsItems: INewsItem[] = (data.value || []).map((item: any) => ({
        ID: item.ID,
        Title: item.English_Title || item.Title,
        Arabic_Title: item.Arabic_Title || '',
        Description: item.English_Description,
        Arabic_Description: item.Arabic_Description,
        Date: item.date,
        ImagePath: item.Image?.Url,
        LikesCount: item.likes,
        CommentsCount: item.Comments
      }));

      // For text searches, do client-side filtering to include descriptions
      // For day/month searches without year, filter by day/month across all years
      let finalItems = newsItems;
      if (!isDateSearch) {
        // For non-date searches, filter client-side to include titles and descriptions
        const searchLower = raw.toLowerCase();
        finalItems = newsItems.filter(item => {
          return (
            (item.Title || '').toLowerCase().includes(searchLower) ||
            (item.Arabic_Title || '').toLowerCase().includes(searchLower) ||
            this.normalizeDescription(item.Description).toLowerCase().includes(searchLower) ||
            this.normalizeDescription(item.Arabic_Description).toLowerCase().includes(searchLower)
          );
        });
      } else if (dayMonth) {
        // For day/month searches (e.g., "20 aug" or "٢٠ أغسطس"), filter by day and month across all years
        try {
          const currentYear = new Date().getFullYear();
          const parsedDate = new Date(`${normalizedQuery} ${currentYear}`);
          
          if (!isNaN(parsedDate.getTime())) {
            const targetDay = parsedDate.getDate();
            const targetMonth = parsedDate.getMonth();
            
            finalItems = newsItems.filter(item => {
              if (!item.Date) return false;
              const itemDate = new Date(item.Date);
              return itemDate.getDate() === targetDay && itemDate.getMonth() === targetMonth;
            });
            
            console.log(`Filtered for day ${targetDay} month ${targetMonth + 1}: ${finalItems.length} items found`);
          }
        } catch (e) {
          console.error('Client-side date filtering error:', e);
        }
      }

      this.setState({ items: finalItems, currentPage: 1 });
      this.loading = false;
      this.forceUpdate();
    })
    .catch((err) => {
      console.error('Error searching news items:', err);
      console.error('Failed URL:', fullUrl);
      this.loading = false;
      this.forceUpdate();
    });
}




  private fetchNewsItems(tabId: number): void {
    this.loading = true;
    this.forceUpdate();

    const isAllTab = tabId === ALL_TAB_ID;
    const tenantUrl = this.props.this.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = `${tenantUrl}/English`;
      const orderDirection = 'desc';

    let fullUrl =
      `${parentSiteUrl}/_api/web/lists/getbytitle('News')/items` +
      `?$select=ID,Title,English_Title,Arabic_Title,English_Description,likes,Comments,Arabic_Description,date,Image,Category/Id,Category/Title` +
      `&$expand=Category`;

    if (!isAllTab) {
      fullUrl += `&$filter=CategoryId eq ${tabId}`;
    }

    fullUrl += `&$orderby=date ${orderDirection}`;

    this.props.spHttpClient.get(fullUrl, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => {
        const newsItems: INewsItem[] = (data.value || []).map((item: any) => ({
          ID: item.ID,
          Title: item.English_Title || item.Title,
          Arabic_Title: item.Arabic_Title ? item.Arabic_Title : '',
          Description: item.English_Description,
          Arabic_Description: item.Arabic_Description,
          Date: item.date,
          ImagePath: item.Image?.Url,
          LikesCount: item.likes,
          CommentsCount: item.Comments
        }));
        this.setState({ items: newsItems });
        this.loading = false;
        this.forceUpdate();
      })
      .catch((error) => {
        console.error('Error fetching news items:', error);
        this.loading = false;
        this.forceUpdate();
      });
  }

  private formatDate(dateStr: string): string {
    const date = new Date(dateStr);
    const isArabic = window.location.href.toLowerCase().includes('/arabic') || window.location.href.toLowerCase().includes('/ar');
    
    if (isArabic) {
      // Arabic formatting
      const day = date.getDate();
      const month = date.getMonth();
      const year = date.getFullYear();
      
      // Arabic month names
      const arabicMonths = [
        'يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو',
        'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'
      ];
      
      // Convert to Arabic numerals
      const toArabicNumerals = (num: number): string => {
        const arabicNumerals = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
        return num.toString().split('').map(digit => arabicNumerals[parseInt(digit)]).join('');
      };
      
      return `${toArabicNumerals(day)} ${arabicMonths[month]} ${toArabicNumerals(year)}`;
    } else {
      // English formatting
      const options: Intl.DateTimeFormatOptions = { 
        day: 'numeric', 
        month: 'short', 
        year: 'numeric' 
      };
      return date.toLocaleDateString('en-GB', options);
    }
  }

  private normalizeDescription(htmlString: string | null | undefined): string {
    if (!htmlString) return '';
    
    // Remove HTML tags
    const withoutTags = htmlString.replace(/<[^>]*>/g, '');
    
    // Decode HTML entities
    const textarea = document.createElement('textarea');
    textarea.innerHTML = withoutTags;
    const decoded = textarea.value;
    
    // Normalize whitespace - replace multiple spaces/newlines with single space
    const normalized = decoded.replace(/\s+/g, ' ').trim();
    
    return normalized;
  }

  public render(): React.ReactElement<INewsListingProps> {
    const { items, tabs, selectedTab, currentPage, itemsPerPage } = this.state;

  const filteredItems = items;
  const tenantUrl = this.props.context.pageContext.site.absoluteUrl.split('/sites')[0];
  const parentSiteUrl = `${tenantUrl}/sites/DubaiHealth`;
  const englishWebUrl = `${parentSiteUrl}/English`;
  const arabicWebUrl = `${parentSiteUrl}/Arabic`;
    const indexOfLastItem = currentPage * itemsPerPage;
    const indexOfFirstItem = indexOfLastItem - itemsPerPage;
    const currentItems = filteredItems.slice(indexOfFirstItem, indexOfLastItem);
    const totalPages = Math.ceil(filteredItems.length / itemsPerPage);

    return (
      <div className="all-news-section listing-search-header">
        <div className="news-header">
          <div className="section-title">
            <h1 className='hide-ar'>News</h1>
            <h1 className='hide-en'>الاخبار</h1>
            <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
              <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
            </svg>
          </div>

          <div className="d-flex justify-content-between align-items-center">
            <p className="hide-ar">Innovating Care, Empowering Lives</p>
            <p className="hide-en">نبدع في الرعاية، ونمكّن الحياة</p>

            {/* Search form - same position as QuickLinks */}
            <form
              className="listing-search-form position-relative"
              onSubmit={this.handleSearchSubmit}
            >
              <input
                className="form-control"
                type="search"
                placeholder="Search for..."
                value={this.searchQuery}
                onChange={this.handleSearchChange}
                style={{ padding: '1rem 1rem 1rem 3rem', borderRadius: '12px' }}
              />
              <button
                type="submit"
                className="btn p-0"
                style={{
                  position: 'absolute',
                  top: '50%',
                  left: '10px',
                  transform: 'translateY(-50%)',
                  background: 'none',
                  border: 'none'
                }}
              >
                <img
                  src={`/sites/DubaiHealth/Assets/DubaiHealth/images/search.svg`}
                  alt="Search"
                  style={{ width: '16px', height: '16px' }}
                />
              </button>
            </form>
          </div>

          <div className="d-flex justify-content-between align-items-start mt-3" style={{ alignItems: 'baseline', marginBottom: '3.5rem' }}>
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
          </div>
        </div>

        {/* Loading state */}
        {this.loading && (
          <div className="text-center py-5">
            <p>⏳ Loading...</p>
          </div>
        )}

        {/* No results */}
        {!this.loading && filteredItems.length === 0 && (
          <div className="no-news-message text-center py-5">
            <p className="hide-ar">No items found</p>
            <p className="hide-en">لا توجد أخبار</p>
          </div>
        )}

        {/* News grid - 2 cards per row with LatestNews styling */}
        {!this.loading && filteredItems.length > 0 && (
          <div className="news-grid listing-search-results">
            <div className="row g-5">
              {currentItems.map((item: INewsItem, index: number) => (
                <div className="col-md-6 mb-4" key={`${item.ID}-${index}`}>
                  <div
                    className="news-card"
                    style={{
                      borderRadius: '16px',
                      boxShadow: '0px 4px 12px 0px #99ADC226'
                    }}
                  >
                    <div className="news-card-image">
                      <img
                        src={item.ImagePath || '/Assets/DubaiHealth/images/default.png'}
                        alt={item.Title}
                        className="d-block w-100"
                        style={{ borderRadius: '12px' }}
                      />
                    </div>
                    <div
                      className="mx-4 d-flex flex-column"
                      style={{
                        padding: '1rem',
                        minHeight: '185px',
                        marginBottom: '0',
                        marginTop: '1rem',
                        ...(window.location.href.toLowerCase().includes('/arabic') || window.location.href.toLowerCase().includes('/ar')
                          ? { gap: '1.2rem' }
                          : {})
                      }}
                    >
                      <div className="d-flex justify-content-end" style={{ margin: '0.5rem 0' }}>
                        {this.props.context && (
                          <SocialComponent
                            context={this.props.context}
                            listName="News"
                            itemId={item.ID}
                            enableLikes={true}
                            enableComments={true}
                            newsWebUrl={`${this.props.context.pageContext.site.absoluteUrl.split('/sites')[0]}/sites/DubaiHealth/English`}
                          />
                        )}
                      </div>

                      <h2 className="news-card-title hide-ar">{item.Title}</h2>
                      <h2 className="news-card-title hide-en">{item.Arabic_Title}</h2>

                      <div
                        className="news-card-description hide-ar"
                        style={{
                          display: "-webkit-box",
                          WebkitBoxOrient: "vertical",
                          WebkitLineClamp: 2,
                          overflow: "hidden"
                        }}
                        dangerouslySetInnerHTML={{ __html: item.Description || '' }}
                      />

                      <div
                        className="news-card-description hide-en"
                        style={{
                          display: "-webkit-box",
                          WebkitBoxOrient: "vertical",
                          WebkitLineClamp: 2,
                          overflow: "hidden"
                        }}
                        dangerouslySetInnerHTML={{ __html: item.Arabic_Description || '' }}
                      />


                      <div className="d-flex justify-content-between align-items-center">
                        <div className="news-card-date">{this.formatDate(item.Date)}</div>

                        <a
                          href={`${englishWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}&English_Title=${encodeURIComponent(item.Title)}&Parent_Page=AllNews&Parent_Label=All News`}
                          data-interception="off"
                          className="news-learn-more hide-ar"
                        >
                          Learn More <i className="fa fa-chevron-right" style={{ color: '#002F70' }} />
                        </a>

                        <a
                          href={`${arabicWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.ID}&English_Title=${encodeURIComponent(item.Title)}&Parent_Page=AllNews&Parent_Label=${encodeURIComponent('جميع الأخبار')}`}
                          data-interception="off"
                          className="news-learn-more hide-en"
                        >
                          عرض المزيد <i className="fa fa-chevron-right" style={{ color: '#002F70', transform: 'rotateY(180deg)' }} />
                        </a>
                      </div>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Pagination Controls - Same as QuickLinks */}
        {!this.loading && totalPages > 1 && (
          <div className="pagination-controls d-flex justify-content-between" style={{ borderTop: '1px solid #CCD6E0', marginTop: '3rem', paddingTop: '2rem' }}>
            <button
              className="btn mx-1"
              disabled={currentPage === 1}
              onClick={() => this.handlePageChange(currentPage - 1)}
            >
              <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '5px' }}>
                <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                </svg>
                السابق
              </div>
              <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '5px' }}>
                <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                </svg>
                Previous
              </div>
            </button>

            <div className="d-flex align-items-center">
              {Array.from({ length: totalPages }, (_, i) => (
                <button
                  key={i + 1}
                  className={`btn pagination-btn mx-1 ${currentPage === i + 1 ? 'default-active' : 'btn-outline-primary'}`}
                  onClick={() => this.handlePageChange(i + 1)}
                >
                  {i + 1}
                </button>
              ))}
            </div>

            <button
              className="btn mx-1"
              disabled={currentPage === totalPages}
              onClick={() => this.handlePageChange(currentPage + 1)}
            >
              <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700 }}>
                Next
                <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                </svg>
              </div>
              <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700 }}>
                التالي
                <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                </svg>
              </div>
            </button>
          </div>
        )}
      </div>
    );
  }
}