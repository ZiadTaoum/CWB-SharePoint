import * as React from 'react';
import { IAnnouncementsProps } from './IAnnouncementsProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

interface IAnnouncementItem {
  ID: number;
  Title: string;
  Description: string;
  Date: string;
  ShowonEnglishHomePage?: boolean;
  ShowonArabicHomePage?: boolean;
}

interface IAnnouncementTab {
  Id: number;
  Title: string;
  ArabicTitle?: string;
}

interface IAnnouncementsState {
  items: IAnnouncementItem[];
  tabs: IAnnouncementTab[];
  selectedTab: IAnnouncementTab | null;
  isArabic: boolean;
  visibleItemsCount: number; // ✅ Add this

}

export default class Announcements extends React.Component<IAnnouncementsProps, IAnnouncementsState> {
  constructor(props: IAnnouncementsProps) {
    super(props);
    this.state = {
      items: [],
      tabs: [],
      selectedTab: null,
      isArabic: false,
      visibleItemsCount: 3 // Always show 3, remove 4 on big screens

    };
  }

  public componentDidMount(): void {
    const isArabic = this.props.siteUrl.toLowerCase().includes("/arabic") || this.props.siteUrl.toLowerCase().includes("/ar");
    this.setState({ isArabic }, this.fetchTabs);

    window.addEventListener("resize", this.handleResize); // ✅
  }

  public componentWillUnmount(): void {
    window.removeEventListener("resize", this.handleResize); // ✅
  }

  private handleResize = (): void => {
    const newCount = 3;
    if (this.state.visibleItemsCount !== newCount) {
      this.setState({ visibleItemsCount: newCount });
    }
  };


  private fetchTabs = (): void => {
    const tenantUrl = this.props.siteUrl.split('/sites')[0];
    const parentSiteUrl = `${tenantUrl}/sites/DubaiHealth/English`;

    this.props.spHttpClient
      .get(
        `${parentSiteUrl}/_api/web/lists/getbytitle('AnnouncementsTabs')/items?$select=Id,Title,Arabic_Title`,
        SPHttpClient.configurations.v1
      )
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => {
        const realTabs: IAnnouncementTab[] = data.value.map((item: any) => ({
          Id: item.Id,
          Title: item.Title,
          ArabicTitle: item.Arabic_Title
        }));

        const allTab: IAnnouncementTab = { Id: -1, Title: 'All', ArabicTitle: 'الكل' };
        const tabsWithAll = [allTab, ...realTabs];

        this.setState({ tabs: tabsWithAll }, () => {
          this.setSelectedTab(allTab);
        });
      })
      .catch(error => console.error("Error fetching tabs:", error));
  };


  private setSelectedTab(tab: IAnnouncementTab): void {
    this.setState({ selectedTab: tab });
    this.fetchAnnouncements(tab);
  }

  private fetchAnnouncements(tab: IAnnouncementTab): void {
    const { isArabic } = this.state;
    const isAllTab =
      tab.Id === -1 ||
      (tab.Title?.toLowerCase() === "all") ||
      (tab.ArabicTitle === "الكل");

    const tenantUrl = this.props.siteUrl.split('/sites')[0];
    const parentSiteUrl = `${tenantUrl}/sites/DubaiHealth/English`;

    // ✅ include new fields
    const selectFields = `$select=ID,Title,Arabic_Title,Description,Arabic_Description,Date,ShowonEnglishHomePage,ShowonArabicHomePage`;
    const filter = isAllTab ? '' : `&$filter=CategoryId eq ${tab.Id}`;
    const fullUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('Announcements')/items?${selectFields}&$orderby=Date desc${filter}`;

    this.props.spHttpClient
      .get(fullUrl, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => {
        let items: IAnnouncementItem[] = data.value.map((item: any) => ({
          ID: item.ID,
          Title: isArabic ? item.Arabic_Title ?? item.Title : item.Title,
          Description: isArabic ? item.Arabic_Description ?? item.Description : item.Description,
          Date: item.Date,
          ShowonEnglishHomePage: item.ShowonEnglishHomePage,
          ShowonArabicHomePage: item.ShowonArabicHomePage
        }));

        // ✅ filter based on Yes/No fields
        items = items.filter(i =>
          isArabic ? i.ShowonArabicHomePage : i.ShowonEnglishHomePage
        );

        items.sort((a, b) => new Date(b.Date).getTime() - new Date(a.Date).getTime());

        this.setState({ items });
      })
      .catch(error => console.error("Error fetching announcements:", error));
  }



  private translateDigits(input: string): string {
    const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
    return input.replace(/\d/g, d => arabicDigits[parseInt(d, 10)]);
  }

  private formatDate(dateStr: string): string {
    const d = new Date(dateStr);
    const { isArabic } = this.state;

    const options: Intl.DateTimeFormatOptions = {
      timeZone: 'Asia/Beirut',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    };

    const formatted = d.toLocaleDateString(isArabic ? 'ar-EG' : 'en-GB', options).replace(/\//g, '-');
    return isArabic ? this.translateDigits(formatted) : formatted;
  }

  private formatTime(dateStr: string): string {
    const d = new Date(dateStr);
    const { isArabic } = this.state;

    const options: Intl.DateTimeFormatOptions = {
      timeZone: 'Asia/Beirut',
      hour: '2-digit',
      minute: '2-digit',
      hour12: false
    };

    const formatted = d.toLocaleTimeString(isArabic ? 'ar-EG' : 'en-GB', options);
    return isArabic ? this.translateDigits(formatted) : formatted;
  }

  public render(): React.ReactElement<IAnnouncementsProps> {
    const { items, tabs, selectedTab, isArabic } = this.state;
    const headerClassList = ["announcement-header--pink", "announcement-header--green", "announcement-header--orange"];
    // const isAllTab =
    //   selectedTab?.Id === -1 ||
    //   selectedTab?.Title?.toLowerCase() === "all" ||
    //   selectedTab?.ArabicTitle === "الكل";

    const displayedItems = items.slice(0, this.state.visibleItemsCount);

    // Get the base URLs for English and Arabic sites
    const tenantUrl = this.props.siteUrl.split('/sites')[0];
    const englishWebUrl = `${tenantUrl}/sites/DubaiHealth/English`;
    const arabicWebUrl = `${tenantUrl}/sites/DubaiHealth/Arabic`;

    return (
      <div className="announcements-container" dir={isArabic ? "rtl" : "ltr"}>
        <div className="section-title">
          <h1>{isArabic ? "الإعلانات" : "Announcements"}</h1>
          <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
          </svg>
        </div>

        <div className="d-flex justify-content-between align-items-center" style={{ alignItems: 'baseline' }}>
          <p>{isArabic ? "ما الجديد في مجتمعنا" : "What’s New in Our Community"}</p>
          <a
            href={
              isArabic
                ? "/sites/DubaiHealth/Arabic/SitePages/AllAnnouncements.aspx"
                : "/sites/DubaiHealth/English/SitePages/AllAnnouncements.aspx"
            }
            className="view-all-btn d-flex align-items-center"
          >
            {isArabic ? "عرض الكل" : "View All"}
            <img
              src="/sites/DubaiHealth/Assets/DubaiHealth/images/white-arrow.svg"
              alt=""
            />
          </a>

        </div>

        <div className="d-flex justify-content-between align-items-start">
          <div className="news-tabs d-flex flex-wrap">
            {tabs.map(tab => (
              <button
                key={tab.Id}
                className={`news-tab ${selectedTab?.Id === tab.Id ? 'active' : ''}`}
                onClick={() => this.setSelectedTab(tab)}
              >
                {isArabic ? tab.ArabicTitle || tab.Title : tab.Title}
              </button>
            ))}
          </div>
        </div>

        <div className={`announcements ${displayedItems.length <= 2 ? 'start-items' : ''}`}>
          {displayedItems.length > 0 ? (
            displayedItems.map((item, index) => (
              <a 
                href={
                  isArabic 
                    ? `${arabicWebUrl}/SitePages/AnnouncementDetails.aspx?CustomID=${item.ID}&English_Title=${encodeURIComponent(item.Title)}&Parent_Page=AllAnnouncements&Parent_Label=${encodeURIComponent(' جميع الإعلانات')}`
                    : `${englishWebUrl}/SitePages/AnnouncementDetails.aspx?CustomID=${item.ID}&English_Title=${encodeURIComponent(item.Title)}&Parent_Page=AllAnnouncements&Parent_Label=All Announcements`
                }
                data-interception="off"
                className="announcement-card-link"
                key={item.ID}
                style={{ textDecoration: 'none', color: 'inherit' }}
              >
                <div className="announcement-card">
                  <div className={`announcement-header ${headerClassList[index % headerClassList.length]}`}>
                    <span className="announcement-date">{this.formatDate(item.Date)}</span>
                    <span className="announcement-time">{this.formatTime(item.Date)}</span>
                  </div>
                  <div className="announcement-body">
                    <h3 className="announcement-title">{item.Title}</h3>
                    <p className="announcement-description">{item.Description}</p>
                  </div>
                </div>
              </a>
            ))
          ) : (
            <p style={{ padding: "1rem" }}>
              {isArabic ? "لا توجد إعلانات لهذه الفئة." : "No announcements found for this category."}
            </p>
          )}
        </div>
      </div>
    );
  }
}
