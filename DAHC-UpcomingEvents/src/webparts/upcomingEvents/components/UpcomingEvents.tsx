import * as React from "react";
import type { IUpcomingEventsProps } from "./IUpcomingEventsProps";
import { useEffect, useState, useRef, useCallback } from "react";
import { SPHttpClient } from "@microsoft/sp-http";
import styles from "./UpcomingEvents.module.scss";

interface EventItem {
  ID?: number;
  Title: string;
  ArabicTitle?: string;
  Description: string;
  ArabicDescription?: string;
  EnglishImage?: string;
  ArabicImage?: string;
  Date?: string;
  StartTime: string;
  EndTime: string;
  AllDayEvent?: string;
  Organization?: string;
  Location?: string;
  LocationURL?: string;
  ContactNumber?: string;
  ContactDetails?: string;
  Link?: string; // Keep in API but not using for navigation - using CustomID redirect instead
  ShowOnEnglishHomepage?: boolean;
  ShowOnArabicHomepage?: boolean;
  Category?: { Id: number; Title: string };
  CategoryId?: number | null;
}

interface CategoryTab {
  Id: number;
  Title: string;
  ArabicTitle?: string;
}

const ALL_TAB_ID = -1;

const UpcomingEvents: React.FC<IUpcomingEventsProps> = (props) => {
  // const [events, setEvents] = useState<EventItem[]>([]);
  const [filteredEvents, setFilteredEvents] = useState<EventItem[]>([]);
  const [selectedDay, setSelectedDay] = useState<Date>(new Date());
  const [activeTab, setActiveTab] = useState<number>(ALL_TAB_ID);
  const [tabs, setTabs] = useState<CategoryTab[]>([]);
  const dateInputRef = useRef<HTMLInputElement>(null);

// ---- Robust Arabic detection ----
const detectArabic = () => {
  if (typeof window === "undefined" || typeof document === "undefined") return false;

  const path = window.location.pathname.toLowerCase();
  const urlArabic = /(^|\/)(arabic|ar)(\/|$)/.test(path); // supports /arabic or /ar
  const htmlLangArabic = (document.documentElement.lang || "").toLowerCase().startsWith("ar");
  const isRtl = getComputedStyle(document.documentElement).direction === "rtl";
  const bodyHasArabic = document.body.classList.contains("ar") || document.body.classList.contains("hide-en");

  return urlArabic || htmlLangArabic || isRtl || bodyHasArabic;
};

const [isArabic, setIsArabic] = useState<boolean>(() => detectArabic());

// If the page flips lang/dir/classes after mount (client-side nav), update isArabic reactively
useEffect(() => {
  const obs = new MutationObserver(() => {
    const now = detectArabic();
    setIsArabic(prev => (prev !== now ? now : prev));
  });

  obs.observe(document.documentElement, {
    attributes: true,
    attributeFilter: ["class", "dir", "lang"],
    subtree: true
  });

  return () => obs.disconnect();
}, []);


  // Date -> YYYY-MM-DD in Asia/Beirut
  const toYMD = (d: Date) =>
    new Intl.DateTimeFormat("en-CA", {
      timeZone: "Asia/Beirut",
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    }).format(d);

  const pickerValue = toYMD(selectedDay);

  // ---- Fetch TABS from the Category lookup list (IDs match CategoryId) ----
  // Replace your existing fetchTabs function with this one:

// Replace your existing fetchTabs function with this one:

// Replace your fetchTabs function with this debug version:

const fetchTabs = useCallback(async () => {
  // console.log('fetchTabs called - starting...');
  
  try {
    const currentUrl = props.context.pageContext.site.absoluteUrl;
    // console.log('currentUrl:', currentUrl);
    
    const parentSiteUrl = currentUrl.split('/').slice(0, 5).join('/');
    // console.log('parentSiteUrl:', parentSiteUrl);
    
    const apiUrl = `${parentSiteUrl}/English/_api/web/lists/getbytitle('UpcomingEventsTabs')/items?$select=Id,Title,English_Title,Arabic_Title`;
    // console.log('API URL:', apiUrl);

    const response = await props.spHttpClient.get(
      apiUrl,
      SPHttpClient.configurations.v1
    );
    
    // console.log('Response status:', response.status);
    // console.log('Response ok:', response.ok);
    
    const data = await response.json();
    // console.log('Raw API response:', data);
    
    const realTabs: CategoryTab[] = (data.value || []).map((item: any) => {
      // console.log('Processing tab item:', item);
      return {
        Id: item.Id,
        Title: item.English_Title || item.Title, // Use English_Title, fallback to Title
        ArabicTitle: item.Arabic_Title
      };
    });

    // console.log('Processed realTabs:', realTabs);

    // Virtual "All" tab
    const allTab: CategoryTab = { Id: ALL_TAB_ID, Title: 'All', ArabicTitle: 'الكل' };
    const tabsWithAll = [allTab, ...realTabs];

    // console.log('Final tabs with All tab:', tabsWithAll);

    setTabs(tabsWithAll);
    setActiveTab(ALL_TAB_ID); // default to All
    
    // console.log('Tabs set successfully');
    
  } catch (error) {
    console.error('Error fetching events tabs:', error);
    console.error('Error details:', error.message);
    
    // Check if it's a 404 error (list doesn't exist)
    if (error.message && error.message.includes('404')) {
      console.error('List "UpcomingEventsTabs" not found. Please check if the list exists in the English site.');
    }
    
    // Fallback to empty tabs with just the "All" tab if fetch fails
    const allTab: CategoryTab = { Id: ALL_TAB_ID, Title: 'All', ArabicTitle: 'الكل' };
    setTabs([allTab]);
    setActiveTab(ALL_TAB_ID);
  }
}, [props.context.pageContext.site.absoluteUrl, props.spHttpClient]);



const fetchEvents = useCallback(
  async (tabId: number, onDate: Date) => {
    try {
      const isAllTab = tabId === ALL_TAB_ID;
      const currentUrl = props.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = currentUrl.split('/').slice(0, 5).join('/');

      const fields =
        `$select=ID,EnglishTitle,ArabicTitle,EnglishDescription,ArabicDescription,` +
        `StartDate_x002f_Time,EndDate_x002f_Time,AllDayEvent,Link,` +
        `ShowOnEnglishHomePage,ShowOnArabicHomePage,CategoryId,Category/Id,Category/Title,EnglishImage,ArabicImage` +
        `&$expand=Category`;

      const visibility = isArabic ? `(ShowOnArabicHomePage eq 1)` : `(ShowOnEnglishHomePage eq 1)`;
      
      let categoryFilter = '';
      if (!isAllTab) {
        categoryFilter = ` and (CategoryId eq ${Number(tabId)})`;
      }
      
      const fullUrl = `${parentSiteUrl}/English/_api/web/lists/getbytitle('UpcomingEvents')/items?${fields}&$filter=${visibility}${categoryFilter}&$orderby=StartDate_x002f_Time`;

      const response = await props.spHttpClient.get(fullUrl, SPHttpClient.configurations.v1);
      const data = await response.json();

      const eventItems: EventItem[] = (data.value || []).map((item: any) => ({
        ID: item.ID,
        Title: item.EnglishTitle || "",
        ArabicTitle: item.ArabicTitle || "",
        Description: item.EnglishDescription || "",
        ArabicDescription: item.ArabicDescription || "",
        StartTime: item["StartDate_x002f_Time"] || "",
        EndTime: item["EndDate_x002f_Time"] || "",
        AllDayEvent: item.AllDayEvent || "No",
        Link: item.Link || "", // Keep fetching but not using for navigation
        ShowOnEnglishHomepage: item.ShowOnEnglishHomePage,
        ShowOnArabicHomepage: item.ShowOnArabicHomePage,
        EnglishImage: item.EnglishImage || "",
        ArabicImage: item.ArabicImage || "",
        Category: item.Category ? { Id: Number(item.Category.Id), Title: item.Category.Title } : undefined,
        CategoryId:
          typeof item.CategoryId === "number"
            ? item.CategoryId
            : item.Category?.Id
            ? Number(item.Category.Id)
            : null,
      }));

      // Client-side date filter (Asia/Beirut day)
      const selectedStr = toYMD(onDate);
      const dateFiltered = eventItems.filter((ev) => {
        if (!ev.StartTime) return false;
        try {
          const eventDateStr = toYMD(new Date(ev.StartTime));
          return eventDateStr === selectedStr;
        } catch {
          return false;
        }
      });

      setFilteredEvents(dateFiltered);
    } catch (error) {
      console.error("fetchEvents error:", error);
      setFilteredEvents([]);
    }
  },
  [isArabic, props.context.pageContext.site.absoluteUrl, props.spHttpClient]
);

  // Load tabs once on mount
  useEffect(() => {
    fetchTabs();
  }, [fetchTabs]);

  // Re-fetch events whenever date or active tab changes
  useEffect(() => {
    fetchEvents(activeTab, selectedDay);
  }, [activeTab, selectedDay, fetchEvents]);

  // ---- UI helpers ----
  const formatTime = (iso: string) => {
    if (!iso) return "";
    try {
      return new Date(iso).toLocaleTimeString(isArabic ? "ar-EG" : "en-US", {
        timeZone: "Asia/Beirut",
        hour: "numeric",
        minute: "2-digit",
        hour12: true,
      });
    } catch {
      return iso;
    }
  };

  const translateDateNumbers = (dateStr: string) => {
    if (!isArabic) return dateStr;
    const arabicDigits = ["٠", "١", "٢", "٣", "٤", "٥", "٦", "٧", "٨", "٩"];
    return dateStr.replace(/\d/g, (digit) => arabicDigits[parseInt(digit, 10)]);
  };

const formatSelectedDate = (date: Date) => {
  const day = date.getDate().toString().padStart(2, "0");
  const month = (date.getMonth() + 1).toString().padStart(2, "0");
  const year = date.getFullYear().toString();

  const label = `${year}/${month}/${day}`;
  return translateDateNumbers(label);
};


  const handleTabClick = (tabId: number) => setActiveTab(tabId);

  const handleDateChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const newDate = new Date(event.target.value + "T00:00:00");
    setSelectedDay(newDate);
  };

  const handleSvgClick = () => {
    if (!dateInputRef.current) return;
    const input = dateInputRef.current as any;
    if (typeof input.showPicker === "function") {
      try {
        input.showPicker();
        return;
      } catch { }
    }
    dateInputRef.current.focus();
    dateInputRef.current.click();
  };

  return (
    <div className={styles.eventsComponent}>
      <div className={styles.sectionTitle}>
        <h1>{isArabic ? "الفعاليات" : "Events"}</h1>
        <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
          <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
      </div>

      <div className={styles.eventsHeaderRow}>
        <p>{isArabic ? "ما التالي؟" : "What's Next?"}</p>
        <a 
          href={isArabic 
            ? "/sites/DubaiHealth/Arabic/SitePages/AllEvents.aspx" 
            : "/sites/DubaiHealth/English/SitePages/AllEvents.aspx"
          } 
          className="view-all-btn d-flex align-items-center"
        >
          {isArabic ? "عرض الكل" : "View All"}
          <img src="/sites/DubaiHealth/Assets/DubaiHealth/images/white-arrow.svg" alt="" />
        </a>
      </div>

      <div className={styles.eventsTabs}>
        {tabs.map((tab) => (
          <button
            key={tab.Id}
            className={`${styles.eventTab} ${activeTab === tab.Id ? styles.active : ""}`}
            onClick={() => handleTabClick(tab.Id)}
          >
            {isArabic ? tab.ArabicTitle || tab.Title : tab.Title}
          </button>
        ))}
      </div>

      <div
        className={styles.eventContainer}
        style={{ boxShadow: "0 2px 10px rgba(0,0,0,0.05)", borderRadius: "8px", padding: "12px" }}
      >
        <div className={styles.eventsDateFilter} style={{ marginBottom: "16px", color: "#1e3a8a", fontWeight: 600 }}>
          <svg
            width="21"
            height="21"
            viewBox="0 0 21 21"
            fill="none"
            xmlns="http://www.w3.org/2000/svg"
            onClick={handleSvgClick}
            style={{ cursor: "pointer", marginRight: "8px" }}
          >
            <path d="M7.16663 2.16669V5.50002" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M13.8334 2.16669V5.50002" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
            <path
              d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z"
              stroke="#002F70"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
            <path d="M3 8.83331H18" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" strokeLinecap="round" strokeLinejoin="round" />
          </svg>

          <span
            onClick={handleSvgClick}
            style={{ cursor: "pointer", color: "#002F70", fontWeight: 600, fontSize: "14px" }}
          >
            {formatSelectedDate(selectedDay)}
            <i
              className="fa fa-chevron-down"
              style={{
                fontSize: "12px",
                marginLeft: isArabic ? "0" : "6px",
                marginRight: isArabic ? "6px" : "0",
              }}
            />
          </span>

          <input
            ref={dateInputRef}
            type="date"
            value={pickerValue}
            onChange={handleDateChange}
            style={{
              position: "absolute",
              opacity: 0,
              width: 0,
              height: 0,
              border: "none",
              pointerEvents: "none",
            }}
          />
        </div>

        {/* Event Cards Container with Vertical Scrolling */}
        <div
          className={styles.eventsScrollContainer}
          style={{
            maxHeight: filteredEvents.length > 2 ? "400px" : "none",
            overflowY: filteredEvents.length > 2 ? "scroll" : "visible",
            paddingRight: "8px",
          }}
        >
          {filteredEvents.map((event, index) => {
            // Generate the redirect URL based on current language
            const currentUrl = props.context.pageContext.site.absoluteUrl;
            const tenantUrl = currentUrl.split('/sites')[0];
            const englishWebUrl = `${tenantUrl}/sites/DubaiHealth/English`;
            const arabicWebUrl = `${tenantUrl}/sites/DubaiHealth/Arabic`;
            
            const redirectUrl = isArabic 
              ? `${arabicWebUrl}/SitePages/EventDetails.aspx?CustomID=${event.ID}&English_Title=${encodeURIComponent(event.ArabicTitle || event.Title)}&Parent_Page=AllEvents&Parent_Label=${encodeURIComponent('جميع الفعاليات')}`
              : `${englishWebUrl}/SitePages/EventDetails.aspx?CustomID=${event.ID}&English_Title=${encodeURIComponent(event.Title)}&Parent_Page=AllEvents&Parent_Label=All Events`;

            return (
              <a
                key={`${event.Title}-${event.StartTime}-${index}`}
                href={redirectUrl}
                data-interception="off"
                className="event-card-link"
                style={{ textDecoration: "none", color: "inherit" }}
                // target="_blank" 
                // rel="noopener noreferrer" 
              >
                <div className={styles.eventItem}>
                  <div className={styles.eventTitleContainer}>
                    <div className={styles.eventTitle}>{isArabic ? event.ArabicTitle || event.Title : event.Title}</div>
                  </div>
                  <div className={styles.eventContent}>
                    <p className={styles.eventDescription}>
                      {isArabic ? event.ArabicDescription || event.Description : event.Description}
                    </p>
                    <div className={styles.eventTime}>
                      <svg style={{ marginRight: "5px" }} width="13" height="13" viewBox="0 0 13 13" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <g clipPath="url(#clip0_45_4912)">
                          <path
                            d="M6.5 3.77124V6.77124L8.5 7.77124M11.5 6.77124C11.5 9.53266 9.26142 11.7712 6.5 11.7712C3.73858 11.7712 1.5 9.53266 1.5 6.77124C1.5 4.00982 3.73858 1.77124 6.5 1.77124C9.26142 1.77124 11.5 4.00982 11.5 6.77124Z"
                            stroke="#002F70"
                            strokeLinecap="round"
                            strokeLinejoin="round"
                          />
                        </g>
                        <defs>
                          <clipPath id="clip0_45_4912">
                            <rect width="12" height="12" fill="white" transform="translate(0.5 0.77124)" />
                          </clipPath>
                        </defs>
                      </svg>
                      {formatTime(event.StartTime)}
                      {event.EndTime ? ` - ${formatTime(event.EndTime)}` : ""}
                    </div>
                  </div>
                </div>
              </a>
            );
          })}

          {filteredEvents.length === 0 && (
            <div className={styles.eventItem}>
              <div className={styles.eventContent}>
                <p>{isArabic ? "لا توجد فعاليات لهذا التاريخ والتصنيف." : "No events found for this date and filter."}</p>
              </div>
            </div>
          )}
        </div>

        {/* Custom Scrollbar Styles */}
        <style>{`
          .${styles.eventsScrollContainer}::-webkit-scrollbar { width: 6px; }
          .${styles.eventsScrollContainer}::-webkit-scrollbar-track { background: #f1f1f1; border-radius: 3px; }
          .${styles.eventsScrollContainer}::-webkit-scrollbar-thumb { background: #1B4778; border-radius: 3px; }
          .${styles.eventsScrollContainer}::-webkit-scrollbar-thumb:hover { background: #001a4d; }
        `}</style>
      </div>
    </div>
  );
};

export default UpcomingEvents;
