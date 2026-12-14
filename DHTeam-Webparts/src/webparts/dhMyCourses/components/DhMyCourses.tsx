import * as React from "react";
import { IDahcMyCoursesProps } from "./IDhMyCoursesProps";
import { SPFI, spfi, SPFx } from "@pnp/sp";
import { ERROR_MAP } from "./errors";
import "@pnp/sp/presets/all"; // ✅ ضروري حتى يتعرف TypeScript على web.lists
import styles from "./DhMyCourses.module.scss";
import * as ReactDOM from "react-dom";
import SearchComponent from "./SearchComponent";
import { SPHttpClient } from '@microsoft/sp-http';


export const baseUrlStg =
  "https://apim-intranetsp-stag.dahc.ae/sharepoint";

export const baseUrlDev =
  "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint";
export const tokenDev =
  "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/oauth";

export const tokenStg =
  "https://apim-intranetsp-stag.dahc.ae/oauth";

export const tokenLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/oauth';
export const baseURLLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/sharepoint';
type CourseTab =
  | "ALL"
  | "CourseStarted"
  | "CourseInTheMiddle"
  | "CourseInProgess"
  | "CourseCompletedSoon";

interface ICourse {
  id: number;
  title: string;
  progress: number;
}

interface ISystemMessage {
  Component: string;
  MessageType: string;
  ArabicMessage: string;
  Message: string;
  IsActive: boolean;
}


// Loader Component (same as DahcNetwaysDynamicListing)
// const Loader = ({ isArabic }: { isArabic?: boolean }) => (
//   <div className={styles.loaderContainer}>
//     <div className={styles.loader}></div>
//     <div style={{ marginTop: "8px", color: "#666" }}>
//       {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
//     </div>
//   </div>
// );
const Loader = ({ isArabic, Message }: { isArabic?: boolean, Message: String }): JSX.Element => (
  <div className={styles.loaderContainer}>
    <div className={styles.loader} />
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? Message !== "" ? Message : "جاري تحميل العناصر..." : Message !== "" ? Message : "Loading items..."}
    </div>
  </div>
);

interface IDahcMyCoursesState {
  courses: ICourse[];
  loading: boolean;
  error: string | null;
  userEmail: string | null;
  activeTab: CourseTab;
  ocp: string;
  token: string;
  isArabic: boolean;
  searchValue: string;
  currentPage: number;
  tokenUrl: string;
  baseUrl: string;
  client_secret: string;
  client_id: string;
  systemMessagesLoaded: boolean;
}


export default class DahcMyCourses extends React.Component<
  IDahcMyCoursesProps,
  IDahcMyCoursesState
> {
  private searchComponentRendered: boolean = false;
  private systemMessages: ISystemMessage[] = [];


  constructor(props: IDahcMyCoursesProps) {
    const currentUrl = window.location.href.toLowerCase();

    const isArabic = currentUrl.indexOf('/ar/') !== -1 ||
      currentUrl.indexOf('/arabic/') !== -1;
    super(props);
    this.state = {
      courses: [],
      loading: true,
      error: null,
      userEmail: null,
      token: "",
      isArabic: isArabic,
      currentPage: 1,
      activeTab: "ALL",
      tokenUrl: '',
      baseUrl: '',
      searchValue: "",
      client_id: '',
      ocp: '',
      client_secret: '',
      systemMessagesLoaded: false
    };
  }
  private handleSearchChange = (value: string) => {
    this.setState({
      searchValue: value,
      currentPage: 1 // reset pagination on search
    });
  };

  private handleSearchSubmit = (e: React.FormEvent) => {
    e.preventDefault();
  };

  // --------------------------------------------------------------------
  // 🔥 UTILITY: Get Parent English URL
  // --------------------------------------------------------------------
  private getParentEnglishUrl = (currentUrl: string): string => {
    try {
      const url = new URL(currentUrl);
      let path = url.pathname.replace(/\/+/g, "/");

      path = path.replace(/\/(arabic|ar-sa|ar|en-us|en)(\/|$)/i, "/English$2");

      const cutoff = path.search(/\/(SitePages|Lists|_layouts|_catalogs)\b/i);
      if (cutoff !== -1) path = path.substring(0, cutoff);

      return `${url.origin}${path.replace(/\/$/, "")}`;
    } catch {
      return currentUrl;
    }
  };
  // Render search component in target div (similar to SocialComponent pattern)
  private renderSearchComponent = () => {
    const { enablePagination } = this.props;

    // Only render if search is enabled and target div is specified
    if (!enablePagination) return;

    // Use requestAnimationFrame for better performance
    requestAnimationFrame(() => {
      const container = document.getElementById('searchTargetDiv');
      if (container) {
        const assetsUrl = `${this.baseSiteUrl}`;
        const searchIconUrl = `${assetsUrl}/Assets/DubaiHealth/images/search.svg`;

        // Only re-render if the container is empty or if it's the first render
        if (!container.hasChildNodes() || !this.searchComponentRendered) {
          ReactDOM.render(
            <SearchComponent
              searchValue={this.state.searchValue}
              onSearchChange={this.handleSearchChange}
              onSearchSubmit={this.handleSearchSubmit}
              isArabic={this.state.isArabic}
              searchIconUrl={searchIconUrl}
              variant='default'
            />,
            container
          );
          this.searchComponentRendered = true;
        } else {
          // Update existing search component without full re-render
          const searchInput = container.querySelector('input[type="search"]') as HTMLInputElement;
          if (searchInput && searchInput.value !== this.state.searchValue) {
            searchInput.value = this.state.searchValue;
          }
        }
      } else {
        console.warn(`Search container with ID  not found in DOM`);
      }
    });
  };
  public async componentDidUpdate() {
    this.renderSearchComponent(); // ✅ keep in sync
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


  // --------------------------------------------------------------------
  // 🔥 ERROR LOGGER (Logs to WebPartLogs list)
  // --------------------------------------------------------------------
  private submitError = async (err: any) => {
    try {
      const siteRoot = this.getParentEnglishUrl(window.location.href);
      const targetSP: SPFI = spfi(siteRoot).using(SPFx(this.props.context));

      const errorCode = err.status || err.code || "999";
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "MyCourses",
        Message: errorInfo.en,
        ArabicMessage: errorInfo.ar,
        StackTrace: err.stack || "No stack trace",
        PageUrl: {
          Url: window.location.href,
          Description: document.title
        },
        Timestamp: new Date().toISOString(),
        Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
        SubmittedBy: this.props.context.pageContext.user.displayName,
        UserEmail: this.props.context.pageContext.user.email
      });
    } catch (logErr) {
      console.warn("⚠ Failed to log error:", logErr);
    }
  };

  // --------------------------------------------------------------------
  // 🔥 COMPONENT DID MOUNT
  // --------------------------------------------------------------------
  public async componentDidMount() {
    try {
      await this.loadSystemMessages();
      await new Promise(resolve => {
        this.checkEnvironment();
        // Wait for state update
        const checkInterval = setInterval(() => {
          if (this.state.tokenUrl && this.state.baseUrl && this.state.client_id && this.state.client_secret && this.state.ocp) {
            clearInterval(checkInterval);
            resolve(null);
          }
        }, 10);
      });
      const email =
        this.props.Email ||
        this.props.context.pageContext.user.email?.toLowerCase() || "";
      if (!email) throw new Error("Unable to detect current user email");

      this.setState({ userEmail: email });
      const token = await this.getToken();
      this.setState({ token });

      const userId = await this.getUserId(token, email);
      if (!userId) throw new Error("User ID not found in FuseLMS");
      this.renderSearchComponent();
      

    } catch (err: any) {
      await this.submitError(err);
      this.setState({ loading: false, courses: [] });
    }
  }
  private checkEnvironment() {
    const url = window.location.href.toLowerCase();
    const isUAT = url.indexOf("uat-") !== -1;
    const isDev = url.includes('dev');
    // const isStagingOrStd = url.includes('stag') || url.includes('std');
    const bb = isDev ? baseUrlDev : isUAT ? baseUrlStg : baseURLLive;
    const tu = isDev ? tokenDev : isUAT ? tokenStg : tokenLive;
    const ocpT = isDev ? '63a246b5c8b9414e8f24061386423831' : isUAT ? '2d1bd39f7be84baeb653d59f18d77c93' : '0deea9464ef5478a88e2464eafd54939';
    const client_it = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' : isUAT ? 'ad23a147-5efb-4ecd-9c04-b4b7144719d3' : '1488b525-e132-410e-883a-0d02cb63fa09';
    const client_s = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' : isUAT ? 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y' : 's5eXPF82/ddtEqh8WYliS0Ek5+dhSSuMUrIe4H1LCNI=';
    this.setState({ baseUrl: bb, tokenUrl: tu, client_id: client_it, client_secret: client_s, ocp: ocpT });
  }
  private get pageSize(): number {
    return this.props.pageSize || 6;
  }
  private renderGridCourse(course: ICourse, index: number) {
    return (
      <div key={course.id} className="col-lg-4 col-md-6 col-12">
        {this.renderCourseInListing(course, index)}
      </div>
    );
  }
  private get totalPages(): number {
    return Math.ceil(this.getFilteredCourses().length / this.pageSize);
  }


  private getPagedCourses(): ICourse[] {
    const filtered = this.getFilteredCourses();

    if (!this.props.enablePagination) {
      return filtered.slice(0, this.pageSize);
    }

    const start = (this.state.currentPage - 1) * this.pageSize;
    return filtered.slice(start, start + this.pageSize);
  }


  private handlePageChange = (page: number, totalPages: number) => {
    if (page < 1 || page > totalPages) return;

    this.setState({ currentPage: page }, () => {
      document
        .querySelector(".uptodatesection")
        ?.scrollIntoView({ behavior: "smooth", block: "start" });
    });
  };
  private getFilteredCourses(): ICourse[] {
    const { courses, activeTab, searchValue } = this.state;

    let filtered = courses;

    // 🔍 SEARCH FILTER
    if (searchValue.trim()) {
      const q = searchValue.toLowerCase();
      filtered = filtered.filter(course =>
        course.title?.toLowerCase().includes(q)
      );
    }

    // 🏷 TAB FILTER
    if (activeTab !== "ALL") {
      filtered = filtered.filter(course =>
        this.getCourseStatusClass(course.progress) === activeTab
      );
    }

    return filtered;
  }



  // --------------------------------------------------------------------
  // 🔥 API CALL: Get Token
  // --------------------------------------------------------------------
  private async getToken(): Promise<string> {
    try {
      const url =
        `${this.state.tokenUrl}/connect/token`

      const body = new URLSearchParams();
      body.append("grant_type", "client_credentials");
      body.append("client_id", this.state.client_id);
      body.append("client_secret", this.state.client_secret);
      body.append("scope", "sharepoint_api sharepoint:read sharepoint:write");

      const res = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/x-www-form-urlencoded",
          "Ocp-Apim-Subscription-Key": this.state.ocp
        },
        body: body.toString()
      });

      if (!res.ok) {
        const errTxt = await res.text();
        throw new Error(errTxt);
      }

      const data = await res.json();
      const token = data.access_token;

      if (!token) throw new Error("Token missing from response");

      return `Bearer ${token}`;
    } catch (err) {
      await this.submitError(err);
      throw err;
    }
  }

  private async getUserId(token: string, email: string): Promise<number | null> {
    try {
      const res = await fetch(`${this.state.baseUrl}/api/v1/fuselms/users?email=${email}`, {
        headers: {
          Authorization: `${token}`,
          "Ocp-Apim-Subscription-Key": this.state.ocp
        }
      });

      if (!res.ok) throw new Error("Failed to load users");

      const data = await res.json();
      const users = data.result?.users || [];

      const normalizedEmail = email?.trim().toLowerCase();

      const match = users.find((u: any) =>
        u.email?.toLowerCase() === normalizedEmail ||
        u.name?.toLowerCase() === normalizedEmail ||
        u.display_name?.toLowerCase() === normalizedEmail
      );

      const userId = match?.id ?? null;

      if (userId) {
        await this.getUserCourses(token, userId);
      }

      return userId;
    } catch (err) {
      await this.submitError(err);
      throw err;
    }
  }


  // --------------------------------------------------------------------
  // 🔥 API CALL: Get User Courses
  // --------------------------------------------------------------------
  private async getUserCourses(token: string, id: number) {
    var apiUrl = `${this.state.baseUrl}/api/v1/fuselms/mycourses/${id}`;
    if (this.props.enablePagination) {
      apiUrl += `?all=true`
    } else {
      apiUrl += `?all=false&page=${this.props.pageNumber}&per_page=${this.props.pageSize}`;
    }
    try {
      const res = await fetch(`${apiUrl}`, {
        headers: {
          Authorization: token,
          "Ocp-Apim-Subscription-Key": this.state.ocp
        }
      });

      if (!res.ok) throw new Error("Failed to fetch courses");

      const data = await res.json();
      const plans = data.result?.learning_plans || [];

      const formatted = plans.map((p: any) => ({
        id: p.id,
        title: p.title,
        progress: Number(p.progress) || 0
      }));

      this.setState({ courses: formatted, loading: false });
    } catch (err) {
      await this.submitError(err);
      this.setState({ loading: false, courses: [] });
    }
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
  // --------------------------------------------------------------------
  // 🔥 HELPERS
  // --------------------------------------------------------------------
  private getCourseStatusClass(progress: number): string {
    if (progress < 40) return "CourseStarted";
    if (progress < 60) return "CourseInTheMiddle";
    if (progress < 79) return "CourseInProgess";
    return "CourseCompletedSoon";
  }

  private getCourseUrl(courseId: number | string): string {
    const url = window.location.href.toLowerCase();
    const isStaging = url.includes('dev-') || url.includes('uat-');
    const baseUrl =
      this.props.BaseCoursesUrl ||
      isStaging ? "https://dubaihealth-staging.fuseuniversal.com/learning/plans/" : "https://learn.dubaihealth.ae/learning/plans/";

    return `${baseUrl}${courseId}`;
  }

  // --------------------------------------------------------------------
  // 🔥 RENDER COURSE
  // --------------------------------------------------------------------
  private renderCourse(course: ICourse, index: number): JSX.Element {
    const progress = Math.min(Math.max(course.progress ?? 0, 0), 100);
    const statusClass = this.getCourseStatusClass(progress);
    const courseUrl = this.getCourseUrl(course.id);

    return (
      <a
        key={course.id ?? index}
        href={courseUrl}
        className="row uptodate-row mt-3"
        style={{ textDecoration: "none" }}
        target="_blank"
        rel="noopener noreferrer"
      >
        <div className="col-lg-12">
          <div className="d-flex flex-column">
            <span className="row-uptodatetitle hide-ar">
              {course.title}
            </span>
            <span className="row-uptodatetitle hide-en" style={{ textAlign: 'right' }}>
              {course.title}
            </span>
            <div className="d-flex align-items-center">
              <div className={`progress ${statusClass}`} style={{ width: "100%" }}>
                <div
                  className={`progress-bar ${statusClass}`}
                  role="progressbar"
                  aria-valuenow={progress}
                  aria-valuemin={0}
                  aria-valuemax={100}
                  style={{ width: `${progress}%` }}
                />
              </div>

              <span className="progress-item mx-2">
                {this.formatNumber(progress)}%
              </span>
            </div>
          </div>
        </div>
      </a>
    );
  }
  // --------------------------------------------------------------------
  // 🔥 RENDER COURSE
  // --------------------------------------------------------------------
  private renderCourseInListing(course: ICourse, index: number): JSX.Element {
    const progress = Math.min(Math.max(course.progress ?? 0, 0), 100);
    const statusClass = this.getCourseStatusClass(progress);
    const courseUrl = this.getCourseUrl(course.id);

    return (
      <a
        key={course.id ?? index}
        href={courseUrl}
        className="row uptodate-row mt-3 m-0 w-100"
        style={{ textDecoration: "none" }}
        target="_blank"
        rel="noopener noreferrer"
      >
        <div className="col-lg-12">
          <div className="d-flex flex-column">
            <span className="row-uptodatetitle hide-ar">
              {course.title}
            </span>
            <span className="row-uptodatetitle hide-en" style={{ textAlign: 'right' }}>
              {course.title}
            </span>
            <div className="d-flex align-items-center">
              <div className={`progress ${statusClass}`} style={{ width: "100%" }}>
                <div
                  className={`progress-bar ${statusClass}`}
                  role="progressbar"
                  aria-valuenow={progress}
                  aria-valuemin={0}
                  aria-valuemax={100}
                  style={{ width: `${progress}%` }}
                />
              </div>

              <span className="progress-item mx-2">
                {this.formatNumber(progress)}%
              </span>
            </div>
          </div>
        </div>
      </a>
    );
  }
  private renderTab(
    tab: CourseTab,
    enLabel: string,
    arLabel: string
  ) {
    const { activeTab, isArabic } = this.state;

    return (
      <button
        className={`news-tab ${activeTab === tab ? "active" : ""}`}
        onClick={() =>
          this.setState({
            activeTab: tab,
            currentPage: 1
          })
        }
      >
        {isArabic ? arLabel : enLabel}
      </button>
    );
  }
  // --------------------------------------------------------------------
  // 🔥 UTILITY: Convert number to Arabic numerals if Arabic
  // --------------------------------------------------------------------
  private formatNumber = (value: number | string): string => {
    return String(value);
    // const { isArabic } = this.state;


    // if (!isArabic) {

    // }

    // return String(value).replace(/\d/g, (d) =>
    //   "٠١٢٣٤٥٦٧٨٩"[Number(d)]
    // );
  };

  // --------------------------------------------------------------------
  // 🔥 RENDER UI
  // --------------------------------------------------------------------
  public render() {
    const { loading, isArabic, systemMessagesLoaded } = this.state;
    const { viewAllUrl } = this.props;
    // const pagedCourses = this.getPagedCourses();
    const filteredCourses = this.getFilteredCourses();
    const pagedCourses = this.getPagedCourses();
    const assetsUrl = `${this.baseSiteUrl}`;

    let systemMessagesMyCoursesItems = this.systemMessages.filter(item => item.Component === "MyCourses" && item.IsActive === true);
    let loadSystemMessage = isArabic ? systemMessagesMyCoursesItems.find(i => i.MessageType === "Load")?.ArabicMessage ?? "" : systemMessagesMyCoursesItems.find(i => i.MessageType === "Load")?.Message ?? "";
    let notFoundSystemMessage = isArabic ? systemMessagesMyCoursesItems.find(i => i.MessageType === "NoItemsFound")?.ArabicMessage ?? "" : systemMessagesMyCoursesItems.find(i => i.MessageType === "NoItemsFound")?.Message ?? "";

    return (
      <div className="mycard">
        <div className="custom_webpart_header"> <div className="news-header w-100"> <div> <div className="section-title w-100" style={{ marginTop: "0px" }}>
          <div className="main-title"> <h1 className="hide-ar">My Courses</h1> <h1 className="hide-en"> دوراتي</h1> </div> <div className="events-header d-flex justify-content-between w-100 align-items-start"> </div> </div>

          {!this.props.enablePagination && (<div className="view-all-section">
            <a href={viewAllUrl || "../../English/SitePages/AllCourses.aspx"} className="view-all-btn d-flex align-items-center hide-ar"> View All </a>
            <a href={viewAllUrl || "../../Arabic/SitePages/AllCourses.aspx"} className="view-all-btn d-flex align-items-center hide-en"> عرض الكل</a>
          </div>)}
          {this.props.enablePagination ? (
            <SearchComponent
              searchValue={this.state.searchValue}
              onSearchChange={this.handleSearchChange}
              onSearchSubmit={this.handleSearchSubmit}
              isArabic={isArabic}
              searchIconUrl={`${assetsUrl}/Assets/DubaiHealth/images/search.svg`}
              variant={'default'}
            />
          ) : null}
        </div>
        </div>
        </div>
        {!this.props.enablePagination && (<div className="container-row-custom">
          <div className="custom-row-items-MyCourses">
            <div className="uptodatesection">
              {loading && systemMessagesLoaded && (<Loader isArabic={isArabic} Message={loadSystemMessage} />)
              }

              {/* ❌ Remove error display — only show no items */}
              {!loading && filteredCourses.length === 0 && (
                <div className="h-100"
                  dangerouslySetInnerHTML={{
                    __html:
                      this.props.noItemsHtml ||
                      `<div class="no-courses-found d-flex flex-column align-items-center justify-content-center h-100">
  <div class="no-item-container no-courses-found d-flex flex-column align-items-center justify-content-center h-100">
    <img src=${this.baseSiteUrl + '/Assets/DubaiHealth/images/Information.svg'} alt="" class="not-item-icon">

    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">${notFoundSystemMessage !== "" ? notFoundSystemMessage : "No courses available for you at the moment"}</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;"> ${notFoundSystemMessage !== "" ? notFoundSystemMessage : "لا تتوفر أي دورات لك في الوقت الحالي."}</div>
   
  </div>
</div>
                       `
                  }}
                />
              )}

              {pagedCourses.map((c, i) => this.renderCourse(c, i))}
            </div>
          </div>
        </div>)}
        {this.props.enablePagination && (
          <div>

            <div className="d-flex justify-content-between align-items-end mb-3">
              <div className="news-tabs d-flex flex-wrap" style={{ gap: "18px" }}>

                {this.renderTab("ALL", "All", "الكل")}

                {this.renderTab(
                  "CourseStarted",
                  "New Courses",
                  "دورات جديدة"
                )}

                {this.renderTab(
                  "CourseInTheMiddle",
                  "In The Middle",
                  "قيد التنفيذ"
                )}

                {this.renderTab(
                  "CourseInProgess",
                  "In Progress",
                  "قيد التقدم"
                )}

                {this.renderTab(
                  "CourseCompletedSoon",
                  "Completed",
                  "مكتملة"
                )}
              </div>
            </div>


            <div className="row">
              {loading && systemMessagesLoaded && <Loader isArabic={isArabic} Message={loadSystemMessage} />
              }

              {/* ❌ Remove error display — only show no items */}
              {!loading && filteredCourses.length === 0 && (
                <div className="h-100"
                  dangerouslySetInnerHTML={{
                    __html:
                      this.props.noItemsHtml ||
                      `<div class="no-courses-found d-flex flex-column align-items-center justify-content-center h-100">
  <div class="no-item-container no-courses-found d-flex flex-column align-items-center justify-content-center h-100">
    <img src=${this.baseSiteUrl + '/Assets/DubaiHealth/images/Information.svg'} alt="" class="not-item-icon">

    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">${notFoundSystemMessage !== "" ? notFoundSystemMessage : "No courses available for you at the moment"}</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;"> ${notFoundSystemMessage !== "" ? notFoundSystemMessage : "لا تتوفر أي دورات لك في الوقت الحالي."}</div>
    
  </div>
</div>
                       `
                  }}
                />
              )}
              {pagedCourses.map((c, i) => this.renderGridCourse(c, i))}
            </div></div>

        )}
        {this.props.enablePagination && this.totalPages > 1 && (
          <div className="pagination-controls d-flex justify-content-between"
            style={{ borderTop: "1px solid #CCD6E0", marginTop: "3rem", paddingTop: "2rem" }}>

            <button
              className="btn mx-1"
              disabled={this.state.currentPage === 1}
              onClick={() => this.handlePageChange(this.state.currentPage - 1, this.totalPages)}
            >
              <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                </svg>
                السابق
              </div>
              <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" />
                </svg>
                Previous
              </div>
            </button>

            <div className="d-flex align-items-center">
              {Array.from({ length: this.totalPages }, (_, i) => {
                const page = i + 1;
                const label = this.state.isArabic
                  ? page.toLocaleString("ar-EG")
                  : page;

                return (
                  <button
                    key={page}
                    className={`btn pagination-btn mx-1 ${this.state.currentPage === page ? "default-active" : "btn-outline-primary"}`}
                    onClick={() => this.handlePageChange(page, this.totalPages)}
                  >
                    {this.formatNumber(label)}

                  </button>

                );
              })}
            </div>

            <button
              className="btn mx-1"
              disabled={this.state.currentPage === this.totalPages}
              onClick={() => this.handlePageChange(this.state.currentPage + 1, this.totalPages)}
            >
              <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                Next
                <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19">
                  <path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" />
                </svg>
              </div>
              <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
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



//  <div class="no-item-txt hide-ar">
//     ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
//                         :
//                         `<span>Try exploring other categories above,or</span>
//       <span>Check back soon, we’re always adding new experiences.</span>`}
      
//     </div>
//     <div class="no-item-txt hide-en">
//     ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
//                         :
//                         `<span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
//       <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
//       `}

//           </div>

{/* <div class="no-item-txt hide-ar">
       ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
                        :
                        `<span>Try exploring other categories above,or</span>
      <span>Check back soon, we’re always adding new experiences.</span>`}
      
    </div>
    <div class="no-item-txt hide-en">
     ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
                        :
                        `<span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
      <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
      `}
    </div> */}