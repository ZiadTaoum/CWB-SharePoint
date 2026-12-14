import * as React from 'react';
import type { IMyTasksWithAgendaProps } from './IMyTasksWithAgendaProps';
// Removed SPHttpClient, SPHttpClientResponse - no longer using SharePoint lists for tasks
import { SPFI, spfi, SPFx } from '@pnp/sp';
import "@pnp/sp/presets/all";
import { ERROR_MAP } from './errors';
import { SPHttpClient } from '@microsoft/sp-http';

// External CSS will be loaded from the SharePoint site

interface ITask {
  id: number | string;
  Ref: string;
  Title: string;
  Arabic_Title: string;
  English_Date: string; // Used for sorting
  Arabic_Date: string;
  Status: string;
  Arabic_Status: string;
  Sources: string;
  Sources_Arabic?: string;
  link: string;
  progress?: number;
}

interface IAgendaItem {
  id: number;
  Title: string;
  ArabicTitle: string;
  English_Date: string;
  Arabic_Date: string;
  Agenda_Type: string;
  Agenda_ArabicType: string;
  link: string;
  Status: string;
  ClassType: string;
  webLink: string
}

interface ISystemMessage {
  Component: string;
  MessageType: string;
  ArabicMessage: string;
  Message: string;
  IsActive: boolean;
}


interface IMyTasksWithAgendaState {
  activeTab: 'myTasks' | 'agenda';
  tasks: ITask[];
  IvantiTasks: any[]
  agendaItems: IAgendaItem[];
  loading: boolean;
  isArabic: boolean;
  ocp: string;
  token?: string;
  tokenUrl: string;
  baseUrl: string;
  client_secret: string;
  client_id: string;
  // isDropdownOpen: boolean; // Commented out - three dots functionality removed
}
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
  <div className="loaderContainer">
    <div className="loader" />
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? Message !== "" ? Message : "جاري تحميل العناصر..." : Message !== "" ? Message : "Loading items..."}
    </div>
  </div>
);

export default class MyTasksWithAgenda extends React.Component<IMyTasksWithAgendaProps, IMyTasksWithAgendaState> {

  constructor(props: IMyTasksWithAgendaProps) {
    super(props);
    // Detect language based on URL
    const currentUrl = window.location.href.toLowerCase();
    const isArabic = currentUrl.indexOf('/ar/') !== -1 ||
      currentUrl.indexOf('/arabic/') !== -1;

    this.state = {
      activeTab: 'agenda',
      tasks: [],
      tokenUrl: '',
      IvantiTasks: [],
      client_id: '',
      ocp: '',
      client_secret: '',
      agendaItems: [],
      loading: true,
      baseUrl: '',
      isArabic: isArabic,
      // isDropdownOpen: false // Commented out - three dots functionality removed
    };
  }
  private systemMessages: ISystemMessage[] = [];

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
  private checkEnvironment() {
    const url = window.location.href.toLowerCase();
    const isDev = url.includes('dev');
    const isUAT = url.indexOf("uat-") !== -1;

    // const isStagingOrStd = url.includes('stag') || url.includes('std');
    const bb = isDev ? baseUrlDev : isUAT ? baseUrlStg : baseURLLive;
    const tu = isDev ? tokenDev : isUAT ? tokenStg : tokenLive;
    const ocpT = isDev ? '63a246b5c8b9414e8f24061386423831' : isUAT ? '2d1bd39f7be84baeb653d59f18d77c93' : '0deea9464ef5478a88e2464eafd54939';
    const client_it = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' : isUAT ? 'ad23a147-5efb-4ecd-9c04-b4b7144719d3' : '1488b525-e132-410e-883a-0d02cb63fa09';
    const client_s = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' : isUAT ? 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y' : 's5eXPF82/ddtEqh8WYliS0Ek5+dhSSuMUrIe4H1LCNI=';
    //console.log('Environment detected:');
    this.setState({ baseUrl: bb, tokenUrl: tu, client_id: client_it, client_secret: client_s, ocp: ocpT });
  }
  private async getIvantiTasks(token: string): Promise<ITask[]> {
    const fullLogin = this.props.context.pageContext.user.loginName; // e.g. "netway_nharb@dubaihealth.ae"
    const alias = fullLogin.split('@')[0]; // Returns "netway_nharb"

    // // If it has claims prefixes:
    const cleanAlias = alias.split('|').pop();
    const userName =
      this.props.ivantiTasksUserName ? this.props.ivantiTasksUserName : cleanAlias;
    const apiUrl = `${this.state.baseUrl}/api/v1/ivanti/tasks`;
    //console.log("📤 Fetching Ivanti Tasks with userName:", userName);
    //console.log("📤 Fetching Ivanti Tasks with userName:", this.props.ivantiTasksUserName);

    try {
      const res = await fetch(apiUrl, {
        method: "POST",
        headers: {
          Authorization: token,
          "Content-Type": "application/json",
          "Ocp-Apim-Subscription-Key": this.state.ocp
        },
        body: JSON.stringify({ top: 10, skip: 0, Username: userName }) // Use cleanAlias or this.props.ivantiTasksUserName if you want to override
      });

      if (!res.ok) return [];

      const data = await res.json();
      const plans = data.result || [];

      return plans.map((p: any) => ({
        id: `ivanti-${p.number}`,
        Ref: p.number,
        Title: p.title || "No Title",
        Arabic_Title: p.title || "بدون عنوان",
        English_Date: p.dueDate || "", // Ensure this is ISO format
        Arabic_Date: p.dueDate || "",
        Status: p.status || "Open",
        Arabic_Status: p.status || "مفتوح",
        Sources: "Ivanti", // <--- Explicitly set source
        Sources_Arabic: "ايفانتي",
        link: p.link,
        progress: p.progress ? Number(p.progress) : 0
      }));
    } catch (err) {
      return [];
    }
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
      console.error('[MyTasksWithAgenda] Error parsing base URL:', error);
      return this.props.context.pageContext.site.absoluteUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
    }
  }

  private extractDateValue(dateValue: any): string {
    if (!dateValue) return '';

    // If it's already a string, check if it's a JSON object string
    if (typeof dateValue === 'string') {
      // Try to parse if it looks like JSON
      if (dateValue.trim().startsWith('{')) {
        try {
          const parsed = JSON.parse(dateValue);
          return parsed.dateTime || dateValue;
        } catch {
          // If parsing fails, return as is
          return dateValue;
        }
      }
      return dateValue;
    }

    // If it's an object, extract dateTime property
    if (typeof dateValue === 'object' && dateValue !== null) {
      return dateValue.dateTime || dateValue.value || '';
    }

    return String(dateValue);
  }

  private formatDate(dateString: string, isArabic: boolean): string {
    if (!dateString) return '';
    const extractedDate = this.extractDateValue(dateString);
    if (!extractedDate) return '';
    const date = new Date(extractedDate);
    if (isNaN(date.getTime())) return extractedDate;

    if (isArabic) {
      const monthsShort = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];
      const dd = String(date.getDate()).padStart(2, '0');
      const m = monthsShort[date.getMonth()];
      const yyyy = date.getFullYear();
      return `${dd} ${m} ${yyyy}`;
    }

    const day = date.getDate().toString().padStart(2, "0");
    const month = date.toLocaleDateString("en-US", { month: "short" });
    const year = date.getFullYear();
    return `${day} ${month} ${year}`;
  }

  private formatTime(dateString: string, isArabic: boolean): string {
    if (!dateString) return '';
    const extractedDate = this.extractDateValue(dateString);
    if (!extractedDate) return '';
    const date = new Date(extractedDate);
    if (isNaN(date.getTime())) return extractedDate;

    const hours24 = date.getHours();
    const minutes = date.getMinutes();
    const hours12 = hours24 % 12 || 12;
    const ampm = hours24 >= 12 ? (isArabic ? 'م' : 'PM') : (isArabic ? 'ص' : 'AM');

    const hh = hours12.toString().padStart(2, "0");
    const mm = minutes.toString().padStart(2, "0");
    return `${hh}:${mm} ${ampm}`;
  }

  // Removed buildODataFilter - no longer using SharePoint OData filters for tasks


  private async submitError(err: any) {
    const { context } = this.props;
    const siteRoot = this.getParentEnglishUrl(window.location.href);
    //console.log("🧭 siteRoot used for SPFI:", siteRoot);

    const targetSP: SPFI = spfi(siteRoot).using(SPFx(context));

    try {
      const errorCode = err.status || err.code || "999";
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      //console.error(`[${errorCode}] ${errorInfo.en}`, err);

      await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "MyTasksAndMyAgenda",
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


      //console.log("✅ Error logged successfully");
    } catch (logErr) {
      //console.warn("⚠️ Failed to log error to WebPartLogs:", logErr);
    }
  }

  public async componentDidMount(): Promise<void> {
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
    void this._loadData();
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
  }

  public getSystemMessages(): unknown[] {
    return this.systemMessages;
  }

  public componentWillUnmount(): void {
    // document.removeEventListener('click', this._handleClickOutside); // Commented out - three dots functionality removed
  }
  private _loadData = async (): Promise<void> => {
    try {
      this.setState({ loading: true });
      const token = await this.getToken();
      // Token already fetched in componentDidMount after environment detection

      // 2. Start all data fetches
      const outlookTasksPromise = this.loadTasksFromFlow();
      const agendaPromise = this.loadTodayAgendaFromFlow();
      const ivantiTasksPromise = this.getIvantiTasks(token!); // Ensure this returns the array

      const [outlookTasks, flowAgenda, ivantiTasks] = await Promise.all([
        outlookTasksPromise,
        agendaPromise,
        ivantiTasksPromise
      ]);

      // 3. Merge Outlook and Ivanti Tasks
      let allTasks = [...outlookTasks, ...ivantiTasks];

      // Filter completed tasks if enabled
      if (this.props.hideCompletedTasks) {
        allTasks = allTasks.filter(task => !task.Status.toLowerCase().includes('completed'));
      }

      // 4. Sort tasks by English_Date (Descending: newest/closest deadline first)
      // Use getTime() for comparison. Items with no date go to the bottom.
      // 4. Sort tasks: Items with dates first (Descending), others at the bottom
      // 4. Sort tasks: Items with dates (combined) first, then no-date items at the bottom
      allTasks.sort((a, b) => {
        // Convert dates to timestamps; empty or invalid dates become 0
        const timeA = a.English_Date ? new Date(a.English_Date).getTime() : 0;
        const timeB = b.English_Date ? new Date(b.English_Date).getTime() : 0;

        const hasDateA = !isNaN(timeA) && timeA !== 0;
        const hasDateB = !isNaN(timeB) && timeB !== 0;

        // Case 1: Both have valid dates - Sort Descending (Newest first)
        if (hasDateA && hasDateB) {
          return timeB - timeA;
        }

        // Case 2: Only 'a' has a date - 'a' comes first
        if (hasDateA && !hasDateB) {
          return -1;
        }

        // Case 3: Only 'b' has a date - 'b' comes first
        if (!hasDateA && hasDateB) {
          return 1;
        }

        // Case 4: Neither has a date - Keep relative order at the bottom
        return 0;
      });
      // 5. Map Agenda
      const mappedAgenda = flowAgenda.map((item: any, index: number) => {
        const localDate = new Date(item.startTime + "Z");
        return {
          id: index + 1,
          Title: item.title,
          link: item.linkitem,
          webLink: item.webLink,
          ArabicTitle: item.title,
          English_Date: localDate.toISOString(),
          Arabic_Date: localDate.toISOString(),
          Agenda_Type: item.type,
          Agenda_ArabicType: item.type,
          Status: "active",
          ClassType: "default"
        };
      });

      this.setState({
        tasks: allTasks,
        agendaItems: mappedAgenda,
        loading: false
      });

    } catch (error) {
      void this.submitError(error);
      this.setState({ loading: false });
    }
  }

  // private convertDubaiToClient(dateString: string): Date | null {
  //   if (!dateString) return null;

  //   // Detect if the date includes timezone offset
  //   let date = new Date(dateString);

  //   if (isNaN(date.getTime())) {
  //     console.warn("Invalid date:", dateString);
  //     return null;
  //   }

  //   // Dubai is UTC+4
  //   const DUBAI_OFFSET = 4 * 60; // minutes
  //   const clientOffset =  new Date().getTimezoneOffset(); // Local offset (minutes, negative for UTC+)

  //   // Convert original Dubai time to UTC
  //   const utcTime = date.getTime() - (DUBAI_OFFSET * 60 * 1000);

  //   // Convert UTC to local client time zone
  //   const clientTime = new Date(utcTime - clientOffset * 60 * 1000);

  //   return clientTime;
  // }



  // Removed _loadMyTasks - now using loadTasksFromFlow() instead



  private _onTabClick = (tab: 'myTasks' | 'agenda'): void => {
    this.setState({ activeTab: tab });
  }
  private async loadTasksFromFlow(): Promise<ITask[]> {
    try {
      // Use override email if provided, otherwise use dynamic user email
      const upn =
        this.props.overrideEmail && this.props.overrideEmail.trim()
          ? this.props.overrideEmail.trim()
          : this.props.context.pageContext.user.email
        ;
      // Get today's date only (YYYY-MM-DD)
      const todayDate = new Date().toISOString().split("T")[0];

      const url =
        "https://default2498e482d4864e8fa0d8bd97124de4.6e.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/812385b7ff9a4b199fb2a61a0de8653d/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=_M-bMvba3J8MqaWfZfRRPehFgaXg-Tk0BDKbMfCnQ5M";

      //console.log("📤 Sending Tasks Request...", {
      //  upn,
      //  userTimeZone: todayDate
      //});

      const response = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          upn,
          userTimeZone: todayDate
        })
      });

      const raw = await response.text();
      //console.log("📥 Raw Power Automate Tasks Response:", raw);

      if (!response.ok) {
        console.error("❌ Tasks Flow error:", response.status, raw);
        return [];
      }

      const result = JSON.parse(raw);

      // Parse the Tasks JSON string
      let tasksArray = [];
      try {
        if (typeof result.Tasks === 'string') {
          tasksArray = JSON.parse(result.Tasks);
        } else {
          tasksArray = result.Tasks || [];
        }
      } catch (parseError) {
        console.error("❌ Error parsing Tasks JSON:", parseError);
        return [];
      }

      // Map API response to ITask interface
      const mappedTasks: ITask[] = tasksArray.map((item: any, index: number) => {
        // Handle date - same approach as agenda
        let dueDateISO = '';

        // Handle "No Due Date" case
        if (item.duedate && item.duedate.toLowerCase() !== 'no due date' && item.duedate.trim() !== '') {
          try {
            // Clean up date format (remove extra zeros like .0000000)
            let cleanDate = item.duedate.trim();
            // If it has microseconds, remove them for better compatibility
            if (cleanDate.includes('.') && !cleanDate.endsWith('Z')) {
              const parts = cleanDate.split('.');
              if (parts.length > 1) {
                cleanDate = parts[0] + (cleanDate.includes('Z') ? 'Z' : '');
              }
            }

            // Convert UTC → Local (same as agenda: add "Z" if not present to treat as UTC)
            const dateString = cleanDate.endsWith('Z') ? cleanDate : cleanDate + "Z";
            const localDate = new Date(dateString);

            // Check if date is valid
            if (!isNaN(localDate.getTime())) {
              dueDateISO = localDate.toISOString();
            }
          } catch (e) {
            console.warn('Error parsing due date:', item.duedate, e);
            dueDateISO = '';
          }
        }

        // Map status values to readable format
        const statusMap: { [key: string]: { en: string; ar: string } } = {
          'notstarted': { en: 'Not Started', ar: 'لم يبدأ' },
          'inprogress': { en: 'In Progress', ar: 'قيد التنفيذ' },
          'completed': { en: 'Completed', ar: 'مكتمل' },
          'deferred': { en: 'Deferred', ar: 'مؤجل' },
          'waitingonsomeoneelse': { en: 'Waiting', ar: 'في الانتظار' }
        };

        const statusKey = (item.status || '').toLowerCase().trim();
        const statusInfo = statusMap[statusKey] || {
          en: item.status || 'Pending',
          ar: item.status || 'قيد الانتظار'
        };

        // Handle Source field
        const sourceValue = item.Source || item.source || '';

        return {
          id: index + 1,
          Title: item.title || '',
          Arabic_Title: item.title || '', // Assuming same for now, adjust if API provides Arabic title
          English_Date: dueDateISO,
          Ref: item.id,
          Arabic_Date: dueDateISO,
          Status: statusInfo.en,
          Arabic_Status: statusInfo.ar,
          link: "https://to-do.office.com/tasks/id/" + item.id,
          Sources: sourceValue,
          Sources_Arabic: sourceValue // Assuming same for now, adjust if API provides Arabic source
        };
      });

      //console.log("✅ Parsed Tasks:", mappedTasks);
      return mappedTasks;

    } catch (error) {
      console.error("🔥 Tasks Load Error:", error);
      return [];
    }
  }

  private async loadTodayAgendaFromFlow(): Promise<any[]> {
    try {
      // Use override email if provided, otherwise use dynamic user email
      const upn =
        this.props.overrideEmail && this.props.overrideEmail.trim()
          ? this.props.overrideEmail.trim() :
          this.props.context.pageContext.user.email;

      // Get today's date only (YYYY-MM-DD)
      const todayDate = new Date().toISOString().split("T")[0];

      const url =
        "https://default2498e482d4864e8fa0d8bd97124de4.6e.environment.api.powerplatform.com/powerautomate/automations/direct/workflows/e55df0cff1844da4b8aa70ed7bf91942/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=s2azt79k7HytQg2MuapFz44pL7gn80zRVo5RPA7naXc";

      //console.log("📤 Sending Today Agenda Request...", {
      //  upn,
      //  userTimeZone: todayDate
      //});

      const response = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          upn,
          userTimeZone: todayDate  // 👈 تاريخ فقط
        })
      });

      const raw = await response.text();
      //console.log("📥 Raw Power Automate Response:", raw);

      if (!response.ok) {
        console.error("❌ Flow error:", response.status, raw);
        return [];
      }

      const result = JSON.parse(raw);

      let agendaArray = [];
      try {
        agendaArray = JSON.parse(result.agenda);
      } catch {
        agendaArray = result.agenda;
      }

      //console.log("✅ Parsed Agenda:", agendaArray);
      return agendaArray;

    } catch (error) {
      console.error("🔥 Agenda Load Error:", error);
      return [];
    }
  }



  private _renderMyTasks = (): React.ReactElement => {
    const { tasks, loading, isArabic } = this.state;

    let systemMessagesMyTasksItems = this.systemMessages.filter(item => item.Component === "MyTasks" && item.IsActive === true);
    let loadSystemMessage = isArabic ? systemMessagesMyTasksItems.find(i => i.MessageType === "Load")?.ArabicMessage ?? "" : systemMessagesMyTasksItems.find(i => i.MessageType === "Load")?.Message ?? "";
    let notFoundSystemMessage = isArabic ? systemMessagesMyTasksItems.find(i => i.MessageType === "NoItemsFound")?.ArabicMessage ?? "" : systemMessagesMyTasksItems.find(i => i.MessageType === "NoItemsFound")?.Message ?? "";



    if (loading) {
      return <Loader isArabic={isArabic} Message={loadSystemMessage} />;
    }

    if (tasks.length === 0) {
      const defaultNoTasksHtml = `<div class="no-item-container event-gallery-listing-not-found">
    <img src="${this.getBaseSiteUrl()}/Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon" />
    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">${notFoundSystemMessage !== "" ? notFoundSystemMessage : "No Tasks Found"}</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;">${notFoundSystemMessage !== "" ? notFoundSystemMessage : "No Tasks Found"}</div>
   
  </div>`;

      //  <div class="no-item-txt hide-ar">
      //      ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
      //         :
      //         `<span>Check back soon, we’re always adding new experiences.</span>`}
      //   </div>
      //   <div class="no-item-txt hide-en">
      //     ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
      //         :
      //         ` <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
      //     `}
      //   </div>

      return (
        <div
          className="no-items-found p-4 d-flex flex-column align-items-center justify-content-center"
          dangerouslySetInnerHTML={{
            __html: this.props.noTasksHtml || defaultNoTasksHtml
          }}
        />
      );
    }

    // Filter completed tasks again for render (double-check)
    const filteredTasks = this.props.hideCompletedTasks
      ? tasks.filter(task => !task.Status.toLowerCase().includes('completed'))
      : tasks;

    const hideCompletedClass = this.props.hideCompletedTasks ? 'hide-completed' : '';

    return (
      <div className={`tasks-container ${hideCompletedClass}`}>
        <div className="tasks-scrollable-content">
          {filteredTasks.map((task) => {
            // Map status to CSS class name - always use English status for class name (e.g., "Pending", "Not-Started")
            const statusClass = task.Status.replace(/\s+/g, '-');

            return (
              <a href={task.link} target='_blank' rel="noopener noreferrer" key={task.id} className="task-row d-flex text-decoration-none justify-content-between">
                <div className="d-flex flex-column">
                  <div className="title">
                    {isArabic ? task.Arabic_Title : task.Title}
                    {task.Sources && (
                      <span className="task-source">
                        <span className="task-source-separator">{' - '}</span>
                        {isArabic ? (task.Sources_Arabic || task.Sources) : task.Sources}
                      </span>
                    )}
                  </div>
                  <div className="desc">
                    {isArabic ? 'الموعد النهائي: ' : 'Due Date: '}
                    <div className="value">
                      {task.English_Date
                        ? this.formatDate(isArabic ? task.Arabic_Date : task.English_Date, isArabic)
                        : (task.Sources === "Ivanti"
                          ? (isArabic ? 'غير قابل للتطبيق' : 'Not Applicable')
                          : (isArabic ? 'لا يوجد موعد نهائي' : 'No Due Date'))
                      }
                    </div>
                  </div>
                </div>
                <div className={`status ${statusClass}`}>
                  {isArabic ? task.Arabic_Status : task.Status}
                </div>
              </a>
            );
          })}
        </div>
        {/* {this.props.myTasksViewAllLink && this.props.myTasksViewAllLink.trim().length > 0 && (
          <div className="view-all-button-container">
            <a
              href={this.props.myTasksViewAllLink}
              className="view-all-button"
              rel="noopener noreferrer"
              target="_blank"
              rel="noopener noreferrer"
            >
              {isArabic ? 'عرض الكل' : 'View All'}
            </a>
          </div>
        )} */}
      </div>
    );
  }

  private _renderAgenda = (): React.ReactElement => {
    const { agendaItems, loading, isArabic } = this.state;


    let systemMessagesTodaysAgendaItems = this.systemMessages.filter(item => item.Component === "TodaysAgenda" && item.IsActive === true);
    let loadSystemMessage = isArabic ? systemMessagesTodaysAgendaItems.find(i => i.MessageType === "Load")?.ArabicMessage ?? "" : systemMessagesTodaysAgendaItems.find(i => i.MessageType === "Load")?.Message ?? "";
    let notFoundSystemMessage = isArabic ? systemMessagesTodaysAgendaItems.find(i => i.MessageType === "NoItemsFound")?.ArabicMessage ?? "" : systemMessagesTodaysAgendaItems.find(i => i.MessageType === "NoItemsFound")?.Message ?? "";


    if (loading) {
      return <Loader isArabic={isArabic} Message={loadSystemMessage} />;
    }

    if (agendaItems.length === 0) {
      const defaultNoAgendaHtml = `<div class="no-item-container event-gallery-listing-not-found">
    <img src="${this.getBaseSiteUrl()}/Assets/DubaiHealth/images/Information.svg" alt="" class="not-item-icon" />
    <div class="agenda-title hide-ar" style="font-size: 2rem; font-weight: 700;">${notFoundSystemMessage !== "" ? notFoundSystemMessage : "No Items Found"}</div>
    <div class="agenda-title hide-en" style="font-size: 2rem; font-weight: 700;">${notFoundSystemMessage !== "" ? notFoundSystemMessage : "لا يوجد عناصر"}</div>
   
  </div>`;

  //  <div class="no-item-txt hide-ar">
  //      ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
  //         :
  //         `<span>Check back soon, we’re always adding new experiences.</span>`}
  //   </div>
  //   <div class="no-item-txt hide-en">
  //     ${notFoundSystemMessage !== "" ? `<span>${notFoundSystemMessage}</span>`
  //         :
  //         `<span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>`}
  //   </div>

      return (
        <div
          className="no-items-found p-4 d-flex flex-column align-items-center justify-content-center"
          dangerouslySetInnerHTML={{
            __html: this.props.noAgendaHtml || defaultNoAgendaHtml
          }}
        />
      );
    }
    // const getTeamsDeepLink = (dynamicUrl: string): string => {
    //   if (!dynamicUrl || dynamicUrl === "#") return "#";

    //   try {
    //     // 1. If it's already using the app protocol, leave it
    //     if (dynamicUrl.startsWith("msteams:")) return dynamicUrl;

    //     const url = new URL(dynamicUrl);

    //     // 2. Handle Outlook/OWA links (like the one in your response)
    //     // Outlook links often contain an 'itemid'. We can force these to open the Teams 
    //     // web-to-app launcher by replacing the protocol.
    //     if (url.hostname.includes("outlook.office365.com") || url.hostname.includes("outlook.office.com")) {
    //       // Direct deep link to join via Outlook ID is not always supported across all tenants,
    //       // but replacing the protocol for a Teams-specific URL is the most reliable method.
    //       if (dynamicUrl.includes("meetup-join")) {
    //         return dynamicUrl.replace(/^https?:\/\//, "msteams://");
    //       }
    //     }

    //     // 3. Standard Teams Meeting URL Conversion
    //     // This converts 'https://teams.microsoft.com/l/meetup-join/...' to 'msteams://...'
    //     if (url.hostname.includes("teams.microsoft.com")) {
    //       return dynamicUrl.replace(/^https?:\/\//, "msteams://");
    //     }

    //     return dynamicUrl;
    //   } catch (error) {
    //     return dynamicUrl;
    //   }
    // };
    return (
      <div className="agenda-items">
        <div className="agenda-scrollable-content">
          {agendaItems.map((item) => {
            const now = new Date();
            const dateString = isArabic ? item.Arabic_Date : item.English_Date;
            const itemDate = new Date(dateString);

            // Default status
            let statusClass = item.Status ? item.Status.toLowerCase() : "active";

            // If event time passed → change status
            if (!isNaN(itemDate.getTime())) {
              if (itemDate.getTime() < now.getTime()) {
                statusClass = "completed";
              }
            }

            return (
              <a href={item.link !== "" ? item.link : item.webLink} key={item.id} target='_blank' rel="noopener noreferrer" className="agenda-item text-decoration-none">
                <div className="time-status-group">
                  <div className={`status ${statusClass}`}></div>
                  <div className="agenda-time">
                    {this.formatTime(dateString, isArabic)}
                  </div>
                </div>
                <div className={`agenda-content ${item.ClassType || "default"}`}>
                  <div className="agenda-title">
                    {isArabic ? item.ArabicTitle : item.Title}
                  </div>
                  <div className="agenda-type">
                    {isArabic ? item.Agenda_ArabicType : item.Agenda_Type}
                  </div>
                </div>
              </a>
            );
          })}

        </div>

        {/* {this.props.agendaViewAllLink && this.props.agendaViewAllLink.trim().length > 0 && (
          <div className="view-all-button-container">
            <a
              href={this.props.agendaViewAllLink}
              className="view-all-button"
              rel="noopener noreferrer"
              target="_blank"
              rel="noopener noreferrer"
            >
              {isArabic ? 'عرض الكل' : 'View All'}
            </a>
          </div>
        )} */}
      </div>
    );

  }


  public render(): React.ReactElement<IMyTasksWithAgendaProps> {
    const { activeTab, isArabic } = this.state;
    // Use active tab to determine list name, or default to "MyTasksWithAgenda"
    const listName = activeTab === 'myTasks' ? 'MyTasks' : activeTab === 'agenda' ? 'Agenda' : 'MyTasksWithAgenda';
    const targetList = listName.replace(/\s+/g, '');

    return (
      <section className={`my-tasks-with-agenda-container custom-row-items-${targetList}`} >
        <div className="MyTasks-Agenda-container">
          <div className="mytasks-header">
            <div className={`mytasks-header-content d-flex align-items-center justify-content-between ${isArabic ? 'arabic-layout' : ''}`}>
              <div className="d-flex align-items-center">
                <button
                  className={`tab-button ${activeTab === 'agenda' ? 'active' : ''}`}
                  onClick={() => this._onTabClick('agenda')}
                >
                  {isArabic ? 'جدول اليوم' : "Today's Agenda"}
                </button>

                <button
                  className={`tab-button ${activeTab === 'myTasks' ? 'active' : ''}`}
                  onClick={() => this._onTabClick('myTasks')}
                >
                  {isArabic ? 'مهامي' : 'My Tasks'}
                </button>
              </div>
              {/* Commented out - three dots functionality removed */}
              {/* <div className="tasks-agenda-dropdown-container" style={{ position: 'relative', display: 'inline-block' }}>
                <button 
                  className="btn dots" 
                  onClick={this._toggleDropdown}
                  aria-haspopup="true"
                  aria-expanded={this.state.isDropdownOpen}
                  type="button"
                >
                  <img src={`../../Assets/DubaiHealth/images/Tasks-Agenda-Dots.svg`} alt="Options" />
                </button>
                {this.state.isDropdownOpen && this.props.dropdownLinks && this.props.dropdownLinks.length > 0 && (
                  <ul 
                    className="tasks-agenda-dropdown-menu dropdown-menu nav-sub-menu profile-submenu" 
                    style={{
                      position: 'absolute',
                      top: '100%',
                      left: '0',
                      marginTop: '4px',
                      zIndex: 99999,
                      minWidth: '200px',
                      backgroundColor: '#fff',
                      boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
                      borderRadius: '12px',
                      padding: '8px 0',
                      listStyle: 'none',
                      margin: 0,
                      display: 'block',
                      visibility: 'visible',
                      opacity: 1
                    }}
                  >
                    {this.props.dropdownLinks.map((link, index) => (
                      <li key={index} style={{ margin: 0, padding: 0 }}>
                        <a 
                          className="dropdown-item hide-ar"
                          href={link.url}
                          data-interception="off"
                          onClick={(e) => this._handleLinkClick(link.url, e)}
                          style={{ 
                            display: 'block', 
                            padding: '8px 16px', 
                            textDecoration: 'none',

                            cursor: 'pointer'
                          }}
                        >
                          {link.textEnglish}
                        </a>
                        <a 
                          className="dropdown-item hide-en"
                          href={link.url}
                          data-interception="off"
                          onClick={(e) => this._handleLinkClick(link.url, e)}
                          style={{ 
                            display: 'block', 
                            padding: '8px 16px', 
                            textDecoration: 'none',
                            cursor: 'pointer'
                          }}
                        >
                          {link.textArabic}
                        </a>
                      </li>
                    ))}
                  </ul>
                )}
              </div> */}
            </div>
          </div>

          <div className="tab-content-container">
            {activeTab === 'myTasks' ? this._renderMyTasks() : this._renderAgenda()}
          </div>
        </div>
      </section >
    );
  }
}
