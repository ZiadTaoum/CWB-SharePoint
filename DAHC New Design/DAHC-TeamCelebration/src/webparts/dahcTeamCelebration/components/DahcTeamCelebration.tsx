import * as React from "react";
import { Dialog, DialogType } from "@fluentui/react/lib/Dialog";
import Slider from "react-slick";
import "slick-carousel/slick/slick.css";
import "slick-carousel/slick/slick-theme.css";
import { SPHttpClient } from '@microsoft/sp-http';

import styles from './DahcTeamCelebration.module.scss';
import type { IDahcTeamCelebrationProps } from './IDahcTeamCelebrationProps';
import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import { getSP } from '../pnpjsConfig';
import SearchComponent from './SearchComponent';
import './toggle-placeholder.css';

export const baseUrlStg = "https://apim-intranetsp-stag.dahc.ae/sharepoint";
export const baseUrlDev = "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint";
export const tokenDev = "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/oauth";
export const tokenStg = "https://apim-intranetsp-stag.dahc.ae/oauth";

interface IEmployeePhotoFile {
  Name: string;
  ServerRelativeUrl: string;
  TimeLastModified: string;
}

interface ICelebrationItem {
  personId: string;
  employeeNumber: string;
  fullNameEng: string;
  fullNameArabic: string;
  department: string;
  positionName: string;
  emailAddress?: string;
  dateOfBirth?: string;
  dateOfLastHire?: string;
  flag: 'Birthday' | 'Anniversary';
  eventDate: Date;
}

interface IDahcTeamCelebrationState {
  items: ICelebrationItem[];
  loading: boolean;
  canShowToggles: boolean;
  showAnniversary: boolean;
  showBirthday: boolean;
  currentUserId?: number;
  currentUserEmail?: string;
  currentEmployeeNumber?: string;
  searchValue: string;
  currentPage: number;
  isArabic: boolean;
  showDialog: boolean;
  dialogMessage: string;
  windowWidth: number;
  currentSlide: number;
  employeeImageUrls: Record<string, string>;
  hasNextPage: boolean;
  totalCount: number;
  birthdayTotalCount: number;
  anniversaryTotalCount: number;
}


const Loader = ({ isArabic }: { isArabic?: boolean }): JSX.Element => (
  <div className={styles.loaderContainer}>
    <div className={styles.loader} />
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);
export default class DahcTeamCelebration extends React.Component<IDahcTeamCelebrationProps, IDahcTeamCelebrationState> {
  private isArabic: boolean;
  private tokenUrl: string = "";
  private baseUrl: string = "";
  private client_id: string = "";
  private client_secret: string = "";
  private ocp: string = "";

  // Cached once on init — reused on every page change so we don't re-fetch settings per page
  private _currentEmpNum: string = "";
  private _settingsMap: Map<string, { disableAniv: boolean, disableBday: boolean }> = new Map();

  private _sp: SPFI;
  private sliderRef = React.createRef<Slider>();
  private sliderRefreshFrame?: number;
  private sliderRefreshTimeout?: number;
  private translations = {
    en: {
      loadingItems: "Loading items...",
      done: "Done",
      successfullySent: "successfully Sent",
      birthdayWishesSent: "Birthday wishes sent successfully!",
      anniversaryWishesSent: "Anniversary wishes sent successfully!",
      close: "Close",
      toggleOn: "ON",
      toggleOff: "OFF",
      showWorkAnniversary: "Show my work anniversary",
      showBirthdayEveryone: "Show my birthday to everyone",
      teamCelebrations: "Team Celebrations",
      celebrateYourCommunity: "Celebrate your community",
      viewAll: "View All",
      noTeamCelebrationsFound: "No Team Celebrations Found",
      exploreOtherCategories: "Try exploring other categories above, or",
      checkBackSoon: "Check back soon, we're always adding new experiences.",
      previous: "Previous",
      searchFor: "Search for...",
      next: "Next",
      happyWorkAnniversary: "Happy Work Anniversary!",
      happyBirthday: "Happy Birthday!",
      hiTeam: "Hi Team,",
      anniversaryMessage1: "Please join us in celebrating a wonderful milestone! Today marks a <strong>Work Anniversary</strong> for our colleague.",
      anniversaryMessage2: "Thank you for your dedication, hard work, and the positive energy you bring to the team every day. Here is to many more successful years together! 🎊✨",
      birthdayMessage1: "Today is a special day! Please join us in wishing a very <strong>Happy Birthday</strong> to our colleague.",
      birthdayMessage2: "We hope your day is filled with joy, laughter, and plenty of cake! 🎂🎈",
      sendBirthdayWishes: "Send Birthday Wishes",
      sendAnniversaryWishes: "Send Anniversary Wishes"
    },
    ar: {
      loadingItems: "جاري تحميل العناصر...",
      done: "حسناً",
      successfullySent: "تم الإرسال بنجاح",
      birthdayWishesSent: "تم إرسال تهاني عيد الميلاد بنجاح!",
      anniversaryWishesSent: "تم إرسال تهاني الذكرى السنوية بنجاح!",
      close: "إغلاق",
      toggleOn: "تشغيل",
      toggleOff: "إيقاف",
      showWorkAnniversary: "إظهار ذكرى عملي",
      showBirthdayEveryone: "إظهار عيد ميلادي للجميع",
      searchFor: "البحث عن الاحتفالات...",
      teamCelebrations: "احتفالات الفريق",
      celebrateYourCommunity: "احتفل بمجتمعك",
      viewAll: "عرض الكل",
      noTeamCelebrationsFound: "لم يتم العثور على أي احتفالات للفريق",
      exploreOtherCategories: "حاول استكشاف الفئات الأخرى أعلاه، أو",
      checkBackSoon: "قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.",
      previous: "السابق",
      next: "التالي",
      happyWorkAnniversary: "عيد ميلاد عمل سعيد!",
      happyBirthday: "عيد ميلاد سعيد!",
      hiTeam: "مرحباً بالفريق،",
      anniversaryMessage1: "انضموا إلينا في الاحتفال بمعلمة رائعة! اليوم يصادف <strong>ذكرى سنوية</strong> لزميلنا.",
      anniversaryMessage2: "شكراً لك على تفانيك وعملك الجاد والطاقة الإيجابية التي تجلبها للفريق كل يوم. إلى سنوات ناجحة أخرى كثيرة معاً! 🎊✨",
      birthdayMessage1: "اليوم يوم خاص! انضموا إلينا في تمني <strong>عيد ميلاد سعيد</strong> جداً لزميلنا.",
      birthdayMessage2: "نأمل أن يكون يومك مليئاً بالفرح والضحك وكم هائل من الكعك! 🎂🎈",
      sendBirthdayWishes: "إرسال تهنئة عيد ميلاد",
      sendAnniversaryWishes: "إرسال تهنئة ذكرى سنوية"
    }
  };

  constructor(props: IDahcTeamCelebrationProps) {
    super(props);
    this.isArabic = this.getIsArabic();
    this.state = {
      items: [],
      loading: true,
      canShowToggles: false,
      showAnniversary: true,
      showBirthday: true,
      currentPage: 1,
      searchValue: '',
      isArabic: this.isArabic,
      showDialog: false,
      dialogMessage: '',
      windowWidth: typeof window !== 'undefined' ? window.innerWidth : 1200,
      currentSlide: 0,
      employeeImageUrls: {},
      hasNextPage: false,
      totalCount: 0,
      birthdayTotalCount: 0,
      anniversaryTotalCount: 0
    };
    this._sp = spfi().using(SPFx(this.props.context));

  }
  private checkEnvironment(): void {
    const url = window.location.href.toLowerCase();
    const isDev = url.indexOf('dev') !== -1;
    this.baseUrl = isDev ? baseUrlDev : baseUrlStg;
    this.tokenUrl = isDev ? tokenDev : tokenStg;
    this.ocp = isDev ? '63a246b5c8b9414e8f24061386423831' : '2d1bd39f7be84baeb653d59f18d77c93';
    this.client_id = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' : 'ad23a147-5efb-4ecd-9c04-b4b7144719d3';
    this.client_secret = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' : 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y';
    
    console.log('[checkEnvironment] Current SharePoint URL:', window.location.href);
    console.log('[checkEnvironment] Environment detected:', isDev ? 'DEV' : 'STAGING');
    console.log('[checkEnvironment] Token endpoint:', this.tokenUrl);
    console.log('[checkEnvironment] Base API URL:', this.baseUrl);
  }

  private async getToken(): Promise<string> {
    const url = `${this.tokenUrl}/connect/token`;
    const body = new URLSearchParams();
    body.append('grant_type', 'client_credentials');
    body.append('client_id', this.client_id);
    body.append('client_secret', this.client_secret);
    body.append('scope', 'sharepoint_api sharepoint:read sharepoint:write');

    console.log('[getToken] Attempting to fetch token from:', url);
    try {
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
        console.error('[getToken] Token endpoint returned status:', res.status);
        console.error('[getToken] Response body:', errTxt);
        throw new Error(`Token endpoint error: ${res.status} - ${errTxt}`);
      }

      const data = await res.json();
      const token = data.access_token;
      if (!token) {
        console.error('[getToken] Token missing from response:', data);
        throw new Error('Token missing from response');
      }

      console.log('[getToken] Successfully obtained token');
      return `Bearer ${token}`;
    } catch (err) {
      console.error('[getToken] Failed to fetch token:', err);
      throw err;
    }
  }

  private async getCurrentUserEmployeeNumber(token: string): Promise<string | undefined> {
    try {
      // Use the current user's email dynamically from context
      const userEmail = this.props.employeeEmail || this.props.context.pageContext.user.email;
      if (!userEmail) {
        console.warn('[getCurrentUserEmployeeNumber] No user email found in context');
        return undefined;
      }

      const apiUrl = `${this.baseUrl}/api/v1/grp/employee/profile/${userEmail}`;
      console.log('[getCurrentUserEmployeeNumber] Fetching employee profile for:', userEmail);

      const res = await fetch(apiUrl, {
        headers: {
          Authorization: token,
          "Ocp-Apim-Subscription-Key": this.ocp
        }
      });

      if (!res.ok) {
        console.error('[getCurrentUserEmployeeNumber] Failed to fetch GRP profile, status:', res.status);
        return undefined;
      }

      const data = await res.json();
      console.log('[getCurrentUserEmployeeNumber] API Response:', data);

      // Based on your JSON sample: data.result is an array
      if (data.isSuccess && data.result && data.result.length > 0) {
        const profile = data.result[0];
        const employeeNumber = profile.employeeNumber;
        console.log('[getCurrentUserEmployeeNumber] Found employee number:', employeeNumber);
        return employeeNumber;
      } else {
        console.warn('[getCurrentUserEmployeeNumber] Profile not found in response');
        return undefined;
      }
    } catch (err) {
      console.error('[getCurrentUserEmployeeNumber] Error:', err);
      return undefined;
    }
  }

  /**
   * Check if user settings record exists in SharePoint list, create one if not
   * This is called on first login to ensure the user has a settings record
   */
  private async ensureUserSettingsRecord(targetSP: SPFI, employeeNumber: string, userEmail: string): Promise<void> {
    try {
      const escapedEmployeeNumber = employeeNumber.replace(/'/g, "''");
      console.log(`[ensureUserSettingsRecord] Checking for existing settings for EmployeeNumber: ${employeeNumber}`);

      // Check if record exists by EmployeeNumber
      const existingRecords = await targetSP.web.lists.getByTitle("User Settings").items
        .filter(`EmployeeNumber eq '${escapedEmployeeNumber}'`)
        .select("Id", "Title", "EmployeeNumber")();

      if (existingRecords.length === 0) {
        console.log(`[ensureUserSettingsRecord] No record found. Creating new default record for: ${employeeNumber} (${userEmail})`);

        // Create new record with default settings (both enabled)
        await targetSP.web.lists.getByTitle("User Settings").items.add({
          Title: userEmail.toLowerCase(),
          EmployeeNumber: employeeNumber,
          DisableBirthdate: false,
          DisableAnniversary: false
        });

        console.log('[ensureUserSettingsRecord] New user settings record created successfully');
      } else {
        const existingId = existingRecords[0].Id;
        console.log(`[ensureUserSettingsRecord] Record already exists (ID: ${existingId}). Updating Title with current email.`);

        // Update the Title (email) to keep it in sync with the employeeEmail prop
        await targetSP.web.lists.getByTitle("User Settings").items.getById(existingId).update({
          Title: userEmail.toLowerCase()
        });

        console.log('[ensureUserSettingsRecord] User settings record updated successfully');
      }
    } catch (error) {
      console.error('[ensureUserSettingsRecord] Error ensuring user settings record:', error);
    }
  }

  private async getApiData(url: string, token: string): Promise<{ items: unknown[]; totalCount: number }> {
    try {
      console.log('[getApiData] Fetching from:', url);
      const res = await fetch(url, {
        headers: {
          Authorization: token,
          "Ocp-Apim-Subscription-Key": this.ocp
        }
      });
      if (!res.ok) {
        console.warn('[getApiData] API returned status:', res.status, 'for URL:', url);
        return { items: [], totalCount: 0 };
      }
      const responseData: unknown = await res.json();
      const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null;

      if (isRecord(responseData) && 'result' in responseData) {
        const result = responseData.result;
        if (isRecord(result) && Array.isArray(result.items)) {
          return { items: result.items as unknown[], totalCount: typeof result.totalCount === 'number' ? result.totalCount : 0 };
        }
        if (Array.isArray(result)) {
          return { items: result as unknown[], totalCount: result.length };
        }
      }

      if (Array.isArray(responseData)) {
        return { items: responseData, totalCount: responseData.length };
      }

      console.warn('[getApiData] Unexpected response format:', responseData);
      return { items: [], totalCount: 0 };
    } catch (err) {
      console.error('[getApiData] Fetch error for URL:', url, 'Error:', err);
      return { items: [], totalCount: 0 };
    }
  }

  /**
   * Called ONCE when pagination is enabled.
   * Hits both endpoints with page=1&size=2000 purely to read totalCount.
   * Stores birthdayTotalCount + anniversaryTotalCount in state so
   * totalPages can be accurately computed before the first data page loads.
   */
  private async fetchTotalCounts(token: string): Promise<void> {
    try {
      const [bdResult, anResult] = await Promise.all([
        this.getApiData(`${this.baseUrl}/api/v1/grp/employee/birthdays/1/2000`, token),
        this.getApiData(`${this.baseUrl}/api/v1/grp/employee/work-anniversaries/1/2000`, token)
      ]);
      console.log('[fetchTotalCounts] birthday totalCount:', bdResult.totalCount, '| anniversary totalCount:', anResult.totalCount);
      this.setState({
        birthdayTotalCount: bdResult.totalCount,
        anniversaryTotalCount: anResult.totalCount,
        totalCount: Math.max(bdResult.totalCount, anResult.totalCount)
      });
    } catch (err) {
      console.error('[fetchTotalCounts] Error:', err);
    }
  }

  /**
   * Loads all User Settings rows from SharePoint into _settingsMap (instance field).
   * Called once before the first data fetch.
   */
  private async loadUserSettings(): Promise<void> {
    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const allSettings = await targetSP.web.lists.getByTitle("User Settings").items
        .select("EmployeeNumber", "DisableAnniversary", "DisableBirthdate")();

      this._settingsMap = new Map();
      allSettings.forEach(s => {
        if (s.EmployeeNumber) {
          this._settingsMap.set(s.EmployeeNumber.toLowerCase(), {
            disableAniv: !!s.DisableAnniversary,
            disableBday: !!s.DisableBirthdate
          });
        }
      });
      console.log('[loadUserSettings] Loaded', this._settingsMap.size, 'settings rows');
    } catch (err) {
      console.error('[loadUserSettings] Error:', err);
    }
  }

  private get baseSiteUrl(): string {
    // Get site URL from context with defensive check
    try {
      const currentUrl = this.props.context?.pageContext?.site?.absoluteUrl;
      if (!currentUrl) {
        console.warn('[baseSiteUrl] No site URL found in context');
        return '';
      }

      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);

      const langIndex = pathSegments.findIndex(seg =>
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
      console.error('[baseSiteUrl] Error parsing URL:', error);
      return '';
    }
  }

  private getEmployeePhotosFolderRelativeUrl(): string {
    const baseUrl = this.baseSiteUrl;
    if (!baseUrl) {
      console.warn('[getEmployeePhotosFolderRelativeUrl] baseSiteUrl is empty');
      return '/English/EmployeePhotos';
    }
    try {
      return `${new URL(baseUrl).pathname.replace(/\/$/, '')}/English/EmployeePhotos`;
    } catch {
      return '/English/EmployeePhotos';
    }
  }

  private getEmployeePhotosWebUrl(): string {
    const baseUrl = this.baseSiteUrl;
    if (!baseUrl) {
      return '/English';
    }
    try {
      return `${new URL(baseUrl).pathname.replace(/\/$/, '')}/English`;
    } catch {
      return '/English';
    }
  }

  private async loadEmployeeImageUrls(items: ICelebrationItem[]): Promise<Record<string, string>> {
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

    const defaultThumbUrl = this.getDefaultThumbUrl();
    const results = employeeNumbers.reduce<Record<string, string>>((map, employeeNumber) => {
      map[employeeNumber] = defaultThumbUrl;
      return map;
    }, {});

    const employeeNumberLookup = new Map(employeeNumbers.map(employeeNumber => [employeeNumber.toLowerCase(), employeeNumber]));
    const folderRelativeUrl = this.getEmployeePhotosFolderRelativeUrl();
    const baseWebUrl = this.getEmployeePhotosWebUrl();
    const requestUrl =
      `${baseWebUrl}/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(folderRelativeUrl)}')/Files?` +
      `$select=Name,ServerRelativeUrl,TimeLastModified&$orderby=TimeLastModified desc&$top=5000`;

    try {
      console.log(`[loadEmployeeImageUrls] Fetching photos from: ${requestUrl}`);
      const response = await this.props.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=verbose'
        }
      });

      if (!response.ok) {
        console.warn(`[loadEmployeeImageUrls] API returned status ${response.status} while loading employee photos`);
        return results;
      }

      const data: { d?: { results?: IEmployeePhotoFile[] } } = await response.json();

      // Ensure we sort by modified date descending so the first match we encounter is the latest
      const files = (data.d?.results || []).sort((a, b) =>
        new Date(b.TimeLastModified).getTime() - new Date(a.TimeLastModified).getTime()
      );

      console.log(`[loadEmployeeImageUrls] Processing ${files.length} files to find matches for ${employeeNumbers.length} employees.`);

      files.forEach(file => {
        const fileNameWithoutExtension = file.Name.replace(/\.[^.]+$/, '').trim();
        const normalizedEmployeeNumber = fileNameWithoutExtension.toLowerCase();
        const employeeNumber = employeeNumberLookup.get(normalizedEmployeeNumber);

        if (employeeNumber && results[employeeNumber] === defaultThumbUrl) {
          const fullImageUrl = `${window.location.origin}${file.ServerRelativeUrl}`;
          results[employeeNumber] = fullImageUrl;
          console.log(`[loadEmployeeImageUrls] Found latest photo for ${employeeNumber}: ${file.Name} (Modified: ${file.TimeLastModified}) -> ${fullImageUrl}`);
        }
      });

      return results;
    } catch (error) {
      console.error('[loadEmployeeImageUrls] Failed to load employee photo gallery:', error);
      return results;
    }
  }

  private getEmployeeImageUrl(employeeNumber: string | undefined): string {
    const normalizedEmployeeNumber = (employeeNumber || '').trim();
    if (!normalizedEmployeeNumber) return this.getDefaultThumbUrl();
    return this.state.employeeImageUrls[normalizedEmployeeNumber] || this.getDefaultThumbUrl();
  }

  private handleImageError = (event: React.SyntheticEvent<HTMLImageElement>): void => {
    const image = event.currentTarget;
    const fallbackUrl = this.getDefaultThumbUrl();

    if (image.src !== fallbackUrl) {
      image.src = fallbackUrl;
    }
  };

  private formatDate(dateStr: string | undefined): string {
    if (!dateStr) return this.isArabic ? 'غير مدرج' : 'Not Listed';
    const date = new Date(dateStr);
    if (this.isArabic) {
      const monthsShort = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];
      const day = String(date.getDate()).padStart(2, '0');
      const year = date.getFullYear();
      return `${day} ${monthsShort[date.getMonth()]} ${year}`;
    }
    const day = date.getDate();
    const month = date.toLocaleDateString("en-US", { month: "short" });
    const year = date.getFullYear();
    return `${day} ${month} ${year}`;
  }

  private getFieldValue(value: string | undefined): string {
    if (value && value.trim()) return value;
    return this.isArabic ? 'غير مدرج' : 'Not Listed';
  }

  private async fetchAllCelebrations(
    token: string,
    showLoading: boolean,
    pageNumber: number = 1,
    currentEmpNum: string = '',
    settingsMap: Map<string, { disableAniv: boolean, disableBday: boolean }> = new Map()
  ): Promise<void> {
    try {
      this.setState({ loading: showLoading });

      const pageSize = this.props.pageSize || 10;

      // When pagination is enabled, use the requested page; otherwise always fetch page 1
      const apiPage = this.props.enablePagination ? pageNumber : 1;

      const [birthdaysResult, anniversariesResult] = await Promise.all([
        this.getApiData(`${this.baseUrl}/api/v1/grp/employee/birthdays/${apiPage}/${pageSize}`, token),
        this.getApiData(`${this.baseUrl}/api/v1/grp/employee/work-anniversaries/${apiPage}/${pageSize}`, token)
      ]);

      const birthdaysData = birthdaysResult.items;
      const anniversariesData = anniversariesResult.items;

      // More pages exist if either endpoint returned a full page of results
      const hasNextPage = birthdaysData.length >= pageSize || anniversariesData.length >= pageSize;

      const today = new Date();
      today.setHours(0, 0, 0, 0);
      const currentYear = today.getFullYear();

      let combinedItems: ICelebrationItem[] = [];

      const processItems = (data: unknown[], flag: 'Birthday' | 'Anniversary', dateField: string): void => {
        data.forEach((item: unknown) => {
          const itemRecord = item as Record<string, unknown>;
          const rawEmployeeNumber = typeof itemRecord.employeeNumber === 'string'
            ? itemRecord.employeeNumber.trim()
            : '';
          const itemEmpNum = rawEmployeeNumber.toLowerCase();

          // Rule 1: same emp number as current user → always show
          if (itemEmpNum && itemEmpNum === currentEmpNum) {
            // fall through to date logic below
          } else {
            // Rule 2: check item owner's settings — if they disabled visibility, skip
            const settings = itemEmpNum ? settingsMap.get(itemEmpNum) : null;
            if (flag === 'Birthday' && settings?.disableBday) return;
            if (flag === 'Anniversary' && settings?.disableAniv) return;
          }

          const originalDateStr = typeof itemRecord[dateField] === 'string' ? itemRecord[dateField] : undefined;
          if (originalDateStr) {
            const eventDate = new Date(originalDateStr as string);
            eventDate.setFullYear(currentYear);

            if ((eventDate.getTime() - today.getTime()) / 86400000 < -180) eventDate.setFullYear(currentYear + 1);
            if ((eventDate.getTime() - today.getTime()) / 86400000 > 180) eventDate.setFullYear(currentYear - 1);

            // In carousel mode: show only items within ±3/+4 days window.
            // In pagination (View All) mode: show all items — no date filter.
            if (!this.props.enablePagination) {
              const diffInDays = (eventDate.getTime() - today.getTime()) / 86400000;
              if (diffInDays < -3 || diffInDays > 4) return;
            }

            const personIdValue = itemRecord.personId;
            const normalizedPersonId =
              typeof personIdValue === 'number'
                ? personIdValue.toString()
                : typeof personIdValue === 'string'
                  ? personIdValue.trim()
                  : '';

            const celebrationItem: ICelebrationItem = {
              personId: normalizedPersonId,
              employeeNumber: rawEmployeeNumber,
              fullNameEng: typeof itemRecord.fullNameEng === 'string' ? itemRecord.fullNameEng : '',
              fullNameArabic: typeof itemRecord.fullNameArabic === 'string' ? itemRecord.fullNameArabic : '',
              department: typeof itemRecord.department === 'string' ? itemRecord.department : '',
              positionName: typeof itemRecord.positionName === 'string' ? itemRecord.positionName : '',
              emailAddress: typeof itemRecord.emailAddress === 'string' ? itemRecord.emailAddress : undefined,
              dateOfBirth: typeof itemRecord.dateOfBirth === 'string' ? itemRecord.dateOfBirth : undefined,
              dateOfLastHire: typeof itemRecord.dateOfLastHire === 'string' ? itemRecord.dateOfLastHire : undefined,
              flag,
              eventDate
            };

            combinedItems.push(celebrationItem);
          }
        });
      };

      processItems(birthdaysData, 'Birthday', 'dateOfBirth');
      processItems(anniversariesData, 'Anniversary', 'dateOfLastHire');

      // Sort by event date
      combinedItems = [...combinedItems].sort((a, b) => a.eventDate.getTime() - b.eventDate.getTime());

      const employeeImageUrls = await this.loadEmployeeImageUrls(combinedItems);

      // Current user's toggle state from their own settings row
      const currentUserSettings = currentEmpNum ? settingsMap.get(currentEmpNum) : null;

      this.setState({
        items: combinedItems,
        employeeImageUrls,
        loading: false,
        hasNextPage,
        canShowToggles: true,
        showBirthday: currentUserSettings ? !currentUserSettings.disableBday : true,
        showAnniversary: currentUserSettings ? !currentUserSettings.disableAniv : true,
        currentSlide: 0
      });
    } catch (error) {
      console.error("Error fetching combined celebrations:", error);
      this.setState({ loading: false });
    }
  }
  private getDefaultThumbUrl(): string {
    return `${this.baseSiteUrl}/Assets/DubaiHealth/images/default-thumb.png`;
  }

  private getIsArabic(): boolean {
    const pageContextRtl = this.props.context.pageContext.cultureInfo.isRightToLeft;
    const pageUrl = typeof window !== 'undefined'
      ? window.location.href.toLowerCase()
      : `${this.props.context.pageContext.site.absoluteUrl}${this.props.context.pageContext.site.serverRequestPath}`.toLowerCase();
    const bodyHasArabicClass = typeof document !== 'undefined' && document.body.classList.contains('ar');
    const documentIsRtl = typeof document !== 'undefined' && document.documentElement.dir.toLowerCase() === 'rtl';
    const htmlLangIsArabic = typeof document !== 'undefined' && document.documentElement.lang.toLowerCase().startsWith('ar');

    return (
      pageContextRtl ||
      pageUrl.includes('/arabic') ||
      pageUrl.includes('/ar/') ||
      bodyHasArabicClass ||
      documentIsRtl ||
      htmlLangIsArabic
    );
  }

  private t(key: string): string {
    const lang = this.state.isArabic ? this.translations.ar : this.translations.en;
    return lang[key as keyof typeof lang] || key;
  }

  private handlePageChange = (page: number, totalPages: number): void => {
    if (page >= 1 && (totalPages === 0 || page <= totalPages)) {
      this.setState({ currentPage: page });
      if (this.props.enablePagination) {
        this.fetchCelebrations(false, page).catch(error => {
          console.error('Error fetching celebrations on page change:', error);
        });
      }
    }
  };

  private openSuccessDialog = (message: string): void => {
    this.setState({ showDialog: true, dialogMessage: message });
    setTimeout(() => {
      this.setState({ showDialog: false });
    }, 100000);
  };

  private closeDialog = (): void => {
    this.setState({ showDialog: false });
  };

  private formatNumber = (num: number | string): string => {
    // Keep numbers in English digits on Arabic pages
    return num.toString();
  };

  public async componentDidMount(): Promise<void> {
    this.detectLanguage();
    this.checkEnvironment();

    try {
      const user = await this._sp.web.currentUser();
      const email = this.props.employeeEmail || user.Email;
      console.log(`[componentDidMount] Current logged-in user: ${email}`);
      this.setState({ currentUserEmail: email });

      const token = await this.getToken();

      // Step 1: fetch current user emp number AND all user settings IN PARALLEL
      const [employeeNumber] = await Promise.all([
        this.getCurrentUserEmployeeNumber(token),
        this.loadUserSettings()
      ]);

      // Store emp number as both instance field and state
      this._currentEmpNum = (employeeNumber || '').toLowerCase();
      if (employeeNumber) {
        this.setState({ currentEmployeeNumber: employeeNumber });
        // Ensure settings row exists for first-time login
        const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
        await this.ensureUserSettingsRecord(targetSP, employeeNumber, email);
      }

      console.log('[componentDidMount] empNum:', this._currentEmpNum, '| settings rows:', this._settingsMap.size);

      // Step 2: fetch total count (pagination mode only), then fetch first page
      if (this.props.enablePagination) {
        await this.fetchTotalCounts(token);
      }
      await this.fetchAllCelebrations(token, true, 1, this._currentEmpNum, this._settingsMap);

      this.refreshSliderLayout();
    } catch (err) {
      console.error("❌ Error in initialization:", err);
      console.error("❌ Stack trace:", err instanceof Error ? err.stack : 'No stack trace available');
      console.error("❌ Environment:", {
        tokenUrl: this.tokenUrl,
        baseUrl: this.baseUrl,
        sharePointUrl: this.props.context?.pageContext?.site?.absoluteUrl
      });
      this.setState({ loading: false, items: [] });
    }
    window.addEventListener('resize', this.handleResize);
    window.addEventListener('load', this.refreshSliderLayout);
    window.setTimeout(this.refreshSliderLayout, 0);
    window.setTimeout(this.refreshSliderLayout, 250);
  }

  private handleResize = (): void => {
    this.setState({ windowWidth: window.innerWidth });
  };

  public componentDidUpdate(prevProps: IDahcTeamCelebrationProps, prevState: IDahcTeamCelebrationState): void {
    if (prevState.windowWidth !== this.state.windowWidth) {
      const prevBreakpoint = this.getBreakpoint(prevState.windowWidth);
      const currBreakpoint = this.getBreakpoint(this.state.windowWidth);
      if (prevBreakpoint !== currBreakpoint) {
        this.forceUpdate();
      }
    }

    const itemsChanged = prevState.items !== this.state.items;
    const rtlChanged = prevState.isArabic !== this.state.isArabic;
    const breakpointChanged = this.getBreakpoint(prevState.windowWidth) !== this.getBreakpoint(this.state.windowWidth);

    if (itemsChanged || rtlChanged || breakpointChanged) {
      this.refreshSliderLayout();
    }
  }

  private getBreakpoint(width: number): string {
    if (width <= 480) return 'mobile';
    if (width <= 600) return 'small-mobile';
    if (width <= 768) return 'tablet';
    if (width <= 1024) return 'small-desktop';
    if (width <= 1200) return 'medium-desktop';
    return 'desktop';
  }

  public componentWillUnmount(): void {
    if (typeof window !== 'undefined') {
      window.removeEventListener('resize', this.handleResize);
      window.removeEventListener('load', this.refreshSliderLayout);
    }

    if (typeof window !== 'undefined') {
      if (this.sliderRefreshFrame) {
        window.cancelAnimationFrame(this.sliderRefreshFrame);
      }

      if (this.sliderRefreshTimeout) {
        window.clearTimeout(this.sliderRefreshTimeout);
      }
    }
  }

  private refreshSliderLayout = (): void => {
    if (typeof window === 'undefined' || this.props.enablePagination) {
      return;
    }

    // 1. Clean up existing scheduled refreshes to prevent race conditions
    if (this.sliderRefreshFrame) window.cancelAnimationFrame(this.sliderRefreshFrame);
    if (this.sliderRefreshTimeout) window.clearTimeout(this.sliderRefreshTimeout);

    const applyRefresh = (forceToStart: boolean): void => {
      const sliderInstance = this.sliderRef.current as unknown as {
        innerSlider?: { onWindowResized?: () => void };
        slickGoTo?: (index: number, dontAnimate?: boolean) => void;
      };
      if (sliderInstance) {
        // 2. Recalculate track positions
        sliderInstance.innerSlider?.onWindowResized?.();

        // 3. ONLY force slide 0 if the user isn't already interacting
        // and it's the initial load/render.
        if (this.state.isArabic && forceToStart && this.state.currentSlide === 0) {
          sliderInstance.slickGoTo?.(0, true); // 'true' makes it instant without animation
        }
      }
    };

    this.sliderRefreshFrame = window.requestAnimationFrame(() => {
      // First pass: just fix the layout
      applyRefresh(false);

      // Second pass: after a short delay to ensure DOM has settled (e.g. Arabic font rendering)
      this.sliderRefreshTimeout = window.setTimeout(() => applyRefresh(true), 150);
    });
  };

  private handleSearchChange = (value: string): void => {
    this.setState({
      searchValue: value,
      currentPage: 1,
      currentSlide: 0
    });
  };

  private handleSearchSubmit = (e: React.FormEvent): void => {
    e.preventDefault();
  };

  private handleCarouselPrev = (): void => {
    if (this.state.isArabic) {
      this.sliderRef.current?.slickNext();
      return;
    }

    this.sliderRef.current?.slickPrev();
  };

  private handleCarouselNext = (): void => {
    if (this.state.isArabic) {
      this.sliderRef.current?.slickPrev();
      return;
    }

    this.sliderRef.current?.slickNext();
  };

  private handleCardImageLoad = (): void => {
    this.refreshSliderLayout();
  };

  private fetchCelebrations = async (showLoading: boolean, pageNumber: number = 1): Promise<void> => {
    try {
      const token = await this.getToken();
      // Reuse cached emp number and settings — no need to re-fetch on every page change
      await this.fetchAllCelebrations(token, showLoading, pageNumber, this._currentEmpNum, this._settingsMap);
    } catch (error) {
      console.error("Error in fetchCelebrations flow:", error);
    }
  };

  private handleToggle = async (type: 'Birthday' | 'Anniversary'): Promise<void> => {
    console.log('[Toggle Debug] handleToggle called:', type);
    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const { currentEmployeeNumber, currentUserEmail } = this.state;

      console.log('[Toggle Debug] Current state:', { currentEmployeeNumber, currentUserEmail });

      if (!currentEmployeeNumber) {
        console.error('[Toggle Debug] No currentEmployeeNumber - cannot toggle');
        return;
      }

      const isBirthdayToggle = type === 'Birthday';
      const fieldToUpdate = isBirthdayToggle ? "DisableBirthdate" : "DisableAnniversary";

      // Use EmployeeNumber for finding the record
      const escapedEmployeeNumber = currentEmployeeNumber.replace(/'/g, "''");
      console.log('[Toggle Debug] Looking for UserSettings record with EmployeeNumber:', currentEmployeeNumber);

      const UserSettings = await targetSP.web.lists.getByTitle("User Settings").items
        .filter(`EmployeeNumber eq '${escapedEmployeeNumber}'`)
        .select("Id", fieldToUpdate)();

      console.log('[Toggle Debug] Found UserSettings records:', UserSettings.length, UserSettings);

      let updated = false;

      if (UserSettings.length > 0) {
        // Update existing record
        const currentValue = UserSettings[0][fieldToUpdate];
        const newValue = !currentValue;
        console.log(`[Toggle Debug] Updating record ID ${UserSettings[0].Id}, ${fieldToUpdate}: ${currentValue} -> ${newValue}`);

        await targetSP.web.lists.getByTitle("User Settings").items.getById(UserSettings[0].Id).update({ [fieldToUpdate]: newValue });
        updated = true;
      } else {
        // Create new record with opposite of default (since toggle clicked, user wants it off)
        const newValue = true; // Disable by default since toggle was clicked to turn off
        console.log(`[Toggle Debug] No record found. Creating new with ${fieldToUpdate}: ${newValue}`);
        await targetSP.web.lists.getByTitle("User Settings").items.add({
          Title: currentUserEmail?.toLowerCase() || '',
          EmployeeNumber: currentEmployeeNumber,
          [fieldToUpdate]: newValue
        });
        updated = true;
      }

      if (updated) {
        console.log('[Toggle Debug] Toggle updated successfully, updating local state only');
        // Just flip the local state — no API refetch needed
        if (type === 'Birthday') {
          this.setState(prev => ({ showBirthday: !prev.showBirthday }));
        } else {
          this.setState(prev => ({ showAnniversary: !prev.showAnniversary }));
        }
      } else {
        console.error('[Toggle Debug] Failed to update toggle');
      }
    } catch (error) {
      console.error("❌ Toggle error details:", error);
    }
  };

  private updateBirthdayTemplate = async (personId: string, flag: string): Promise<void> => {
    const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
    const item = this.state.items.find(i => i.personId === personId && i.flag === flag);
    if (!item) return;

    const anniversaryTemplateEN = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; background-color: #f9f9f9; padding: 20px;">
      <table align="center" border="0" cellpadding="0" cellspacing="0" width="600" style="background-color: #ffffff; border-radius: 12px; overflow: hidden; border: 1px solid #eeeeee; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        <tr>
          <td align="center" style="padding: 40px 0; background: linear-gradient(135deg, #002F70 0%, #004aaf 100%);">
            <h1 style="color: #ffffff; margin: 0; font-size: 26px; text-transform: uppercase; letter-spacing: 2px;">${this.t('happyWorkAnniversary')}</h1>
          </td>
        </tr>
        <tr>
          <td style="padding: 40px 30px;">
            <p style="font-size: 18px; color: #333333; line-height: 1.6; margin-bottom: 20px;">${this.t('hiTeam')}</p>
            <p style="font-size: 16px; color: #555555; line-height: 1.6;">${this.t('anniversaryMessage1')}</p>
            <p style="font-size: 16px; color: #555555; line-height: 1.6;">${this.t('anniversaryMessage2')}</p>
          </td>
        </tr>
      </table>
    </div>`;

    const birthdayTemplateEN = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; background-color: #f4f4f4; padding: 20px;">
      <table align="center" border="0" cellpadding="0" cellspacing="0" width="600" style="background-color: #ffffff; border-radius: 12px; overflow: hidden; border: 1px solid #dddddd; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        <tr>
          <td align="center" style="padding: 40px 0; background: linear-gradient(135deg, #0078d4 0%, #2b88d8 100%);">
            <h1 style="color: #ffffff; margin: 0; font-size: 28px; text-transform: uppercase; letter-spacing: 2px;">${this.t('happyBirthday')}</h1>
          </td>
        </tr>
        <tr>
          <td style="padding: 40px 30px;">
            <p style="font-size: 18px; color: #333333; line-height: 1.6; margin-bottom: 20px;">${this.t('hiTeam')}</p>
            <p style="font-size: 16px; color: #555555; line-height: 1.6;">${this.t('birthdayMessage1')}</p>
            <p style="font-size: 16px; color: #555555; line-height: 1.6;">${this.t('birthdayMessage2')}</p>
          </td>
        </tr>
      </table>
    </div>`;

    const templateValue = flag === "Birthday" ? birthdayTemplateEN : anniversaryTemplateEN;
    const successMessage = flag === "Birthday" ? this.t('birthdayWishesSent') : this.t('anniversaryWishesSent');

    try {
      const toISODate = (val: string | undefined | null): string | null => {
        if (!val) return null;
        // Convert "YYYY-MM-DD HH:mm:ss.S" or similar to ISO 8601
        const normalized = val.trim().replace(' ', 'T').replace(/\.\d+$/, '') + 'Z';
        const d = new Date(normalized);
        return isNaN(d.getTime()) ? null : d.toISOString();
      };

      const trimmedEmployeeNumber = item.employeeNumber.trim();
      if (!trimmedEmployeeNumber) {
        throw new Error('[TeamCelebrationEmails] Missing employeeNumber for UserId mapping');
      }

      const escapedEmployeeNumber = trimmedEmployeeNumber.replace(/'/g, "''");
      const matchingSettingsItems = await targetSP.web.lists.getByTitle("User Settings").items
        .filter(`EmployeeNumber eq '${escapedEmployeeNumber}'`)
        .select("Id")
        .top(1)();

      if (!matchingSettingsItems.length) {
        throw new Error(`[TeamCelebrationEmails] No User Settings item found for EmployeeNumber: "${trimmedEmployeeNumber}"`);
      }

      const userId = matchingSettingsItems[0].Id as number;

      await targetSP.web.lists.getByTitle("TeamCelebrationEmails").items.add({
        Title: flag === 'Birthday' ? 'Happy Birthday!' : 'Happy Work Anniversary!',
        Name: item.fullNameEng,
        Arabic_Name: item.fullNameArabic,
        Department: item.department,
        Position: item.positionName,
        Birthday: item.flag === 'Birthday' ? toISODate(item.dateOfBirth) : null,
        Anniversary: item.flag === 'Anniversary' ? toISODate(item.dateOfLastHire) : null,
        Flag: item.flag,
        UserId: userId,
        SendWishesEmail: templateValue,
        SendEmail: true
      });
      this.openSuccessDialog(successMessage);
    } catch (err) {
      console.error("❌ Error updating item:", err);
    }
  }

  private detectLanguage(): void {
    const isArabic = this.getIsArabic();

    if (this.state.isArabic !== isArabic) {
      this.setState({ isArabic });
    }
  }

  private renderNoItemsFound(title: string): React.ReactElement {
    return (
      <div className="no-items-found">
        <div className="no-item-container celebration-not-found">
          <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/Information.svg`} alt="" className="not-item-icon" />
          <div className="agenda-title hide-ar" style={{ fontSize: '2rem', fontWeight: '700' }}>{title}</div>
          <div className="agenda-title hide-en" style={{ fontSize: '2rem', fontWeight: '700' }}>{title}</div>
          <div className="no-item-txt hide-ar">
            <span>{this.t('exploreOtherCategories')}</span>
            <span>{this.t('checkBackSoon')}</span>
          </div>
          <div className="no-item-txt hide-en">
            <span>{this.t('exploreOtherCategories')}</span>
            <span>{this.t('checkBackSoon')}</span>
          </div>
        </div>
      </div>
    );
  }

  private getPageNumbers = (currentPage: number, totalPages: number): (number | string)[] => {
    if (totalPages <= 7) {
      // Show all pages if 7 or fewer
      return Array.from({ length: totalPages }, (_, i) => i + 1);
    }

    const pages: (number | string)[] = [];

    // First three pages
    pages.push(1, 2, 3);

    // Dots after first three
    if (currentPage > 5) {
      pages.push('...', '...', '...');
    }

    // Three pages around current (clamped)
    const startPage = Math.max(4, currentPage - 1);
    const endPage = Math.min(totalPages - 3, currentPage + 1);
    for (let i = startPage; i <= endPage; i++) {
      pages.push(i);
    }

    // Dots before last three
    if (currentPage < totalPages - 4) {
      pages.push('...', '...', '...');
    }

    // Last three pages
    if (totalPages > 6) {
      pages.push(totalPages - 2, totalPages - 1, totalPages);
    }

    // Filter consecutive dots - keep only single "..."
    const filteredPages = pages.filter((page, index, self) => {
      if (page !== '...') return true;
      // Keep first occurrence of consecutive dots only
      return !self[index - 1] || self[index - 1] !== '...';
    });

    return filteredPages;
  };

  public render(): React.ReactElement<IDahcTeamCelebrationProps> {
    const customCss = this.props.customCss;
    const { items, loading, canShowToggles, showBirthday, showAnniversary, currentPage, searchValue, isArabic, windowWidth, showDialog, dialogMessage, currentSlide } = this.state;

    const filteredItems = items.filter(item => {
      const searchLower = searchValue.toLowerCase().trim();

      return !searchLower ||
        (item.fullNameEng && item.fullNameEng.toLowerCase().includes(searchLower)) ||
        (item.fullNameArabic && item.fullNameArabic.toLowerCase().includes(searchLower)) ||
        (item.department && item.department.toLowerCase().includes(searchLower));
    });

    const pageSize = this.props.pageSize || 10;
    // In pagination mode: show all combined items from the current API page (birthday + anniversary).
    // In carousel mode: show all returned items (date-filtered to ±3 days).
    const displayItems = filteredItems;

    // totalPages: when server-side pagination is active, use the totalCount fetched once on init.
    // When pagination is disabled, compute from items in hand (carousel logic).
    const totalPages = this.props.enablePagination
      ? Math.max(1, Math.ceil(this.state.totalCount / pageSize))
      : Math.max(1, Math.ceil(filteredItems.length / pageSize));

    const getSlidesToShow = (): number => {
      const width = windowWidth || 1200;
      if (width <= 480) return 1;
      if (width <= 600) return 2;
      if (width <= 768) return 2;
      if (width <= 1024) return 3;
      if (width <= 1200) return 4;
      if (width <= 1600) return 5;
      if (width <= 2768) return 5;
      if (width <= 3024) return 5;
      if (width <= 4200) return 5;
      return 5;
    };

    const currentSlidesToShow = getSlidesToShow(); // Fix: Use responsive slidesToShow for carousel mode too
    const sliderKey = `${isArabic ? 'rtl' : 'ltr'}-${displayItems.length}-slides-${currentSlidesToShow}`;
    const maxSlideIndex = Math.max(displayItems.length - currentSlidesToShow, 0);
    const canMoveBackward = currentSlide > 0;
    const canMoveForward = currentSlide < maxSlideIndex;
    const isPrevDisabled = isArabic ? !canMoveForward : !canMoveBackward;
    const isNextDisabled = isArabic ? !canMoveBackward : !canMoveForward;

    const settings = {
      dots: false,
      infinite: false,
      speed: 500,
      slidesToShow: currentSlidesToShow,
      slidesToScroll: 1,
      rtl: isArabic,
      arrows: false,
      adaptiveHeight: true,
      centerMode: false,
      variableWidth: false,
      draggable: true,
      swipeToSlide: true,
      touchMove: true,
      waitForAnimate: false,
      initialSlide: Math.min(currentSlide, maxSlideIndex),
      afterChange: (slideIndex: number) => this.setState({ currentSlide: slideIndex }),
      responsive: [
        { breakpoint: 3800, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },
        { breakpoint: 3100, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },
        { breakpoint: 2900, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },
        { breakpoint: 2700, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },

        { breakpoint: 2300, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },
        { breakpoint: 2000, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },
        { breakpoint: 1700, settings: { slidesToShow: 5, slidesToScroll: 5, infinite: false } },
        { breakpoint: 1200, settings: { slidesToShow: 4, slidesToScroll: 4, infinite: false } },
        { breakpoint: 1024, settings: { slidesToShow: 3, slidesToScroll: 3, infinite: false } },
        { breakpoint: 600, settings: { slidesToShow: 2, slidesToScroll: 1, infinite: false } },
        { breakpoint: 480, settings: { slidesToShow: 1, slidesToScroll: 1, infinite: false } }
      ]
    };

    const showArrows = !this.props.enablePagination && displayItems.length > currentSlidesToShow;

    return (
      <section className='dahcTeamCelebration' dir={isArabic ? 'rtl' : 'ltr'}>
        <Dialog
          hidden={!showDialog}
          onDismiss={this.closeDialog}
          dialogContentProps={{
            type: DialogType.normal,
            title: '',
            showCloseButton: false
          }}
          className="Popup-celebration"
          modalProps={{ isBlocking: false }}
          styles={{
            main: {
              width: '648px',
              height: '316px',
              maxWidth: '90vw',
              maxHeight: '90vh',
              minHeight: '316px',
              borderRadius: '20px',
              overflow: 'hidden',
              display: 'flex',
              flexDirection: 'column'
            }
          }}
        >
          <div className="d-flex w-100 justify-content-end px-3 pt-3">
            <button
              type="button"
              className="mt-4 btn-close"
              onClick={this.closeDialog}
              aria-label={this.t('close')}
              style={{
                background: "rgba(229, 235, 240, 1)",
                border: "none",
                fontSize: "33px",
                width: "36px",
                height: "36px",
                borderRadius: "100%",
                fontWeight: "bold",
                cursor: "pointer",
                lineHeight: "1",
                color: "rgba(0, 47, 112, 1)",
                opacity: "unset",
              }}
            >
              ×
            </button>
          </div>

          <div style={{
            textAlign: "center",
            alignItems: 'center',
            display: 'flex',
            flexDirection: 'column',
            justifyContent: 'center',
            flexGrow: 1,
            padding: "0 20px 20px 20px",
            overflow: 'hidden'
          }}>
            <svg width="86" height="86" viewBox="0 0 86 86" fill="none">
              <g opacity="0.3">
                <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" strokeWidth="2" />
              </g>
              <g opacity="0.1">
                <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" strokeWidth="2" />
              </g>
              <path d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z" stroke="#32AFFC" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>

            <div className="my-2 success sent" style={{ fontSize: '26px', fontWeight: '700', color: '#002F70' }}>
              {this.t('successfullySent')}
            </div>

            <p style={{ fontSize: 16, color: "#1A4775", fontWeight: '400', margin: 0 }}>
              {dialogMessage}
            </p>

            <button
              style={{
                width: '100px',
                height: '36px',
                marginTop: '20px',
                color: '#002F70',
                fontSize: '14px',
                fontWeight: '400',
                border: '1px solid #002F70',
                backgroundColor: 'white',
                borderRadius: '25px',
                cursor: 'pointer'
              }}
              onClick={this.closeDialog}
            >
              {this.t('done')}
            </button>
          </div>
        </Dialog>

        <div className="section-title justify-content-between d-flex flex-md-row w-100 mt-0">
          <div className="news-header w-100 d-flex flex-column">
            <div className="section-title justify-content-between mt-0">
              <div className="celebration-header">
                <h1 className="hide-ar">{this.t('teamCelebrations')}</h1>
                <h1 className="hide-en">{this.t('teamCelebrations')}</h1>
                <svg width="72" height="2" viewBox="0 0 72 2" fill="none">
                  <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
                </svg>
              </div>
              <div className="celebrate-head">
                <div className="celebrate-title-btn">
                  <div className="celebrate-title hide-ar">
                    {this.t('celebrateYourCommunity')}
                  </div>
                  <div className="celebrate-title hide-en">
                    {this.t('celebrateYourCommunity')}
                  </div>
                </div>
              </div>
            </div>
          </div>
          {this.props.enablePagination ? (
            <SearchComponent
              searchValue={this.state.searchValue}
              onSearchChange={this.handleSearchChange}
              onSearchSubmit={this.handleSearchSubmit}
              isArabic={isArabic}
              searchIconUrl={`${this.baseSiteUrl}/Assets/DubaiHealth/images/search.svg`}
              variant={'default'}
              placeholder={this.t('searchFor') || 'Search...'}
            />
          ) : (
            <div className="Links">
              <a href={this.baseSiteUrl + "/English/SitePages/AllTeamCelebrations.aspx"} style={{ width: 'fit-content' }} className="view-all-btn d-flex align-items-center hide-ar">{this.t('viewAll')}</a>
              <a href={this.baseSiteUrl + `/Arabic/SitePages/AllTeamCelebrations.aspx`} style={{ width: 'fit-content' }} className="view-all-btn d-flex align-items-center hide-en">{this.t('viewAll')}</a>
            </div>
          )}
        </div>

        {customCss && <style dangerouslySetInnerHTML={{ __html: customCss }} />}

        {canShowToggles ? (
          <div className="celebration-toggler d-flex flex-column flex-md-row">
            <div className="toggler d-flex">
              <label className="switch">
                <input
                  type="checkbox"
                  checked={showAnniversary}
                  onChange={() => this.handleToggle('Anniversary')}
                />
                <span className="slider round" />
                {showAnniversary ? (
                  <span className="toggle-label" id="toggleLabelOn">{this.t('toggleOn')}</span>
                ) : (
                  <span className="toggle-label" id="toggleLabelOff">{this.t('toggleOff')}</span>
                )}
              </label>
              <div className="show-birth">{this.t('showWorkAnniversary')}</div>
            </div>

            <div className="toggler d-flex">
              <label className="switch">
                <input
                  type="checkbox"
                  checked={showBirthday}
                  onChange={() => this.handleToggle('Birthday')}
                />
                <span className="slider round" />
                {showBirthday ? (
                  <span className="toggle-label" id="toggleLabelOn">{this.t('toggleOn')}</span>
                ) : (
                  <span className="toggle-label" id="toggleLabelOff">{this.t('toggleOff')}</span>
                )}
              </label>
              <div className="show-birth">{this.t('showBirthdayEveryone')}</div>
            </div>
          </div>
        ) : (
          <div className="toggle-placeholder">
            {/* <div className="loading-toggle">{this.t('loadingItems')}</div> */}
          </div>
        )}

        <div className="custom-row-items-Team-Celebrations mt-5">
          {loading ? (
            <Loader isArabic={isArabic} />
          ) : !this.props.enablePagination && items.length === 0 ? (
            this.renderNoItemsFound(this.t('noTeamCelebrationsFound'))
          ) : !this.props.enablePagination && filteredItems.length === 0 ? (
            this.renderNoItemsFound(this.t('noTeamCelebrationsFound'))
          ) : (
            <div className="celebratements-content">
              {!this.props.enablePagination ? (
                <div className='team-celebration-caroussel-with-arrows' dir={isArabic ? 'rtl' : 'ltr'}>
                  {showArrows && (
                    <button
                      type="button"
                      disabled={isPrevDisabled}
                      className={`event-gallery-arrow event-gallery-arrow--left-cel position-absolute ${styles.arrow}`}
                      onClick={this.handleCarouselPrev}
                      style={{ opacity: isPrevDisabled ? 0.9 : 1, cursor: isPrevDisabled ? 'not-allowed' : 'pointer' }}
                    >
                      <svg width="34" height="35" viewBox="0 0 34 35" fill="none">
                        <rect x="0.5" y="1" width="33" height="33" rx="16.5" fill={isPrevDisabled ? "#E5EBF0" : "white"} stroke={isPrevDisabled ? "#CCD6E0" : "#99ADC2"} />
                        <path d="M20 11.5L14 17.5L20 23.5" stroke={isPrevDisabled ? "#99ADC2" : "#99ADC2"} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                    </button>
                  )}
                  <div className="carousel-wrapper-celebrate position-relative" dir={isArabic ? 'rtl' : 'ltr'}>
                    <Slider ref={this.sliderRef} {...settings} key={sliderKey}>
                      {displayItems.map((item) => this.renderCelebrationCard(item, isArabic))}
                    </Slider>
                  </div>
                  {showArrows && (
                    <button
                      type="button"
                      disabled={isNextDisabled}
                      style={{ right: '2rem', opacity: isNextDisabled ? 0.9 : 1, cursor: isNextDisabled ? 'not-allowed' : 'pointer' }}
                      className={`event-gallery-arrow event-gallery-arrow--right-cel position-absolute ${styles.arrow}`}
                      onClick={this.handleCarouselNext}
                    >
                      <svg width="34" height="35" viewBox="0 0 34 35" fill="none">
                        <rect x="0.5" y="1" width="33" height="33" rx="16.5" fill={isNextDisabled ? "#E5EBF0" : "white"} stroke={isNextDisabled ? "#CCD6E0" : "#1B4778"} />
                        <path d="M14 11.5L20 17.5L14 23.5" stroke={isNextDisabled ? "#99ADC2" : "#1B4778"} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                    </button>
                  )}
                </div>
              ) : (
                <div>
                  <div className="pagination-view-wrapper">
                    {displayItems.length === 0 ? (
                      this.renderNoItemsFound(this.t('noTeamCelebrationsFound'))
                    ) : (
                      <div className="row g-4">
                        {displayItems.map((item) => (
                          <div key={`${item.personId}-${item.flag}`} className="col-12 col-sm-6 col-md-4 col-lg-3">
                            {this.renderCelebrationCard(item, isArabic)}
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                  {totalPages > 1 && (
                    <div className="pagination-controls d-flex justify-content-between align-items-center" style={{ borderTop: "1px solid #CCD6E0", marginTop: "3rem", paddingTop: "2rem" }}>
                      <button className="btn mx-1" disabled={currentPage === 1} onClick={() => this.handlePageChange(currentPage - 1, totalPages)}>
                        <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                          <svg style={{ marginLeft: '8px', transform: 'rotate(-180deg)' }} width="10" height="19" viewBox="0 0 10 19"><path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" /></svg>
                          {this.t('previous')}
                        </div>
                        <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                          {this.t('previous')}
                          <svg style={{ marginRight: '8px', transform: 'rotate(-180deg)' }} width="10" height="19" viewBox="0 0 10 19"><path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" /></svg>
                        </div>
                      </button>

                      <div className="d-flex align-items-center">
                        {this.getPageNumbers(currentPage, totalPages).map((page, index) => (
                          typeof page === 'number' ? (
                            <button
                              key={`page-${page}`}
                              className={`btn pagination-btn mx-1 ${this.state.currentPage === page ? "default-active" : "btn-outline-primary"}`}
                              onClick={() => this.handlePageChange(page, totalPages)}
                            >
                              {this.formatNumber(page)}
                            </button>
                          ) : (
                            <span key={`dots-${index}`} className="mx-2" style={{ color: '#002F70', fontWeight: '700' }}>{page}</span>
                          )
                        ))}
                      </div>

                      <button className="btn mx-1" disabled={currentPage === totalPages} onClick={() => this.handlePageChange(currentPage + 1, totalPages)}>
                        <div className="hide-ar d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                          {this.t('next')}
                          <svg style={{ marginRight: '8px' }} width="10" height="19" viewBox="0 0 10 19"><path d="M1.09524 0.5L0 1.604L7.83333 9.5L0 17.396L1.09524 18.5L9.47619 10.052L10 9.5L9.47619 8.948L1.09524 0.5Z" fill="#002F70" /></svg>
                        </div>
                        <div className="hide-en d-flex align-items-center" style={{ fontSize: '18px', fontWeight: 700, gap: '18px' }}>
                          <svg style={{ marginLeft: '8px' }} width="10" height="19" viewBox="0 0 10 19"><path d="M8.90476 0.5L10 1.604L2.16667 9.5L10 17.396L8.90476 18.5L0.523809 10.052L0 9.5L0.523809 8.948L8.90476 0.5Z" fill="#002F70" /></svg>
                          {this.t('next')}
                        </div>
                      </button>
                    </div>
                  )}
                </div>


              )}
            </div>
          )}
        </div>
      </section>
    );
  }

  private renderCelebrationCard(item: ICelebrationItem, isArabic: boolean): JSX.Element {
    const buttonText = item.flag === "Birthday"
      ? this.t('sendBirthdayWishes')
      : this.t('sendAnniversaryWishes');

    // Format the event date for display
    const eventDateStr = item.flag === 'Birthday'
      ? this.formatDate(item.dateOfBirth)
      : this.formatDate(item.dateOfLastHire);

    // Display the event date with calendar icon
    const eventDateDisplay = (
      <div className="anniversary-date">
        <img src="/sites/Dev-DubaiHealth/assets/DubaiHealth/images/calendar.svg" alt="calendar" />
        <span>{eventDateStr}</span>
      </div>
    );

    return (
      <div key={`${item.personId}-${item.flag}`} style={{ width: 'auto' }} className="celebrate-item-slide">
        <div className={`celebrate-card d-flex flex-column ${styles.celebrationCard}`}>
          <div className="celebration-image">
            <img
              src={this.getEmployeeImageUrl(item.employeeNumber)}
              className="celebrate-img"
              alt={isArabic ? item.fullNameArabic : item.fullNameEng}
              onLoad={this.handleCardImageLoad}
              onError={this.handleImageError}
            />
          </div>
          <p className="celebrate-title">{item.flag === 'Birthday' ? (isArabic ? 'عيد ميلاد سعيد!' : 'Happy Birthday!') : (isArabic ? 'ذكرى عمل سعيدة!' : 'Happy Work Anniversary!')}</p>
          <p className="user-celeb-name">{isArabic ? item.fullNameArabic : item.fullNameEng}</p>
          <div className="department">{this.getFieldValue(item.department)}</div>
          <div className="position">{this.getFieldValue(item.positionName)}</div>
          {eventDateDisplay}
          <a role="button" className={"send-wishes " + item.flag} onClick={() => this.updateBirthdayTemplate(item.personId, item.flag)}>
            {buttonText}
          </a>
        </div>
      </div>
    );
  }
}
