import * as React from 'react';
import type { IMyInformationProps } from './IMyInformationProps';
import { ResponseType } from '@microsoft/microsoft-graph-client';
import { SPFI, spfi, SPFx } from '@pnp/sp';
import { ERROR_MAP } from './errors';
import "@pnp/sp/presets/all";
interface IMyInformationState {
  profileImageUrl: string;
  userName: string;
  employeeId: string; // Added to store dynamic ID
  isArabic: boolean;
  showLeaveRequestBtn: boolean;
  loading: boolean;
  token?: string;
  tokenUrl: string;
  client_secret: string;
  ocp: string;
  client_id: string;
  baseUrl: string;
}
export const baseUrlStg =
  "https://apim-intranetsp-stag.dahc.ae/sharepoint";

export const baseUrlDev =
  "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint";
export const tokenDev =
  "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/oauth";

export const tokenStg =
  "https://apim-intranetsp-stag.dahc.ae/oauth";
// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }): JSX.Element => (
  <div className="loaderContainer">
    <div className="loader" />
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

const translations = {
  en: {
    myInformation: "My Information",
    remainingLeaveDays: "remaining leave days",
    checkIn: "Check-In",
    checkOut: "Check-Out",
    checkInBtn: "Check in",
    checkOutBtn: "Check out",
    leaveRequestBtn: "Leave Request",
    employeeId: "1234567890",
  },
  ar: {
    myInformation: "معلوماتي",
    remainingLeaveDays: "أيام الإجازة المتبقية",
    checkIn: "تسجيل الدخول",
    checkOut: "تسجيل الخروج",
    checkInBtn: "تسجيل الدخول",
    checkOutBtn: "تسجيل الخروج",
    leaveRequestBtn: "طلب إجازة",
    employeeId: "1234567890",
  }
};
export const baseUrl =
  "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint";

interface IEnvironmentConfig {
  baseUrl: string;
  tokenUrl: string;
  client_id: string;
  client_secret: string;
  ocp: string;
}

const DEFAULT_ENVIRONMENT_CONFIG: IEnvironmentConfig = {
  baseUrl: baseUrlStg,
  tokenUrl: tokenStg,
  client_id: 'ad23a147-5efb-4ecd-9c04-b4b7144719d3',
  client_secret: 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y',
  ocp: '2d1bd39f7be84baeb653d59f18d77c93'
};

export default class MyInformation extends React.Component<IMyInformationProps, IMyInformationState> {
  constructor(props: IMyInformationProps) {
    super(props);

    const href = this.currentHref;
    const isArabic = href.includes("/arabic") || href.includes("/ar");
    const environmentConfig = this.getEnvironmentConfig();
    this.state = {
      profileImageUrl: '',
      userName: '',
      isArabic,
      showLeaveRequestBtn: true,
      loading: true,
      client_id: environmentConfig.client_id,
      ocp: environmentConfig.ocp,
      client_secret: environmentConfig.client_secret,
      tokenUrl: environmentConfig.tokenUrl,
      baseUrl: environmentConfig.baseUrl,
      employeeId: '',
    };
  }

  private get currentHref(): string {
    return (typeof window !== 'undefined' && window.location && window.location.href)
      ? window.location.href.toLowerCase()
      : '';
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
  private getEnvironmentConfig(): IEnvironmentConfig {
    try {
      const url = this.currentHref;
      const isDev = url.includes('dev');
      const bb = isDev ? baseUrlDev : baseUrlStg;
      const tu = isDev ? tokenDev : tokenStg;
      const ocpT = isDev ? '63a246b5c8b9414e8f24061386423831' : '2d1bd39f7be84baeb653d59f18d77c93';
      const client_it = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' : 'ad23a147-5efb-4ecd-9c04-b4b7144719d3';
      const client_s = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' : 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y';

      return {
        baseUrl: bb,
        tokenUrl: tu,
        client_id: client_it,
        client_secret: client_s,
        ocp: ocpT
      };
    } catch (err) {
      console.warn('[MyInformation] Failed to resolve environment config. Falling back to staging config.', err);
      return DEFAULT_ENVIRONMENT_CONFIG;
    }
  }
  private async getGRPProfile(token: string): Promise<void> {
    // Use the current user's email dynamically from context
    const userEmail = this.props.context.pageContext.user.email;
    // const userEmail = 'asBinBrek@dubaihealth.ae';
    const apiUrl = `${this.state.baseUrl}/api/v1/grp/employee/profile/${userEmail}`;
    console.log('Auth Token [MI] ,', token)
    try {
      const res = await fetch(`${apiUrl}`, {
        headers: {
          Authorization: token,
          "Ocp-Apim-Subscription-Key": this.state.ocp
        }
      });


      if (!res.ok) throw new Error("Failed to fetch GRP profile");

      const data = await res.json();

      // Based on your JSON sample: data.result is an array
      if (data.isSuccess && data.result && data.result.length > 0) {
        const profile = data.result[0];

        this.setState({
          userName: this.state.isArabic ? profile.fullNameArabic : profile.fullNameEng,
          employeeId: profile.employeeNumber,
          loading: false
        });
      } else {
        throw new Error("Profile not found in response");
      }
    } catch (err) {
      await this.submitError(err);
      this.setState({ loading: false });
    }
  }
  public async componentDidMount(): Promise<void> {
    try {
      const token = await this.getToken();
      this.setState({ token });

      await this.getGRPProfile(token);

      const client = await this.props.context.msGraphClientFactory.getClient("3");
      const blob = await client.api("/me/photo/$value").responseType(ResponseType.BLOB).get();
      const imageUrl = URL.createObjectURL(blob);
      this.setState({ profileImageUrl: imageUrl });

    } catch (e) {
      this.setState({
        profileImageUrl: `${this.baseSiteUrl}/Assets/DubaiHealth/images/Profile_Placeholder.webp`,
        loading: false
      });
      await this.submitError(e);
    }
  }
  // private formatDate(date: Date, isArabic: boolean): string {
  //   if (isArabic) {
  //     // Short Arabic month names
  //     const monthsShort = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];

  //     const m = monthsShort[date.getMonth()];

  //     // Arabic numerals
  //     const nf = new Intl.NumberFormat("ar-EG-u-nu-arab");
  //     // Year formatter without grouping separators
  //     const nfYear = new Intl.NumberFormat("ar-EG-u-nu-arab", { useGrouping: false });

  //     const dd = nf.format(date.getDate()).padStart(2, "٠");
  //     const yyyy = nfYear.format(date.getFullYear());
  //     const hh = nf.format(date.getHours()).padStart(2, "٠");
  //     const mm = nf.format(date.getMinutes()).padStart(2, "٠");

  //     // Arabic format: ٠٢ أغسطس ٢٠٢٥ ١٤ : ٣٠
  //     return `${dd} ${m} ${yyyy} ${hh} : ${mm}`;
  //   }

  //   // English: 02 Aug 2025 14:30
  //   const day = date.getDate().toString().padStart(2, "0");
  //   const month = date.toLocaleDateString("en-US", { month: "short" });
  //   const year = date.getFullYear();
  //   const hours = date.getHours().toString().padStart(2, "0");
  //   const minutes = date.getMinutes().toString().padStart(2, "0");

  //   return `${day} ${month} ${year} ${hours}:${minutes}`;
  // }
  private getParentEnglishUrl(currentUrl: string): string {
    // Try to use SharePoint context first (most reliable)
    const ctx = this.props.context?.pageContext;
    if (ctx && ctx.web && ctx.web.absoluteUrl) {
      const webUrl = ctx.web.absoluteUrl;
      try {
        const url = new URL(webUrl);
        const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

        // Find the index of 'English' or 'Arabic' in the path
        const langIndex = pathSegments.findIndex(seg =>
          seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
        );

        if (langIndex !== -1) {
          // Replace the language segment with 'English' and keep everything after
          const englishSegments = [...pathSegments];
          englishSegments[langIndex] = 'English';
          return `${url.origin}/${englishSegments.join('/')}`;
        } else {
          // No language segment found, append /English
          return `${url.origin}/${pathSegments.join('/')}/English`;
        }
      } catch (e) {
        console.warn("getParentEnglishUrl: Error parsing web URL:", e);
      }
    }

    // Fallback: parse from provided URL
    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex !== -1) {
        // Replace the language segment with 'English' and keep everything after
        const englishSegments = [...pathSegments];
        englishSegments[langIndex] = 'English';
        return `${url.origin}/${englishSegments.join('/')}`;
      } else {
        // No language segment found, append /English
        return `${url.origin}/${pathSegments.join('/')}/English`;
      }
    } catch (e) {
      console.warn("getParentEnglishUrl: Error parsing URL:", e);
      // Final fallback: replace /Arabic with /English
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }
  private async submitError(err: unknown): Promise<void> {
    const { context } = this.props;
    const siteRoot = this.getParentEnglishUrl(window.location.href);
    console.log("🧭 siteRoot used for SPFI:", siteRoot);

    const targetSP: SPFI = spfi(siteRoot).using(SPFx(context));

    try {
      const error = err as { status?: string | number; code?: string | number; stack?: string };
      const errorCode = String(error.status || error.code || "999");
      const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

      console.error(`[${errorCode}] ${errorInfo.en}`, err);

      await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
        Title: `Error ${errorCode}`,
        LogType: "Error",
        WebPartName: "MyInformation",
        Message: errorInfo.en,
        ArabicMessage: errorInfo.ar,
        StackTrace: error.stack || "No stack trace",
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
      console.log(`${url.origin}${basePath}`)
      // Return origin + basePath
      return `${url.origin}${basePath}`;
    } catch (error) {
      console.error('[baseSiteUrl] Error parsing URL:', error);

      // Fallback: manually strip /English or /Arabic and everything after
      // We use regex to strip case-insensitive
      return currentUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
    }
  }

  // private formatNumber(n: number, isArabic: boolean): string {
  //   const locale = isArabic ? "ar-EG-u-nu-arab" : "en-US";
  //   return new Intl.NumberFormat(locale).format(n);
  // }

  public render(): React.ReactElement<IMyInformationProps> {
    const { isArabic, userName, profileImageUrl, showLeaveRequestBtn, loading } = this.state;
    const { leaverRequestUrl } = this.props;
    const t = isArabic ? translations.ar : translations.en;
    const leaveUrl = (leaverRequestUrl && leaverRequestUrl.trim()) || "https://grp.dubai.gov.ae/";

    if (loading) {
      return <Loader isArabic={isArabic} />;
    }

    // Real current date/time
    // const now = new Date();
    // const checkInDate = this.formatDate(now, isArabic);
    // const checkOutDate = this.formatDate(now, isArabic);

    return (





      <div className="myInformation" dir={isArabic ? "rtl" : "ltr"}>
        <div className="first-section-infp pt-4">
          <div className="header-info">
            <div className="header-info-title">
              <div className="title">
                {t.myInformation}
              </div>
            </div>
            <div className="header-info-body">
              <div className="user-info">
                <img
                  src={profileImageUrl || `${this.baseSiteUrl}/Assets/DubaiHealth/images/Profile_Placeholder.webp`}

                  className="profile"
                  alt="profile"
                  style={{ width: 120, height: 120, borderRadius: '50%' }}
                />
              </div>
              <div className="info-data-body">
                <div className="info-title">
                  {userName || 'User'}
                </div>
                <div className="info-number">
                  {/* Use the dynamic ID from API, fallback to translation if empty */}
                  {this.state.employeeId || t.employeeId}
                </div>
              </div>
            </div>
          </div>
        </div>

        <div className=" second-section-info">
          <div className="check-in-out">
            <div className="check-status-group">
              <div className="check-status">
                <div className="text-checkin">
                  <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/clock.svg`} alt="check-in" />
                  <span>{t.checkIn}</span>
                </div>
                {/* <div className="checkin-value">
                  {checkInDate}
                </div> */}
                <div className="checkin-value">
                  -
                </div>
              </div>
              <div className="check-status">
                <div className="text-checkin">
                  <img src={`${this.baseSiteUrl}/Assets/DubaiHealth/images/clock.svg`} alt="check-out" />
                  <span>{t.checkOut}</span>
                </div>
                {/* <div className="checkin-value">
                  {checkOutDate}
                </div> */}
                <div className="checkin-value">
                  -
                </div>
              </div>
            </div>
            {showLeaveRequestBtn && (
              <div className="leave-btn">
                <a
                  className="btn leave-request"
                  href={leaveUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  aria-label={t.leaveRequestBtn}
                >
                  {t.leaveRequestBtn}
                </a>
              </div>
            )}
          </div>
        </div>
      </div>




    );
  }
}
