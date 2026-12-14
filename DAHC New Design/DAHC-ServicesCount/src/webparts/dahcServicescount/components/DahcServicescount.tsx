import * as React from 'react';
import { IDahcServicescountProps } from './IDahcServicescountProps';
// 1. Updated Interface to match your new JSON
interface IServiceCounts {
  openIncidentCount: string;
  closeIncidentCount: string;
  openServiceReqCount: string;
  closeServiceReqCount: string;
}

interface IDahcServicesCountState {
  counts: IServiceCounts | null;
  loading: boolean;
  isArabic: boolean;
  token: string;
  tokenUrl: string;
  baseUrl: string;
  client_secret: string;
  client_id: string;
  ocp: string;
  c1: number;
  c2: number;
  c3: number;
  c4: number;
}

export const baseUrlStg = "https://apim-intranetsp-stag.dahc.ae/sharepoint";
export const tokenStg = "https://apim-intranetsp-stag.dahc.ae/oauth";

export const baseUrlDev = "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/sharepoint";
export const tokenDev = "https://az-apimgmtsp-entapp-nonprod-uaen-01.azure-api.net/oauth";

export const tokenLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/oauth';
export const baseURLLive = 'https://az-apim-intranetsp-entapp-prod-uaen-02.azure-api.net/sharepoint';

export default class DahcServicesCount extends React.Component<IDahcServicescountProps, IDahcServicesCountState> {

  constructor(props: IDahcServicescountProps) {
    super(props);
    const currentUrl = window.location.href.toLowerCase();
    const isArabic = currentUrl.indexOf('/ar/') !== -1 ||
      currentUrl.indexOf('/arabic/') !== -1;

    this.state = {
      counts: null,
      loading: true,
      isArabic: isArabic,
      c1: 0,
      token: "",
      tokenUrl: '',
      baseUrl: '',
      client_id: '',
      client_secret: '',
      ocp: '',
      c2: 0,
      c3: 0,
      c4: 0
    };
  }

  async componentDidMount() {
    // Ensure environment variables are set before calling getToken
    await new Promise(resolve => {
      this.checkEnvironment();
      const checkInterval = setInterval(() => {
        if (this.state.tokenUrl && this.state.baseUrl && this.state.client_id && this.state.client_secret && this.state.ocp) {
          clearInterval(checkInterval);
          resolve(null);
        }
      }, 10);
    });
    this.getToken()
      .then(token => this.getCounts(token))
      .catch(err => console.error("Error in initialization:", err));
  }
  private checkEnvironment(): void {
    const url = window.location.href.toLowerCase();
    const isDev = url.indexOf('dev-') !== -1;
    const isUAT = url.indexOf("uat-") !== -1;

    const bb = isDev ? baseUrlDev :  isUAT ? baseUrlStg : baseURLLive;
    const tu = isDev ? tokenDev : isUAT ? tokenStg : tokenLive;
    const ocpT = isDev ? '63a246b5c8b9414e8f24061386423831' :isUAT ? '2d1bd39f7be84baeb653d59f18d77c93': '0deea9464ef5478a88e2464eafd54939';
    const client_it = isDev ? 'bcd51898-f03f-469c-bfa0-e517d83e3ab6' :isUAT ? 'ad23a147-5efb-4ecd-9c04-b4b7144719d3': '1488b525-e132-410e-883a-0d02cb63fa09';
    const client_s = isDev ? 'KIEzIPxSIbuovBlS1qQuDDbsnz2KQVcTASqtAeOPw3o' :isUAT ? 'HLKGuM90fNyRBUt3tTbM-zmhaHvpnywWukPtqS0Db6Y': 's5eXPF82/ddtEqh8WYliS0Ek5+dhSSuMUrIe4H1LCNI=';
    this.setState({ baseUrl: bb, tokenUrl: tu, client_id: client_it, client_secret: client_s, ocp: ocpT });
  }


  // --------------------------------------------------------------------
  // 🔥 API CALL: Get Service Counts
  // --------------------------------------------------------------------
  private async getCounts(token: string): Promise<void> {
    const apiUrl = `${this.state.baseUrl}/api/v1/ivanti/counts`;

    try {
      const res = await fetch(apiUrl, {
        headers: {
          Authorization: token,
          "Ocp-Apim-Subscription-Key": this.state.ocp
        }
      });

      if (!res.ok) throw new Error("Failed to fetch counts");

      const data = await res.json();

      // Extract the first object from the result array
      const counts = data.result && data.result.length > 0 ? data.result[0] : null;

      this.setState(
        { counts, loading: false },
        () => this.startCounters(counts!)
      );

    } catch (err) {
      console.error(err);
      this.setState({ loading: false, counts: null });
    }
  }
  private startCounters(counts: IServiceCounts) {
    this.animateCounter(Number(counts.openServiceReqCount), "c1");
    this.animateCounter(Number(counts.closeServiceReqCount), "c2");
    this.animateCounter(Number(counts.openIncidentCount), "c3");
    this.animateCounter(Number(counts.closeIncidentCount), "c4");
  }

  private animateCounter(
    target: number,
    key: "c1" | "c2" | "c3" | "c4",
    duration = 5000
  ) {
    let start = 0;
    const increment = Math.ceil(target / (duration / 10));

    const timer = setInterval(() => {
      start += increment;

      if (start >= target) {
        start = target;
        clearInterval(timer);
      }

      this.setState({ [key]: start } as unknown as Pick<IDahcServicesCountState, keyof IDahcServicesCountState>);
    }, 10);
  }


  private async getToken(): Promise<string> {
    try {
      const url = `${this.state.tokenUrl}/connect/token`;
      const body = new URLSearchParams();
      body.append('grant_type', 'client_credentials');
      body.append('client_id', this.state.client_id);
      body.append('client_secret', this.state.client_secret);
      body.append('scope', 'sharepoint_api sharepoint:read sharepoint:write');

      const res = await fetch(url, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
          'Ocp-Apim-Subscription-Key': this.state.ocp
        },
        body: body.toString()
      });

      if (!res.ok) {
        const errTxt = await res.text();
        throw new Error(errTxt);
      }

      const data = await res.json();
      const token = data.access_token;
      if (!token) {
        throw new Error('Token missing from response');
      }

      return `Bearer ${token}`;
    } catch (err) {
      // await this.submitError(err);
      throw err;
    }
  }
  private t = (en: string, ar: string) => {
    return this.state.isArabic ? ar : en;
  };

  private n = (value: string | number) => {
    // Keep numbers in English digits on Arabic pages
    return value.toString();
  };

  public render(): React.ReactElement<IDahcServicescountProps> {
    const { loading } = this.state;


    var baseURL = this.props.context.pageContext.web.absoluteUrl.toLocaleLowerCase().split('/english')[0].split('/arabic')[0];

    // Default values if data hasn't loaded yet
    // const data = counts || {
    //   openServiceReqCount: "0",
    //   closeServiceReqCount: "0",
    //   openIncidentCount: "0",
    //   closeIncidentCount: "0"
    // };

    return (
      <section >
        {/* Header Section */}
        <div className="news-header">
          <div className="d-flex justify-content-between main-title w-100">
            <div className="d-flex align-items-center" style={{ gap: "12px" }}>
              <h1>{this.t("Service Request / Incidents", "طلبات الخدمة / الحوادث")}</h1>
              <svg width="72" height="2" viewBox="0 0 72 2" fill="none"
                xmlns="http://www.w3.org/2000/svg">
                <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C"></rect>
              </svg>
            </div>
            <div className="service-note">{this.t("Last 30 Days", "آخر 30 يومًا")}</div>
          </div>

          {/* <div className="section-title w-100" style={{ marginTop: '0px' }}>
            <div className="main-title">
              <h1>
                {this.t("Service Request / Incidents", "طلبات الخدمة / الحوادث")}
              </h1>
              <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
              </svg>
            </div>
            <div className="events-header d-flex justify-content-between w-100 align-items-start">
              <p>
                {this.t("Current Week", "الأسبوع الحالي")}
              </p>
            </div>
          </div> */}
        </div>


        {/* Data Cards Section */}
        <div className="py-4 px-5 Ivanti_data_container" id="ivanti_data" style={{ background: '#002f70', borderRadius: '16px' }}>
          <div className="row g-4 py-5 row-cols-1 row-cols-lg-4 text-center">

            {/* Open Service Request */}
            <div className="feature col col_pb_mobile">
              <div className="feature-icon d-inline-flex align-items-center justify-content-center fs-2 mb-3">
                <img src={`${baseURL}/Assets/DubaiHealth/images/data_icon.svg`} />
              </div>
              <h3 className="fs-1 fw-bold py-5" style={{ color: '#DBFFE4' }}>
                {loading ? "..." : this.n(this.state.c1)}
              </h3>

              <h5 className="fs-2 text-white fw-semibold">
                {this.t("Open Service Request", "طلبات الخدمة المفتوحة")}
              </h5>
            </div>

            {/* Closed Service Request */}
            <div className="feature col col_pb_mobile">
              <div className="feature-icon d-inline-flex align-items-center justify-content-center fs-2 mb-3">
                <img src={`${baseURL}/Assets/DubaiHealth/images/data_icon.svg`} />
              </div>
              <h3 className="fs-1 fw-bold py-5" style={{ color: '#DBFFE4' }}>
                {loading ? "..." : this.n(this.state.c2)}

              </h3>
              <h5 className="fs-2 text-white fw-semibold">
                {this.t("Closed Service Request", "طلبات الخدمة المغلقة")}
              </h5>
            </div>

            {/* Open Incidents */}
            <div className="feature col col_pb_mobile">
              <div className="feature-icon d-inline-flex align-items-center justify-content-center fs-2 mb-3">
                <img src={`${baseURL}/Assets/DubaiHealth/images/data_icon.svg`} />
              </div>
              <h3 className="fs-1 fw-bold py-5" style={{ color: '#DBFFE4' }}>
                {loading ? "..." : this.n(this.state.c3)}
              </h3>

              <h5 className="fs-2 text-white fw-semibold">
                {this.t("Open Incidents", "الحوادث المفتوحة")}
              </h5>
            </div>

            {/* Closed Incidents */}
            <div className="feature col col_pb_mobile">
              <div className="feature-icon d-inline-flex align-items-center justify-content-center fs-2 mb-3">
                <img src={`${baseURL}/Assets/DubaiHealth/images/data_icon.svg`} />
              </div>
              <h3 className="fs-1 fw-bold py-5" style={{ color: '#DBFFE4' }}>
                {loading ? "..." : this.n(this.state.c4)}
              </h3>

              <h5 className="fs-2 text-white fw-semibold">
                {this.t("Closed Incidents", "الحوادث المغلقة")}
              </h5>

            </div>

          </div>
        </div>
      </section>
    );
  }
}