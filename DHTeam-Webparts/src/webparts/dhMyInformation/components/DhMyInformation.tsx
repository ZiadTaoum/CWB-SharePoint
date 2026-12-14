import * as React from "react";
import { IDhMyInformationProps } from "./IDhMyInformationProps";

import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp";
import "@pnp/sp/presets/all";

import styles from "./DhMyInformation.module.scss";

const DhMyInformation: React.FC<IDhMyInformationProps> = ({ context }) => {

  const currentUrl = context.pageContext.web.absoluteUrl;
  const siteCollectionRoot = currentUrl.split("/").slice(0, 5).join("/");

  const englishITUrl = `${siteCollectionRoot}/English/It`;

  const isArabicSite = window.location.href.toLowerCase().includes("/arabic/");

  const sp: SPFI = React.useMemo(() => {
    return spfi(englishITUrl).using(SPFx(context));
  }, [englishITUrl, context]);

  const [info, setInfo] = React.useState<any>(null);

  const cleanHtml = (html: string): string => {
    if (!html) return "";
    return html
      .replace(/<div[^>]*class="ExternalClass[^"]*"[^>]*>/gi, "")
      .replace(/<\/div>/gi, "")
      .replace(/mso-[^:]+:[^;"]+;?/gi, "")
      .replace(/<span[^>]*>\s*<\/span>/gi, "")
      .replace(/class="[^"]*Mso[^"]*"/gi, "")
      .trim();
  };

  React.useEffect(() => {
    loadItem();
  }, []);

  const loadItem = async () => {
    const today = new Date().toISOString();

    try {
      const active = await sp.web.lists
        .getByTitle("My Information")
        .items.select("*")
        .filter(`Show eq 1 and StartDate le '${today}' and EndDate ge '${today}'`)
        .orderBy("StartDate", true)
        .top(1)();

      if (active.length > 0) {
        setInfo(active[0]);
        return;
      }

      const fallback = await sp.web.lists
        .getByTitle("My Information")
        .items.select("*")
        .filter(`Show eq 1`)
        .orderBy("Created", false)
        .top(1)();

      if (fallback.length > 0) {
        setInfo(fallback[0]);
      }

    } catch (err) {
      console.error("List error:", err);
    }
  };

  // ⭐ NO ITEM FOUND BLOCK
  if (info === null) return <div>Loading...</div>;

  if (!info || Object.keys(info).length === 0) {
    return (
      <div className="no-team-found">
        <div className="no-item-container">
          <img
            src={`${siteCollectionRoot}/Assets/DubaiHealth/images/Information.svg`}
            alt=""
            className="not-item-icon"
          />

          <div className="agenda-title hide-ar" style={{ fontSize: "2rem", fontWeight: 700 }}>
            No Members Found
          </div>

          <div className="agenda-title hide-en" style={{ fontSize: "2rem", fontWeight: 700 }}>
            لم يتم العثور على أي عضو
          </div>

          <div className="no-item-txt hide-ar">
            <span>Try exploring other categories above, or</span>
            <span>Check back soon, we’re always adding new experiences.</span>
          </div>

          <div className="no-item-txt hide-en">
            <span>حاول استكشاف الفئات الأخرى أعلاه، أو</span>
            <span>قم بزيارتنا مرة أخرى قريبًا، فنحن نضيف دائمًا تجارب جديدة.</span>
          </div>
        </div>
      </div>
    );
  }

  // ⭐ FINAL IMAGE RESOLVER
  const resolvePhotoUrl = () => {
    if (!info.Photos) return `${siteCollectionRoot}/Assets/DubaiHealth/images/default-thumb.png`;

    let photoObj = null;

    try {
      photoObj = JSON.parse(info.Photos);
    } catch (e) {
      console.error("Invalid Photos JSON:", info.Photos);
      return `${siteCollectionRoot}/Assets/DubaiHealth/images/default-thumb.png`;
    }

    if(photoObj?.type === "thumbnail" && photoObj?.serverRelativeUrl) {
      return `${photoObj.serverRelativeUrl}`;
    }


    if (photoObj?.fileName) {
      return `${siteCollectionRoot}/English/It/Lists/My Information/Attachments/${info.ID}/${photoObj.fileName}`;
    }

    return `${siteCollectionRoot}/Assets/DubaiHealth/images/default-thumb.png`;
  };

  const photoUrl = resolvePhotoUrl();

  // Language fields
  const title = isArabicSite ? info.ArabicTitle : info.Title;
  const position = isArabicSite ? info.ArabicPosition : info.Position;
  const department = isArabicSite ? info.ArabicDepartment : info.Department;

  const aboutMe = cleanHtml(isArabicSite ? info.ArabicAboutMe : info.AboutMe);
  const expertise = cleanHtml(isArabicSite ? info.ArabicExpertise : info.Expertise);
  const thingIEnjoy = cleanHtml(isArabicSite ? info.ArabicThingIEnjoy : info.ThingIEnjoy);

  return (
    <div>
      <div className="news-header w-100 myspace">
        <div>
          <div className="section-title w-100" style={{ marginTop: 0 }}>
            <div className="main-title">
              <h1 className="hide-ar">Digital Champion</h1>
              <h1 className="hide-en">بطل رقمي</h1>
              <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C"></rect>
              </svg>
            </div>
          </div>
        </div>

        <div className="view-all-section">
          <a href={`${context.pageContext.site.absoluteUrl}/English/SitePages/EmployeeDirectory.aspx`} className="view-all-btn d-flex align-items-center hide-ar">
            View All
          </a>
          <a href={`${context.pageContext.site.absoluteUrl}/English/SitePages/EmployeeDirectory.aspx`} className="view-all-btn d-flex align-items-center hide-en">
            عرض الكل
          </a>
        </div>
      </div>
      <div className={`${styles.profileCard} ${isArabicSite ? styles.rtl : ""}`}>

        {/* HEADER */}
        <div className="custom_webpart_header">
        </div>
        <header className={styles.headerBg}>
          <div className={styles.infoTop}>

            {/* ⭐ ARABIC: ICONS → TEXT → IMAGE */}
            {isArabicSite && (
              <>


                <div className={styles.infoTextOnly}>
                  <div className="inf_t">
                    <h1 className={styles.infoTitle} title={title}>{title}</h1>
                  </div>
                  <div className="pos_dep_ic">
                    <div className="pos_dep">
                      <p className={styles.infoPosition} title={position}>{position}</p>
                      <p className={styles.infoDepartment} title={department}>{department}</p>
                    </div>
                    <div className={styles.contactIcons}>
                      {info.Email && (
                        <a href={`mailto:${info.Email}`} className={styles.iconBtn}><svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path
                            d="M4.08203 20.4443C3.53203 20.4443 3.06136 20.2487 2.67003 19.8573C2.27803 19.4653 2.08203 18.9943 2.08203 18.4443V6.44434C2.08203 5.89434 2.27803 5.42367 2.67003 5.03234C3.06136 4.64034 3.53203 4.44434 4.08203 4.44434H20.082C20.632 4.44434 21.103 4.64034 21.495 5.03234C21.8864 5.42367 22.082 5.89434 22.082 6.44434V18.4443C22.082 18.9943 21.8864 19.4653 21.495 19.8573C21.103 20.2487 20.632 20.4443 20.082 20.4443H4.08203ZM12.082 13.4443L4.08203 8.44434V18.4443H20.082V8.44434L12.082 13.4443ZM12.082 11.4443L20.082 6.44434H4.08203L12.082 11.4443ZM4.08203 8.44434V6.44434V18.4443V8.44434Z"
                            fill="white" />
                        </svg></a>)
                      }
                      {info.Mobile && (<a href={`tel:${info.Mobile}`} className={styles.iconBtn}><svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path
                          d="M6.20059 7.04866C6.89659 8.49828 7.84537 9.85693 9.04695 11.0585C10.2485 12.2601 11.6072 13.2089 13.0568 13.9049C13.1815 13.9647 13.2438 13.9947 13.3227 14.0177C13.6031 14.0994 13.9473 14.0407 14.1848 13.8707C14.2516 13.8228 14.3087 13.7657 14.423 13.6514C14.7726 13.3018 14.9475 13.127 15.1232 13.0127C15.7861 12.5817 16.6407 12.5817 17.3036 13.0127C17.4794 13.127 17.6542 13.3018 18.0038 13.6514L18.1986 13.8462C18.7301 14.3777 18.9958 14.6434 19.1402 14.9288C19.4272 15.4963 19.4272 16.1666 19.1402 16.7342C18.9958 17.0195 18.7301 17.2853 18.1986 17.8167L18.041 17.9743C17.5114 18.504 17.2466 18.7688 16.8865 18.971C16.487 19.1955 15.8665 19.3568 15.4083 19.3554C14.9954 19.3542 14.7132 19.2741 14.1487 19.1139C11.1153 18.2529 8.25295 16.6285 5.86497 14.2405C3.47699 11.8525 1.85252 8.99014 0.991548 5.95675C0.831341 5.3923 0.751237 5.11008 0.750009 4.69713C0.748645 4.23891 0.910007 3.61842 1.13443 3.21891C1.33668 2.85888 1.60149 2.59407 2.13111 2.06445L2.28874 1.90681C2.82019 1.37537 3.08591 1.10965 3.37129 0.965303C3.93885 0.678232 4.60912 0.678232 5.17668 0.965302C5.46206 1.10965 5.72778 1.37537 6.25922 1.90681L6.45409 2.10168C6.8037 2.45129 6.9785 2.62609 7.09279 2.80187C7.52378 3.46476 7.52378 4.31934 7.09278 4.98223C6.9785 5.15801 6.8037 5.33281 6.45409 5.68242C6.33978 5.79673 6.28262 5.85388 6.23478 5.9207C6.06477 6.15813 6.00607 6.50239 6.08779 6.78274C6.11079 6.86163 6.14072 6.92397 6.20059 7.04866Z"
                          stroke="white" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
                      </svg>
                      </a>)}

                    </div>
                  </div>


                </div>

                <img src={photoUrl} alt={title} className={styles.profileImg} />
              </>
            )}

            {/* ⭐ ENGLISH: IMAGE → TEXT → ICONS */}
            {!isArabicSite && (
              <>
                <img src={photoUrl} alt={title} className={styles.profileImg} />

                <div className={styles.infoTextOnly}>
                  <div className="inf_t">
                    <h1 className={styles.infoTitle} title={title}>{title}</h1>
                  </div>
                  <div className="pos_dep_ic">
                    <div className="pos_dep">
                      <p className={styles.infoPosition} title={position}>{position}</p>
                      <p className={styles.infoDepartment} title={department}>{department}</p>
                    </div>
                    <div className={styles.contactIcons}>
                      {info.Email && (<a href={`mailto:${info.Email}`} className={styles.iconBtn}><svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path
                          d="M4.08203 20.4443C3.53203 20.4443 3.06136 20.2487 2.67003 19.8573C2.27803 19.4653 2.08203 18.9943 2.08203 18.4443V6.44434C2.08203 5.89434 2.27803 5.42367 2.67003 5.03234C3.06136 4.64034 3.53203 4.44434 4.08203 4.44434H20.082C20.632 4.44434 21.103 4.64034 21.495 5.03234C21.8864 5.42367 22.082 5.89434 22.082 6.44434V18.4443C22.082 18.9943 21.8864 19.4653 21.495 19.8573C21.103 20.2487 20.632 20.4443 20.082 20.4443H4.08203ZM12.082 13.4443L4.08203 8.44434V18.4443H20.082V8.44434L12.082 13.4443ZM12.082 11.4443L20.082 6.44434H4.08203L12.082 11.4443ZM4.08203 8.44434V6.44434V18.4443V8.44434Z"
                          fill="white" />
                      </svg></a>)}
                      {info.Mobile && (
                        <a href={`tel:${info.Mobile}`} className={styles.iconBtn}><svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path
                            d="M6.20059 7.04866C6.89659 8.49828 7.84537 9.85693 9.04695 11.0585C10.2485 12.2601 11.6072 13.2089 13.0568 13.9049C13.1815 13.9647 13.2438 13.9947 13.3227 14.0177C13.6031 14.0994 13.9473 14.0407 14.1848 13.8707C14.2516 13.8228 14.3087 13.7657 14.423 13.6514C14.7726 13.3018 14.9475 13.127 15.1232 13.0127C15.7861 12.5817 16.6407 12.5817 17.3036 13.0127C17.4794 13.127 17.6542 13.3018 18.0038 13.6514L18.1986 13.8462C18.7301 14.3777 18.9958 14.6434 19.1402 14.9288C19.4272 15.4963 19.4272 16.1666 19.1402 16.7342C18.9958 17.0195 18.7301 17.2853 18.1986 17.8167L18.041 17.9743C17.5114 18.504 17.2466 18.7688 16.8865 18.971C16.487 19.1955 15.8665 19.3568 15.4083 19.3554C14.9954 19.3542 14.7132 19.2741 14.1487 19.1139C11.1153 18.2529 8.25295 16.6285 5.86497 14.2405C3.47699 11.8525 1.85252 8.99014 0.991548 5.95675C0.831341 5.3923 0.751237 5.11008 0.750009 4.69713C0.748645 4.23891 0.910007 3.61842 1.13443 3.21891C1.33668 2.85888 1.60149 2.59407 2.13111 2.06445L2.28874 1.90681C2.82019 1.37537 3.08591 1.10965 3.37129 0.965303C3.93885 0.678232 4.60912 0.678232 5.17668 0.965302C5.46206 1.10965 5.72778 1.37537 6.25922 1.90681L6.45409 2.10168C6.8037 2.45129 6.9785 2.62609 7.09279 2.80187C7.52378 3.46476 7.52378 4.31934 7.09278 4.98223C6.9785 5.15801 6.8037 5.33281 6.45409 5.68242C6.33978 5.79673 6.28262 5.85388 6.23478 5.9207C6.06477 6.15813 6.00607 6.50239 6.08779 6.78274C6.11079 6.86163 6.14072 6.92397 6.20059 7.04866Z"
                            stroke="white" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
                        </svg></a>)}
                    </div>
                  </div>


                </div>


              </>
            )}

          </div>
        </header>

        {/* BODY */}
        <section className={styles.bodySection}>

          <div className={styles.sectionBlock}>
            <h2 className={styles.sectionTitle}>
              {isArabicSite ? "عني" : "About Me"}
            </h2>
            <div
              className={styles.trimText}
              title={aboutMe}
              dangerouslySetInnerHTML={{ __html: aboutMe }}
            ></div>
          </div>

          <div className={styles.sectionBlock}>
            <h2 className={styles.sectionTitle}>
              {isArabicSite ? "خبرة" : "Expertise"}
            </h2>
            <div
              className={styles.trimText}
              title={expertise}
              dangerouslySetInnerHTML={{ __html: expertise }}
            ></div>
          </div>

          <div className={styles.sectionBlock}>
            <h2 className={styles.sectionTitle}>
              {isArabicSite ? "الأشياء التي أستمتع بها" : "Things I Enjoy"}
            </h2>
            <div
              className={styles.trimText}
              title={thingIEnjoy}
              dangerouslySetInnerHTML={{ __html: thingIEnjoy }}
            ></div>
          </div>

          <div className={styles.textcenter}>
            <a
              href={`../SitePages/myInfoDetails.aspx?CustomID=${info.ID}`}
              className={styles.viewBtn}
            >
              {isArabicSite ? "عرض الملف الشخصي" : "View Profile"}
            </a>
          </div>

        </section>
      </div>
    </div>
  );
};

export default DhMyInformation;
