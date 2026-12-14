import * as React from "react";
import { useEffect, useState } from "react";
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { IServicesProps } from "./IServicesProps";

interface IServicesItem {
  Id: number;
  English_Title: string;
  English_Description: string;
  ArabicTitle: string;
  ArabicDescription: string;
  URL: { Url: string; Description: string };
  show: boolean;
  Order0: number;
  Is_External: boolean;

}

const Services: React.FC<IServicesProps> = (props) => {
  const [services, setServices] = useState<IServicesItem[]>([]);
  const [isArabic, setIsArabic] = useState(false);

  useEffect(() => {
    const baseUrl = props.context.pageContext.site.absoluteUrl;
    const sp = spfi(`${baseUrl}/English`)
      .using(SPFx({ pageContext: (window as any)._spPageContextInfo }));

    const url = window.location.href.toLowerCase();
    if (url.indexOf("/arabic/") !== -1) {
      setIsArabic(true);
    }

    const loadServices = async () => {
      try {
        const items: IServicesItem[] = await sp.web.lists
          .getByTitle("Services")
          .items.select(
            "Id",
            "English_Title",
            "English_Description",
            "ArabicTitle",
            "ArabicDescription",
            "URL",
            "show",
            "Order0",
            "Is_External"
          )
          .orderBy("Order0", true)();

        setServices(items.filter((item) => item.show));
      } catch (err) {
        console.error("Error loading services: ", err);
      }
    };

    loadServices();
  }, []);

  return (
    <section className={`services-section ${isArabic ? "rtl" : "ltr"}`}>
    <div className="services-header">
      <div className="services-header-titles">
        <span className="services-label">
          {isArabic ? "الخدمات" : "Services"}
        </span>
        <h2 className="services-title">
          {isArabic
            ? "دعم البحث، تعزيز التقدم"
            : "Supporting Research, Empowering Progress"}
        </h2>
      </div>
      <a href="#" className="view-all-btn">
        {isArabic ? "عرض الكل" : "View All"}
        <img
          src="../../Assets/DubaiHealth/images/white-arrow.svg"
          alt=""
          className="-next-arrow-icon"
        />
      </a>
    </div>

    <div className="services-grid">
      {services.map((item) => (
        <div key={item.Id} className="service-card">
          <h3 className="service-title">
            {isArabic ? item.ArabicTitle : item.English_Title}
          </h3>
          <p className="service-description">
            {isArabic ? item.ArabicDescription : item.English_Description}
          </p>
          {item.URL && (
            <a
              href={item.URL.Url}
              target={item.Is_External ? "_blank" : "_self"}
              rel="noopener noreferrer"
              className="service-link"
            >
              {isArabic ? "اذهب إلى الخدمة" : "Go To Service"}
              <img
                src="../../Assets/DubaiHealth/images/blue-next-arrow.svg"
                alt=""
                className="blue-next-arrow-icon"
              />
            </a>
          )}
        </div>
      ))}
    </div>
  </section>
  );
};

export default Services;
