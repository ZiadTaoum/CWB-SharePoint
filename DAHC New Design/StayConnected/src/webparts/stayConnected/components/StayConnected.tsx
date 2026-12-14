import * as React from 'react';
import { IStayConnectedProps } from './IStayConnectedProps';
import { SPFI } from '@pnp/sp';
import { getSP } from '../../../pnpjsConfig';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IStayConnectedItem {
  Title: string;
  Description: string;
  Email: string;
  Phone: number;
  Order0: number;
  Show: boolean;
  Image: { Url: string };
  ArabicTitle: string;
  ArabicDescription: string;
}

const StayConnected: React.FC<IStayConnectedProps> = ({ context }) => {
  const [items, setItems] = React.useState<IStayConnectedItem[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [lang, setLang] = React.useState<'en' | 'ar'>('en');

  React.useEffect(() => {
    // Detect page language
    const isArabic = window.location.pathname.toLowerCase().includes('/arabic/');
    setLang(isArabic ? 'ar' : 'en');

    // Always fetch from the English site list
    const currentOrigin = context.pageContext.site.absoluteUrl;
    const siteUrl = `${currentOrigin}/English`;

    const fetchItems = async () => {
      try {
        const sp: SPFI = getSP(context, siteUrl);

        const data: IStayConnectedItem[] = await sp.web.lists
          .getByTitle("StayConnected")
          .items.select(
            "Title",
            "Description",
            "Email",
            "Phone",
            "Order0",
            "Show",
            "Image",
            "ArabicTitle",
            "ArabicDescription"
          )
          .filter("Show eq 1")
          .orderBy("Order0", true)();

        setItems(data);
      } catch (err) {
        console.error("Error fetching StayConnected items", err);
      } finally {
        setLoading(false);
      }
    };

    fetchItems();
  }, [context]);

  if (loading) return <div>Loading...</div>;

  return (
    <div className="stay-connected">
      <div className="section-header">
        <div className='header-titles'>
          <div className="section-title">
            <h1 className="hide-ar section-title-1">HR Department</h1>
            <h1 className="hide-en section-title-1">قسم الموارد البشرية</h1>
            <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
              <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
            </svg>
          </div>
          <div className="d-flex justify-content-between align-items-center" style={{ alignItems: "baseline !important" }}>
            <p className="hide-ar section-title-2">Stay Connected</p>
            <p className="hide-en section-title-2">ابق على اتصال</p>
          </div>
        </div>
        <div className='view-all-section'>
          <a href="../../english/SitePages/AllHrDepatrments.aspx" className="view-all-btn d-flex align-items-center hide-ar">
            View All <img src="../../Assets/DubaiHealth/images/white-arrow.svg" alt="" />
          </a>
          <a href="../../arabic/SitePages/AllHrDepatrments.aspx" className="view-all-btn d-flex align-items-center hide-en">
            عرض الكل <img src="../../Assets/DubaiHealth/images/white-arrow.svg" alt="" />
          </a>
        </div>
      </div>

      <div className='stayConnected-items'>
        {items.map((item, i) => (
          <div key={i} className="stayConnected-card">
            {item.Image?.Url && (
              <div className='stayConnected-img'>
                <img
                  src={item.Image.Url}
                  alt={lang === 'ar' ? item.ArabicTitle : item.Title}
                />
              </div>
            )}
            <div className='stayConnected-body'>
              <div className="stayConnected-title">
                {lang === 'ar' ? item.ArabicTitle : item.Title}
              </div>
              <div className="stayConnected-description">
                {lang === 'ar' ? item.ArabicDescription : item.Description}
              </div>
              <div className="stayConnected-email">
                <img src='../../Assets/DubaiHealth/images/StayConnectedEmail.svg' alt="email"/>
                {item.Email}
              </div>
              <div className="stayConnected-phone">
                <img src='../../Assets/DubaiHealth/images/StayConnectedPhone.svg' alt="phone"/>
                {item.Phone}
              </div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
};

export default StayConnected;
