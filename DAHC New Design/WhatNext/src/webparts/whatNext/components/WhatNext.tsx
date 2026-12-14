import * as React from 'react';
import { IWhatNextProps } from './IWhatNextProps';
import { SPFI } from '@pnp/sp';
import { getSP } from '../../../pnpjsConfig';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IWhatNextItem {
  Title: string;
  ArabicTitle: string;
  Description: string;
  ArabicDescription: string;
  Image: { Url: string };
  Order0: number;
  Show: boolean;
  Position: string;
}

const WhatNext: React.FC<IWhatNextProps> = ({ context }) => {
  const [mainItem, setMainItem] = React.useState<IWhatNextItem | null>(null);
  const [listItems, setListItems] = React.useState<IWhatNextItem[]>([]);
  const [buttonUrl, setButtonUrl] = React.useState<string>('');
  const [lang, setLang] = React.useState<'en' | 'ar'>('en');
  const [loading, setLoading] = React.useState<boolean>(true);

  React.useEffect(() => {
    const isArabic = window.location.pathname.toLowerCase().includes('/arabic/');
    setLang(isArabic ? 'ar' : 'en');

    const loadData = async () => {
      if (!context) return;

      try {
        // Always fetch from English site URL
        const siteUrl = `${context.pageContext.site.absoluteUrl}/English`;
        const spSite: SPFI = getSP(context, siteUrl);

        // ✅ Fetch WhatNext items
        const items: IWhatNextItem[] = await spSite.web.lists
          .getByTitle("WhatNext")
          .items.select("Title,ArabicTitle,Description,ArabicDescription,Image,Order0,Show,Position")
          .filter("Show eq 1")
          .orderBy("Order0", true)();

        setMainItem(items.find(i => i.Position === "Main") || null);
        setListItems(items.filter(i => i.Position === "List").slice(0, 3));

        // Fetch button URL from SiteSettings list
        const settings = await spSite.web.lists.getByTitle("SiteSettings").items.select("Key,Value")();
        const policy = settings.find((s: any) => s.Key === "ENPolicyDocumentURL");
        if (policy) setButtonUrl(policy.Value);

      } catch (err) {
        console.error("Error loading WhatNext:", err);
      } finally {
        setLoading(false);
      }
    };

    loadData();
  }, [context]);

  if (loading) return <div>Loading...</div>;

  return (
    <div className="whatNext">
      <div className="section-header">
        <div className="header-titles">
          <div className="section-title">
            <h1 className='section-title-1'>{lang === 'ar' ? 'على متن الطائرة' : 'On Boarding'}</h1>
            <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
              <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
            </svg>
          </div>
          <div className='d-flex justify-content-between align-items-center'>
            <p className="section-title-2">{lang === 'ar' ? 'ماذا بعد؟' : "What’s Next?"}</p>
          </div>
        </div>
      </div>

      <div className="whatNext-Body">
        <div className="WN-left">
          {listItems.map((item, i) => (
            <div key={i} className="WN-left-item">
              {item.Image?.Url && (
                <div className='WN-Left-icons'>
                  <img src={item.Image.Url} alt={lang === 'ar' ? item.ArabicTitle : item.Title} />
                </div>
              )}
              <div className='WN-left-txt'>
                <span>{lang === 'ar' ? item.ArabicTitle : item.Title}</span>
                <p>{lang === 'ar' ? item.ArabicDescription : item.Description}</p>
              </div>
            </div>
          ))}
        </div>

        <div className="WN-right">
          <div className='WN-right-texts'>
          {mainItem && (
            <div className='right-container'>
              <span className="WN-right-title">{lang === 'ar' ? mainItem.ArabicTitle : mainItem.Title}</span>
              <p className="WN-right-desc">{lang === 'ar' ? mainItem.ArabicDescription : mainItem.Description}</p>
            </div>
          )}
          <div className='policies'>{lang==='ar' ? "السياسات" : "policies"}</div>
          </div>
          {buttonUrl && (
            <a href={buttonUrl} target="_blank" rel="noopener noreferrer" className="WN-browse">
              {lang === 'ar' ? 'استعرض المكتبة' : 'Browse Library'}
              <img src="../../Assets/DubaiHealth/images/white-arrow.svg" />
            </a>
          )}
        </div>
      </div>
    </div>
  );
};

export default WhatNext;
