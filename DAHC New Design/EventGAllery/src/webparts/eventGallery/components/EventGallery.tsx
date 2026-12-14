import * as React from 'react';
import { SPFI } from "@pnp/sp";
import { getSPForEnglishSite } from '../../../pnpjsConfig';
import { IEventGalleryProps } from './IEventGalleryProps';

interface IFolder {
  Name: string;
  FileLeafRef?: string;
  ServerRelativeUrl: string;
  CoverImage?: string;
  ArabicName?: string;
}

const EventGallery: React.FC<IEventGalleryProps> = (props) => {
  const [folders, setFolders] = React.useState<IFolder[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | null>(null);

  React.useEffect(() => {
    const fetchFolders = async () => {
      try {
        const spEnglish: SPFI = getSPForEnglishSite(props.spContext);

        const subFolders: any[] = await spEnglish.web
          .getFolderByServerRelativePath("PhotoGallery")
          .folders
          .expand("ListItemAllFields")
          .select(
            "Name,ServerRelativeUrl,ListItemAllFields/FileLeafRef,ListItemAllFields/Title,ListItemAllFields/ArabicName,ListItemAllFields/CoverImage"
          )();

        const cleanFolders: IFolder[] = (subFolders || [])
          .filter(f => f.Name && !f.Name.startsWith("Forms") && !f.Name.startsWith("_"))
          .map(f => {
            const coverImg = f.ListItemAllFields?.CoverImage;
            return {
              Name: f.Name,
              ServerRelativeUrl: f.ServerRelativeUrl,
              FileLeafRef: f.ListItemAllFields?.FileLeafRef || f.Name,
              ArabicName: f.ListItemAllFields?.ArabicName || f.ListItemAllFields?.FileLeafRef || f.Name,
              CoverImage: typeof coverImg === "string"
                ? coverImg
                : coverImg?.Url || "/sites/DubaiHealth/Assets/DubaiHealth/images/default-thumb.png"
            };
          });

        if (!cleanFolders.length) setError("No valid folders found in PhotoGallery.");
        setFolders(cleanFolders);
      } catch (err) {
        console.error("The Event Gallery component Error is: " + err);
        setError("Error loading gallery.");
      } finally {
        setLoading(false);
      }
    };

    void fetchFolders();
  }, [props.spContext]);

  // Load carousel JS after folders are loaded
  React.useEffect(() => {
    if (folders.length > 0) {
      const script = document.createElement('script');
      script.src = '/sites/DubaiHealth/Assets/DubaiHealth/JS/gallery-caroussel.js?Rev=1.0.0.2';
      script.async = true;
      document.body.appendChild(script);

      return () => {
        document.body.removeChild(script);
      };
    }
  }, [folders]);

  if (loading) return <p>Loading gallery...</p>;
  if (error) return <p style={{ color: "red" }}>{error}</p>;

  return (
    <div className="event-gallery-container">
      <div className="section-title">
        <h1 className="hide-ar">Event Gallery</h1>
        <h1 className="hide-en">معرض الفعاليات</h1>
        <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
          <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
      </div>

      <div className="d-flex justify-content-between align-items-center" style={{ alignItems: "baseline !important" }}>
        <p className="hide-ar">Highlights From The Past</p>
        <p className="hide-en">أبرز الأحداث من الماضي</p>

        {folders.length > 0 && (
          <>
            <a href="/sites/DubaiHealth/english/SitePages/AllEventGalleries.aspx" className="view-all-btn d-flex align-items-center hide-ar">
              View All <img src="/sites/DubaiHealth/Assets/DubaiHealth/images/white-arrow.svg" alt="" />
            </a>
            <a href="/sites/DubaiHealth/arabic/SitePages/AllEventGalleries.aspx" className="view-all-btn d-flex align-items-center hide-en">
              عرض الكل <img src="/sites/DubaiHealth/Assets/DubaiHealth/images/white-arrow.svg" alt="" />
            </a>
          </>
        )}
      </div>

      <div className="event-gallery">
        <button className="event-gallery-arrow event-gallery-arrow--left" id="prevBtn">
          <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#99ADC2" />
            <path d="M20 11.5L14 17.5L20 23.5" stroke="#99ADC2" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>

        <div className="event-gallery-container">
          <div className="event-gallery-track" id="galleryTrack">
            {folders.map((folder, index) => {
              const labelClass = index % 2 === 0
                ? "event-gallery-label--orange"
                : "event-gallery-label--yellow";

              return (
                <div className="item" key={folder.Name}>
                  <div className="event-gallery-wrapper">
                    <a
                      className="event-gallery-card"
                      href={`/sites/DubaiHealth/English/SitePages/Image-G.aspx?CustomID=${encodeURIComponent(folder.FileLeafRef || folder.Name)}
                      &English_Title=${encodeURIComponent(folder.FileLeafRef || folder.Name)}
                      &Parent_Page=AllEventGalleries&Parent_Label=All Event Galleries`}
                    >
                      <img
                        src={folder.CoverImage}
                        alt={folder.FileLeafRef}
                        className="event-gallery-image"
                      />
                      <span className={`event-gallery-label ${labelClass} hide-ar`}>
                        {folder.FileLeafRef}
                      </span>
                      <span className={`event-gallery-label ${labelClass} hide-en`}>
                        {folder.ArabicName}
                      </span>
                    </a>
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        <button className="event-gallery-arrow event-gallery-arrow--right" id="nextBtn">
          <svg width="34" height="35" viewBox="0 0 34 35" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect x="0.5" y="1" width="33" height="33" rx="16.5" stroke="#1B4778" />
            <path d="M14 11.5L20 17.5L14 23.5" stroke="#1B4778" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>
      </div>
    </div>
  );
};

export default EventGallery;
