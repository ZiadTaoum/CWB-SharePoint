import * as React from "react";
import { IImageGalleryProps } from "./IImageGalleryProps";
import { getSPForEnglishSite } from "../../../pnpjsConfig";
import { SPFI } from "@pnp/sp";
// @ts-ignore
import FsLightbox from "fslightbox-react";

interface IFile {
  Name: string;
  ServerRelativeUrl: string;
}

interface IImageGalleryState {
  images: IFile[];
  loading: boolean;
  error: string | null;
  lightboxToggler: boolean;
  slideIndex: number;
}

export default class ImageGallery extends React.Component<
  IImageGalleryProps,
  IImageGalleryState
> {
  constructor(props: IImageGalleryProps) {
    super(props);
    this.state = {
      images: [],
      loading: true,
      error: null,
      lightboxToggler: false,
      slideIndex: 1
    };
  }

  // -----------------------------
  // Lifecycle
  // -----------------------------
  public async componentDidMount(): Promise<void> {
    await this.fetchImages();
  }

  public async componentDidUpdate(
    prevProps: IImageGalleryProps
  ): Promise<void> {
    if (
      prevProps.libUrl !== this.props.libUrl ||
      prevProps.spContext !== this.props.spContext
    ) {
      await this.fetchImages();
    }
  }

  // -----------------------------
  // Data Fetch
  // -----------------------------
  private async fetchImages(): Promise<void> {
    try {
      this.setState({ loading: true, error: null });

      let libUrl = this.props.libUrl;

      // 🔹 Resolve library URL from query string if not provided
      if (!libUrl) {
        const params = new URLSearchParams(window.location.search);
        const englishTitle = params.get("English_Title");
        const customId = params.get("CustomID");

        const siteRelativeUrl =
          this.props.spContext.pageContext.site.serverRelativeUrl;
        const englishGalleryPath = `${siteRelativeUrl}/English/EventGalleries`;

        if (customId) {
          try {
            const spEnglish: SPFI = getSPForEnglishSite(
              this.props.spContext
            );

            const folders: any[] = await spEnglish.web
              .getFolderByServerRelativePath("EventGalleries")
              .folders.select(
                "Name",
                "ListItemAllFields/ID",
                "ListItemAllFields/EnglishName"
              )
              .expand("ListItemAllFields")();

            const targetFolder = folders.find(
              (f: any) => f.ListItemAllFields?.ID == customId
            );

            if (targetFolder) {
              libUrl = `${englishGalleryPath}/${targetFolder.Name}`;
            } else if (englishTitle) {
              libUrl = `${englishGalleryPath}/${englishTitle}`;
            }
          } catch (err) {
            if (englishTitle) {
              libUrl = `${englishGalleryPath}/${englishTitle}`;
            }
          }
        } else if (englishTitle) {
          libUrl = `${englishGalleryPath}/${englishTitle}`;
        }
      }

      if (!libUrl) {
        this.setState({
          loading: false,
          error: "No library name or URL provided."
        });
        return;
      }

      // 🔹 Load files
      const spEnglish: SPFI = getSPForEnglishSite(this.props.spContext);

      const files: IFile[] = await spEnglish.web
        .getFolderByServerRelativePath(libUrl)
        .files.select("Name", "ServerRelativeUrl")();

      this.setState({
        images: files || [],
        loading: false,
        error: null
      });
    } catch (err) {
      console.error("❌ ImageGallery fetch error:", err);
      this.setState({
        loading: false,
        error: "Error loading images."
      });
    }
  }

  // -----------------------------
  // Lightbox
  // -----------------------------
  private openLightbox = (index: number): void => {
    this.setState(prevState => ({
      lightboxToggler: !prevState.lightboxToggler,
      slideIndex: index + 1 // FsLightbox is 1-based
    }));
  };

  // -----------------------------
  // Render
  // -----------------------------
  public render(): React.ReactNode {
    const {
      images,
      loading,
      error,
      lightboxToggler,
      slideIndex
    } = this.state;

    // 🔹 Loading
    if (loading) {
      return <p>Loading images...</p>;
    }

    // 🔹 Error
    if (error) {
      return <p style={{ color: "red" }}>{error}</p>;
    }

    // 🔹 No items found
    if (!images.length) {
      return (
        <div
          className="no-items-found"
          style={{
            minHeight: "400px",
            marginTop: "50px",
            display: "flex",
            justifyContent: "center"
          }}
        >
          <div className="no-item-container">
            <img
              src="../../Assets/DubaiHealth/images/Information.svg"
              alt=""
              className="not-item-icon"
            />

            <div
              className="agenda-title hide-ar"
              style={{ fontSize: "2rem", fontWeight: 700 }}
            >
              No Images Found
            </div>

            <div
              className="agenda-title hide-en"
              style={{ fontSize: "2rem", fontWeight: 700 }}
            >
              لا يوجد أي صور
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

    // 🔹 Normal render
    return (
      <div>
        <FsLightbox
          toggler={lightboxToggler}
          sources={images.map(img => img.ServerRelativeUrl)}
          slide={slideIndex}
        />

        <div
          style={{
            display: "grid",
            gridTemplateColumns:
              "repeat(auto-fill, minmax(200px, 1fr))",
            gap: "16px"
          }}
        >
          {images.map((img, index) => (
            <div
              key={img.Name}
              style={{
                border: "1px solid #ddd",
                borderRadius: "8px",
                overflow: "hidden",
                cursor: "pointer"
              }}
              onClick={() => this.openLightbox(index)}
            >
              <img
                src={img.ServerRelativeUrl}
                alt={img.Name}
                style={{
                  width: "100%",
                  height: "170px",
                  display: "block",
                  objectFit: "cover"
                }}
              />
              <p style={{ padding: "8px", textAlign: "center" }}>
                {img.Name}
              </p>
            </div>
          ))}
        </div>
      </div>
    );
  }
}
