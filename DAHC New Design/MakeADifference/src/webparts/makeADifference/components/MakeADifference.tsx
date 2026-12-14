import * as React from 'react';
import type { IMakeADifferenceProps } from './IMakeADifferenceProps';

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

interface IMakeADifferenceState {
  loading: boolean;
}

export default class MakeADifference extends React.Component<IMakeADifferenceProps, IMakeADifferenceState> {
  private isArabic: boolean;

  constructor(props: IMakeADifferenceProps) {
    super(props);
    this.isArabic = document.documentElement.lang === 'ar';
    this.state = { loading: true };
  }

  public componentDidMount(): void {
    this.setState({ loading: false });
  }

  /** Getter to calculate base site URL without needing props */
  private get baseSiteUrl(): string {
    const currentUrl = window.location.href;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);

      // Find index of 'English' or 'Arabic'
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      // If found, slice everything before that
      const baseSegments =
        langIndex !== -1 ? pathSegments.slice(0, langIndex) : pathSegments;

      return `${url.origin}/${baseSegments.join('/')}`;
    } catch (error) {
      console.error('[MakeADifference] Error parsing baseSiteUrl:', error);
      // fallback: strip manually
      return currentUrl
        .replace(/\/Arabic(\/|$)/i, '')
        .replace(/\/English(\/|$)/i, '');
    }
  }

  public render(): React.ReactElement<IMakeADifferenceProps> {
    const { loading } = this.state;

    if (loading) {
      return <Loader isArabic={this.isArabic} />;
    }

    const {
      donationUrl,
      buttonLabelEn = 'Donate',
      buttonLabelAr = 'تبرع'
    } = this.props;

    // STATIC title/description
    const titleEn = 'Make a Difference';
    const titleAr = 'أحدث فرقاً';
    const descriptionEn = `Support our mission to provide better healthcare for everyone.
Your donation helps fund treatment, research, and health programs across Dubai.`;
    const descriptionAr = `ادعم مهمتنا لتقديم رعاية صحية أفضل للجميع.
تساهم تبرعاتك في تمويل العلاج والبحث والبرامج الصحية في جميع أنحاء دبي.`;

    const title = this.isArabic ? titleAr : titleEn;
    const description = this.isArabic ? descriptionAr : descriptionEn;
    const btnLabel = this.isArabic ? buttonLabelAr : buttonLabelEn;

    const iconPath = `${this.baseSiteUrl}/Assets/DubaiHealth/images/Giving.svg`;

    return (
      <div className="make-a-difference-container">
        <div className="make-a-difference">
          <img src={iconPath} alt="Giving" className="giving-icon" />
          <h2>{title}</h2>
          <p>
            {description.split('\n').map((line, i) => (
              <React.Fragment key={i}>
                {line}
                <br />
              </React.Fragment>
            ))}
          </p>

          {donationUrl ? (
            <a
              className="donate-btn"
              href={donationUrl}
              target="_blank"
              rel="noopener noreferrer"
              aria-label={btnLabel}
            >
              {btnLabel}
            </a>
          ) : (
            <button
              className="donate-btn"
              disabled
              title={this.isArabic ? 'الرابط غير مُعدّ' : 'Donation URL not configured'}
            >
              {btnLabel}
            </button>
          )}

        </div>
      </div>
    );
  }
}
