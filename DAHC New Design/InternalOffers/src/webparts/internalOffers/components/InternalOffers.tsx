import * as React from 'react';
import styles from './InternalOffers.module.scss';
import type { IInternalOffersProps } from './IInternalOffersProps';
import { IOffer } from './InternalOffers.types';
import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp";

interface InternalOffersState {
  offers: IOffer[];
  loading: boolean;
  error?: string;
  language: 'en' | 'ar';
}

export default class InternalOffers extends React.Component<IInternalOffersProps, InternalOffersState> {
  private _sp: SPFI;

  constructor(props: IInternalOffersProps) {
    super(props);
    this.state = {
      offers: [],
      loading: true,
      language: 'en'
    };
    this._sp = spfi().using(SPFx(this.props.context));
    console.log("[InternalOffers] Constructor initialized.");
  }

  public componentDidMount(): void {
    console.log("[InternalOffers] componentDidMount called.");
    this._fetchOffers();
  }

  private async _fetchOffers(): Promise<void> {
    const listId = this.props.listId;
    console.log("[InternalOffers] _fetchOffers called. List ID:", listId);

    if (!listId || !/^[0-9a-fA-F-]{36}$/.test(listId)) {
      console.warn("[InternalOffers] Invalid or missing listId:", listId);
      this.setState({ loading: false, error: "Invalid or missing list ID." });
      return;
    }

    try {
      const items = await this._sp.web.lists.getById(listId).items.select(
        "Id",
        "ArabicTitle",
        "EnglishTitle",
        "ArabicDescription",
        "EnglishDescription",
        "ArabicEligibilityInfo",
        "EnglishEligibilityInfo",
        "Image",
        "LinktoOffer",
        "StartDate",
        "EndDate",
        "EnglishCategory",
        "IsFeatured"
      )();

      console.log("[InternalOffers] Items fetched from SharePoint:", items);

      const offers: IOffer[] = items.map(item => ({
        id: item.Id,
        title: item.ArabicTitle,
        englishTitle: item.EnglishTitle,
        description: item.EnglishDescription,
        arabicDescription: item.ArabicDescription,
        eligibility: item.EnglishEligibilityInfo,
        arabicEligibility: item.ArabicEligibilityInfo,
        imageUrl: item.Image || '',
        link: item.LinktoOffer?.Url || '',
        startDate: new Date(item.StartDate),
        endDate: new Date(item.EndDate),
        category: item.EnglishCategory,
        isFeatured: item.IsFeatured === true || item.IsFeatured === 'true'
      }));

      console.log("[InternalOffers] Offers mapped:", offers);

      this.setState({ offers, loading: false }, () => {
        console.log("[InternalOffers] State updated. Offers in state:", this.state.offers);
      });
    } catch (error) {
      console.error("[InternalOffers] Error fetching offers:", error);
      this.setState({ loading: false, error: "Error fetching offers." });
    }
  }

  public render(): React.ReactElement<IInternalOffersProps> {
    const { offers, loading, error, language } = this.state;
    const currentDate = new Date();

    console.log("[InternalOffers] render called. Loading:", loading, "Error:", error, "Offers:", offers);

    if (loading) return <div>Loading offers...</div>;
    if (error) return <div className={styles.error}>{error}</div>;

    const filteredOffers = offers.filter(o => o.endDate > currentDate);

    return (
      <section className={styles.internalOffers}>
        <div className={styles.toggleContainer}>
          <button onClick={() => this.setState({ language: language === 'en' ? 'ar' : 'en' })}>
            Switch to {language === 'en' ? 'Arabic' : 'English'}
          </button>
        </div>

        <div className={styles.grid}>
          {filteredOffers.map(offer => (
            <div
              key={offer.id}
              className={
                `${styles.card} ${offer.isFeatured ? styles.featured : ''} ` +
                (offer.endDate.getTime() - currentDate.getTime() < 3 * 24 * 60 * 60 * 1000 ? styles.timeSensitive : '')
              }
            >
              <div className={styles.banner}>
                <img src={offer.imageUrl} alt={language === 'en' ? offer.englishTitle : offer.title} className={styles.image} />
              </div>
              <h3>{language === 'en' ? offer.englishTitle : offer.title}</h3>
              <p>{language === 'en' ? offer.description : offer.arabicDescription}</p>
              <p className={styles.eligibility}>
                <strong>Eligibility:</strong> {language === 'en' ? offer.eligibility : offer.arabicEligibility}
              </p>
              <a href={offer.link} target="_blank" rel="noreferrer" className={styles.link}>View Offer</a>
            </div>
          ))}
        </div>
      </section>
    );
  }
}
